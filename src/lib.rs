//! The Microsoft Graph provider. It serves mail, calendars, tasks and contacts of Outlook.com
//! accounts from the Graph REST API, compiles to a WebAssembly component (`wasm32-wasip2`) like the
//! JMAP provider, and reaches Graph only through the core's `http` interface. That there is new mail it
//! hears over IMAP.
//!
//! The account's `server` is the API root, such as `https://graph.microsoft.com/v1.0`.

use std::collections::{BTreeMap, BTreeSet, HashSet};

use serde::de::DeserializeOwned;
use serde::{Deserialize, Serialize};
use serde_json::{Value, json};

wit_bindgen::generate!({
    inline: "
        package dockpost:graph;
        world graph {
            include dockpost:provider/groupware-provider@1.15.0;
            export dockpost:provider/mail-html@1.15.0;
            export dockpost:provider/mail-attachments@1.15.0;
            export dockpost:provider/mail-files@1.15.0;
            export dockpost:provider/mail-recipients@1.15.0;
            export dockpost:provider/mail-headers@1.15.0;
            export dockpost:provider/mail-bodies@1.15.0;
            export dockpost:provider/mail-search@1.15.0;
            export dockpost:provider/mail-embedded@1.15.0;
            export dockpost:provider/mail-folders@1.15.0;
            export dockpost:provider/mail-rules@1.15.0;
            export dockpost:provider/calendar-reminders@1.15.0;
            export dockpost:provider/calendar-guests@1.15.0;
            export dockpost:provider/mail-headers-many@1.15.0;
            export dockpost:provider/contacts-store@1.15.0;
            export dockpost:provider/mail-watch@1.15.0;
            export dockpost:provider/mail-find@1.15.0;
            export dockpost:provider/mail-source@1.15.0;
            export dockpost:provider/mail-invitations@1.15.0;
            export dockpost:provider/mail-answers@1.15.0;
        }
    ",
    path: "wit",
    world: "dockpost:graph/graph",
    generate_all,
});

mod calendar;
mod contacts;
mod invitations;
mod rules;
mod tasks;
mod watch;

use dockpost::provider::http;
use exports::dockpost::provider::account::{self, SignedIn};
use exports::dockpost::provider::mail_attachments::Attachment;
use exports::dockpost::provider::mail_embedded::Image;
use exports::dockpost::provider::mail_files as files;
use exports::dockpost::provider::mail_find::{self as find, Query};
use exports::dockpost::provider::mail_headers as headers;
use exports::dockpost::provider::mail_recipients::{self as recipients, Addressees};
use exports::dockpost::provider::mail_source::{self as source, Location};
use exports::dockpost::provider::mail_store::{
    self as store, Account, Changes, Error, Role, States,
};

struct Graph;

/// How far back a folder is synced first; once every folder is, the older messages follow.
const INITIAL_DAYS: i64 = 90;

/// Changed emails gathered before a sync round ends; the core asks for the rest.
const ROUND: usize = 500;

/// Starts the emails state. A state without it is from before changed messages were completed
/// (version 0.4.0): the first sync then replaces the emails that lost their subject and date.
const STATE_VERSION: &str = "2:";

/// Older messages gathered before a round ends, and per page: a round starts with a request
/// or more for every folder, so it should bring many.
const OLDER_ROUND: usize = 2000;
const OLDER_PAGE: &str = "odata.maxpagesize=200";

/// Messages fetched in one batch: Graph serves four requests per mailbox at a time.
const BATCH: usize = 4;

const MESSAGE_FIELDS: &str = "id,conversationId,parentFolderId,isRead,isDraft,flag,from,\
                              toRecipients,subject,receivedDateTime,bodyPreview,hasAttachments";

/// Graph's well-known folder names, by role, in the order folders are listed.
const ROLES: [(&str, Role); 6] = [
    ("inbox", Role::Inbox),
    ("drafts", Role::Drafts),
    ("sentitems", Role::Sent),
    ("archive", Role::Archive),
    ("junkemail", Role::Junk),
    ("deleteditems", Role::Trash),
];

impl account::Guest for Graph {
    fn sign_in(server: String) -> Result<SignedIn, account::Error> {
        let base = server.trim_end_matches('/');
        let me: Me = get(&format!(
            "{base}/me?$select=id,displayName,mail,userPrincipalName"
        ))
        .map_err(|error| match error {
            Error::Unauthorized => account::Error::Unauthorized,
            Error::NotPermitted(reason) => account::Error::NotPermitted(reason),
            Error::Unreachable(reason) => account::Error::Unreachable(reason),
            Error::Failed(reason) => account::Error::Failed(reason),
        })?;
        let mut contracts = vec!["mail.store", "calendar.store", "tasks.store"];
        contracts.extend(contacts::allowed(base).then_some("contacts.store"));
        Ok(SignedIn {
            remote_id: me.id,
            name: me
                .mail
                .or(me.user_principal_name)
                .or(me.display_name)
                .unwrap_or_default(),
            server: base.to_owned(),
            contracts: contracts.into_iter().map(str::to_owned).collect(),
        })
    }
}

/// The emails state behind [`STATE_VERSION`].
#[derive(Default, Serialize, Deserialize)]
struct Links {
    /// Each folder's next delta link, by folder ID.
    #[serde(flatten)]
    changes: BTreeMap<String, String>,
    /// The folders whose link still covers only [`INITIAL_DAYS`], once their delta over all
    /// messages has begun: that delta's next link. It replaces the other when it is through.
    #[serde(rename = "/older", default)]
    older: BTreeMap<String, String>,
    /// The folders whose link covers all their messages.
    #[serde(rename = "/whole", default)]
    whole: BTreeSet<String>,
}

impl store::Guest for Graph {
    /// Lists every folder, then follows each folder's message delta from where the last
    /// round stopped. When none has news, it goes on with the messages from before the first
    /// sync's reach.
    fn sync(account: Account, states: States) -> Result<Changes, Error> {
        let base = account.server.as_str();
        let folders = folders(base)?;
        let roles = roles(base)?;
        let ids: HashSet<&str> = folders.iter().map(|f| f.id.as_str()).collect();
        let known: Option<Links> = states
            .emails
            .as_deref()
            .and_then(|state| state.strip_prefix(STATE_VERSION))
            .and_then(|state| serde_json::from_str(state).ok());
        let reset = known.is_none();
        let mut links = known.unwrap_or_default();
        links
            .changes
            .retain(|folder, _| ids.contains(folder.as_str()));
        links
            .older
            .retain(|folder, _| ids.contains(folder.as_str()));
        links.whole.retain(|folder| ids.contains(folder.as_str()));

        let mut changes = Changes {
            mailboxes_complete: true,
            mailboxes: folders
                .iter()
                .map(|f| store::Mailbox {
                    id: f.id.clone(),
                    name: f.display_name.clone(),
                    parent: f
                        .parent_folder_id
                        .clone()
                        .filter(|parent| ids.contains(parent.as_str())),
                    role: role_of(&roles, &f.id),
                    // Graph has no folder order: folders with a role first, the rest by name.
                    sort_order: role_of(&roles, &f.id).map_or(ROLES.len() as u32, |role| {
                        ROLES.iter().position(|(_, r)| *r == role).unwrap_or(0) as u32
                    }),
                    total: f.total_item_count,
                    unread: f.unread_item_count,
                })
                .collect(),
            removed_mailboxes: Vec::new(),
            emails_reset: reset,
            emails: Vec::new(),
            removed_emails: Vec::new(),
            states: States {
                mailboxes: None,
                emails: None,
            },
            more: false,
        };
        let mut partial = Vec::new();
        'folders: for folder in &folders {
            let mut url = links
                .changes
                .get(&folder.id)
                .cloned()
                .unwrap_or_else(|| first_delta(base, &folder.id));
            loop {
                if changes.emails.len() + changes.removed_emails.len() + partial.len() >= ROUND {
                    links.changes.insert(folder.id.clone(), url);
                    changes.more = true;
                    break 'folders;
                }
                let reply = call(http::Method::Get, &url, None)?;
                // The delta link expired: start the folder over.
                if reply.status == 410 {
                    links.whole.remove(&folder.id);
                    url = first_delta(base, &folder.id);
                    continue;
                }
                let page: Page<Message> = parse(&ok(reply)?)?;
                sort(page.value, &mut changes, &mut partial)?;
                match (page.next, page.delta) {
                    (Some(next), _) => url = next,
                    (None, Some(delta)) => {
                        links.changes.insert(folder.id.clone(), delta);
                        break;
                    }
                    (None, None) => return Err(failed("a delta page without a next link")),
                }
            }
        }
        // News goes out first: the user waits for it, not for the older messages.
        if !changes.more && !folders.iter().all(|f| links.whole.contains(&f.id)) {
            changes.more = !changes.emails.is_empty();
        }
        if !changes.more {
            older(base, &folders, &mut links, &mut changes, &mut partial)?;
        }
        complete(base, &partial, &mut changes)?;
        let links = serde_json::to_string(&links).map_err(failed)?;
        changes.states.emails = Some(format!("{STATE_VERSION}{links}"));
        Ok(changes)
    }

    fn body(account: Account, email: String) -> Result<Option<store::MessageBody>, Error> {
        let url = message_url(&account, &email) + "?$select=body";
        let reply = call(http::Method::Get, &url, None)?;
        if reply.status == 404 {
            return Ok(None);
        }
        Ok(Some(parse::<WithBody>(&ok(reply)?)?.into_body()))
    }

    /// Flags first: moving gives the message a new ID.
    fn update(account: Account, email: String, update: store::EmailUpdate) -> Result<(), Error> {
        let url = message_url(&account, &email);
        let mut patch = serde_json::Map::new();
        if let Some(seen) = update.seen {
            patch.insert("isRead".into(), seen.into());
        }
        if let Some(flagged) = update.flagged {
            let status = if flagged { "flagged" } else { "notFlagged" };
            patch.insert("flag".into(), json!({ "flagStatus": status }));
        }
        if !patch.is_empty() {
            ok(call(http::Method::Patch, &url, Some(patch.into()))?)?;
        }
        if let Some(mailboxes) = update.mailboxes {
            let [folder] = mailboxes.as_slice() else {
                return Err(Error::Failed(
                    "an Outlook message is in exactly one folder".to_owned(),
                ));
            };
            let target = json!({ "destinationId": folder });
            ok(call(http::Method::Post, &(url + "/move"), Some(target))?)?;
        }
        Ok(())
    }

    fn save_draft(account: Account, message: store::Outgoing) -> Result<String, Error> {
        save_draft(&account, &message, None)
    }

    fn submit(account: Account, message: store::Outgoing) -> Result<(), Error> {
        submit(&account, &message, None)
    }

    fn remove(account: Account, email: String) -> Result<(), Error> {
        discard(&account, Some(&email))
    }

    fn push_url(_account: Account) -> Result<Option<String>, Error> {
        Ok(None)
    }

    fn is_change(_account: Account, _event: String, _data: String) -> bool {
        false
    }
}

impl exports::dockpost::provider::mail_html::Guest for Graph {
    fn save_draft(
        account: Account,
        message: store::Outgoing,
        html: String,
    ) -> Result<String, Error> {
        save_draft(&account, &message, Some(&html))
    }

    fn submit(account: Account, message: store::Outgoing, html: String) -> Result<(), Error> {
        submit(&account, &message, Some(&html))
    }
}

export!(Graph);

/// Saves `message` as a draft, replacing the one it was, and returns its ID.
fn save_draft(
    account: &Account,
    message: &store::Outgoing,
    html: Option<&str>,
) -> Result<String, Error> {
    let id = create_draft(account, message, html)?;
    discard(account, message.draft.as_deref())?;
    Ok(id)
}

/// A message with this Message-ID that is no longer a draft went out on an earlier
/// attempt; a draft other than the one being replaced is that attempt's, unsent.
fn submit(account: &Account, message: &store::Outgoing, html: Option<&str>) -> Result<(), Error> {
    let Some(unsent) = unsent(account, message)? else {
        return Ok(());
    };
    let id = match unsent.into_iter().next() {
        Some(earlier) => earlier,
        None => create_draft(account, message, html)?,
    };
    send(account, message, &id)
}

/// The drafts earlier attempts to send this message left, or `None` if it is out.
fn unsent(account: &Account, message: &store::Outgoing) -> Result<Option<Vec<String>>, Error> {
    let found: Page<Found> = get(&format!(
        "{}/me/messages?$select=id,isDraft&$filter=internetMessageId%20eq%20'{}'",
        account.server,
        encode(&format!("<{}>", message.message_id).replace('\'', "''"))
    ))?;
    if found.value.iter().any(|m| !m.is_draft) {
        return Ok(None);
    }
    let ids = found.value.into_iter().map(|m| m.id);
    Ok(Some(
        ids.filter(|id| Some(id) != message.draft.as_ref())
            .collect(),
    ))
}

/// Sends the draft `id`, then removes the one `message` was saved as.
fn send(account: &Account, message: &store::Outgoing, id: &str) -> Result<(), Error> {
    let url = message_url(account, id) + "/send";
    ok(call(http::Method::Post, &url, None)?)?;
    // ponytail: Graph sends asynchronously, so a retry within seconds may still find
    // the draft and send it again; check the Sent folder too if that ever happens.
    discard(account, message.draft.as_deref())
}

/// Files from this size on go through an upload session, which takes no smaller ones.
const SESSION_FROM: u64 = 3_000_000;
/// Graph wants less than 4 MB at a time.
const CHUNK: u64 = 3 << 20;

/// How far a submission with files is, kept between its uploads.
#[derive(Debug, Serialize, Deserialize)]
struct Progress {
    /// The draft the files are attached to.
    draft: String,
    /// Files attached so far.
    done: usize,
    /// The upload session of the next file, if it needs one, and the bytes it has.
    session: Option<String>,
    uploaded: u64,
}

impl files::Guest for Graph {
    /// Saves the message as a draft, attaches the files one by one, then sends it.
    fn submit(
        account: Account,
        message: store::Outgoing,
        html: Option<String>,
        files: Vec<files::File>,
        answer: Option<files::Answer>,
    ) -> Result<files::Step, Error> {
        let mut progress = match answer {
            Some(answer) => advance(answer, &files)?,
            None => {
                let Some(unsent) = unsent(&account, &message)? else {
                    return Ok(files::Step::Sent);
                };
                // They may lack files.
                for draft in &unsent {
                    discard(&account, Some(draft))?;
                }
                Progress {
                    draft: create_draft(&account, &message, html.as_deref())?,
                    done: 0,
                    session: None,
                    uploaded: 0,
                }
            }
        };
        let Some(file) = files.get(progress.done) else {
            send(&account, &message, &progress.draft)?;
            return Ok(files::Step::Sent);
        };
        let url = message_url(&account, &progress.draft) + "/attachments";
        if file.size >= SESSION_FROM && progress.session.is_none() {
            progress.session = Some(start_session(&url, file)?);
        }
        next_upload(&progress, file, url).map(files::Step::Upload)
    }
}

/// Opens an upload session for a large file and returns the URL its bytes go to.
fn start_session(attachments: &str, file: &files::File) -> Result<String, Error> {
    #[derive(Deserialize)]
    #[serde(rename_all = "camelCase")]
    struct Session {
        upload_url: String,
    }
    let item = json!({ "AttachmentItem": {
        "attachmentType": "file",
        "name": file.name,
        "size": file.size,
        "contentType": file.media_type,
    } });
    let url = format!("{attachments}/createUploadSession");
    let session: Session = parse(&ok(call(http::Method::Post, &url, Some(item))?)?)?;
    Ok(session.upload_url)
}

/// The next bytes of `file`: all of it, or a part for its upload session.
fn next_upload(
    progress: &Progress,
    file: &files::File,
    attachments: String,
) -> Result<files::Upload, Error> {
    let index = progress.done as u32;
    let state = serde_json::to_string(progress).map_err(failed)?;
    let Some(session) = &progress.session else {
        let fields = json!({
            "@odata.type": "#microsoft.graph.fileAttachment",
            "name": file.name,
            "contentType": file.media_type,
        })
        .to_string();
        let open = fields.trim_end_matches('}');
        return Ok(files::Upload {
            method: "POST".to_owned(),
            url: attachments,
            headers: vec![("content-type".to_owned(), "application/json".to_owned())],
            body: vec![
                files::Part::Text(format!("{open},\"contentBytes\":\"")),
                files::Part::Base64(files::Range {
                    index,
                    start: 0,
                    end: file.size,
                }),
                files::Part::Text("\"}".to_owned()),
            ],
            state,
        });
    };
    let (start, end) = (progress.uploaded, chunk_end(progress.uploaded, file.size));
    Ok(files::Upload {
        method: "PUT".to_owned(),
        url: session.clone(),
        headers: vec![(
            "content-range".to_owned(),
            format!("bytes {start}-{}/{}", end - 1, file.size),
        )],
        body: vec![files::Part::Bytes(files::Range { index, start, end })],
        state,
    })
}

fn chunk_end(start: u64, size: u64) -> u64 {
    (start + CHUNK).min(size)
}

/// The progress after an upload the server took.
fn advance(answer: files::Answer, files: &[files::File]) -> Result<Progress, Error> {
    let mut progress: Progress = serde_json::from_str(&answer.state).map_err(failed)?;
    let status = answer.status;
    // The session's URL is its own credential: a refusal says it ended, not the sign-in.
    if progress.session.is_some() && matches!(status, 401 | 403 | 404 | 410) {
        return Err(Error::Unreachable("the upload session ended".to_owned()));
    }
    ok(Reply {
        status,
        body: answer.body,
    })?;
    if progress.session.is_some() {
        let size = files.get(progress.done).map_or(0, |f| f.size);
        progress.uploaded = chunk_end(progress.uploaded, size);
        if progress.uploaded < size {
            return Ok(progress);
        }
        if status != 201 {
            return Err(failed("the last part of a file did not complete it"));
        }
    }
    progress.done += 1;
    progress.session = None;
    progress.uploaded = 0;
    Ok(progress)
}

/// Saves `message` as a new draft and returns its ID. A reply starts from Graph's own
/// reply draft, which carries `In-Reply-To` and `References`. Graph keeps one body: for HTML
/// it derives the text itself.
fn create_draft(
    account: &Account,
    message: &store::Outgoing,
    html: Option<&str>,
) -> Result<String, Error> {
    // ponytail: always sends as the signed-in user; `from` matters once shared mailboxes do.
    let recipients = |list: &[store::Address]| -> Value {
        list.iter()
            .map(|a| json!({ "emailAddress": { "name": a.name, "address": a.email } }))
            .collect()
    };
    let fields = json!({
        "subject": message.subject,
        "body": match html {
            Some(html) => json!({ "contentType": "html", "content": html }),
            None => json!({ "contentType": "text", "content": message.text }),
        },
        "toRecipients": recipients(&message.to),
        "ccRecipients": recipients(&message.cc),
        "bccRecipients": recipients(&message.bcc),
        "internetMessageId": format!("<{}>", message.message_id),
    });
    if let Some(original) = &message.reply_to_email {
        let url = message_url(account, original) + "/createReply";
        let reply = call(http::Method::Post, &url, Some(json!({})))?;
        // A reply to a message deleted meanwhile is saved as a new message.
        if reply.status != 404 {
            let created: Created = parse(&ok(reply)?)?;
            let url = message_url(account, &created.id);
            ok(call(http::Method::Patch, &url, Some(fields))?)?;
            return Ok(created.id);
        }
    }
    let url = format!("{}/me/messages", account.server);
    let created: Created = parse(&ok(call(http::Method::Post, &url, Some(fields))?)?)?;
    Ok(created.id)
}

/// Deletes a message for good; one that is already gone is no error.
fn discard(account: &Account, email: Option<&str>) -> Result<(), Error> {
    let Some(email) = email else {
        return Ok(());
    };
    let url = message_url(account, email) + "/permanentDelete";
    let reply = call(http::Method::Post, &url, None)?;
    if reply.status != 404 {
        ok(reply)?;
    }
    Ok(())
}

fn folder_url(account: &Account, folder: &str) -> String {
    format!("{}/me/mailFolders/{}", account.server, encode(folder))
}

impl exports::dockpost::provider::mail_folders::Guest for Graph {
    fn create(account: Account, name: String, parent: Option<String>) -> Result<String, Error> {
        let url = match parent {
            Some(parent) => folder_url(&account, &parent) + "/childFolders",
            None => format!("{}/me/mailFolders", account.server),
        };
        let new = json!({ "displayName": name });
        let created: Created = parse(&ok(call(http::Method::Post, &url, Some(new))?)?)?;
        Ok(created.id)
    }

    fn rename(account: Account, mailbox: String, name: String) -> Result<(), Error> {
        let url = folder_url(&account, &mailbox);
        let change = json!({ "displayName": name });
        ok(call(http::Method::Patch, &url, Some(change))?).map(drop)
    }

    fn reparent(
        account: Account,
        mailbox: String,
        parent: Option<String>,
    ) -> Result<String, Error> {
        let url = folder_url(&account, &mailbox) + "/move";
        let target = parent.as_deref().unwrap_or("msgfolderroot");
        let target = json!({ "destinationId": target });
        let moved: Created = parse(&ok(call(http::Method::Post, &url, Some(target))?)?)?;
        Ok(moved.id)
    }

    fn remove(account: Account, mailbox: String) -> Result<(), Error> {
        let url = folder_url(&account, &mailbox) + "/permanentDelete";
        let reply = call(http::Method::Post, &url, None)?;
        if reply.status != 404 {
            ok(reply)?;
        }
        Ok(())
    }
}

impl exports::dockpost::provider::mail_attachments::Guest for Graph {
    fn attachments(account: Account, email: String) -> Result<Vec<Attachment>, Error> {
        let url = message_url(&account, &email) + "/attachments";
        let files = file_attachments(call(http::Method::Get, &(url.clone() + FILE_FIELDS), None)?)?;
        Ok(files.into_iter().map(|a| a.into_file(&url)).collect())
    }
}

const FILE_FIELDS: &str = "?$select=id,name,contentType,size";

impl exports::dockpost::provider::mail_embedded::Guest for Graph {
    fn images(account: Account, email: String) -> Result<Vec<Image>, Error> {
        let url = message_url(&account, &email) + "/attachments";
        // Only file attachments have a content ID, so its name needs their type.
        let fields = format!("{url}{FILE_FIELDS},microsoft.graph.fileAttachment/contentId");
        let mut reply = call(http::Method::Get, &fields, None)?;
        if reply.status == 400 {
            // Without a selection all fields come, the files' bytes too.
            reply = call(http::Method::Get, &url, None)?;
        }
        Ok((file_attachments(reply)?.into_iter())
            .filter_map(|a| {
                let content_id = a.embedded_as()?;
                let file = a.into_file(&url);
                Some(Image { content_id, file })
            })
            .collect())
    }
}

/// File attachments only: attached messages and links to cloud files have no bytes to
/// download.
fn file_attachments(reply: Reply) -> Result<Vec<GraphAttachment>, Error> {
    if reply.status == 404 {
        return Ok(Vec::new());
    }
    let page: Page<GraphAttachment> = parse(&ok(reply)?)?;
    Ok((page.value.into_iter())
        .filter(|a| a.kind == "#microsoft.graph.fileAttachment")
        .collect())
}

impl recipients::Guest for Graph {
    fn recipients(account: Account, email: String) -> Result<Option<Addressees>, Error> {
        let fields = "?$select=toRecipients,ccRecipients,bccRecipients,replyTo";
        let url = message_url(&account, &email) + fields;
        let reply = call(http::Method::Get, &url, None)?;
        if reply.status == 404 {
            return Ok(None);
        }
        let headers: Headers = parse(&ok(reply)?)?;
        let list = |recipients: Vec<Recipient>| {
            (recipients.into_iter())
                .filter_map(Recipient::into_address)
                .collect()
        };
        Ok(Some(Addressees {
            to: list(headers.to_recipients),
            cc: list(headers.cc_recipients),
            bcc: list(headers.bcc_recipients),
            reply_to: list(headers.reply_to),
        }))
    }
}

impl headers::Guest for Graph {
    fn headers(
        account: Account,
        email: String,
        names: Vec<String>,
    ) -> Result<Vec<(String, String)>, Error> {
        let url = message_url(&account, &email) + "?$select=internetMessageHeaders";
        let reply = call(http::Method::Get, &url, None)?;
        if reply.status == 404 {
            return Ok(Vec::new());
        }
        let message: RawHeaders = parse(&ok(reply)?)?;
        Ok(message.named(&names))
    }
}

impl WithBody {
    fn into_body(self) -> store::MessageBody {
        let content = Some(self.body.content);
        let (html, text) = match self.body.content_type.as_str() {
            "html" => (content, None),
            _ => (None, content),
        };
        store::MessageBody { html, text }
    }
}

impl exports::dockpost::provider::mail_bodies::Guest for Graph {
    fn bodies(
        account: Account,
        emails: Vec<String>,
    ) -> Result<Vec<(String, store::MessageBody)>, Error> {
        let bodies = of_each::<WithBody>(&account, &emails, "body")?;
        let bodies = bodies.into_iter().map(|(id, body)| (id, body.into_body()));
        Ok(bodies.collect())
    }
}

type NamedHeaders = Vec<(String, String)>;

impl exports::dockpost::provider::mail_headers_many::Guest for Graph {
    fn headers(
        account: Account,
        emails: Vec<String>,
        names: Vec<String>,
    ) -> Result<Vec<(String, NamedHeaders)>, Error> {
        let found = of_each::<RawHeaders>(&account, &emails, "internetMessageHeaders")?;
        let found = found.into_iter().map(|(id, all)| (id, all.named(&names)));
        Ok(found.collect())
    }
}

/// One property of each message, without those that are gone.
fn of_each<T: DeserializeOwned>(
    account: &Account,
    emails: &[String],
    property: &str,
) -> Result<Vec<(String, T)>, Error> {
    let mut found = Vec::new();
    for ids in emails.chunks(BATCH) {
        let paths = ids.iter().enumerate().map(|(i, id)| {
            let path = format!("/me/messages/{}?$select={property}", encode(id));
            (i.to_string(), path)
        });
        for answer in batch(&account.server, paths)? {
            let id = answer.id.parse::<usize>().ok().and_then(|i| ids.get(i));
            let id = id.ok_or_else(|| failed("an answer to no request"))?;
            if answer.status == 404 {
                continue;
            }
            let body = ok(Reply {
                status: answer.status,
                body: answer.body.to_string(),
            })?;
            found.push((id.clone(), parse(&body)?));
        }
    }
    Ok(found)
}

impl exports::dockpost::provider::mail_search::Guest for Graph {
    fn search(
        account: Account,
        words: Vec<String>,
        limit: u32,
    ) -> Result<Vec<store::Email>, Error> {
        match search_query(&words) {
            query if query.is_empty() => Ok(Vec::new()),
            query => newest(&account, None, &query, limit),
        }
    }
}

impl find::Guest for Graph {
    fn find(account: Account, query: Query, limit: u32) -> Result<Vec<store::Email>, Error> {
        match find_query(&query) {
            text if text.is_empty() && query.mailbox.is_none() => Ok(Vec::new()),
            text => newest(&account, query.mailbox.as_deref(), &text, limit),
        }
    }
}

/// The newest messages of a folder, or of all, that fit the `$search` query, if there is one.
fn newest(
    account: &Account,
    folder: Option<&str>,
    query: &str,
    limit: u32,
) -> Result<Vec<store::Email>, Error> {
    let folder = folder.map(|id| format!("/mailFolders/{}", encode(id)));
    // A search comes newest first and takes no order.
    let which = match query {
        "" => "$orderby=receivedDateTime%20desc".to_owned(),
        _ => format!("$search={}", encode(&format!("\"{query}\""))),
    };
    let page: Page<Message> = get(&format!(
        "{}/me{}/messages?{which}&$select={MESSAGE_FIELDS}&$top={limit}",
        account.server,
        folder.unwrap_or_default(),
    ))?;
    (page.value.into_iter())
        .take(limit as usize)
        .map(Message::into_email)
        .collect()
}

/// The query in Graph's search language, KQL. The dates are a day wider on both sides, as KQL
/// knows days only and not whose; the core drops what is too much.
fn find_query(query: &Query) -> String {
    let mut all = vec![search_query(&query.words)];
    for (field, texts) in [
        ("from", &query.from),
        ("to", &query.to),
        ("subject", &query.subject),
    ] {
        // Part by part: two values of one property would mean either of them without the AND.
        // Addresses stay whole.
        let plain = |c: char| c.is_alphanumeric() || (field != "subject" && "@.-_".contains(c));
        let words = texts.iter().flat_map(|t| t.split(|c| !plain(c)));
        all.extend(words.filter(|w| !w.is_empty()).map(|w| {
            let w = w.to_lowercase();
            match field {
                "to" => format!("(to:{w} OR cc:{w})"),
                _ => format!("{field}:{w}"),
            }
        }));
    }
    let day = |ms: i64, days: i64| {
        let at = jiff::Timestamp::from_millisecond(ms.saturating_add(days * 86_400_000)).ok()?;
        Some(at.strftime("%Y-%m-%d").to_string())
    };
    if let Some(day) = query.since.and_then(|ms| day(ms, -1)) {
        all.push(format!("received>={day}"));
    }
    if let Some(day) = query.before.and_then(|ms| day(ms, 1)) {
        all.push(format!("received<={day}"));
    }
    if query.has_attachment {
        all.push("hasAttachments:true".to_owned());
    }
    all.retain(|part| !part.is_empty());
    all.join(" AND ")
}

impl source::Guest for Graph {
    fn source(account: Account, email: String) -> Result<Option<Location>, Error> {
        let url = message_url(&account, &email);
        let there = call(http::Method::Get, &(url.clone() + "?$select=id"), None)?;
        if there.status == 404 {
            return Ok(None);
        }
        ok(there)?;
        Ok(Some(Location::Url(url + "/$value")))
    }
}

/// Words for `$search`, without what its query language gives a meaning: signs such as `:` and
/// quotes, and the operators, which are in capitals.
fn search_query(words: &[String]) -> String {
    let plain = |c: char| if c.is_alphanumeric() { c } else { ' ' };
    let text: String = words.join(" ").chars().map(plain).collect();
    let words: Vec<_> = text.split_whitespace().map(str::to_lowercase).collect();
    words.join(" ")
}

/// Graph leaves the headers out of messages the user wrote.
#[derive(Default, Deserialize)]
#[serde(rename_all = "camelCase", default)]
struct RawHeaders {
    internet_message_headers: Vec<RawHeader>,
}

impl RawHeaders {
    fn named(self, names: &[String]) -> Vec<(String, String)> {
        (self.internet_message_headers.into_iter())
            .filter(|h| names.iter().any(|n| n.eq_ignore_ascii_case(&h.name)))
            .map(|h| (h.name, h.value))
            .collect()
    }
}

#[derive(Deserialize)]
struct RawHeader {
    name: String,
    value: String,
}

#[derive(Default, Deserialize)]
#[serde(rename_all = "camelCase", default)]
struct Headers {
    to_recipients: Vec<Recipient>,
    cc_recipients: Vec<Recipient>,
    bcc_recipients: Vec<Recipient>,
    reply_to: Vec<Recipient>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct GraphAttachment {
    #[serde(rename = "@odata.type")]
    kind: String,
    id: String,
    name: Option<String>,
    content_type: Option<String>,
    #[serde(default)]
    size: u64,
    content_id: Option<String>,
}

impl GraphAttachment {
    /// The content ID the message's text shows this image by.
    fn embedded_as(&self) -> Option<String> {
        let image = (self.content_type.as_deref())
            .is_some_and(|t| t.to_ascii_lowercase().starts_with("image/"));
        let id = self.content_id.as_deref()?.trim_matches(['<', '>', ' ']);
        (image && !id.is_empty()).then(|| id.to_owned())
    }

    /// `url` is that of the message's attachments.
    fn into_file(self, url: &str) -> Attachment {
        Attachment {
            url: format!("{url}/{}/$value", encode(&self.id)),
            id: self.id,
            name: self.name,
            media_type: (self.content_type)
                .unwrap_or_else(|| "application/octet-stream".to_owned()),
            size: self.size,
        }
    }
}

fn message_url(account: &Account, email: &str) -> String {
    format!("{}/me/messages/{}", account.server, encode(email))
}

/// Sorts a delta's messages into what is there, what is gone, and what needs fetching.
fn sort(
    messages: Vec<Message>,
    changes: &mut Changes,
    partial: &mut Vec<String>,
) -> Result<(), Error> {
    for message in messages {
        if message.removed.is_some() {
            changes.removed_emails.push(message.id);
        } else if message.received_date_time.is_none() {
            partial.push(message.id);
        } else {
            changes.emails.push(message.into_email()?);
        }
    }
    Ok(())
}

/// Goes on with the messages from before the first sync's reach, folder by folder. A delta
/// with a date filter never reports older ones, so each folder gets a second one without.
fn older(
    base: &str,
    folders: &[Folder],
    links: &mut Links,
    changes: &mut Changes,
    partial: &mut Vec<String>,
) -> Result<(), Error> {
    let mut got = 0;
    for folder in folders {
        if links.whole.contains(&folder.id) {
            continue;
        }
        let mut url = (links.older.get(&folder.id).cloned()).unwrap_or_else(|| {
            let folder = encode(&folder.id);
            format!("{base}/me/mailFolders/{folder}/messages/delta?$select={MESSAGE_FIELDS}")
        });
        loop {
            if got >= OLDER_ROUND {
                links.older.insert(folder.id.clone(), url);
                changes.more = true;
                return Ok(());
            }
            let prefer = vec![("prefer".to_owned(), OLDER_PAGE.to_owned())];
            let reply = call_with(http::Method::Get, &url, prefer, None)?;
            // The link expired: this folder starts over with the next round.
            if reply.status == 410 {
                links.older.remove(&folder.id);
                changes.more = true;
                return Ok(());
            }
            let page: Page<Message> = parse(&ok(reply)?)?;
            got += page.value.len();
            sort(page.value, changes, partial)?;
            match (page.next, page.delta) {
                (Some(next), _) => url = next,
                (None, Some(delta)) => {
                    links.older.remove(&folder.id);
                    links.changes.insert(folder.id.clone(), delta);
                    links.whole.insert(folder.id.clone());
                    break;
                }
                (None, None) => return Err(failed("a delta page without a next link")),
            }
        }
    }
    Ok(())
}

/// Fetches messages a delta names with only what changed, such as `isRead`.
fn complete(base: &str, ids: &[String], changes: &mut Changes) -> Result<(), Error> {
    for ids in ids.chunks(BATCH) {
        let paths = ids.iter().enumerate().map(|(i, id)| {
            let path = format!("/me/messages/{}?$select={MESSAGE_FIELDS}", encode(id));
            (i.to_string(), path)
        });
        for answer in batch(base, paths)? {
            let id = answer.id.parse::<usize>().ok().and_then(|i| ids.get(i));
            let id = id.ok_or_else(|| failed("an answer to no request"))?;
            if answer.status == 404 {
                changes.removed_emails.push(id.clone());
                continue;
            }
            let body = ok(Reply {
                status: answer.status,
                body: answer.body.to_string(),
            })?;
            changes.emails.push(parse::<Message>(&body)?.into_email()?);
        }
    }
    Ok(())
}

/// The newest messages of a folder, as the start of its delta.
fn first_delta(base: &str, folder: &str) -> String {
    let since = jiff::Timestamp::now()
        .checked_sub(jiff::SignedDuration::from_hours(24 * INITIAL_DAYS))
        .unwrap_or(jiff::Timestamp::UNIX_EPOCH)
        .round(jiff::Unit::Second)
        .unwrap_or(jiff::Timestamp::UNIX_EPOCH);
    format!(
        "{base}/me/mailFolders/{}/messages/delta?$select={MESSAGE_FIELDS}\
         &$filter=receivedDateTime%20ge%20{since}&$orderby=receivedDateTime%20desc",
        encode(folder)
    )
}

/// Every folder, child folders included: the first round of a folder delta lists them all.
fn folders(base: &str) -> Result<Vec<Folder>, Error> {
    let mut url = format!("{base}/me/mailFolders/delta");
    let mut folders = Vec::new();
    loop {
        let page: Page<Folder> = get(&url)?;
        folders.extend(page.value);
        match page.next {
            Some(next) => url = next,
            None => return Ok(folders),
        }
    }
}

fn role_of(roles: &[(String, Role)], folder: &str) -> Option<Role> {
    roles
        .iter()
        .find(|(id, _)| id == folder)
        .map(|(_, role)| *role)
}

/// The IDs of the well-known folders the account has, in one batch request.
fn roles(base: &str) -> Result<Vec<(String, Role)>, Error> {
    let paths = ROLES.iter().map(|(name, _)| {
        (
            (*name).to_owned(),
            format!("/me/mailFolders/{name}?$select=id"),
        )
    });
    Ok(batch(base, paths)?
        .into_iter()
        .filter(|answer| answer.status == 200)
        .filter_map(|answer| {
            let role = ROLES.iter().find(|(name, _)| *name == answer.id)?.1;
            Some((answer.body["id"].as_str()?.to_owned(), role))
        })
        .collect())
}

/// One answer of a batch; `id` is the one its request had.
#[derive(Deserialize)]
struct BatchAnswer {
    id: String,
    status: u16,
    #[serde(default)]
    body: Value,
}

/// GETs paths in one batch request, each with an ID its answer comes back with.
fn batch(
    base: &str,
    paths: impl Iterator<Item = (String, String)>,
) -> Result<Vec<BatchAnswer>, Error> {
    #[derive(Deserialize)]
    struct Batch {
        responses: Vec<BatchAnswer>,
    }
    let requests: Vec<Value> = paths
        .map(|(id, url)| json!({ "id": id, "method": "GET", "url": url }))
        .collect();
    let reply = call(
        http::Method::Post,
        &format!("{base}/$batch"),
        Some(json!({ "requests": requests })),
    )?;
    Ok(parse::<Batch>(&ok(reply)?)?.responses)
}

struct Reply {
    status: u16,
    body: String,
}

fn call(method: http::Method, url: &str, body: Option<Value>) -> Result<Reply, Error> {
    call_with(method, url, Vec::new(), body)
}

fn call_with(
    method: http::Method,
    url: &str,
    headers: Vec<(String, String)>,
    body: Option<Value>,
) -> Result<Reply, Error> {
    let request = http::Request {
        method,
        url: url.to_owned(),
        headers,
        body: body.map(|b| b.to_string()),
    };
    let response = http::send(&request).map_err(|error| match error {
        http::Error::NotPermitted(reason) => Error::NotPermitted(reason),
        http::Error::Failed(reason) => Error::Unreachable(reason),
    })?;
    Ok(Reply {
        status: response.status,
        body: response.body,
    })
}

/// The body of a successful reply, or the error Graph's answer stands for.
fn ok(reply: Reply) -> Result<String, Error> {
    match reply.status {
        200..=299 => Ok(reply.body),
        401 | 403 => Err(Error::Unauthorized),
        status @ (429 | 500..) => Err(Error::Unreachable(format!(
            "the server answered HTTP {status}"
        ))),
        status => {
            let error: Value = serde_json::from_str(&reply.body).unwrap_or_default();
            let reason = error["error"]["message"]
                .as_str()
                .unwrap_or("no reason given");
            Err(Error::Failed(format!(
                "the server answered HTTP {status}: {reason}"
            )))
        }
    }
}

fn get<T: DeserializeOwned>(url: &str) -> Result<T, Error> {
    parse(&ok(call(http::Method::Get, url, None)?)?)
}

fn parse<T: DeserializeOwned>(body: &str) -> Result<T, Error> {
    serde_json::from_str(body).map_err(failed)
}

fn failed(error: impl std::fmt::Display) -> Error {
    Error::Failed(format!("unexpected server response: {error}"))
}

/// Percent-encodes everything but unreserved characters, for paths and query values.
fn encode(value: &str) -> String {
    value
        .bytes()
        .map(|b| match b {
            b'A'..=b'Z' | b'a'..=b'z' | b'0'..=b'9' | b'-' | b'.' | b'_' | b'~' => {
                char::from(b).to_string()
            }
            _ => format!("%{b:02X}"),
        })
        .collect()
}

#[derive(Deserialize)]
struct Page<T> {
    value: Vec<T>,
    #[serde(rename = "@odata.nextLink")]
    next: Option<String>,
    #[serde(rename = "@odata.deltaLink")]
    delta: Option<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct Me {
    id: String,
    display_name: Option<String>,
    mail: Option<String>,
    user_principal_name: Option<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct Folder {
    id: String,
    #[serde(default)]
    display_name: String,
    parent_folder_id: Option<String>,
    #[serde(default)]
    total_item_count: u64,
    #[serde(default)]
    unread_item_count: u64,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct Message {
    id: String,
    #[serde(rename = "@removed")]
    removed: Option<Value>,
    conversation_id: Option<String>,
    parent_folder_id: Option<String>,
    is_read: Option<bool>,
    is_draft: Option<bool>,
    flag: Option<Flag>,
    from: Option<Recipient>,
    #[serde(default)]
    to_recipients: Vec<Recipient>,
    subject: Option<String>,
    received_date_time: Option<String>,
    body_preview: Option<String>,
    has_attachments: Option<bool>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct Flag {
    flag_status: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct Recipient {
    email_address: Address,
}

#[derive(Deserialize)]
struct Address {
    name: Option<String>,
    address: Option<String>,
}

impl Recipient {
    fn into_address(self) -> Option<store::Address> {
        let Address { name, address } = self.email_address;
        Some(store::Address {
            name: name.filter(|n| !n.is_empty()),
            email: address?,
        })
    }
}

impl Message {
    fn into_email(self) -> Result<store::Email, Error> {
        let received_at = match &self.received_date_time {
            Some(time) => time.parse::<jiff::Timestamp>().map_err(failed)?,
            None => jiff::Timestamp::UNIX_EPOCH,
        };
        Ok(store::Email {
            thread: self.conversation_id.unwrap_or_else(|| self.id.clone()),
            id: self.id,
            mailboxes: self.parent_folder_id.into_iter().collect(),
            flags: store::Flags {
                seen: self.is_read.unwrap_or(false),
                flagged: self.flag.is_some_and(|f| f.flag_status == "flagged"),
                // Graph's v1.0 API does not say whether a message was answered.
                answered: false,
                draft: self.is_draft.unwrap_or(false),
            },
            from: self
                .from
                .and_then(Recipient::into_address)
                .into_iter()
                .collect(),
            to: self
                .to_recipients
                .into_iter()
                .filter_map(Recipient::into_address)
                .collect(),
            subject: self.subject.unwrap_or_default(),
            received_at: received_at.as_millisecond(),
            preview: self.body_preview.unwrap_or_default(),
            // Graph's v1.0 API does not report a message's size.
            size: 0,
            has_attachment: self.has_attachments.unwrap_or(false),
        })
    }
}

#[derive(Deserialize)]
struct Created {
    id: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct Found {
    id: String,
    is_draft: bool,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct WithBody {
    body: Body,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct Body {
    content_type: String,
    content: String,
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn searches_for_plain_words() {
        let words = ["Q1:", "\"report\"", "OR", "Übersicht"].map(str::to_owned);
        assert_eq!(search_query(&words), "q1 report or übersicht");
        assert_eq!(search_query(&["*".to_owned()]), "");
    }

    #[test]
    fn finds_by_every_part_of_the_query() {
        let text = |words: &[&str]| words.iter().map(|w| (*w).to_owned()).collect();
        let mut query = Query {
            words: text(&["budget", "2026"]),
            from: text(&["Maria Lopez"]),
            to: text(&["jane@example.com"]),
            subject: text(&["\"plan\" OR"]),
            mailbox: None,
            since: Some(1_790_812_800_000),
            before: Some(1_793_491_200_000),
            has_attachment: true,
        };
        assert_eq!(
            find_query(&query),
            "budget 2026 AND from:maria AND from:lopez AND \
             (to:jane@example.com OR cc:jane@example.com) AND subject:plan AND subject:or \
             AND received>=2026-09-30 AND received<=2026-11-02 AND hasAttachments:true"
        );
        query = Query {
            words: Vec::new(),
            from: Vec::new(),
            to: Vec::new(),
            subject: Vec::new(),
            since: None,
            before: None,
            has_attachment: false,
            ..query
        };
        assert_eq!(find_query(&query), "");
    }

    #[test]
    fn a_state_from_before_older_messages_keeps_its_links() {
        let mut links: Links = serde_json::from_str(r#"{"inbox":"https://x/1"}"#).unwrap();
        assert_eq!(links.changes["inbox"], "https://x/1");
        assert!(links.older.is_empty() && links.whole.is_empty());

        links.whole.insert("inbox".to_owned());
        links
            .older
            .insert("sent".to_owned(), "https://x/2".to_owned());
        let kept = serde_json::to_string(&links).unwrap();
        let links: Links = serde_json::from_str(&kept).unwrap();
        assert_eq!(links.changes.len(), 1);
        assert_eq!(links.older["sent"], "https://x/2");
        assert!(links.whole.contains("inbox"));
    }

    #[test]
    fn only_images_with_a_content_id_are_embedded() {
        let body = serde_json::json!({ "value": [
            { "@odata.type": "#microsoft.graph.fileAttachment", "id": "1", "name": "logo.png",
              "contentType": "image/png", "size": 4, "contentId": "<logo@example.com>" },
            { "@odata.type": "#microsoft.graph.fileAttachment", "id": "2", "name": "q1.pdf",
              "contentType": "application/pdf", "size": 4, "contentId": "q1@example.com" },
            { "@odata.type": "#microsoft.graph.fileAttachment", "id": "3", "name": "photo.jpg",
              "contentType": "image/jpeg", "size": 4, "contentId": null },
            { "@odata.type": "#microsoft.graph.itemAttachment", "id": "4", "name": "Fwd",
              "contentType": null, "size": 4 }
        ] })
        .to_string();

        let files = file_attachments(Reply { status: 200, body }).unwrap();

        let embedded: Vec<_> = files.iter().map(GraphAttachment::embedded_as).collect();
        assert_eq!(embedded, [Some("logo@example.com".to_owned()), None, None]);
    }

    #[test]
    fn only_the_headers_asked_for_come_back() {
        let message: RawHeaders = serde_json::from_value(serde_json::json!({
            "internetMessageHeaders": [
                { "name": "Received", "value": "from mx.example.org" },
                { "name": "list-unsubscribe", "value": "<https://example.org/u>" }
            ]
        }))
        .unwrap();

        let found = message.named(&["List-Unsubscribe".to_owned()]);

        let expected = ("list-unsubscribe", "<https://example.org/u>");
        assert_eq!(found, [(expected.0.to_owned(), expected.1.to_owned())]);
        // A message the user wrote has none.
        let sent: RawHeaders = serde_json::from_str("{}").unwrap();
        assert!(sent.internet_message_headers.is_empty());
    }
}
