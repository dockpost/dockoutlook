//! Outlook's contacts: `/me/contacts`, and the folders beside it. Graph keeps up to three mail
//! addresses without a kind, one mobile number, and one postal address of each kind.

use std::hash::{DefaultHasher, Hash, Hasher};

use serde_json::{Map, Value, json};

use crate::exports::dockpost::provider::contacts_store::{
    self, Account, AddressBook, Changes, Contact, Entry, Error, Fields, Label, Person, Postal,
};
use crate::{Created, Graph, Page, http};
use crate::{call, encode, get, ok, parse};

/// The folder that every account has; the list of folders leaves it out.
const MAIN: &str = "main";

impl contacts_store::Guest for Graph {
    /// Asks what version each contact has, and for the contacts only when one differs.
    fn sync(account: Account, state: Option<String>) -> Result<Changes, Error> {
        let base = &account.server;
        let folders: Vec<Value> = all(format!("{base}/me/contactFolders?$top=100"))?;
        let mut books = vec![AddressBook {
            id: MAIN.to_owned(),
            name: "Contacts".to_owned(),
            is_default: true,
            read_only: false,
        }];
        books.extend(folders.iter().map(|folder| AddressBook {
            id: text(&folder["id"]),
            name: text(&folder["displayName"]),
            is_default: false,
            read_only: false,
        }));
        // The number goes up when more of a contact is read, so that all are fetched once more.
        let mut seen = DefaultHasher::new();
        for book in &books {
            let url = contacts_url(&account, &book.id) + "?$select=id,changeKey&$top=500";
            for contact in all::<Value>(url)? {
                (text(&contact["id"]), text(&contact["changeKey"])).hash(&mut seen);
            }
        }
        let new = Some(format!("1/{:x}", seen.finish()));
        let mut changes = Changes {
            contacts_reset: new != state,
            contacts: Vec::new(),
            removed_contacts: Vec::new(),
            state: new,
            more: false,
            books,
        };
        if changes.contacts_reset {
            for book in &changes.books {
                let found: Vec<Value> = all(contacts_url(&account, &book.id) + "?$top=200")?;
                changes
                    .contacts
                    .extend(found.iter().map(|c| read(c, &book.id)));
            }
        }
        Ok(changes)
    }

    fn create(account: Account, book: String, person: Person) -> Result<String, Error> {
        let mut contact = write(&Value::Null, &person, Fields::all())?;
        contact.retain(|_, value| !value.is_null());
        let url = contacts_url(&account, &book);
        let reply = call(http::Method::Post, &url, Some(Value::Object(contact)))?;
        Ok(parse::<Created>(&ok(reply)?)?.id)
    }

    fn update(
        account: Account,
        contact: String,
        person: Person,
        changed: Fields,
    ) -> Result<(), Error> {
        let url = contact_url(&account, &contact);
        let patch = write(&get(&url)?, &person, changed)?;
        ok(call(http::Method::Patch, &url, Some(Value::Object(patch)))?)?;
        Ok(())
    }

    fn remove(account: Account, contact: String) -> Result<(), Error> {
        let reply = call(http::Method::Delete, &contact_url(&account, &contact), None)?;
        if reply.status != 404 {
            ok(reply)?;
        }
        Ok(())
    }
}

/// Whether the user let Dockpost see the contacts: sign-ins from before it asked did not.
pub(crate) fn allowed(base: &str) -> bool {
    let answer = get::<Value>(&format!("{base}/me/contacts?$select=id&$top=1"));
    !matches!(answer, Err(Error::Unauthorized))
}

fn contacts_url(account: &Account, book: &str) -> String {
    match book {
        MAIN => format!("{}/me/contacts", account.server),
        _ => format!(
            "{}/me/contactFolders/{}/contacts",
            account.server,
            encode(book)
        ),
    }
}

fn contact_url(account: &Account, contact: &str) -> String {
    format!("{}/me/contacts/{}", account.server, encode(contact))
}

fn all<T: serde::de::DeserializeOwned>(url: String) -> Result<Vec<T>, Error> {
    let (mut out, mut url) = (Vec::new(), Some(url));
    while let Some(next) = url {
        let page: Page<T> = get(&next)?;
        out.extend(page.value);
        url = page.next;
    }
    Ok(out)
}

fn text(value: &Value) -> String {
    value.as_str().unwrap_or_default().trim().to_owned()
}

const ADDRESSES: [(&str, Label); 3] = [
    ("homeAddress", Label::Home),
    ("businessAddress", Label::Work),
    ("otherAddress", Label::Other),
];

/// What Outlook keeps and Dockpost does not show.
const MORE: [&str; 16] = [
    "middleName",
    "nickName",
    "title",
    "generation",
    "department",
    "officeLocation",
    "profession",
    "spouseName",
    "assistantName",
    "manager",
    "businessHomePage",
    "initials",
    "yomiGivenName",
    "children",
    "imAddresses",
    "categories",
];

fn read(contact: &Value, book: &str) -> Contact {
    let field = |name: &str| text(&contact[name]);
    let list = |name: &str| contact[name].as_array().cloned().unwrap_or_default();
    let emails = list("emailAddresses").into_iter().enumerate();
    let emails = emails.map(|(i, email)| Entry {
        id: i.to_string(),
        label: Label::Other,
        value: text(&email["address"]),
    });
    let mut phones = Vec::new();
    for (name, label) in [("homePhones", Label::Home), ("businessPhones", Label::Work)] {
        let numbers = list(name).into_iter().enumerate();
        phones.extend(numbers.map(|(i, number)| (format!("{name}{i}"), label, text(&number))));
    }
    phones.push((
        "mobilePhone".to_owned(),
        Label::Mobile,
        field("mobilePhone"),
    ));
    let phones = phones.into_iter().filter(|(.., number)| !number.is_empty());
    let addresses = ADDRESSES.iter().filter_map(|(name, label)| {
        let part = |part: &str| text(&contact[*name][part]);
        let address = Postal {
            id: (*name).to_owned(),
            label: *label,
            street: part("street"),
            postcode: part("postalCode"),
            town: part("city"),
            region: part("state"),
            country: part("countryOrRegion"),
        };
        let parts = [
            &address.street,
            &address.postcode,
            &address.town,
            &address.region,
        ];
        let empty = parts.iter().all(|p| p.is_empty()) && address.country.is_empty();
        (!empty).then_some(address)
    });
    let mut person = Person {
        name: field("displayName"),
        given: field("givenName"),
        surname: field("surname"),
        company: field("companyName"),
        job_title: field("jobTitle"),
        emails: emails.filter(|e| !e.value.is_empty()).collect(),
        phones: phones
            .map(|(id, label, value)| Entry { id, label, value })
            .collect(),
        addresses: addresses.collect(),
        // A day, which Outlook keeps with a time; the year 1604 stands for none.
        birthday: match field("birthday").get(..10) {
            Some(day) => day
                .strip_prefix("1604-")
                .map_or(day.to_owned(), |d| format!("--{d}")),
            None => String::new(),
        },
        notes: field("personalNotes"),
    };
    if person.name.is_empty() {
        let mail = person.emails.first().map(|e| e.value.clone());
        let full = format!("{} {}", person.given, person.surname)
            .trim()
            .to_owned();
        let named = [full, person.company.clone(), mail.unwrap_or_default()];
        person.name = named
            .into_iter()
            .find(|n| !n.is_empty())
            .unwrap_or_default();
    }
    let says = |value: &Value| match value {
        Value::Array(all) => !all.is_empty(),
        value => !text(value).is_empty(),
    };
    Contact {
        id: field("id"),
        book: book.to_owned(),
        person,
        more: MORE.iter().any(|name| says(&contact[*name])),
    }
}

/// The properties that say what changed; Graph leaves all others as they are.
fn write(old: &Value, person: &Person, changed: Fields) -> Result<Map<String, Value>, Error> {
    let mut out = Map::new();
    let mut set = |name: &str, value: Value| out.insert(name.to_owned(), value);
    let filled = |text: &str| {
        if text.is_empty() {
            Value::Null
        } else {
            json!(text)
        }
    };
    if changed.contains(Fields::NAME) {
        set("displayName", json!(person.name));
        set("givenName", filled(&person.given));
        set("surname", filled(&person.surname));
    }
    if changed.contains(Fields::COMPANY) {
        set("companyName", filled(&person.company));
    }
    if changed.contains(Fields::JOB_TITLE) {
        set("jobTitle", filled(&person.job_title));
    }
    if changed.contains(Fields::NOTES) {
        set("personalNotes", json!(person.notes));
    }
    if changed.contains(Fields::BIRTHDAY) {
        let day = person.birthday.replacen("--", "1604-", 1);
        // Late in the day, as Outlook does it, so that it is the same day everywhere.
        let day = (!day.is_empty()).then(|| format!("{day}T11:59:00Z"));
        set("birthday", json!(day));
    }
    if changed.contains(Fields::EMAILS) {
        let emails = person.emails.iter().map(|email| {
            let before = email.id.parse::<usize>().ok();
            let before = before.map_or(&Value::Null, |i| &old["emailAddresses"][i]);
            if text(&before["address"]) == email.value {
                return json!({ "address": email.value, "name": before["name"] });
            }
            json!({ "address": email.value, "name": email.value })
        });
        set("emailAddresses", emails.collect());
    }
    if changed.contains(Fields::PHONES) {
        let of = |label: Label| {
            let phones = person.phones.iter().filter(move |p| p.label == label);
            phones.map(|p| json!(p.value)).collect::<Vec<_>>()
        };
        let mut mobile = of(Label::Mobile).into_iter();
        set("mobilePhone", mobile.next().unwrap_or(Value::Null));
        // There is one mobile number, and none of another kind.
        let home = of(Label::Home)
            .into_iter()
            .chain(of(Label::Other))
            .chain(mobile);
        set("homePhones", home.collect());
        set("businessPhones", of(Label::Work).into());
    }
    if changed.contains(Fields::ADDRESSES) {
        let mut slots: [Option<&Postal>; 3] = [None; 3];
        let mut left = Vec::new();
        for address in &person.addresses {
            let own = ADDRESSES
                .iter()
                .position(|(_, label)| *label == address.label);
            match own.filter(|at| slots[*at].is_none()) {
                Some(at) => slots[at] = Some(address),
                None => left.push(address),
            }
        }
        for address in left {
            let free = slots.iter_mut().find(|slot| slot.is_none());
            let full = || Error::Failed("Outlook keeps three addresses at most".to_owned());
            *free.ok_or_else(full)? = Some(address);
        }
        for ((name, _), address) in ADDRESSES.iter().zip(slots) {
            let part = |of: fn(&Postal) -> &String| address.map_or(Value::Null, |a| filled(of(a)));
            let new = json!({
                "street": part(|a| &a.street), "postalCode": part(|a| &a.postcode),
                "city": part(|a| &a.town), "state": part(|a| &a.region),
                "countryOrRegion": part(|a| &a.country),
            });
            set(name, new);
        }
    }
    Ok(out)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_contact_is_read_and_written_field_by_field() {
        let contact = json!({
            "id": "1", "displayName": "Jane Doe", "givenName": "Jane", "surname": "Doe",
            "birthday": "1604-02-29T11:59:00Z", "homePhones": ["1"], "businessPhones": [], "mobilePhone": "2",
            "emailAddresses": [{ "name": "Jane", "address": "jane@example.com" }, { "name": "x", "address": "j@example.org" }],
            "homeAddress": { "city": "Town" }, "businessAddress": {}, "categories": ["Friends"],
        });
        let found = read(&contact, MAIN);
        let mut person = found.person;
        assert!(found.more);
        assert_eq!(person.birthday, "--02-29");
        let phones: Vec<_> = person
            .phones
            .iter()
            .map(|p| (p.label, p.value.as_str()))
            .collect();
        assert_eq!(phones, [(Label::Home, "1"), (Label::Mobile, "2")]);
        assert_eq!(person.addresses.len(), 1);

        person.emails[1].value = "new@example.org".into();
        person.addresses.push(Postal {
            label: Label::Home,
            town: "City".into(),
            ..person.addresses[0].clone()
        });
        person.phones.push(Entry {
            id: String::new(),
            label: Label::Mobile,
            value: "3".into(),
        });
        let patch = write(
            &contact,
            &person,
            Fields::EMAILS | Fields::PHONES | Fields::ADDRESSES,
        )
        .unwrap();

        assert_eq!(
            patch["emailAddresses"],
            json!([
                { "name": "Jane", "address": "jane@example.com" },
                { "name": "new@example.org", "address": "new@example.org" },
            ])
        );
        assert_eq!(
            (&patch["mobilePhone"], &patch["homePhones"]),
            (&json!("2"), &json!(["1", "3"]))
        );
        assert_eq!(patch["homeAddress"]["city"], "Town");
        assert_eq!(patch["businessAddress"]["city"], "City");
        assert!(patch["otherAddress"]["city"].is_null() && !patch.contains_key("displayName"));
        for _ in 0..2 {
            person.addresses.push(person.addresses[0].clone());
        }
        assert!(write(&contact, &person, Fields::ADDRESSES).is_err());
    }
}
