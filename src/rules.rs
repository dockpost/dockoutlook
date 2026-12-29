//! `mail-rules` as the inbox's message rules. Graph's rules can do far more than Dockpost shows:
//! one with anything else in it only counts as another rule and stays as it is.

use serde::Deserialize;
use serde_json::{Value, json};

use crate::exports::dockpost::provider::mail_rules::{Guest, Rule, Rules};
use crate::exports::dockpost::provider::mail_store::{Account, Error};
use crate::{Graph, Page, Reply, call, encode, http, ok, parse};

/// The longest name for a rule, which Outlook lists it under.
const MAX_NAME: usize = 100;

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase")]
struct MessageRule {
    id: String,
    sequence: i64,
    is_enabled: bool,
    #[serde(default)]
    is_read_only: bool,
    #[serde(default)]
    conditions: Value,
    #[serde(default)]
    exceptions: Value,
    #[serde(default)]
    actions: Value,
}

/// The names of the fields that say something.
fn set(of: &Value) -> Vec<&str> {
    let says = |value: &Value| match value {
        Value::Null | Value::Bool(false) => false,
        Value::Array(list) => !list.is_empty(),
        _ => true,
    };
    of.as_object()
        .into_iter()
        .flatten()
        .filter(|(name, value)| !name.starts_with('@') && says(value))
        .map(|(name, _)| name.as_str())
        .collect()
}

fn texts(value: &Value) -> Vec<String> {
    let texts = value.as_array().into_iter().flatten();
    texts
        .filter_map(|t| t.as_str())
        .map(str::to_owned)
        .collect()
}

impl MessageRule {
    /// The rule in Dockpost's terms, if they say all of it.
    fn shown(&self) -> Option<Rule> {
        let conditions = set(&self.conditions);
        let actions = set(&self.actions);
        let known = conditions
            .iter()
            .all(|c| ["senderContains", "recipientContains", "subjectContains"].contains(c))
            && actions
                .iter()
                .all(|a| ["moveToFolder", "markAsRead", "stopProcessingRules"].contains(a));
        let move_to = self.actions["moveToFolder"].as_str().map(str::to_owned);
        let mark_seen = self.actions["markAsRead"] == true;
        // The first of Dockpost's rules that fits is the last.
        let last = self.actions["stopProcessingRules"] == true;
        let does = move_to.is_some() || mark_seen;
        (known
            && last
            && does
            && !conditions.is_empty()
            && set(&self.exceptions).is_empty()
            && !self.is_read_only)
            .then(|| Rule {
                id: self.id.clone(),
                enabled: self.is_enabled,
                from: texts(&self.conditions["senderContains"]),
                to: texts(&self.conditions["recipientContains"]),
                subject: texts(&self.conditions["subjectContains"]),
                move_to,
                mark_seen,
            })
    }
}

fn url(account: &Account) -> String {
    format!("{}/me/mailFolders/inbox/messageRules", account.server)
}

/// Without the permission for rules Graph answers 403; signing in again would not help, since
/// the account keeps the permissions it was added with.
fn permitted(reply: Reply) -> Result<String, Error> {
    if reply.status == 403 {
        let reason = "this account was added without the permission for rules: \
                      remove it and add it again";
        return Err(Error::NotPermitted(reason.to_owned()));
    }
    ok(reply)
}

fn all(account: &Account) -> Result<Vec<MessageRule>, Error> {
    let mut next = Some(url(account));
    let mut rules = Vec::new();
    while let Some(url) = next {
        let page: Page<MessageRule> = parse(&permitted(call(http::Method::Get, &url, None)?)?)?;
        rules.extend(page.value);
        next = page.next;
    }
    rules.sort_by_key(|r| r.sequence);
    Ok(rules)
}

/// All conditions and actions Dockpost knows, empty ones as null: a change has to clear what the
/// rule no longer looks for.
fn fields(rule: &Rule) -> Value {
    let given = |texts: &Vec<String>| (!texts.is_empty()).then(|| texts.clone());
    let conditions = json!({
        "senderContains": given(&rule.from),
        "recipientContains": given(&rule.to),
        "subjectContains": given(&rule.subject),
    });
    let actions = json!({
        "moveToFolder": rule.move_to,
        "markAsRead": rule.mark_seen,
        "stopProcessingRules": true,
    });
    let texts: Vec<_> = [&rule.from, &rule.to, &rule.subject]
        .into_iter()
        .flatten()
        .map(String::as_str)
        .collect();
    let name: String = texts.join(", ").chars().take(MAX_NAME).collect();
    json!({
        "displayName": name,
        "isEnabled": rule.enabled,
        "conditions": conditions,
        "actions": actions,
    })
}

impl Guest for Graph {
    fn all(account: Account) -> Result<Rules, Error> {
        let all = all(&account)?;
        let rules: Vec<_> = all.iter().filter_map(MessageRule::shown).collect();
        Ok(Rules {
            others: rules.len() < all.len(),
            rules,
        })
    }

    fn save(account: Account, rule: Rule) -> Result<(), Error> {
        let mut fields = fields(&rule);
        let (method, url) = if rule.id.is_empty() {
            let last = all(&account)?.last().map_or(0, |r| r.sequence);
            fields["sequence"] = json!(last + 1);
            (http::Method::Post, url(&account))
        } else {
            let url = format!("{}/{}", url(&account), encode(&rule.id));
            (http::Method::Patch, url)
        };
        permitted(call(method, &url, Some(fields))?).map(drop)
    }

    fn remove(account: Account, id: String) -> Result<(), Error> {
        let url = format!("{}/{}", url(&account), encode(&id));
        let reply = call(http::Method::Delete, &url, None)?;
        if reply.status != 404 {
            permitted(reply)?;
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn rule(change: impl Fn(&mut Value)) -> Option<Rule> {
        let mut rule = json!({
            "id": "r1", "displayName": "News", "sequence": 2, "isEnabled": true,
            "isReadOnly": false,
            "conditions": { "senderContains": ["news@"], "subjectContains": [], "hasAttachments": null },
            "actions": { "moveToFolder": "f1", "markAsRead": true, "stopProcessingRules": true, "delete": false },
            "exceptions": null,
        });
        change(&mut rule);
        serde_json::from_value::<MessageRule>(rule).unwrap().shown()
    }

    #[test]
    fn a_rule_with_more_than_dockpost_shows_is_another_one() {
        let shown = rule(|_| {}).unwrap();
        assert_eq!(shown.from, ["news@"]);
        assert_eq!(
            (shown.move_to.as_deref(), shown.mark_seen),
            (Some("f1"), true)
        );

        assert!(rule(|r| r["conditions"]["hasAttachments"] = json!(true)).is_none());
        assert!(rule(|r| r["actions"]["forwardTo"] = json!([{}])).is_none());
        assert!(rule(|r| r["exceptions"] = json!({ "sentToMe": true })).is_none());
        assert!(rule(|r| r["actions"]["stopProcessingRules"] = json!(false)).is_none());
        assert!(rule(|r| r["isReadOnly"] = json!(true)).is_none());
        assert!(rule(|r| r["conditions"] = Value::Null).is_none());
    }

    #[test]
    fn a_saved_rule_clears_what_it_does_not_look_for() {
        let fields = fields(&rule(|_| {}).unwrap());
        let conditions = json!({
            "senderContains": ["news@"], "recipientContains": null, "subjectContains": null,
        });
        assert_eq!(fields["conditions"], conditions);
        assert_eq!(fields["displayName"], "news@");
    }
}
