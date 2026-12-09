//! Microsoft To Do: lists from `/me/todo/lists`, tasks from each list's task delta.

use std::collections::BTreeMap;

use jiff::ToSpan;
use jiff::civil::DateTime;
use serde::Deserialize;
use serde_json::{Value, json};

use crate::exports::stillpost::mail::store;
use crate::exports::stillpost::mail::tasks_store::{
    self as tasks, Account, Changes, Details, Error,
};
use crate::{Created, Graph, Page, http};

/// Changed tasks gathered before a sync round ends; the core asks for the rest.
const ROUND: usize = 500;

impl tasks::Guest for Graph {
    /// Lists every list, then follows each list's task delta from where the last round
    /// stopped. The state maps list IDs to their next delta link.
    fn sync(account: Account, state: Option<String>) -> Result<Changes, Error> {
        let base = account.server.as_str();
        let mut lists: Vec<TodoList> = Vec::new();
        let mut url = Some(format!("{base}/me/todo/lists"));
        while let Some(next) = url {
            let page: Page<TodoList> = get(&next)?;
            lists.extend(page.value);
            url = page.next;
        }
        // Flagged emails show up as a list of their own, which takes no new tasks.
        lists.retain(|l| l.wellknown_list_name.as_deref() != Some("flaggedEmails"));
        let mut links: BTreeMap<String, String> = state
            .as_deref()
            .and_then(|s| serde_json::from_str(s).ok())
            .unwrap_or_default();
        links.retain(|list, _| lists.iter().any(|l| &l.id == list));

        let mut changes = Changes {
            lists: lists
                .iter()
                .map(|l| tasks::TaskList {
                    id: l.id.clone(),
                    name: l.display_name.clone(),
                    is_default: l.wellknown_list_name.as_deref() == Some("defaultList"),
                })
                .collect(),
            tasks_reset: state.is_none(),
            tasks: Vec::new(),
            removed_tasks: Vec::new(),
            state: None,
            more: false,
        };
        'lists: for list in &lists {
            let first = format!(
                "{base}/me/todo/lists/{}/tasks/delta",
                crate::encode(&list.id)
            );
            let mut url = links
                .get(&list.id)
                .cloned()
                .unwrap_or_else(|| first.clone());
            loop {
                if changes.tasks.len() + changes.removed_tasks.len() >= ROUND {
                    links.insert(list.id.clone(), url);
                    changes.more = true;
                    break 'lists;
                }
                let reply = call(http::Method::Get, &url, None)?;
                // The delta link expired: start the list over.
                if reply.status == 410 {
                    url = first.clone();
                    continue;
                }
                let page: Page<TodoTask> = parse(&ok(reply)?)?;
                for task in page.value {
                    if task.removed.is_some() {
                        changes.removed_tasks.push(task.id);
                    } else {
                        changes.tasks.push(task.into_wit(&list.id));
                    }
                }
                match (page.next, page.delta) {
                    (Some(next), _) => url = next,
                    (None, Some(delta)) => {
                        links.insert(list.id.clone(), delta);
                        break;
                    }
                    (None, None) => break,
                }
            }
        }
        changes.state = Some(serde_json::to_string(&links).map_err(failed)?);
        Ok(changes)
    }

    fn create(account: Account, details: Details) -> Result<String, Error> {
        let url = format!(
            "{}/me/todo/lists/{}/tasks",
            account.server,
            crate::encode(&details.list_id)
        );
        let created: Created = parse(&ok(call(
            http::Method::Post,
            &url,
            Some(fields(&details)),
        )?)?)?;
        Ok(created.id)
    }

    fn update(account: Account, list: String, task: String, details: Details) -> Result<(), Error> {
        let url = task_url(&account, &list, &task);
        ok(call(http::Method::Patch, &url, Some(fields(&details)))?)?;
        Ok(())
    }

    fn remove(account: Account, list: String, task: String) -> Result<(), Error> {
        let reply = call(
            http::Method::Delete,
            &task_url(&account, &list, &task),
            None,
        )?;
        if reply.status != 404 {
            ok(reply)?;
        }
        Ok(())
    }
}

fn task_url(account: &Account, list: &str, task: &str) -> String {
    format!(
        "{}/me/todo/lists/{}/tasks/{}",
        account.server,
        crate::encode(list),
        crate::encode(task)
    )
}

fn fields(details: &Details) -> Value {
    let due = details.due.as_ref().map(|day| {
        json!({ "dateTime": format!("{day}T00:00:00"),
                "timeZone": details.time_zone.as_deref().unwrap_or("UTC") })
    });
    json!({
        "title": details.title,
        "body": { "contentType": "text", "content": details.notes },
        "importance": if details.important { "high" } else { "normal" },
        "status": if details.done { "completed" } else { "notStarted" },
        "dueDateTime": due,
    })
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct TodoList {
    id: String,
    display_name: String,
    wellknown_list_name: Option<String>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct TodoTask {
    id: String,
    #[serde(rename = "@removed")]
    removed: Option<Value>,
    title: Option<String>,
    body: Option<Body>,
    due_date_time: Option<When>,
    status: Option<String>,
    importance: Option<String>,
}

#[derive(Deserialize)]
struct Body {
    content: String,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct When {
    date_time: String,
    time_zone: Option<String>,
}

impl When {
    /// To Do keeps a due day as midnight in the user's zone and reports it in UTC, a few
    /// hours off midnight: the nearest midnight is the day.
    fn day(&self) -> Option<String> {
        let local: DateTime = self.date_time.parse().ok()?;
        let utc = self.time_zone.as_deref().is_none_or(|z| z == "UTC");
        let day = if utc {
            local.checked_add(12.hours()).ok()?.date()
        } else {
            local.date()
        };
        Some(day.to_string())
    }
}

impl TodoTask {
    fn into_wit(self, list: &str) -> tasks::Task {
        tasks::Task {
            id: self.id,
            list_id: list.to_owned(),
            title: self.title.unwrap_or_default(),
            notes: self.body.map(|b| b.content).unwrap_or_default(),
            due: self.due_date_time.and_then(|d| d.day()),
            done: self.status.as_deref() == Some("completed"),
            important: self.importance.as_deref() == Some("high"),
        }
    }
}

fn call(method: http::Method, url: &str, body: Option<Value>) -> Result<crate::Reply, Error> {
    crate::call(method, url, body).map_err(from_store)
}

fn ok(reply: crate::Reply) -> Result<String, Error> {
    crate::ok(reply).map_err(from_store)
}

fn get<T: serde::de::DeserializeOwned>(url: &str) -> Result<T, Error> {
    crate::get(url).map_err(from_store)
}

fn parse<T: serde::de::DeserializeOwned>(body: &str) -> Result<T, Error> {
    crate::parse(body).map_err(from_store)
}

fn failed(error: impl std::fmt::Display) -> Error {
    from_store(crate::failed(error))
}

fn from_store(error: store::Error) -> Error {
    match error {
        store::Error::Unauthorized => Error::Unauthorized,
        store::Error::NotPermitted(url) => Error::NotPermitted(url),
        store::Error::Unreachable(reason) => Error::Unreachable(reason),
        store::Error::Failed(reason) => Error::Failed(reason),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_a_due_day_reported_in_utc_as_the_nearest_midnight() {
        let when = |date_time: &str, zone: &str| When {
            date_time: date_time.to_owned(),
            time_zone: Some(zone.to_owned()),
        };

        // Midnight in Berlin, in New York, and in UTC itself.
        assert_eq!(
            when("2026-12-14T23:00:00.0000000", "UTC").day().unwrap(),
            "2026-12-15"
        );
        assert_eq!(
            when("2026-12-15T05:00:00.0000000", "UTC").day().unwrap(),
            "2026-12-15"
        );
        assert_eq!(
            when("2026-12-15T00:00:00.0000000", "UTC").day().unwrap(),
            "2026-12-15"
        );
        assert_eq!(
            when("2026-12-15T00:00:00", "Europe/Berlin").day().unwrap(),
            "2026-12-15"
        );
    }
}
