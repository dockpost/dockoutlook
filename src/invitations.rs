//! Invitations to meetings. Outlook puts them into the calendar and tells the organizer by itself,
//! so the core only shows what Graph says of a message and its event.

use jiff::civil::Date;
use serde_json::{Value, json};

use crate::calendar::{When, event_url};
use crate::exports::dockpost::provider::mail_answers::{self as answers, Answer};
use crate::exports::dockpost::provider::mail_invitations::{
    self as invitations, Invitation, News, Served,
};
use crate::exports::dockpost::provider::mail_store::{Account, Error, Outgoing};
use crate::{Graph, call, http, message_url, ok, parse};

/// The message with its event, if it is about a meeting.
fn read(account: &Account, email: &str) -> Result<Option<Value>, Error> {
    let url = message_url(account, email);
    // Nearly every message is none, and the whole of it would come with its event.
    for query in ["$select=id", "$expand=microsoft.graph.eventMessage/event"] {
        let reply = call(http::Method::Get, &format!("{url}?{query}"), None)?;
        if reply.status == 404 {
            return Ok(None);
        }
        let message: Value = parse(&ok(reply)?)?;
        let kind = message["@odata.type"].as_str().unwrap_or_default();
        if !kind.starts_with("#microsoft.graph.eventMessage") {
            return Ok(None);
        }
        if query.starts_with("$expand") {
            return Ok(Some(message));
        }
    }
    Ok(None)
}

impl invitations::Guest for Graph {
    fn find(account: Account, email: String) -> Result<Option<Invitation>, Error> {
        Ok(read(&account, &email)?.and_then(|message| invitation(&message)))
    }
}

impl answers::Guest for Graph {
    fn send(
        account: Account,
        email: String,
        answer: Answer,
        _message: Outgoing,
        _reply: String,
    ) -> Result<(), Error> {
        let gone = || Error::Failed("the meeting is no longer in the calendar".to_owned());
        let message = read(&account, &email)?.ok_or_else(gone)?;
        let Some(id) = event_id(&message) else {
            return match answer {
                Answer::Removed | Answer::Declined => Ok(()),
                _ => Err(gone()),
            };
        };
        let url = event_url(&account.server, id, "");
        let action = match answer {
            Answer::Accepted => "accept",
            Answer::Tentative => "tentativelyAccept",
            Answer::Declined => "decline",
            Answer::Removed => {
                let reply = call(http::Method::Delete, &url, None)?;
                return match reply.status {
                    404 => Ok(()),
                    _ => ok(reply).map(drop),
                };
            }
        };
        // Graph refuses to send an answer that the organizer does not want.
        let wanted = message["event"]["responseRequested"] != false;
        let body = json!({ "sendResponse": wanted });
        ok(call(
            http::Method::Post,
            &format!("{url}/{action}"),
            Some(body),
        )?)
        .map(drop)
    }
}

/// The event to answer: the series if the message is about that.
fn event_id(message: &Value) -> Option<&str> {
    let event = &message["event"];
    let series = event["seriesMasterId"].as_str();
    series
        .filter(|_| message["type"] == "seriesMaster")
        .or(event["id"].as_str())
}

/// The message as the iCalendar object it stands for, and what Outlook did with it.
fn invitation(message: &Value) -> Option<Invitation> {
    let event = &message["event"];
    let there = event["id"].is_string();
    let cancelled = match message["meetingMessageType"].as_str()? {
        "meetingRequest" => false,
        "meetingCancelled" => true,
        _ => return None,
    };
    let method = match cancelled {
        true => "CANCEL",
        // There is nothing to answer without an event, nor for who invited.
        false if !there || event["isOrganizer"] == true => "PUBLISH",
        false => "REQUEST",
    };
    let given = |own: &str, of_event: &str| match &message[own] {
        Value::Null => event[of_event].clone(),
        value => value.clone(),
    };
    let all_day = given("isAllDay", "isAllDay") == true;
    let time = |own, of_event| {
        let when: When = serde_json::from_value(given(own, of_event)).ok()?;
        Some(if all_day {
            when.civil()?.strftime(";VALUE=DATE:%Y%m%d").to_string()
        } else {
            let at = jiff::Timestamp::from_millisecond(when.instant()?).ok()?;
            at.strftime(":%Y%m%dT%H%M%SZ").to_string()
        })
    };
    let (start, end) = (time("startDateTime", "start")?, time("endDateTime", "end")?);

    // Graph's own subject of a cancellation begins with a word for that, in some language.
    let title = match cancelled {
        true => &event["subject"],
        false => &Value::Null,
    };
    let title = title.as_str().or(message["subject"].as_str());
    let location = given("location", "location");
    let mut lines = vec![
        "BEGIN:VCALENDAR".to_owned(),
        "VERSION:2.0".to_owned(),
        format!("METHOD:{method}"),
        "BEGIN:VEVENT".to_owned(),
        // That of the event is gone once the user declined, and the core keeps answers by it.
        format!("UID:{}", escaped(message["internetMessageId"].as_str()?)),
        format!("DTSTART{start}"),
        format!("DTEND{end}"),
        format!("SUMMARY:{}", escaped(title.unwrap_or_default())),
    ];
    if let Some(place) = location["displayName"].as_str().filter(|l| !l.is_empty()) {
        lines.push(format!("LOCATION:{}", escaped(place)));
    }
    let organizer = [&event["organizer"], &message["from"]];
    let organizer = organizer.map(|who| &who["emailAddress"]);
    if let Some(who) = organizer.iter().find(|who| who["address"].is_string()) {
        let plain = |text: &Value| text.as_str().unwrap_or_default().replace(ODD, "");
        let (name, address) = (plain(&who["name"]), plain(&who["address"]));
        lines.push(format!("ORGANIZER;CN=\"{name}\":mailto:{address}"));
    }
    lines.extend(rule(&given("recurrence", "recurrence")));
    lines.extend(["END:VEVENT".to_owned(), "END:VCALENDAR".to_owned()]);

    let answer = match event["responseStatus"]["response"].as_str() {
        _ if cancelled => (!there).then_some(invitations::Answer::Removed),
        Some("accepted") => Some(invitations::Answer::Accepted),
        Some("tentativelyAccepted") => Some(invitations::Answer::Tentative),
        Some("declined") => Some(invitations::Answer::Declined),
        _ => None,
    };
    let moved = ["previousStartDateTime", "previousEndDateTime"];
    let news = if message["isOutOfDate"] == true {
        News::Outdated
    } else if moved.iter().any(|name| message[name].is_object()) {
        News::Changed
    } else {
        News::Unknown
    };
    Some(Invitation {
        data: lines.join("\r\n") + "\r\n",
        aliases: Vec::new(),
        served: Some(Served { answer, news }),
    })
}

/// What would end a quoted name, an address or a line.
const ODD: [char; 3] = ['"', '\r', '\n'];

fn escaped(text: &str) -> String {
    let text = text.replace('\\', "\\\\").replace('\r', "");
    let text = text.replace('\n', "\\n");
    text.replace(',', "\\,").replace(';', "\\;")
}

/// How often a meeting repeats, as far as the core tells it: not on which days.
fn rule(recurrence: &Value) -> Option<String> {
    let (pattern, range) = (&recurrence["pattern"], &recurrence["range"]);
    let frequency = match pattern["type"].as_str()? {
        "daily" => "DAILY",
        "weekly" => "WEEKLY",
        "absoluteMonthly" | "relativeMonthly" => "MONTHLY",
        "absoluteYearly" | "relativeYearly" => "YEARLY",
        _ => return None,
    };
    let interval = pattern["interval"].as_u64().unwrap_or(1).max(1);
    let end = match range["type"].as_str() {
        Some("numbered") => (range["numberOfOccurrences"].as_u64()).map(|n| format!(";COUNT={n}")),
        Some("endDate") => (range["endDate"].as_str())
            .and_then(|day| day.parse::<Date>().ok())
            .map(|day| day.strftime(";UNTIL=%Y%m%d").to_string()),
        _ => None,
    };
    let end = end.unwrap_or_default();
    Some(format!("RRULE:FREQ={frequency};INTERVAL={interval}{end}"))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn request() -> Value {
        json!({
            "@odata.type": "#microsoft.graph.eventMessageRequest",
            "meetingMessageType": "meetingRequest",
            "internetMessageId": "<1@example.com>",
            "subject": "Lunch, maybe",
            "type": "seriesMaster",
            "isOutOfDate": false,
            "startDateTime": { "dateTime": "2027-02-02T11:00:00.0000000", "timeZone": "UTC" },
            "endDateTime": { "dateTime": "2027-02-02T12:00:00.0000000", "timeZone": "UTC" },
            "previousStartDateTime": null,
            "location": { "displayName": "Canteen" },
            "recurrence": {
                "pattern": { "type": "weekly", "interval": 2 },
                "range": { "type": "endDate", "endDate": "2027-06-01" }
            },
            "event": {
                "id": "first", "seriesMasterId": "series", "subject": "Lunch, maybe",
                "isOrganizer": false, "isAllDay": false, "responseRequested": true,
                "responseStatus": { "response": "notResponded" },
                "organizer": { "emailAddress": {
                    "name": "Sam \"S\"\r\nX-EVIL:1", "address": "sam@example.com" } }
            }
        })
    }

    #[test]
    fn a_request_is_written_as_calendars_send_it() {
        let message = request();
        let shown = invitation(&message).unwrap();
        for line in [
            "METHOD:REQUEST",
            "UID:<1@example.com>",
            "DTSTART:20270202T110000Z",
            "DTEND:20270202T120000Z",
            "SUMMARY:Lunch\\, maybe",
            "LOCATION:Canteen",
            "ORGANIZER;CN=\"Sam SX-EVIL:1\":mailto:sam@example.com",
            "RRULE:FREQ=WEEKLY;INTERVAL=2;UNTIL=20270601",
        ] {
            assert!(
                shown.data.contains(&format!("\r\n{line}\r\n")),
                "{line}: {}",
                shown.data
            );
        }
        let served = shown.served.unwrap();
        assert!(served.answer.is_none() && matches!(served.news, News::Unknown));
        assert_eq!(event_id(&message), Some("series"));
    }

    #[test]
    fn what_outlook_knows_shows() {
        let served = |change: &dyn Fn(&mut Value)| {
            let mut message = request();
            change(&mut message);
            let shown = invitation(&message).unwrap();
            let method = shown.data.lines().nth(2).unwrap().to_owned();
            (method, shown.served.unwrap())
        };
        let (_, accepted) =
            served(&|m| m["event"]["responseStatus"]["response"] = "accepted".into());
        assert!(matches!(
            accepted.answer,
            Some(invitations::Answer::Accepted)
        ));
        let (_, moved) = served(&|m| m["previousStartDateTime"] = m["startDateTime"].clone());
        assert!(matches!(moved.news, News::Changed));
        let (_, old) = served(&|m| m["isOutOfDate"] = true.into());
        assert!(matches!(old.news, News::Outdated));
        // Declined meetings are gone from the calendar.
        let (method, _) = served(&|m| m["event"] = Value::Null);
        assert_eq!(method, "METHOD:PUBLISH");
        let (method, off) = served(&|m| {
            m["meetingMessageType"] = "meetingCancelled".into();
            m["event"] = Value::Null;
        });
        assert_eq!(method, "METHOD:CANCEL");
        assert!(matches!(off.answer, Some(invitations::Answer::Removed)));
    }

    #[test]
    fn answers_of_guests_are_no_invitations() {
        let mut message = request();
        message["meetingMessageType"] = "meetingAccepted".into();
        assert!(invitation(&message).is_none());
    }

    #[test]
    fn a_whole_day_has_no_time() {
        let mut message = request();
        message["event"]["isAllDay"] = true.into();
        let data = invitation(&message).unwrap().data;
        assert!(data.contains("DTSTART;VALUE=DATE:20270202"), "{data}");
    }
}
