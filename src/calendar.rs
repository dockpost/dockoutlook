//! Outlook calendars. Graph's `calendarView` expands series on the server, so each
//! occurrence arrives with its own ID and its series master's.

use jiff::Timestamp;
use jiff::civil::{Date, DateTime};
use jiff::tz::TimeZone;
use serde::Deserialize;
use serde_json::{Value, json};

use crate::exports::dockpost::provider::calendar_guests::{
    self as gst, Attendee, Invited, Meeting, Person, Response, Synced,
};
use crate::exports::dockpost::provider::calendar_reminders::{self as rem, Reminders};
use crate::exports::dockpost::provider::calendar_store::{
    self as cal, Account, Changes, Details, Error, Scope,
};
use crate::{Created, Graph, Page, http};
use crate::{call, failed, get, ok, parse};

const EVENT_FIELDS: &str = "id,subject,bodyPreview,location,start,end,isAllDay,showAs,seriesMasterId,type,\
     isReminderOn,reminderMinutesBeforeStart,attendees,organizer,isOrganizer";

impl cal::Guest for Graph {
    fn sync(account: Account, state: Option<String>, window: cal::Span) -> Result<Changes, Error> {
        <Graph as rem::Guest>::sync(account, state, window).map(|synced| synced.changes)
    }

    fn create(account: Account, details: Details) -> Result<String, Error> {
        <Graph as rem::Guest>::create(account, details, None)
    }

    fn update(
        account: Account,
        event: String,
        details: Details,
        scope: Scope,
    ) -> Result<(), Error> {
        <Graph as rem::Guest>::update(account, event, details, None, scope)
    }

    fn remove(account: Account, event: String, scope: Scope) -> Result<(), Error> {
        let base = account.server.as_str();
        let reply = call(
            http::Method::Get,
            &event_url(base, &event, "id,seriesMasterId"),
            None,
        )?;
        if reply.status == 404 {
            return Ok(());
        }
        let current: OutlookEvent = parse(&ok(reply)?)?;
        let target = match (scope, current.series_master_id) {
            (Scope::Series, Some(master)) => master,
            _ => event,
        };
        let reply = call(http::Method::Delete, &event_url(base, &target, ""), None)?;
        if reply.status != 404 {
            ok(reply)?;
        }
        Ok(())
    }
}

impl rem::Guest for Graph {
    fn sync(
        account: Account,
        state: Option<String>,
        window: cal::Span,
    ) -> Result<rem::Synced, Error> {
        let synced = <Graph as gst::Guest>::sync(account, state, window)?;
        Ok(rem::Synced {
            changes: synced.changes,
            reminders: synced.reminders,
        })
    }

    fn create(
        account: Account,
        details: Details,
        reminders: Option<Vec<u32>>,
    ) -> Result<String, Error> {
        <Graph as gst::Guest>::create(account, details, reminders, None)
    }

    fn update(
        account: Account,
        event: String,
        details: Details,
        reminders: Option<Vec<u32>>,
        scope: Scope,
    ) -> Result<(), Error> {
        <Graph as gst::Guest>::update(account, event, details, reminders, None, scope)
    }
}

impl gst::Guest for Graph {
    /// Fetches every calendar's occurrences in the window each time.
    // ponytail: no calendarView delta yet; add it when full syncs of large calendars get slow.
    fn sync(account: Account, _state: Option<String>, window: cal::Span) -> Result<Synced, Error> {
        let base = account.server.as_str();
        let calendars: Vec<OutlookCalendar> = pages(&format!(
            "{base}/me/calendars?$select=id,name,hexColor,isDefaultCalendar,canEdit"
        ))?;
        let instant = |ms| Timestamp::from_millisecond(ms).map(|t| crate::encode(&t.to_string()));
        let (from, to) = (
            instant(window.start).map_err(failed)?,
            instant(window.end).map_err(failed)?,
        );
        let mut events = Vec::new();
        let (mut reminders, mut meetings) = (Vec::new(), Vec::new());
        for calendar in &calendars {
            let url = format!(
                "{base}/me/calendars/{}/calendarView?startDateTime={from}&endDateTime={to}\
                 &$top=250&$select={EVENT_FIELDS}",
                crate::encode(&calendar.id)
            );
            let found: Vec<OutlookEvent> = pages(&url)?;
            reminders.extend(found.iter().filter_map(OutlookEvent::reminders));
            meetings.extend(found.iter().filter_map(OutlookEvent::meeting));
            events.extend(found.into_iter().filter_map(|e| e.into_wit(&calendar.id)));
        }
        let changes = Changes {
            calendars: calendars
                .into_iter()
                .map(OutlookCalendar::into_wit)
                .collect(),
            events_reset: true,
            events,
            removed_events: Vec::new(),
            state: Some(format!("{}-{}", window.start, window.end)),
            more: false,
        };
        Ok(Synced {
            changes,
            reminders,
            meetings,
            invites: true,
        })
    }

    fn create(
        account: Account,
        details: Details,
        reminders: Option<Vec<u32>>,
        invited: Option<Invited>,
    ) -> Result<String, Error> {
        let mut body = fields(&details)?;
        if let Some(invited) = &invited {
            body["attendees"] = attendees(invited, &[]);
        }
        remind(&mut body, reminders.as_deref());
        if let Some(recurrence) = &details.recurrence {
            body["recurrence"] = pattern(recurrence, &details)?;
        }
        let url = format!(
            "{}/me/calendars/{}/events",
            account.server,
            crate::encode(&details.calendar)
        );
        let created: Created = parse(&ok(call(http::Method::Post, &url, Some(body))?)?)?;
        Ok(created.id)
    }

    /// One occurrence becomes an exception; the whole series moves by as much as this
    /// occurrence did.
    fn update(
        account: Account,
        event: String,
        details: Details,
        reminders: Option<Vec<u32>>,
        invited: Option<Invited>,
        scope: Scope,
    ) -> Result<(), Error> {
        let base = account.server.as_str();
        let current: OutlookEvent = get(&event_url(base, &event, EVENT_FIELDS))?;
        let mut details = details;
        let mut target = event;
        let mut before = current.time();
        let mut guests = current.attendees.clone();
        if let (Scope::Series, Some(master)) = (scope, current.series_master_id.clone()) {
            let series: OutlookEvent = get(&event_url(base, &master, EVENT_FIELDS))?;
            let was = current.time().and_then(|t| millis(&t));
            let now = millis(&details.time);
            let start = series.time().and_then(|t| millis(&t));
            if let (Some(was), Some(now), Some(start)) = (was, now, start) {
                let shifted = start.0 + (now.0 - was.0);
                details.time = with_millis(&details.time, shifted, shifted + (now.1 - now.0))
                    .ok_or_else(|| Error::Failed("an event outside the calendar's range".into()))?;
            }
            (before, guests) = (series.time(), series.attendees);
            target = master;
        }
        let mut patch = fields(&details)?;
        // What stays as it was is left out: Outlook writes to the guests about what it gets.
        let mut same = |keys: &[&str]| {
            for key in keys {
                patch.as_object_mut().map(|p| p.remove(*key));
            }
        };
        if before.as_ref().and_then(millis) == millis(&details.time)
            && matches!(before, Some(cal::Time::AllDay(_)))
                == matches!(details.time, cal::Time::AllDay(_))
        {
            same(&["start", "end", "isAllDay"]);
        }
        if current.subject.as_deref().unwrap_or_default() == details.title {
            same(&["subject"]);
        }
        let place = current.location.as_ref();
        let place = place.and_then(|l| l.display_name.as_deref());
        if place.unwrap_or_default() == details.location {
            same(&["location"]);
        }
        if (current.show_as.as_deref() != Some("free")) == details.busy {
            same(&["showAs"]);
        }
        remind(&mut patch, reminders.as_deref());
        if let Some(invited) = &invited {
            patch["attendees"] = attendees(invited, &guests);
        }
        // The preview is the body cut short: sending it back unchanged would truncate it.
        if current.body_preview.unwrap_or_default().trim() == details.description.trim() {
            patch.as_object_mut().map(|p| p.remove("body"));
        }
        if let Some(recurrence) = &details.recurrence {
            patch["recurrence"] = pattern(recurrence, &details)?;
        }
        ok(call(
            http::Method::Patch,
            &event_url(base, &target, ""),
            Some(patch),
        )?)?;
        Ok(())
    }

    /// Only asked where nobody invites.
    fn object(_: Account, _: String) -> Result<Option<String>, Error> {
        Ok(None)
    }
}

fn address_of(attendee: &Value) -> Option<String> {
    let address = attendee["emailAddress"]["address"].as_str()?;
    Some(address.to_lowercase())
}

/// The attendees Graph takes. Those who were there stay as they are, such as optional ones.
fn attendees(invited: &Invited, before: &[Value]) -> Value {
    let guest = |person: &Person| {
        let email = person.email.to_lowercase();
        let known = before
            .iter()
            .find(|a| address_of(a).as_ref() == Some(&email));
        known.cloned().unwrap_or_else(|| {
            let name = person.name.as_ref().unwrap_or(&person.email);
            json!({
                "emailAddress": { "address": person.email, "name": name },
                "type": "required",
            })
        })
    };
    invited.guests.iter().map(guest).collect()
}

pub(crate) fn event_url(base: &str, id: &str, select: &str) -> String {
    let url = format!("{base}/me/events/{}", crate::encode(id));
    if select.is_empty() {
        url
    } else {
        format!("{url}?$select={select}")
    }
}

/// Every item of a paged list.
fn pages<T: serde::de::DeserializeOwned>(first: &str) -> Result<Vec<T>, Error> {
    let mut items = Vec::new();
    let mut url = Some(first.to_owned());
    while let Some(next) = url {
        let page: Page<T> = get(&next)?;
        items.extend(page.value);
        url = page.next;
    }
    Ok(items)
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct OutlookCalendar {
    id: String,
    name: String,
    hex_color: Option<String>,
    #[serde(default)]
    is_default_calendar: bool,
    #[serde(default)]
    can_edit: bool,
}

impl OutlookCalendar {
    fn into_wit(self) -> cal::Calendar {
        cal::Calendar {
            id: self.id,
            name: self.name,
            color: self.hex_color.filter(|c| c.starts_with('#')),
            is_default: self.is_default_calendar,
            read_only: !self.can_edit,
        }
    }
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct OutlookEvent {
    id: String,
    subject: Option<String>,
    body_preview: Option<String>,
    location: Option<Location>,
    start: Option<When>,
    end: Option<When>,
    #[serde(default)]
    is_all_day: bool,
    show_as: Option<String>,
    series_master_id: Option<String>,
    #[serde(default)]
    is_reminder_on: bool,
    reminder_minutes_before_start: Option<i64>,
    #[serde(default)]
    attendees: Vec<Value>,
    organizer: Option<Value>,
    is_organizer: Option<bool>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct Location {
    display_name: Option<String>,
}

/// Graph's `dateTimeTimeZone`: a local time and the zone it is in, UTC unless asked otherwise.
#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub(crate) struct When {
    date_time: String,
    time_zone: Option<String>,
}

impl When {
    pub(crate) fn civil(&self) -> Option<DateTime> {
        self.date_time.parse().ok()
    }

    pub(crate) fn instant(&self) -> Option<i64> {
        let zone = self.time_zone.as_deref().unwrap_or("UTC");
        let tz = TimeZone::get(zone).unwrap_or(TimeZone::UTC);
        let zoned = self.civil()?.to_zoned_datetime(tz).ok()?;
        Some(zoned.timestamp().as_millisecond())
    }
}

impl OutlookEvent {
    /// Its reminder; Outlook keeps one at most.
    fn reminders(&self) -> Option<Reminders> {
        let minutes = self
            .reminder_minutes_before_start
            .filter(|_| self.is_reminder_on)?;
        Some(Reminders {
            event: self.id.clone(),
            minutes: vec![u32::try_from(minutes).ok()?],
        })
    }

    /// Who takes part, if anyone was invited.
    fn meeting(&self) -> Option<Meeting> {
        let person = |given: &Value| {
            let email = address_of(given)?;
            let name = given["emailAddress"]["name"].as_str();
            // Graph repeats the address where it knows no name.
            let name = name.filter(|n| !n.is_empty() && !n.eq_ignore_ascii_case(&email));
            Some(Person {
                name: name.map(str::to_owned),
                email,
            })
        };
        let organizer = self.organizer.as_ref().and_then(person);
        let host = organizer.as_ref().map(|o| o.email.clone());
        let guests = self.attendees.iter().filter_map(|attendee| {
            Some(Attendee {
                person: person(attendee).filter(|p| Some(&p.email) != host.as_ref())?,
                response: match attendee["status"]["response"].as_str() {
                    Some("accepted") => Response::Accepted,
                    Some("tentativelyAccepted") => Response::Tentative,
                    Some("declined") => Response::Declined,
                    _ => Response::None,
                },
            })
        });
        let guests: Vec<Attendee> = guests.collect();
        (!guests.is_empty()).then(|| Meeting {
            event: self.id.clone(),
            organizer,
            mine: self.is_organizer != Some(false),
            guests,
        })
    }

    fn time(&self) -> Option<cal::Time> {
        let (start, end) = (self.start.as_ref()?, self.end.as_ref()?);
        Some(if self.is_all_day {
            cal::Time::AllDay(cal::Days {
                start: start.civil()?.date().to_string(),
                end: end.civil()?.date().to_string(),
            })
        } else {
            cal::Time::Timed(cal::Span {
                start: start.instant()?,
                end: end.instant()?,
            })
        })
    }

    fn into_wit(self, calendar: &str) -> Option<cal::Event> {
        Some(cal::Event {
            time: self.time()?,
            id: self.id,
            calendar: calendar.to_owned(),
            series: self.series_master_id,
            title: self.subject.unwrap_or_default(),
            location: self
                .location
                .and_then(|l| l.display_name)
                .unwrap_or_default(),
            description: self.body_preview.unwrap_or_default(),
            // Graph names Windows zones; the model's are IANA, so none is given.
            time_zone: None,
            busy: self.show_as.as_deref() != Some("free"),
        })
    }
}

/// The event's zone if Graph knows it by that IANA name, UTC otherwise.
fn zone(details: &Details) -> (String, TimeZone) {
    details
        .time_zone
        .as_deref()
        .and_then(|name| TimeZone::get(name).ok().map(|tz| (name.to_owned(), tz)))
        .unwrap_or_else(|| ("UTC".to_owned(), TimeZone::UTC))
}

fn local(ms: i64, tz: &TimeZone) -> Result<DateTime, Error> {
    let at = Timestamp::from_millisecond(ms).map_err(failed)?;
    Ok(at.to_zoned_datetime(tz.clone()).datetime())
}

/// The properties Graph takes for a new event or a change.
fn fields(details: &Details) -> Result<Value, Error> {
    let format = |dt: DateTime| dt.strftime("%Y-%m-%dT%H:%M:%S").to_string();
    let (start, end, all_day) = match &details.time {
        cal::Time::AllDay(days) => {
            let at = |d: &str| json!({ "dateTime": format!("{d}T00:00:00"), "timeZone": "UTC" });
            (at(&days.start), at(&days.end), true)
        }
        cal::Time::Timed(span) => {
            let (name, tz) = zone(details);
            let at =
                |ms| local(ms, &tz).map(|dt| json!({ "dateTime": format(dt), "timeZone": name }));
            (at(span.start)?, at(span.end)?, false)
        }
    };
    Ok(json!({
        "subject": details.title,
        "body": { "contentType": "text", "content": details.description },
        "location": { "displayName": details.location },
        "isAllDay": all_day,
        "showAs": if details.busy { "busy" } else { "free" },
        "start": start,
        "end": end,
    }))
}

/// Adds the reminder to an event's properties, the first of several.
fn remind(event: &mut Value, reminders: Option<&[u32]>) {
    let Some(reminders) = reminders else { return };
    event["isReminderOn"] = json!(!reminders.is_empty());
    if let Some(minutes) = reminders.first() {
        event["reminderMinutesBeforeStart"] = json!(minutes);
    }
}

/// A simple recurrence as Graph's pattern and range, anchored on the event's first day.
fn pattern(recurrence: &cal::Recurrence, details: &Details) -> Result<Value, Error> {
    let first = match &details.time {
        cal::Time::AllDay(days) => days.start.parse::<Date>().map_err(failed)?,
        cal::Time::Timed(span) => local(span.start, &zone(details).1)?.date(),
    };
    let weekday = format!("{:?}", first.weekday()).to_lowercase();
    let interval = recurrence.interval.max(1);
    let pattern = match recurrence.frequency {
        cal::Frequency::Daily => json!({ "type": "daily", "interval": interval }),
        cal::Frequency::Weekly => {
            json!({ "type": "weekly", "interval": interval, "daysOfWeek": [weekday] })
        }
        cal::Frequency::Monthly => {
            json!({ "type": "absoluteMonthly", "interval": interval, "dayOfMonth": first.day() })
        }
        cal::Frequency::Yearly => json!({ "type": "absoluteYearly", "interval": interval,
            "dayOfMonth": first.day(), "month": first.month() }),
    };
    let start = first.to_string();
    let range = match (&recurrence.count, &recurrence.until) {
        (Some(count), _) => {
            json!({ "type": "numbered", "startDate": start, "numberOfOccurrences": count })
        }
        (None, Some(until)) => json!({ "type": "endDate", "startDate": start, "endDate": until }),
        (None, None) => json!({ "type": "noEnd", "startDate": start }),
    };
    Ok(json!({ "pattern": pattern, "range": range }))
}

/// A time as milliseconds, all-day dates at midnight UTC.
fn millis(time: &cal::Time) -> Option<(i64, i64)> {
    let midnight = |d: &str| {
        let date: Date = d.parse().ok()?;
        Some(
            date.to_zoned_datetime(TimeZone::UTC)
                .ok()?
                .timestamp()
                .as_millisecond(),
        )
    };
    match time {
        cal::Time::Timed(span) => Some((span.start, span.end)),
        cal::Time::AllDay(days) => Some((midnight(&days.start)?, midnight(&days.end)?)),
    }
}

/// `time` moved to `start`..`end`, keeping its kind.
fn with_millis(time: &cal::Time, start: i64, end: i64) -> Option<cal::Time> {
    Some(match time {
        cal::Time::Timed(_) => cal::Time::Timed(cal::Span { start, end }),
        cal::Time::AllDay(_) => {
            let date = |ms| {
                let at = Timestamp::from_millisecond(ms).ok()?;
                Some(at.to_zoned_datetime(TimeZone::UTC).date().to_string())
            };
            cal::Time::AllDay(cal::Days {
                start: date(start)?,
                end: date(end)?,
            })
        }
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    fn invited(guests: &[&str]) -> Invited {
        let person = |email: &str| Person {
            name: None,
            email: email.to_owned(),
        };
        Invited {
            organizer: person("jane@example.com"),
            guests: guests.iter().map(|g| person(g)).collect(),
        }
    }

    #[test]
    fn guests_are_read_with_their_answers_and_written_back_as_they_were() {
        let guest = |email: &str, kind: &str, response: &str| {
            json!({ "type": kind, "status": { "response": response, "time": "0001-01-01T00:00:00Z" },
                "emailAddress": { "name": email, "address": email } })
        };
        let event: OutlookEvent = serde_json::from_value(json!({
            "id": "AAMk", "isOrganizer": true,
            "organizer": { "emailAddress": { "name": "Jane", "address": "Jane@example.com" } },
            "attendees": [guest("jane@example.com", "required", "organizer"),
                guest("Sam@example.com", "optional", "tentativelyAccepted"),
                guest("alex@example.com", "required", "notResponded")],
        }))
        .unwrap();
        let meeting = event.meeting().unwrap();
        assert!(meeting.mine && meeting.organizer.unwrap().name.as_deref() == Some("Jane"));
        let found: Vec<_> = (meeting.guests.iter())
            .map(|g| (g.person.email.as_str(), g.response))
            .collect();
        assert_eq!(
            found,
            [
                ("sam@example.com", Response::Tentative),
                ("alex@example.com", Response::None)
            ]
        );
        assert!(meeting.guests[0].person.name.is_none());

        let written = attendees(
            &invited(&["sam@example.com", "kim@example.com"]),
            &event.attendees,
        );
        assert_eq!(written[0], event.attendees[1]);
        assert_eq!(written[1]["emailAddress"]["address"], "kim@example.com");
        assert_eq!(written.as_array().unwrap().len(), 2);
        let alone: OutlookEvent = serde_json::from_value(json!({ "id": "a" })).unwrap();
        assert!(alone.meeting().is_none());
    }
}
