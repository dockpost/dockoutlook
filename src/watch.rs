//! Hears of new mail over IMAP, which Graph cannot tell a desktop app
//! ([ADR 29](https://github.com/dockpost/dockpost/blob/main/docs/decisions/0029-outlook-accounts-hear-of-mail-over-imap-and-read-it-over-graph.md)).
//! Nothing is read here but that the inbox changed.

use std::cell::RefCell;
use std::sync::LazyLock;
use std::time::{Duration, Instant};

use crate::Graph;
use crate::dockpost::provider::connections::{self, Connection, Part};
use crate::exports::dockpost::provider::mail_watch::{Account, Error, Guest, News};

/// Graph has a message some seconds after IMAP tells of it, so the core looks again after these.
const AGAIN: [Duration; 2] = [Duration::from_secs(3), Duration::from_secs(10)];
/// `IDLE` begins anew this often: a connection that died unnoticed, such as in standby, shows then.
const RENEW: Duration = Duration::from_secs(4 * 60);
/// How long an answer may take.
const PATIENCE: Duration = Duration::from_secs(20);
/// A connection that breaks sooner than this is not tried again at once.
const LASTING: Duration = Duration::from_secs(60);
const MAX_LINE: usize = 64 << 10;

/// The connection is of no use any more.
struct Broken;

trait Wire: Sized {
    fn open() -> Result<Self, Broken>;
    /// What came within `wait`, if anything.
    fn read(&mut self, wait: Duration) -> Result<Option<Vec<u8>>, Broken>;
    fn write(&mut self, line: &str) -> Result<(), Broken>;
    fn now(&self) -> Duration;
}

impl Wire for Connection {
    fn open() -> Result<Self, Broken> {
        connections::open("imap").map_err(|_| Broken)
    }

    fn read(&mut self, wait: Duration) -> Result<Option<Vec<u8>>, Broken> {
        match Connection::read(self, wait.as_millis() as u32) {
            Ok(Some(bytes)) if bytes.is_empty() => Err(Broken),
            Ok(bytes) => Ok(bytes),
            Err(_) => Err(Broken),
        }
    }

    fn write(&mut self, line: &str) -> Result<(), Broken> {
        let bytes = Part::Bytes(format!("{line}\r\n").into_bytes());
        Connection::write(self, &[bytes]).map_err(|_| Broken)
    }

    fn now(&self) -> Duration {
        static START: LazyLock<Instant> = LazyLock::new(Instant::now);
        START.elapsed()
    }
}

struct Listening<W> {
    wire: W,
    unread: Vec<u8>,
    opened: Duration,
    idle_since: Duration,
    /// When the core should look again.
    again: Vec<Duration>,
}

impl<W: Wire> Listening<W> {
    fn begin() -> Result<Self, Broken> {
        let wire = W::open()?;
        let now = wire.now();
        let mut new = Self {
            wire,
            unread: Vec::new(),
            opened: now,
            idle_since: now,
            again: Vec::new(),
        };
        new.wire.write("s EXAMINE INBOX")?;
        new.until("s OK")?;
        new.idle()?;
        Ok(new)
    }

    fn idle(&mut self) -> Result<bool, Broken> {
        self.wire.write("i IDLE")?;
        let news = self.until("+")?;
        self.idle_since = self.wire.now();
        Ok(news)
    }

    /// Reads up to the line that starts with `expected`; whether news came before it.
    fn until(&mut self, expected: &str) -> Result<bool, Broken> {
        let mut news = false;
        loop {
            let line = self.line(PATIENCE)?.ok_or(Broken)?;
            if line.starts_with(expected) {
                return Ok(news);
            }
            if !line.starts_with("* ") {
                return Err(Broken);
            }
            news |= is_news(&line);
        }
    }

    fn line(&mut self, wait: Duration) -> Result<Option<String>, Broken> {
        let until = self.wire.now() + wait;
        loop {
            if let Some(end) = self.unread.iter().position(|b| *b == b'\n') {
                let line: Vec<u8> = self.unread.drain(..=end).collect();
                let line = String::from_utf8_lossy(&line).trim_end().to_owned();
                return if line.starts_with("* BYE") {
                    Err(Broken)
                } else {
                    Ok(Some(line))
                };
            }
            if self.unread.len() > MAX_LINE {
                return Err(Broken);
            }
            match self.wire.read(until.saturating_sub(self.wire.now()))? {
                Some(bytes) => self.unread.extend(bytes),
                None => return Ok(None),
            }
        }
    }

    fn news(&mut self) -> Result<News, Broken> {
        loop {
            let now = self.wire.now();
            if self.again.first().is_some_and(|at| *at <= now) {
                self.again.remove(0);
                return Ok(News::Changed);
            }
            let renew = self.idle_since + RENEW;
            if renew <= now {
                self.wire.write("DONE")?;
                let before = self.until("i OK")?;
                if self.idle()? || before {
                    return Ok(self.changed());
                }
                return Ok(News::Nothing);
            }
            let next = self.again.first().map_or(renew, |at| renew.min(*at));
            let mut news = false;
            let mut wait = next - now;
            // One change comes as several lines.
            while let Some(line) = self.line(wait)? {
                news |= is_news(&line);
                wait = Duration::ZERO;
            }
            if news {
                return Ok(self.changed());
            }
        }
    }

    fn changed(&mut self) -> News {
        let now = self.wire.now();
        self.again = AGAIN.map(|after| now + after).to_vec();
        News::Changed
    }
}

/// Whether the mailbox changed; now and then a server only says that it is still there.
fn is_news(line: &str) -> bool {
    let word = line
        .strip_prefix("* ")
        .and_then(|rest| rest.split(' ').nth(1));
    word.is_some_and(|word| ["EXISTS", "EXPUNGE", "FETCH"].contains(&word))
}

fn wait<W: Wire>(kept: &mut Option<Listening<W>>) -> News {
    let Some(listening) = kept else {
        *kept = Listening::begin().ok();
        return if kept.is_some() {
            News::Listening
        } else {
            News::Unsupported
        };
    };
    if let Ok(news) = listening.news() {
        return news;
    }
    let lasted = listening.wire.now().saturating_sub(listening.opened) >= LASTING;
    // The old connection goes first: a server may allow only so many.
    *kept = None;
    if lasted {
        *kept = Listening::begin().ok();
    }
    match kept {
        // Something may have come in between.
        Some(listening) => listening.changed(),
        None => News::Unsupported,
    }
}

impl Guest for Graph {
    fn wait(_: Account) -> Result<News, Error> {
        thread_local! {
            static KEPT: RefCell<Option<Listening<Connection>>> = const { RefCell::new(None) };
        }
        Ok(KEPT.with_borrow_mut(wait))
    }
}

#[cfg(test)]
mod tests {
    use std::cell::Cell;
    use std::collections::VecDeque;

    use super::*;

    thread_local! {
        static CLOCK: Cell<Duration> = const { Cell::new(Duration::ZERO) };
        /// What the server says next: how many seconds later, and what. Empty: it closes.
        static SAYS: RefCell<VecDeque<(u64, &'static str)>> = const { RefCell::new(VecDeque::new()) };
        static HEARD: RefCell<Vec<String>> = const { RefCell::new(Vec::new()) };
    }

    struct Fake;

    impl Wire for Fake {
        fn open() -> Result<Self, Broken> {
            SAYS.with_borrow(|says| (!says.is_empty()).then_some(Fake).ok_or(Broken))
        }

        fn read(&mut self, wait: Duration) -> Result<Option<Vec<u8>>, Broken> {
            SAYS.with_borrow_mut(|says| {
                let Some((later, text)) = says.front_mut() else {
                    CLOCK.set(CLOCK.get() + wait);
                    return Ok(None);
                };
                let later_by = Duration::from_secs(*later);
                if later_by > wait {
                    *later -= wait.as_secs();
                    CLOCK.set(CLOCK.get() + wait);
                    return Ok(None);
                }
                CLOCK.set(CLOCK.get() + later_by);
                let text = *text;
                says.pop_front();
                if text.is_empty() {
                    return Err(Broken);
                }
                Ok(Some(text.as_bytes().to_vec()))
            })
        }

        fn write(&mut self, line: &str) -> Result<(), Broken> {
            HEARD.with_borrow_mut(|heard| heard.push(line.to_owned()));
            Ok(())
        }

        fn now(&self) -> Duration {
            CLOCK.get()
        }
    }

    const OPENS: [(u64, &str); 2] = [
        (
            0,
            "* 4 EXISTS\r\n* OK [UIDVALIDITY 1] ok\r\ns OK [READ-ONLY] done\r\n",
        ),
        (0, "+ idling\r\n"),
    ];

    /// What `wait` returns call by call, and at which second.
    fn hears(says: &[(u64, &'static str)], calls: usize) -> Vec<(News, u64)> {
        CLOCK.set(Duration::ZERO);
        SAYS.set(OPENS.iter().chain(says).copied().collect());
        HEARD.take();
        let mut kept: Option<Listening<Fake>> = None;
        (0..calls)
            .map(|_| (wait(&mut kept), CLOCK.get().as_secs()))
            .collect()
    }

    #[test]
    fn tells_of_a_message_at_once_and_twice_more_for_graph() {
        // In two pieces, and with a line that means nothing.
        let says = [
            (20, "* OK still here\r\n* 5 EXI"),
            (0, "STS\r\n* 1 RECENT\r\n"),
        ];
        assert_eq!(
            hears(&says, 4),
            [
                (News::Listening, 0),
                (News::Changed, 20),
                (News::Changed, 23),
                (News::Changed, 30),
            ]
        );
    }

    #[test]
    fn begins_anew_after_a_while_and_misses_nothing_meanwhile() {
        let says = [
            (241, "i OK done\r\n"),
            (0, "+ idling\r\n"),
            (241, "* 6 EXISTS\r\ni OK done\r\n"),
            (0, "+ idling\r\n"),
        ];
        assert_eq!(
            hears(&says, 3),
            [
                (News::Listening, 0),
                (News::Nothing, 241),
                (News::Changed, 482)
            ]
        );
        let heard = HEARD.take();
        let renewed = [
            "s EXAMINE INBOX",
            "i IDLE",
            "DONE",
            "i IDLE",
            "DONE",
            "i IDLE",
        ];
        assert_eq!(heard, renewed);
    }

    #[test]
    fn opens_a_broken_connection_anew_unless_it_never_lasts() {
        let lasted: Vec<_> = [(100, "")].into_iter().chain(OPENS).collect();
        assert_eq!(hears(&lasted, 2)[1], (News::Changed, 100));
        let said_goodbye: Vec<_> = [(100, "* BYE\r\n")].into_iter().chain(OPENS).collect();
        assert_eq!(hears(&said_goodbye, 2)[1], (News::Changed, 100));

        let at_once: Vec<_> = [(5, "")].into_iter().chain(OPENS).collect();
        assert_eq!(hears(&at_once, 2)[1], (News::Unsupported, 5));
        assert_eq!(hears(&[(100, "")], 2)[1], (News::Unsupported, 100));
    }

    #[test]
    fn a_dead_connection_shows_when_idle_begins_anew() {
        assert_eq!(hears(&[], 2)[1], (News::Unsupported, 260));
    }
}
