//! Decode the read-only, local Outlook bridge and combine it with subscribed calendars.
use crate::date::{Date, DAY};
use crate::ics::Event;
use serde::Deserialize;
use std::collections::HashSet;

const MAX: usize = 10_000;

#[derive(Deserialize)]
struct Appointment {
    title: String,
    start: i64,
    end: i64,
    all_day: bool,
    private: bool,
}

/// Outlook sends wall-clock seconds, the same units as Smooth's ICS code. The bridge
/// expands recurrences and excludes canceled meetings using Outlook itself.
pub fn events(json: &str, from: Date, to: Date, private_title: &str, untitled: &str) -> Option<Vec<Event>> {
    let rows: Vec<Appointment> = serde_json::from_str(json.trim_start_matches('\u{feff}')).ok()?;
    if rows.len() > MAX {
        return None;
    }
    let (lo, hi) = (from.at(0), to.at(0));
    let mut all = Vec::with_capacity(rows.len());
    for row in rows {
        if row.end < row.start || row.end.checked_sub(row.start)? > 36_525 * DAY {
            return None;
        }
        if row.start >= hi || row.end.max(row.start + 1) <= lo {
            continue;
        }
        let cleaned: String = row.title.chars().map(|c| if c.is_control() { ' ' } else { c }).take(300).collect();
        let title = if row.private {
            private_title
        } else if cleaned.trim().is_empty() {
            untitled
        } else {
            cleaned.trim()
        };
        all.push(Event { title: title.into(), place: String::new(), start: row.start, end: row.end, all_day: row.all_day, link: None });
    }
    all.sort_by_key(|e| e.start);
    Some(all)
}

/// Retain all ICS events (including their meeting links), and avoid exact duplicate
/// Outlook events if the same calendar is also subscribed.
pub fn merge(subscribed: &[Event], outlook: &[Event]) -> Vec<Event> {
    let mut all = subscribed.to_vec();
    let mut seen: HashSet<_> = subscribed.iter().map(|e| (e.start, e.end, e.all_day, e.title.as_str())).collect();
    all.extend(outlook.iter().filter(|e| seen.insert((e.start, e.end, e.all_day, e.title.as_str()))).cloned());
    all.sort_by_key(|e| e.start);
    all
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn local_times_all_day_privacy_and_empty_calendar() {
        let day = Date::new(2026, 12, 29);
        let (start, end) = (day.at(600), day.at(660));
        let json = serde_json::json!([
            {"title":"周会","start":start,"end":end,"all_day":false,"private":false},
            {"title":"must not appear","start":day.at(0),"end":day.add(2).at(0),"all_day":true,"private":true},
            {"title":"outside","start":day.add(30).at(0),"end":day.add(31).at(0),"all_day":true,"private":false}
        ]);
        let all = events(&json.to_string(), day, day.add(7), "Private", "Untitled").unwrap();
        assert_eq!(all.len(), 2);
        assert_eq!((&all[0].title[..], all[0].all_day, all[0].end), ("Private", true, day.add(2).at(0)));
        assert_eq!((&all[1].title[..], all[1].start, all[1].end), ("周会", start, end));
        assert!(all.iter().all(|e| e.link.is_none() && e.place.is_empty()));
        assert_eq!(events("[]", day, day.add(1), "Private", "Untitled"), Some(vec![]));
        assert!(events("not json", day, day.add(1), "Private", "Untitled").is_none());
        assert!(events("[{}]", day, day.add(1), "Private", "Untitled").is_none());
    }

    #[test]
    fn merge_preserves_ics_and_ignores_exact_duplicates() {
        let event = |title: &str, start: i64| Event { title: title.into(), start, end: start + 60, all_day: false, place: String::new(), link: None };
        let mut subscribed = event("Meeting", 10);
        subscribed.link = Some("https://teams.microsoft.com/meet/test".into());
        let all = merge(&[subscribed.clone()], &[event("Meeting", 10), event("Other", 5), event("Other", 5)]);
        assert_eq!(all, vec![event("Other", 5), subscribed]);
        assert_eq!(merge(&all, &[]), all);
    }
}
