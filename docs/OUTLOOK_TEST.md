# Testing the local Classic Outlook calendar

The integration is a read-only provider, disabled by default. It uses the default calendar of the *running* Classic Outlook profile; it never opens the new Outlook client, launches Outlook or publishes an ICS feed. A Windows build should be tested with the normal taskbar preserved (`smooth.exe --try`).

## Automated checks

Run `cargo fmt --all --check`, `cargo clippy --workspace --all-targets --locked`, and `cargo test --workspace --locked`. The Outlook-specific tests verify configuration migration and opt-in, local wall-clock time conversion, private appointment masking, merge/deduplication, malformed/empty responses, and parse the embedded Windows PowerShell script without invoking Outlook. CI also builds the x64 and ARM64 executables.

## Real Windows acceptance checklist

Use a test calendar/profile or pre-existing appointments. Do not create or change meetings in a production mailbox merely for this test.

1. Leave the switch off. The home agenda and existing ICS feeds remain unchanged.
2. Open **Classic Outlook**, enable the switch under **Weather and accounts → Calendars**, and check that the status changes to connected. Compare dates and times against Outlook's default calendar.
3. Compare a recurring series with no known end plus a moved and a deleted exception, a multi-day all-day appointment, a canceled meeting, and a private or confidential appointment. Private titles must not be read or displayed. No calendar body, meeting link, attendee list, location, or attachment is requested.
4. On a day without events, the status should still say connected. Confirm ordinary titles in a Chinese Windows locale render correctly.
5. After a change to a test appointment, check that the existing panel and pill reflect Outlook at the next five-minute refresh without affecting ICS subscriptions. Disable the source while a refresh is in progress; stale Outlook data must not reappear.
6. Close Classic Outlook, wait one refresh, and confirm the status says unavailable while ICS feeds remain present. Reopen Outlook to allow the next refresh. Verify Outlook was not automatically started. If the COM session is not accessible, use the supported Outlook session; do not bypass policy or change security settings.
7. Run through the same checklist on ARM64 if available.

The integration has no persistent Outlook event cache, does not upload content, and cannot modify Outlook appointments. The current profile's default calendar is the only Outlook source in this version.
