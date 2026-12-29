//! Read the running Classic Outlook's default calendar using its supported COM automation.
//! Windows PowerShell is an isolated, bounded COM worker; no script or calendar file is created.
use std::io::Read;
use std::os::windows::process::CommandExt;
use std::process::{Command, Stdio};
use std::sync::mpsc::channel;
use std::time::{Duration, Instant};
use windows::Win32::System::Threading::CREATE_NO_WINDOW;

const SCRIPT: &str = include_str!("outlook_calendar.ps1");

/// No new Outlook process, no credentials, no outgoing requests. On absence, failure,
/// timeout or oversized response return None, so the caller can show an honest status.
pub fn calendar() -> Option<String> {
    run(SCRIPT)
}

fn run(script: &str) -> Option<String> {
    const MOST: u64 = 32 << 20;
    let mut child = Command::new(crate::util::system(r"WindowsPowerShell\v1.0\powershell.exe"))
        .args(["-NoLogo", "-NoProfile", "-NonInteractive", "-STA", "-Command", script])
        .stdin(Stdio::null())
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .creation_flags(CREATE_NO_WINDOW.0)
        .spawn()
        .ok()?;
    let Some(stdout) = child.stdout.take() else {
        let _ = child.kill();
        let _ = child.wait();
        return None;
    };
    let (tx, rx) = channel();
    std::thread::spawn(move || {
        let mut bytes = Vec::new();
        let whole = stdout.take(MOST + 1).read_to_end(&mut bytes).is_ok_and(|n| (n as u64) <= MOST);
        let _ = tx.send(whole.then_some(bytes));
    });
    let deadline = Instant::now() + Duration::from_secs(30);
    let bytes = rx.recv_timeout(deadline.saturating_duration_since(Instant::now())).ok().flatten();
    if bytes.is_some() {
        while Instant::now() < deadline {
            match child.try_wait() {
                Ok(Some(status)) => return if status.success() { String::from_utf8(bytes?).ok() } else { None },
                Ok(None) => std::thread::sleep(Duration::from_millis(25)),
                Err(_) => break,
            }
        }
    }
    let _ = child.kill();
    let _ = child.wait();
    None
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn embedded_powershell_is_valid_without_accessing_outlook() {
        // Parse only: no Outlook instance or user's calendar is needed for this test.
        let parse = format!("$source = @'\n{SCRIPT}\n'@\n$tokens = $null; $errors = $null; [void][System.Management.Automation.Language.Parser]::ParseInput($source, [ref]$tokens, [ref]$errors); if ($errors.Count -ne 0) {{ exit 1 }}; [Console]::Write('ok')");
        assert_eq!(run(&parse).as_deref(), Some("ok"));
    }
}
