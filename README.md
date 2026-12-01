# Meeting Transcriber

A Chrome extension that saves a speaker-named transcript of every call on **Google Meet**, **Zoom (web client)** and **Microsoft Teams (web)**. It reads the platform's own live captions, so there is no audio recording, no bot joining the call and no cloud service. Forked from [TranscripTonic](https://github.com/vivek-nexus/transcriptonic) by Vivek G.

## What it does

- **Turns captions on for you** when a call starts (auto mode), then records everything said, with speaker names and timestamps.
- **Keeps the call looking normal.** On Google Meet the caption panel is hidden and the video is scaled back to full size, so the captions never get in your way.
- **Records captions switched on at any point.** If captions come on late (by hand, or by another extension), recording starts from that moment. After 20 seconds with captions still off, it shows a reminder.
- **Saves the transcript when you hang up** as a text file in `Downloads/MeetingTranscriber/`.
- **Optionally sends it to a local server** of your own (see [Local webhook](#local-webhook)), for example to file transcripts in a folder or a git repo.
- **Recovers after a crash.** If the tab closes mid-call, the partial transcript is kept and saved, and failed uploads are retried.

## Supported platforms

| Platform | URL pattern | How captions are switched on |
|---|---|---|
| Google Meet | `https://meet.google.com/*` | Clicks the captions button, then "Turn on captions" in the dialog it opens (Meet's November 2026 layout; the older one-click button still works) |
| Zoom web client | `https://*.zoom.us/wc/*` | Desktop-app links (`zoom.us/j/...`) are redirected to the web client via `rules.json` |
| Microsoft Teams | `https://teams.microsoft.com/*`, `https://teams.live.com/*` | Keyboard shortcut, Cmd+Shift+A on Mac and Alt+Shift+C on Windows. Does not work in guest meetings |

## Install

1. Clone or download this repo.
2. Open `chrome://extensions` and switch on **Developer mode**.
3. Click **Load unpacked** and pick the `extension/` folder.
4. After pulling updates, click the reload arrow on the extension card and close any open meeting tabs.

Chrome shows a warning, "'background.scripts' requires manifest version of 2 or lower". It is harmless. The manifest lists a background script for Firefox as well as the service worker Chrome uses, and Chrome ignores the Firefox entry.

## Modes

- **Auto mode (default).** Captions are switched on and every meeting is recorded.
- **Manual mode.** Nothing is switched on for you. Turn captions on yourself in any meeting you want recorded.

## Output

Each meeting is saved as `Downloads/MeetingTranscriber/<platform> transcript-<meeting title> at <date and time> on.txt`, one block per speaker turn:

```
Alice Chen (01/12/2026, 10:51 AM)
Let's start with the status update.

Bob Martinez (01/12/2026, 10:51 AM)
Nice. I saw the PR, clean solution.
```

Auto-captioning sometimes repeats a line or saves a growing sentence more than once (typically a few percent of lines). Long pauses by a single speaker make it more visible.

## Local webhook

At the end of each meeting the extension also POSTs the transcript to `http://localhost:3456/upload` (the URL can be changed in the extension's storage as `localWebhookUrl`). If nothing is listening, the upload is queued and retried later. The text download happens either way.

Request body (JSON):

```json
{
  "transcript": "---\ntitle: \"Weekly sync\"\ndate: \"2026-12-01T10:03:17.424Z\"\nduration: 31\nparticipants:\n  - \"Alice Chen\"\n  - \"You\"\nsource: meeting-transcriber\nplatform: google-meet\n---\n\n**Alice Chen** [00:01:12]: Let's start with the status update.\n",
  "title": "Weekly sync",
  "date": "2026-12-01"
}
```

`transcript` is Markdown with YAML front matter, ready to write straight to a `.md` file. Any small HTTP server that accepts this POST and returns a 2xx status will do. The receiver is not included in this repo.

## Privacy

Everything happens in your browser. Transcripts are not sent anywhere except the local webhook URL above, which points at your own machine by default. This fork removes the original project's remote status checks and its anonymous error and usage reporting, so the extension makes no other network calls.

## Development

- `node test-transcript-formatter.js` runs the transcript formatter tests.
- The Meet, Zoom and Teams logic lives in `extension/content-*.js`. These scripts depend on each platform's page structure, which changes without notice. When captioning stops working, check the extension's errors in `chrome://extensions` first.

## Notice

Transcripts may not be accurate and are meant as a productivity aid. You are responsible for complying with the laws and rules on recording meetings where you and the other participants are, including telling people they are being transcribed.

## Licence

MIT. Based on [TranscripTonic](https://github.com/vivek-nexus/transcriptonic), copyright (c) 2024 Vivek G. See [LICENSE](LICENSE).
