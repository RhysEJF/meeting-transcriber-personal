# Meeting Transcriber

Captures speaker-named transcripts from **Google Meet**, **Zoom (web client)**, and **Microsoft Teams (web)**. Forked from [TranscripTonic](https://github.com/vivek-nexus/transcriptonic).

## Supported Platforms

| Platform | URL pattern | Notes |
|---|---|---|
| Google Meet | `https://meet.google.com/*` | Captions auto-enabled when in auto mode |
| Zoom Web Client | `https://*.zoom.us/wc/*` | Desktop-app links (`zoom.us/j/...`) are redirected to the web client via `rules.json` |
| Microsoft Teams | `https://teams.microsoft.com/*`, `https://teams.live.com/*` | Captions auto-enabled via Cmd+Shift+A (Mac) / Alt+Shift+C (Win) |

## Installation

Load unpacked from `chrome://extensions` (Developer mode).

## Usage

Meeting Transcriber has two modes of operation:

- **Auto mode:** Automatically records transcripts for all meetings (default)
- **Manual mode:** Start transcription by enabling captions yourself

In both modes, the transcript is downloaded as a text file and posted to the local webhook at the end of each meeting.

## Privacy

All processing and transcript storage happens within your Chrome browser and does not leave the device, unless you configure a webhook (e.g. the local webhook receiver that uploads to Google Drive).

This fork removes the original project's remote status checks and anonymous error logging — no network calls leave the extension except to the user-configured webhook.

## Notice

The transcript may not always be accurate and is only intended to aid in improving productivity. It is the responsibility of the user to ensure they comply with any applicable laws/rules around recording meetings.

Based on [TranscripTonic](https://github.com/vivek-nexus/transcriptonic) by Vivek. Licensed under the original project's license.
