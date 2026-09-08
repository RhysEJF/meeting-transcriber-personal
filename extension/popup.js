// @ts-check
/// <reference path="../types/chrome.d.ts" />
/// <reference path="../types/index.js" />

window.onload = function () {
  const statusDot = document.querySelector("#status-dot")
  const statusLabel = document.querySelector("#status-label")
  const transcriptInfo = document.querySelector("#transcript-info")
  const versionElement = document.querySelector("#version")

  if (versionElement) {
    versionElement.textContent = "v" + chrome.runtime.getManifest().version
  }

  function updateStatus() {
    chrome.storage.local.get(["meetingTabId", "meetings"], function (result) {
      // Update recording status.
      // meetingTabId is the only live-state key the background actually maintains: it is set to the
      // meeting tab's id when a meeting starts, to "processing" while the transcript is being saved,
      // and cleared afterwards. This used to read a "meeting_active" key that nothing ever wrote, so
      // the panel reported Idle through every recording (fixed 2026-09-08).
      const isSaving = result.meetingTabId === "processing"
      const isActive = typeof result.meetingTabId === "number"
      if (statusDot && statusLabel) {
        const state = isActive ? "recording" : "idle"
        statusDot.className = "status-dot " + state
        statusLabel.className = "status-label " + state
        statusLabel.textContent = isActive ? "Recording" : (isSaving ? "Saving transcript" : "Idle")
      }

      // Update last transcript
      if (transcriptInfo) {
        const meetings = result.meetings
        if (meetings && meetings.length > 0) {
          const last = meetings[meetings.length - 1]
          const title = last.meetingTitle || last.title || "Untitled meeting"
          const timestamp = new Date(last.meetingStartTimestamp).toLocaleString()
          transcriptInfo.innerHTML =
            '<div class="transcript-title">' + escapeHtml(title) + '</div>' +
            '<div class="transcript-time">' + escapeHtml(timestamp) + '</div>'
        } else {
          transcriptInfo.innerHTML = '<div class="no-transcript">No transcripts yet</div>'
        }
      }
    })
  }

  function escapeHtml(text) {
    const div = document.createElement("div")
    div.textContent = text
    return div.innerHTML
  }

  // Initial load
  updateStatus()

  // Live updates when storage changes
  chrome.storage.onChanged.addListener(function (changes, areaName) {
    if (areaName === "local") {
      updateStatus()
    }
  })
}
