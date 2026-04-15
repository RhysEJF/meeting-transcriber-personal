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
    chrome.storage.local.get(["meeting_active", "meetings"], function (result) {
      // Update recording status
      const isActive = result.meeting_active === true
      if (statusDot && statusLabel) {
        statusDot.className = "status-dot " + (isActive ? "recording" : "idle")
        statusLabel.className = "status-label " + (isActive ? "recording" : "idle")
        statusLabel.textContent = isActive ? "Recording" : "Idle"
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
