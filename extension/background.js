// @ts-check
/// <reference path="../types/chrome.d.ts" />
/// <reference path="../types/index.js" />

// Import transcript formatter for markdown export generation
importScripts("transcript-formatter.js")

/** @type {Intl.DateTimeFormatOptions} */
const timeFormat = {
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
    hour12: true
}

const PLATFORM_CONFIGS = {
    "google_meet": {
        id: "content-google-meet",
        js: ["content-google-meet.js"],
        matches: ["https://meet.google.com/*"],
        excludeMatches: ["https://meet.google.com/", "https://meet.google.com/landing"]
    },
    "zoom": {
        id: "content-zoom",
        js: ["content-zoom.js"],
        matches: ["https://zoom.us/wc/*", "https://*.zoom.us/wc/*"],
        excludeMatches: []
    },
    "teams": {
        id: "content-teams",
        js: ["content-teams.js"],
        matches: ["https://teams.microsoft.com/*", "https://teams.live.com/*"],
        excludeMatches: []
    }
}

const DEFAULT_LOCAL_WEBHOOK_URL = "http://localhost:3456/upload"

/**
 * Sets the extension badge to reflect current state.
 * @param {"idle" | "recording" | "saved" | "error" | "warning"} state
 */
function setBadgeState(state) {
    switch (state) {
        case "idle":
            chrome.action.setBadgeText({ text: "" })
            break
        case "recording":
            chrome.action.setBadgeText({ text: "REC" })
            chrome.action.setBadgeBackgroundColor({ color: "#4CAF50" })
            break
        case "saved":
            chrome.action.setBadgeText({ text: "OK" })
            chrome.action.setBadgeBackgroundColor({ color: "#2196F3" })
            break
        case "error":
            chrome.action.setBadgeText({ text: "!" })
            chrome.action.setBadgeBackgroundColor({ color: "#F44336" })
            break
        case "warning":
            chrome.action.setBadgeText({ text: "CC?" })
            chrome.action.setBadgeBackgroundColor({ color: "#FF9800" })
            break
    }
}


chrome.runtime.onMessage.addListener(function (messageUnTyped, sender, sendResponse) {
    const message = /** @type {ExtensionMessage} */ (messageUnTyped)
    console.log(message.type)

    if (message.type === "new_meeting_started") {
        setBadgeState("recording")
        // Saving current tab id, to download transcript when this tab is closed
        chrome.tabs.query({ active: true, currentWindow: true }, function (tabs) {
            const tabId = tabs[0].id
            chrome.storage.local.set({ meetingTabId: tabId }, function () {
                console.log("Meeting tab id saved")
            })
        })
    }

    if (message.type === "meeting_ended") {
        // Prevents double downloading of transcript from tab closed event listener. Also prevents available update from being applied, during meeting post processing.
        chrome.storage.local.set({ meetingTabId: "processing" }, function () {
            console.log("Meeting tab id set to processing meeting")

            processLastMeeting()
                .then(() => {
                    /** @type {ExtensionResponse} */
                    const response = { success: true }
                    sendResponse(response)
                })
                .catch((error) => {
                    // Fails with error codes: 009, 010, 011, 012, 013, 014
                    const parsedError = /** @type {ErrorObject} */ (error)

                    // Clear the REC badge on the way out. Error 014 (nothing captured, usually
                    // captions never came on) used to leave the badge showing REC indefinitely,
                    // so the toolbar claimed to be recording long after the call ended and the
                    // transcript had been dropped (diagnosed 2026-09-08).
                    setBadgeState("error")

                    /** @type {ExtensionResponse} */
                    const response = { success: false, message: parsedError }
                    sendResponse(response)
                })
                .finally(() => {
                    clearTabIdAndApplyUpdate()
                })
        })
    }

    if (message.type === "download_transcript_at_index") {
        if ((typeof message.index === "number") && (message.index >= 0)) {
            // Download the requested item
            downloadTranscript(message.index, false)
                .then(() => {
                    /** @type {ExtensionResponse} */
                    const response = { success: true }
                    sendResponse(response)
                })
                .catch((error) => {
                    // Fails with error codes: 009, 010
                    const parsedError = /** @type {ErrorObject} */ (error)

                    /** @type {ExtensionResponse} */
                    const response = { success: false, message: parsedError }
                    sendResponse(response)
                })
        }
        else {
            /** @type {ExtensionResponse} */
            const response = { success: false, message: { errorCode: "015", errorMessage: "Invalid index" } }
            sendResponse(response)
        }
    }

    if (message.type === "post_webhook_at_index") {
        if ((typeof message.index === "number") && (message.index >= 0)) {
            // Handle webhook retry
            postTranscriptToWebhook(message.index)
                .then(() => {
                    /** @type {ExtensionResponse} */
                    const response = { success: true }
                    sendResponse(response)
                })
                .catch(error => {
                    // Fails with error codes: 009, 010, 011, 012
                    const parsedError = /** @type {ErrorObject} */ (error)

                    console.error("Webhook retry failed:", parsedError)
                    /** @type {ExtensionResponse} */
                    const response = { success: false, message: parsedError }
                    sendResponse(response)
                })
        }
        else {
            /** @type {ExtensionResponse} */
            const response = { success: false, message: { errorCode: "015", errorMessage: "Invalid index" } }
            sendResponse(response)
        }
    }

    if (message.type === "recover_last_meeting") {
        recoverLastMeeting().then((message) => {
            /** @type {ExtensionResponse} */
            const response = { success: true, message: message }
            sendResponse(response)
        })
            .catch((error) => {
                // Fails with error codes: 009, 010, 011, 012, 013, 014
                const parsedError = /** @type {ErrorObject} */ (error)

                /** @type {ExtensionResponse} */
                const response = { success: false, message: parsedError }
                sendResponse(response)
            })
    }

    if (message.type === "caption_disrupted") {
        // Caption container was removed mid-meeting — set warning badge
        setBadgeState("warning")
        /** @type {ExtensionResponse} */
        const response = { success: true }
        sendResponse(response)
    }

    if (message.type === "cc_unavailable") {
        // CC button not found within timeout — set warning badge
        setBadgeState("warning")
        /** @type {ExtensionResponse} */
        const response = { success: true }
        sendResponse(response)
    }

    if (message.type === "get_platform_status") {
        /** @type {Platform} */
        let platform = message.platform || "google_meet"

        getContentScriptStatus(platform)
            .then((status) => {
                /** @type {ExtensionResponse} */
                const response = {
                    success: true,
                    message: status
                }
                sendResponse(response)
            })
            .catch((error) => {
                const parsedError = /** @type {ErrorObject} */ (error)
                /** @type {ExtensionResponse} */
                const response = { success: false, message: parsedError }
                sendResponse(response)
            })
    }

    if (message.type === "open_popup") {
        openExtensionPopup().then((message) => {
            /** @type {ExtensionResponse} */
            const response = { success: true, message: message }
            sendResponse(response)
        }).catch((error) => {
            const parsedError = /** @type {ErrorObject} */ (error)

            /** @type {ExtensionResponse} */
            const response = { success: false, message: parsedError }
            sendResponse(response)
        })
    }



    return true
})

// Download last meeting if meeting tab is closed
chrome.tabs.onRemoved.addListener(function (tabId) {
    chrome.storage.local.get(["meetingTabId"], function (resultLocalUntyped) {
        const resultLocal = /** @type {ResultLocal} */ (resultLocalUntyped)

        if (tabId === resultLocal.meetingTabId) {
            console.log("Successfully intercepted tab close")

            // Prevent misfires of onRemoved until next meeting. Also prevents available update from being applied, during meeting post processing.
            chrome.storage.local.set({ meetingTabId: "processing" }, function () {
                console.log("Meeting tab id set to processing meeting")

                processLastMeeting().finally(() => {
                    clearTabIdAndApplyUpdate()
                })
            })
        }
    })
})

// Listen for extension updates
chrome.runtime.onUpdateAvailable.addListener(() => {
    // Check if there is an active meeting
    chrome.storage.local.get(["meetingTabId"], function (resultUntyped) {
        const result = /** @type {ResultLocal} */ (resultUntyped)

        if (result.meetingTabId) {
            // There is an active meeting(values: tabId or processing), defer the update
            chrome.storage.local.set({ isDeferredUpdatedAvailable: true }, function () {
                console.log("Deferred update flag set")
            })
        } else {
            // No active meeting, apply the update immediately. Meeting tab id is nullified only post meeting operations are done, so no race conditions.
            console.log("No active meeting, applying update immediately")
            chrome.runtime.reload()
        }
    })
})

// Register content scripts whenever runtime permission changes — backup for changes made outside the UI.
chrome.permissions.onAdded.addListener((event) => {
    // Prevent competing with explicit content script registrations
    setTimeout(() => {
        reRegisterContentScripts()
    }, 2000)
})


chrome.runtime.onInstalled.addListener(() => {
    // Re-register content scripts whenever extension is installed or updated, provided permissions are available. Suppress notification for silent background operation.
    reRegisterContentScripts()

    // Set defaults values
    chrome.storage.sync.get(["autoPostWebhookAfterMeeting", "autoDownloadFileAfterMeeting", "operationMode", "webhookBodyType", "webhookUrl", "localWebhookUrl"], function (resultSyncUntyped) {
        const resultSync = /** @type {ResultSync} */ (resultSyncUntyped)

        chrome.storage.sync.set({
            autoPostWebhookAfterMeeting: resultSync.autoPostWebhookAfterMeeting === false ? false : true,
            autoDownloadFileAfterMeeting: resultSync.autoDownloadFileAfterMeeting === false ? false : true,
            operationMode: resultSync.operationMode === "manual" ? "manual" : "auto",
            webhookBodyType: resultSync.webhookBodyType === "advanced" ? "advanced" : "simple",
            localWebhookUrl: resultSync.localWebhookUrl || DEFAULT_LOCAL_WEBHOOK_URL,
        }, function () { })
    })
});

// --- Crash recovery ---
// On service worker startup (every activation), check for orphaned transcript data
// that was never processed into the meetings array (e.g., tab crash, extension restart).
// Also drain any pending uploads that accumulated from prior webhook failures.
function crashRecovery() {
    chrome.storage.local.get(["meetingTabId", "meetingStartTimestamp", "transcript", "meetings", "pending_uploads"], function (resultLocalUntyped) {
        const result = /** @type {ResultLocal} */ (resultLocalUntyped)

        // Check for orphaned transcript data: meetingStartTimestamp exists but doesn't match
        // the last entry in meetings, and no active processing is happening.
        if (result.meetingStartTimestamp && result.meetingTabId !== "processing") {
            /** @type {Meeting | undefined} */
            let lastSavedMeeting
            if (result.meetings && result.meetings.length > 0) {
                lastSavedMeeting = result.meetings[result.meetings.length - 1]
            }

            const isOrphaned = !lastSavedMeeting || (result.meetingStartTimestamp !== lastSavedMeeting.meetingStartTimestamp)
            const hasData = result.transcript && result.transcript.length > 0

            if (isOrphaned && hasData) {
                console.log("Crash recovery: found orphaned transcript data, processing...")
                // Check if the meeting tab still exists
                if (typeof result.meetingTabId === "number") {
                    chrome.tabs.get(result.meetingTabId, function (tab) {
                        if (chrome.runtime.lastError || !tab) {
                            // Tab is gone — process the orphaned data
                            processLastMeeting()
                                .then(() => console.log("Crash recovery: orphaned transcript processed successfully"))
                                .catch((err) => console.error("Crash recovery: failed to process orphaned transcript:", err))
                                .finally(() => clearTabIdAndApplyUpdate())
                        } else {
                            console.log("Crash recovery: meeting tab still exists, skipping")
                        }
                    })
                } else {
                    // meetingTabId is null or invalid — safe to process
                    processLastMeeting()
                        .then(() => console.log("Crash recovery: orphaned transcript processed successfully"))
                        .catch((err) => console.error("Crash recovery: failed to process orphaned transcript:", err))
                        .finally(() => clearTabIdAndApplyUpdate())
                }
            }
        }

        // Drain any pending uploads from prior webhook failures
        const pendingUploads = result.pending_uploads || []
        if (pendingUploads.length > 0) {
            console.log(`Crash recovery: found ${pendingUploads.length} pending upload(s), attempting to drain...`)
            drainPendingUploads(pendingUploads, 0).then(remaining => {
                chrome.storage.local.set({ pending_uploads: remaining }, function () {
                    if (remaining.length === 0) {
                        console.log("Crash recovery: all pending uploads drained successfully")
                    } else {
                        console.log(`Crash recovery: ${remaining.length} upload(s) still pending`)
                    }
                })
            })
        }
    })
}
crashRecovery()

// --- Periodic pending upload retry via chrome.alarms (reliable in MV3 service workers) ---
chrome.alarms.create("retry_pending_uploads", { periodInMinutes: 5 })

chrome.alarms.onAlarm.addListener(function (alarm) {
    if (alarm.name === "retry_pending_uploads") {
        chrome.storage.local.get(["pending_uploads"], function (resultLocalUntyped) {
            const result = /** @type {ResultLocal} */ (resultLocalUntyped)
            const pendingUploads = result.pending_uploads || []
            if (pendingUploads.length > 0) {
                console.log(`Periodic retry: ${pendingUploads.length} pending upload(s), attempting drain...`)
                drainPendingUploads(pendingUploads, 0).then(remaining => {
                    chrome.storage.local.set({ pending_uploads: remaining }, function () {
                        if (remaining.length === 0) {
                            console.log("Periodic retry: all pending uploads drained")
                            setBadgeState("idle")
                        } else {
                            console.log(`Periodic retry: ${remaining.length} upload(s) still pending`)
                        }
                    })
                })
            }
        })
    }
})

// Download transcripts, post webhook if URL is enabled and available
// Fails if transcript is empty or webhook request fails or if no meetings in storage
/** @throws error codes: 009, 010, 011, 012, 013, 014 */
function processLastMeeting() {
    return new Promise((resolve, reject) => {
        pickupLastMeetingFromStorage()
            .then(() => {
                chrome.storage.local.get(["meetings"], function (resultLocalUntyped) {
                    const resultLocal = /** @type {ResultLocal} */ (resultLocalUntyped)
                    chrome.storage.sync.get(["webhookUrl", "autoPostWebhookAfterMeeting", "autoDownloadFileAfterMeeting"], function (resultSyncUntyped) {
                        const resultSync = /** @type {ResultSync} */ (resultSyncUntyped)

                        // Create an array of promises to execute in parallel
                        /** @type {Promise<any>[]} */
                        const promises = []

                        // Meeting index to download and post webhook
                        // @ts-ignore - Because this line exists in the resolved promise from pickupLastMeetingFromStorage, which clearly means that at least one meeting exists and resultLocal.meetings cannot be undefined.
                        const lastIndex = resultLocal.meetings.length - 1

                        // Promise to download transcript
                        if (resultSync.autoDownloadFileAfterMeeting) {
                            promises.push(
                                downloadTranscript(
                                    lastIndex,
                                    // Just for anonymous analytics
                                    resultSync.webhookUrl && resultSync.autoPostWebhookAfterMeeting ? true : false
                                )
                            )
                        }

                        // Promise to post webhook if enabled
                        if (resultSync.autoPostWebhookAfterMeeting && resultSync.webhookUrl) {
                            promises.push(postTranscriptToWebhook(lastIndex))
                        }

                        // Always post to local webhook (drains pending uploads first)
                        // @ts-ignore
                        promises.push(sendToLocalWebhookWithRetry(resultLocal.meetings[lastIndex]))

                        // Execute all promises in parallel
                        Promise.all(promises)
                            .then(() => {
                                resolve("Meeting processing and download/webhook posting complete")
                            })
                            .catch(error => {
                                // Fails with error codes: 009, 010, 011, 012
                                const parsedError = /** @type {ErrorObject} */ (error)
                                console.error("Operation failed:", parsedError.errorMessage)
                                reject({ errorCode: parsedError.errorCode, errorMessage: parsedError.errorMessage })
                            })
                    })
                })
            })
            .catch((error) => {
                // Fails with error codes: 013, 014
                const parsedError = /** @type {ErrorObject} */ (error)
                reject({ errorCode: parsedError.errorCode, errorMessage: parsedError.errorMessage })
            })
    })
}

/**
 * @throws error codes: 013, 014
 */
// Process transcript and chat messages of the meeting that just ended from storage, format them into strings, and save as a new entry in meetings (keeping last 10)
function pickupLastMeetingFromStorage() {
    return new Promise((resolve, reject) => {
        chrome.storage.local.get([
            "meetingSoftware",
            "meetingTitle",
            "meetingStartTimestamp",
            "transcript",
            "chatMessages",
        ], function (resultUntyped) {
            const result = /** @type {ResultLocal} */ (resultUntyped)

            if (result.meetingStartTimestamp) {
                if ((result.transcript.length > 0) || (result.chatMessages.length > 0)) {
                    // Create new transcript entry
                    /** @type {Meeting} */
                    const newMeetingEntry = {
                        meetingSoftware: result.meetingSoftware ? result.meetingSoftware : "",
                        meetingTitle: result.meetingTitle,
                        meetingStartTimestamp: result.meetingStartTimestamp,
                        meetingEndTimestamp: new Date().toISOString(),
                        transcript: result.transcript,
                        chatMessages: result.chatMessages,
                        webhookPostStatus: "new"
                    }

                    // Generate markdown export if transcript is non-empty
                    const markdownExport = generateMarkdownTranscript(newMeetingEntry)
                    if (markdownExport) {
                        newMeetingEntry.markdownExport = markdownExport
                        console.log("Markdown transcript generated (" + markdownExport.length + " chars)")
                    }

                    // Get existing recent meetings and add the new meeting
                    chrome.storage.local.get(["meetings"], function (resultLocalUntyped) {
                        const resultLocal = /** @type {ResultLocal} */ (resultLocalUntyped)
                        let meetings = resultLocal.meetings || []
                        meetings.push(newMeetingEntry)

                        // Keep only last 10 transcripts
                        if (meetings.length > 10) {
                            meetings = meetings.slice(-10)
                        }

                        // Save updated recent transcripts and lastExport for webhook step
                        const storageUpdate = { meetings: meetings }
                        if (markdownExport) {
                            storageUpdate.lastExport = markdownExport
                        }
                        chrome.storage.local.set(storageUpdate, function () {
                            console.log("Last meeting picked up")
                            resolve("Last meeting picked up")
                        })
                    })
                }
                else {
                    reject({ errorCode: "014", errorMessage: "Empty transcript and empty chatMessages" })
                }
            }
            else {
                reject({ errorCode: "013", errorMessage: "No meetings found. May be attend one?" })
            }
        })
    })
}



/**
 * @param {number} index
 * @param {boolean} isWebhookEnabled
 * @throws error codes: 009, 010
 */
function downloadTranscript(index, isWebhookEnabled) {
    return new Promise((resolve, reject) => {
        chrome.storage.local.get(["meetings"], function (resultLocalUntyped) {
            const resultLocal = /** @type {ResultLocal} */ (resultLocalUntyped)

            if (resultLocal.meetings && resultLocal.meetings[index]) {
                const meeting = resultLocal.meetings[index]

                // Sanitise meeting title to prevent invalid file name errors
                // https://stackoverflow.com/a/78675894
                const invalidFilenameRegex = /[:?"*<>|~/\\\u{1}-\u{1f}\u{7f}\u{80}-\u{9f}\p{Cf}\p{Cn}]|^[.\u{0}\p{Zl}\p{Zp}\p{Zs}]|[.\u{0}\p{Zl}\p{Zp}\p{Zs}]$|^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?=\.|$)/gui
                let sanitisedMeetingTitle = "Meeting"
                if (meeting.meetingTitle) {
                    sanitisedMeetingTitle = meeting.meetingTitle.replaceAll(invalidFilenameRegex, "_")
                }
                else if (meeting.title) {
                    sanitisedMeetingTitle = meeting.title.replaceAll(invalidFilenameRegex, "_")
                }

                // Format timestamp for human-readable filename and sanitise to prevent invalid filenames
                const timestamp = new Date(meeting.meetingStartTimestamp)
                const formattedTimestamp = timestamp.toLocaleString("default", timeFormat).replace(/[\/:]/g, "-")

                const prefix = meeting.meetingSoftware ? `${meeting.meetingSoftware} transcript` : "Transcript"

                const fileName = `MeetingTranscriber/${prefix}-${sanitisedMeetingTitle} at ${formattedTimestamp} on.txt`


                // Format transcript and chatMessages content
                let content = getTranscriptString(meeting.transcript)
                content += `\n\n---------------\nCHAT MESSAGES\n---------------\n\n`
                content += getChatMessagesString(meeting.chatMessages)

                // Add branding
                content += "\n\n---------------\n"
                content += "Transcript saved using Meeting Transcriber Chrome extension"
                content += "\n---------------"

                const blob = new Blob([content], { type: "text/plain" })

                // Cross-browser download URL:
                // - Chrome MV3 runs background.js as a service worker where URL.createObjectURL
                //   is unavailable, so a data: URL (via FileReader) is used (Chrome accepts it).
                // - Firefox runs background.js as an event page where URL.createObjectURL is
                //   available AND downloads.download() rejects data: URLs, so a blob: URL is used
                //   and revoked once the download reaches a terminal state (revoking it
                //   synchronously can truncate the saved file).

                /**
                 * @param {string} downloadUrl
                 * @param {boolean} isBlobUrl
                 */
                const startDownload = (downloadUrl, isBlobUrl) => {
                    /** @param {number} [downloadId] */
                    const revokeWhenDone = (downloadId) => {
                        if (!isBlobUrl) {
                            return
                        }
                        if (typeof downloadId !== "number") {
                            URL.revokeObjectURL(downloadUrl)
                            return
                        }
                        /** @param {any} delta */
                        const onChanged = (delta) => {
                            if ((delta.id === downloadId) && delta.state && ((delta.state.current === "complete") || (delta.state.current === "interrupted"))) {
                                URL.revokeObjectURL(downloadUrl)
                                chrome.downloads.onChanged.removeListener(onChanged)
                            }
                        }
                        chrome.downloads.onChanged.addListener(onChanged)
                    }

                    // Create a download with the WebExtension downloads API
                    chrome.downloads.download({
                        url: downloadUrl,
                        filename: fileName,
                        conflictAction: "uniquify"
                    }).then((downloadId) => {
                        revokeWhenDone(downloadId)
                        console.log("Transcript downloaded")
                        resolve("Transcript downloaded successfully")
                    }).catch((err) => {
                        console.error(err)
                        // Likely an invalid file name. Retry once with a safe default name.
                        chrome.downloads.download({
                            url: downloadUrl,
                            filename: "MeetingTranscriber/Transcript.txt",
                            conflictAction: "uniquify"
                        }).then((downloadId) => {
                            revokeWhenDone(downloadId)
                            console.log("Invalid file name. Transcript downloaded to MeetingTranscriber directory with simple file name.")
                            resolve("Transcript downloaded successfully with default file name")
                        }).catch((err2) => {
                            if (isBlobUrl) {
                                URL.revokeObjectURL(downloadUrl)
                            }
                            reject({ errorCode: "009", errorMessage: err2 })
                        })
                    })
                }

                if ((typeof URL !== "undefined") && (typeof URL.createObjectURL === "function")) {
                    // Firefox / event-page or DOM background context
                    startDownload(URL.createObjectURL(blob), true)
                }
                else {
                    // Chrome MV3 service worker: no createObjectURL, fall back to a data: URL
                    const reader = new FileReader()
                    reader.readAsDataURL(blob)
                    reader.onload = (event) => {
                        if (event.target?.result) {
                            startDownload(/** @type {string} */(event.target.result), false)
                        }
                        else {
                            reject({ errorCode: "009", errorMessage: "Failed to read blob" })
                        }
                    }
                }
            }
            else {
                reject({ errorCode: "010", errorMessage: "Meeting at specified index not found" })
            }
        })
    })
}

/**
 * @param {number} index
 * @throws error code: 010, 011, 012
 */
function postTranscriptToWebhook(index) {
    return new Promise((resolve, reject) => {
        // Get webhook URL and meetings
        chrome.storage.local.get(["meetings"], function (resultLocalUntyped) {
            const resultLocal = /** @type {ResultLocal} */ (resultLocalUntyped)
            chrome.storage.sync.get(["webhookUrl", "webhookBodyType"], function (resultSyncUntyped) {
                const resultSync = /** @type {ResultSync} */ (resultSyncUntyped)

                if (resultSync.webhookUrl) {
                    if (resultLocal.meetings && resultLocal.meetings[index]) {
                        const meeting = resultLocal.meetings[index]

                        /** @type {WebhookBody} */
                        let webhookData
                        if (resultSync.webhookBodyType === "advanced") {
                            webhookData = {
                                webhookBodyType: "advanced",
                                meetingSoftware: meeting.meetingSoftware ? meeting.meetingSoftware : "",
                                meetingTitle: meeting.meetingTitle || meeting.title || "",
                                meetingStartTimestamp: new Date(meeting.meetingStartTimestamp).toISOString(),
                                meetingEndTimestamp: new Date(meeting.meetingEndTimestamp).toISOString(),
                                transcript: meeting.transcript,
                                chatMessages: meeting.chatMessages
                            }
                        }
                        else {
                            webhookData = {
                                webhookBodyType: "simple",
                                meetingSoftware: meeting.meetingSoftware ? meeting.meetingSoftware : "",
                                meetingTitle: meeting.meetingTitle || meeting.title || "",
                                meetingStartTimestamp: new Date(meeting.meetingStartTimestamp).toLocaleString("default", timeFormat).toUpperCase(),
                                meetingEndTimestamp: new Date(meeting.meetingEndTimestamp).toLocaleString("default", timeFormat).toUpperCase(),
                                transcript: getTranscriptString(meeting.transcript),
                                chatMessages: getChatMessagesString(meeting.chatMessages)
                            }
                        }

                        // Post to webhook
                        fetch(resultSync.webhookUrl, {
                            method: "POST",
                            headers: {
                                "Content-Type": "application/json"
                            },
                            body: JSON.stringify(webhookData)
                        }).then(response => {
                            if (!response.ok) {
                                throw new Error(`Webhook request failed with HTTP status code ${response.status} ${response.statusText}`)
                            }
                        }).then(() => {
                            // Update success status.
                            // @ts-ignore - Pointless type error about resultLocal.meetings being undefined, which is already checked above.
                            resultLocal.meetings[index].webhookPostStatus = "successful"
                            chrome.storage.local.set({ meetings: resultLocal.meetings }, function () {
                                resolve("Webhook posted successfully")
                            })
                        }).catch(error => {
                            console.error(error)
                            // Update failure status.
                            // @ts-ignore - Pointless type error about resultLocal.meetings being undefined, which is already checked above.
                            resultLocal.meetings[index].webhookPostStatus = "failed"
                            chrome.storage.local.set({ meetings: resultLocal.meetings }, function () {
                                // Create notification and open webhooks page
                                chrome.notifications.create({
                                    type: "basic",
                                    iconUrl: "icon.png",
                                    title: "Could not post webhook!",
                                    message: "Click to view status and retry. Check console for more details."
                                }, function (notificationId) {
                                    // Handle notification click
                                    chrome.notifications.onClicked.addListener(function (clickedNotificationId) {
                                        if (clickedNotificationId === notificationId) {
                                            chrome.tabs.create({ url: "meetings.html" })
                                        }
                                    })
                                })
                                reject({ errorCode: "011", errorMessage: error })
                            })
                        })
                    }
                    else {
                        reject({ errorCode: "010", errorMessage: "Meeting at specified index not found" })
                    }
                }
                else {
                    reject({ errorCode: "012", errorMessage: "No webhook URL configured" })
                }
            })
        })
    })
}


/**
 * Posts a single payload to the local webhook receiver.
 * @param {{ transcript: string, title: string, date: string }} payload
 * @returns {Promise<any>}
 */
function postToLocalWebhook(payload) {
    return new Promise((resolve, reject) => {
        chrome.storage.sync.get(["localWebhookUrl"], function (resultSyncUntyped) {
            const resultSync = /** @type {ResultSync} */ (resultSyncUntyped)
            const webhookUrl = resultSync.localWebhookUrl || DEFAULT_LOCAL_WEBHOOK_URL

            fetch(webhookUrl, {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify(payload)
            }).then(response => {
                if (!response.ok) {
                    throw new Error(`Local webhook failed: ${response.status} ${response.statusText}`)
                }
                return response.json()
            }).then(data => {
                resolve(data)
            }).catch(error => {
                reject(error)
            })
        })
    })
}

/**
 * Drains pending uploads in FIFO order. Returns the remaining uploads on first failure.
 * @param {PendingUpload[]} uploads
 * @param {number} index
 * @returns {Promise<PendingUpload[]>}
 */
function drainPendingUploads(uploads, index) {
    return new Promise((resolve) => {
        if (index >= uploads.length) {
            resolve([])
            return
        }

        const payload = {
            transcript: uploads[index].transcript,
            title: uploads[index].title,
            date: uploads[index].date
        }

        postToLocalWebhook(payload).then(() => {
            console.log(`Pending upload ${index + 1}/${uploads.length} sent successfully`)
            drainPendingUploads(uploads, index + 1).then(resolve)
        }).catch(error => {
            console.error(`Pending upload ${index + 1}/${uploads.length} failed:`, error)
            resolve(uploads.slice(index))
        })
    })
}

/**
 * Drains any pending uploads, then sends the current meeting transcript to the local webhook.
 * Always resolves (never rejects) — failure is handled internally via pending_uploads + badge.
 * @param {Meeting} meeting
 * @returns {Promise<string>}
 */
function sendToLocalWebhookWithRetry(meeting) {
    return new Promise((resolve) => {
        chrome.storage.local.get(["pending_uploads"], function (resultLocalUntyped) {
            const resultLocal = /** @type {ResultLocal} */ (resultLocalUntyped)
            const pendingUploads = resultLocal.pending_uploads || []

            drainPendingUploads(pendingUploads, 0).then(remaining => {
                const transcript = meeting.markdownExport || generateMarkdownTranscript(meeting)
                const title = meeting.meetingTitle || meeting.title || "Untitled Meeting"
                const date = new Date(meeting.meetingStartTimestamp).toISOString().slice(0, 10)

                const payload = { transcript, title, date }

                postToLocalWebhook(payload).then(() => {
                    // Success — save remaining pending (all drained ones removed), clear lastExport
                    chrome.storage.local.set({ pending_uploads: remaining, lastExport: null }, function () {
                        setBadgeState("saved")
                        console.log("Transcript sent to local webhook successfully")
                        resolve("Local webhook posted successfully")
                    })
                }).catch(error => {
                    // Failure — queue current transcript for retry
                    console.error("Local webhook failed:", error)
                    remaining.push({
                        transcript: payload.transcript,
                        title: payload.title,
                        date: payload.date,
                        failedAt: new Date().toISOString()
                    })
                    chrome.storage.local.set({ pending_uploads: remaining }, function () {
                        setBadgeState("error")
                        console.log("Transcript saved to pending_uploads for retry")
                        resolve("Local webhook failed, transcript queued for retry")
                    })
                })
            })
        })
    })
}

/**
 * Format transcript entries into string
 * @param {TranscriptBlock[] | []} transcript
 */
function getTranscriptString(transcript) {
    let transcriptString = ""
    if (transcript.length > 0) {
        transcript.forEach(transcriptBlock => {
            transcriptString += `${transcriptBlock.personName} (${new Date(transcriptBlock.timestamp).toLocaleString("default", timeFormat).toUpperCase()})\n`
            transcriptString += transcriptBlock.transcriptText
            transcriptString += "\n\n"
        })
        return transcriptString
    }
    return transcriptString
}


/**
 * Format chat messages into string
 * @param {ChatMessage[] | []} chatMessages
 */
function getChatMessagesString(chatMessages) {
    let chatMessagesString = ""
    if (chatMessages.length > 0) {
        chatMessages.forEach(chatMessage => {
            chatMessagesString += `${chatMessage.personName} (${new Date(chatMessage.timestamp).toLocaleString("default", timeFormat).toUpperCase()})\n`
            chatMessagesString += chatMessage.chatMessageText
            chatMessagesString += "\n\n"
        })
    }
    return chatMessagesString
}

function clearTabIdAndApplyUpdate() {
    // Nullify to indicate end of meeting processing
    chrome.storage.local.set({ meetingTabId: null }, function () {
        console.log("Meeting tab id cleared for next meeting")

        // Check if there's a deferred update
        chrome.storage.local.get(["isDeferredUpdatedAvailable"], function (resultLocalUntyped) {
            const resultLocal = /** @type {ResultLocal} */ (resultLocalUntyped)

            if (resultLocal.isDeferredUpdatedAvailable) {
                console.log("Applying deferred update")
                chrome.storage.local.set({ isDeferredUpdatedAvailable: false }, function () {
                    chrome.runtime.reload()
                })
            }
        })
    })
}

/** @throws error codes: 009, 010, 011, 012, 013, 014 */
function recoverLastMeeting() {
    return new Promise((resolve, reject) => {
        chrome.storage.local.get(["meetings", "meetingStartTimestamp"], function (resultLocalUntyped) {
            const resultLocal = /** @type {ResultLocal} */ (resultLocalUntyped)
            // Check if user ever attended a meeting
            if (resultLocal.meetingStartTimestamp) {
                /** @type {Meeting | undefined} */
                let lastSavedMeeting
                if ((resultLocal.meetings) && (resultLocal.meetings.length > 0)) {
                    lastSavedMeeting = resultLocal.meetings[resultLocal.meetings.length - 1]
                }

                // Last meeting was not processed for some reason. Need to recover that data, process and download it.
                if ((!lastSavedMeeting) || (resultLocal.meetingStartTimestamp !== lastSavedMeeting.meetingStartTimestamp)) {
                    processLastMeeting().then(() => {
                        resolve("Recovered last meeting to the best possible extent")
                    }).catch((error) => {
                        // Fails with error codes: 009, 010, 011, 013, 014
                        const parsedError = /** @type {ErrorObject} */ (error)
                        reject({ errorCode: parsedError.errorCode, errorMessage: parsedError.errorMessage })
                    })
                }
                else {
                    resolve("No recovery needed")
                }
            }
            else {
                reject({ errorCode: "013", errorMessage: "No meetings found. May be attend one?" })
            }
        })
    })
}

/**
 * @param {Platform} platform
 */
function requestPlatformPermission(platform) {
    return new Promise((resolve, reject) => {
        const config = PLATFORM_CONFIGS[platform]

        chrome.permissions.request({
            origins: config.matches,
            permissions: ["notifications", "declarativeNetRequestWithHostAccess"]
        }).then((granted) => {
            if (granted) {
                resolve("Permissions granted")
            }
            else {
                reject("Permissions denied")
            }
        }).catch((error) => {
            console.error(error)
            reject(`Could not get permissions for ${platform}`)
        })
    })
}

/**
 * @param {Platform} platform
 */
function getContentScriptStatus(platform) {
    return new Promise((resolve, reject) => {
        const config = PLATFORM_CONFIGS[platform]

        if (!config) {
            reject(`Invalid platform: ${platform}`)
            return
        }

        chrome.scripting
            .getRegisteredContentScripts()
            .then((scripts) => {
                const isRegistered = scripts.some(s => s.id === config.id)

                if (isRegistered) {
                    resolve("Enabled")
                } else {
                    resolve("Disabled")
                }
            })
            .catch((error) => {
                console.error(`Error fetching status for ${platform}:`, error)
                reject(`Could not retrieve status for ${platform}`)
            })
    })
}

/**
 * @param {Platform} platform
 */
function getPermissionStatus(platform) {
    return new Promise((resolve, reject) => {
        const config = PLATFORM_CONFIGS[platform]

        if (!config) {
            reject(`Invalid platform: ${platform}`)
            return
        }

        chrome.permissions.contains({ origins: config.matches }).then((hasPermission) => {
            if (hasPermission) {
                resolve("Enabled")
            }
            else {
                resolve("Disabled")
            }
        })
    })
}

/**
 * @param {Platform} platform
 */
function registerContentScript(platform, showNotification = true) {
    return new Promise((resolve, reject) => {
        const config = PLATFORM_CONFIGS[platform]

        chrome.permissions.contains({ origins: config.matches }).then((hasPermission) => {
            if (hasPermission) {
                chrome.scripting
                    .getRegisteredContentScripts()
                    .then((scripts) => {
                        let isRegistered = scripts.some(s => s.id === config.id)

                        if (isRegistered) {
                            console.log(`${platform} content script already registered`)
                            resolve(`Content script already registered`)
                        } else {
                            chrome.scripting.registerContentScripts([{
                                id: config.id,
                                js: config.js,
                                matches: config.matches,
                                excludeMatches: config.excludeMatches,
                                runAt: "document_end",
                            }])
                                .then(() => {
                                    console.log(`${platform} content script registered successfully.`)

                                    if (showNotification) {
                                        chrome.permissions.contains({
                                            permissions: ["notifications"]
                                        }).then((hasNotifyPermission) => {
                                            if (hasNotifyPermission) {
                                                chrome.notifications.create({
                                                    type: "basic",
                                                    iconUrl: "icon.png",
                                                    title: "Enabled!",
                                                    message: `Refresh any existing meeting pages`
                                                })
                                            }
                                        })
                                    }
                                    resolve(`Content script registered`)
                                })
                                .catch((error) => {
                                    console.error(`${platform} registration failed.`, error)
                                    reject(`Failed to register content script`)
                                })
                        }
                    })
            } else {
                reject(`Insufficient permissions`)
            }
        })
    })
}

function reRegisterContentScripts() {
    chrome.storage.sync.get(["wantGoogleMeet", "wantZoom", "wantTeams"], function (resultSyncUntyped) {
        const resultSync = /** @type {ResultSync} */ (resultSyncUntyped)

        /** @type {Array<{platform: Platform, want: boolean}>} */
        const platforms = [
            { platform: "google_meet", want: resultSync.wantGoogleMeet !== false },
            { platform: "zoom", want: resultSync.wantZoom !== false },
            { platform: "teams", want: resultSync.wantTeams !== false }
        ]

        platforms.forEach(({ platform, want }) => {
            getPermissionStatus(platform).then((status) => {
                if (status === "Enabled" && want) {
                    registerContentScript(platform, false)
                        .catch((error) => {
                            console.log(error)
                        })
                }
            })
        })
    })
}

/**
 * @param {Platform} platform
 */
function deregisterContentScript(platform) {
    return new Promise((resolve, reject) => {
        const config = PLATFORM_CONFIGS[platform]

        chrome.scripting
            .getRegisteredContentScripts()
            .then((scripts) => {
                let isRegistered = scripts.some(s => s.id === config.id)

                if (!isRegistered) {
                    console.log(`${platform} content script not registered`)
                    resolve(`Content script not registered`)
                } else {
                    chrome.scripting.unregisterContentScripts({
                        ids: [config.id]
                    })
                        .then(() => {
                            console.log(`${platform} content script deregistered successfully.`)
                            resolve(`Content script deregistered`)
                        })
                        .catch((error) => {
                            console.error(`${platform} deregistration failed.`, error)
                            reject(`Failed to deregister content script`)
                        })
                }
            })
    })
}

/**
 * Opens the extension popup programmatically.
 */
function openExtensionPopup() {
    return new Promise((resolve, reject) => {
        chrome.action.openPopup()
            .then(() => {
                console.log("Popup opened successfully")
                resolve("Popup opened")
            })
            .catch((error) => {
                console.error("Failed to open popup:", error)
                reject("Failed to open popup")
            })
    })
}