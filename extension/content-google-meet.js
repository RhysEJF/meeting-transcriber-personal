// @ts-check
/// <reference path="../types/chrome.d.ts" />
/// <reference path="../types/index.js" />


//*********** CROSS-EXTENSION CAPTIONS CLAIM **********//
// Meeting Transcriber and sitroom can be installed side by side. They run in separate isolated
// worlds but share one DOM, so an attribute on <html> is an atomic claim: whichever content script
// asks first owns the captions button on this page and the other one only observes. Without this,
// both press the button, the second press switches captions straight back off, the caption panel
// stays empty and the call ends with error 014 and no saved transcript (diagnosed 2026-09-08).
const CAPTIONS_CLAIM_ATTR = "data-captions-toggle-owner"

/**
 * Claim the right to press the captions button, or report that another extension already owns it.
 * @param {string} owner
 * @returns {boolean} true when this extension may press the button
 */
function claimCaptionsToggle(owner) {
  const root = document.documentElement
  const current = root.getAttribute(CAPTIONS_CLAIM_ATTR)
  if (current) {
    return current === owner
  }
  root.setAttribute(CAPTIONS_CLAIM_ATTR, owner)
  return true
}

//*********** GLOBAL VARIABLES **********//
/** @type {ExtensionStatusJSON} */
const extensionStatusJSON_bug = {
  "status": 400,
  "message": `<strong>Meeting Transcriber encountered an error</strong> <br /> Please check the extension and try again.`
}

const reportErrorMessage = "Meeting Transcriber encountered a bug. Please check the extension console for details."
/** @type {MutationObserverInit} */
const mutationConfig = { childList: true, attributes: true, subtree: true, characterData: true }

// Name of the person attending the meeting
let userName = "You"

// Transcript array that holds one or more transcript blocks
/** @type {TranscriptBlock[]} */
let transcript = []

// Buffer variables to dump values, which get pushed to transcript array as transcript blocks, at defined conditions
/**
   * @type {HTMLElement | null}
   */
let transcriptTargetBuffer
let personNameBuffer = "", transcriptTextBuffer = "", timestampBuffer = ""

// Chat messages array that holds one or more chat messages of the meeting
/** @type {ChatMessage[]} */
let chatMessages = []

/** @type {MeetingSoftware} */
const meetingSoftware = "Google Meet"

// Capture meeting start timestamp, stored in ISO format
let meetingStartTimestamp = new Date().toISOString()
let meetingTitle = document.title

// Capture invalid transcript and chatMessages DOM element error for the first time and silence for the rest of the meeting to prevent notification noise
let isTranscriptDomErrorCaptured = false
let isChatMessagesDomErrorCaptured = false

// Capture meeting begin to abort userName capturing interval
let hasMeetingStarted = false

// Capture meeting end to suppress any errors
let hasMeetingEnded = false

// Caption parent observer for detecting caption container removal mid-meeting
/** @type {MutationObserver | null} */
let captionParentObserver = null

/** @type {ExtensionStatusJSON} */
let extensionStatusJSON





// Attempt to recover last meeting, if any. Abort if it takes more than 2 seconds to prevent current meeting getting messed up.
Promise.race([
  recoverLastMeeting(),
  new Promise((_, reject) =>
    setTimeout(() => reject({ errorCode: "016", errorMessage: "Recovery timed out" }), 2000)
  )
]).
  catch((error) => {
    const parsedError = /** @type {ErrorObject} */ (error)
    if ((parsedError.errorCode !== "013") && (parsedError.errorCode !== "014")) {
      console.error(parsedError.errorMessage)
    }
  }).
  finally(() => {
    // Save current meeting data to chrome storage once recovery is complete or is aborted
    overWriteChromeStorage(["meetingSoftware", "meetingStartTimestamp", "meetingTitle", "transcript", "chatMessages"], false)
  })




//*********** MAIN FUNCTIONS **********//
checkExtensionStatus().finally(() => {
  console.log("Extension status " + extensionStatusJSON.status)

  // Enable extension functions only if status is 200
  if (extensionStatusJSON.status === 200) {
    // NON CRITICAL DOM DEPENDENCY. Attempt to get username before meeting starts. Abort interval if valid username is found or if meeting starts and default to "You".
    waitForElement(".awLEm").then(() => {
      // Poll the element until the textContent loads from network or until meeting starts
      const captureUserNameInterval = setInterval(() => {
        if (!hasMeetingStarted) {
          const capturedUserName = document.querySelector(".awLEm")?.textContent
          if (capturedUserName) {
            userName = capturedUserName
            clearInterval(captureUserNameInterval)
          }
        }
        else {
          clearInterval(captureUserNameInterval)
        }
      }, 100)
    })

    // Meet UI post July/Aug 2024
    meetingRoutines(2)
  }
  else {
    // Show downtime message as extension status is 400
    showNotification(extensionStatusJSON)
  }

})


/**
 * @param {number} uiType
 */
function meetingRoutines(uiType) {
  const meetingEndIconData = {
    selector: "",
    text: ""
  }
  const captionsIconData = {
    selector: "",
    text: ""
  }
  // Different selector data for different UI versions
  switch (uiType) {
    case 2:
      meetingEndIconData.selector = ".google-symbols"
      meetingEndIconData.text = "call_end"
      captionsIconData.selector = ".google-symbols"
      captionsIconData.text = "closed_caption_off"
    default:
      break
  }

  // CRITICAL DOM DEPENDENCY. Wait until the meeting end icon appears, used to detect meeting start
  waitForElement(meetingEndIconData.selector, meetingEndIconData.text).then(() => {
    console.log("Meeting started")
    /** @type {ExtensionMessage} */
    const message = {
      type: "new_meeting_started"
    }
    chrome.runtime.sendMessage(message, function () { })
    hasMeetingStarted = true
    // Update meeting startTimestamp
    meetingStartTimestamp = new Date().toISOString()
    overWriteChromeStorage(["meetingStartTimestamp"], false)


    //*********** MEETING START ROUTINES **********//
    updateMeetingTitle()

    // --- Tab close / visibility change recovery ---
    // Flush and save partial transcript if the tab is closing or hidden mid-meeting.
    function emergencySave() {
      if (hasMeetingEnded) return
      // Flush any buffered speaker data
      if ((personNameBuffer !== "") && (transcriptTextBuffer !== "")) {
        pushBufferToTranscript()
      }
      // Write to storage (best-effort — chrome.storage is async but fires before unload completes in practice).
      // Do NOT send download message here: the background script's tabs.onRemoved handler will
      // process the saved data when the tab actually closes. Sending meeting_ended from here
      // would race with onRemoved and risk duplicate processing.
      overWriteChromeStorage(["transcript", "chatMessages"], false)
      console.log("Emergency save triggered — partial transcript saved")
    }

    window.addEventListener("beforeunload", emergencySave)
    document.addEventListener("visibilitychange", function () {
      if (document.visibilityState === "hidden" && hasMeetingStarted && !hasMeetingEnded) {
        emergencySave()
      }
    })

    /** @type {MutationObserver} */
    let transcriptObserver
    /** @type {MutationObserver} */
    let chatMessagesObserver

    // **** REGISTER TRANSCRIPT AND CHAT MESSAGES LISTENERS **** //
    // REGISTER TRANSCRIPT LISTENER
    // Two independent steps (changed 2026-12-01):
    //  1. Try to switch captions on (auto mode only). Failure here is not fatal.
    //  2. Wait for the caption region for the whole call, however captions get switched on
    //     (by us, by another extension, or by the user by hand). Previously this gave up after
    //     10s, so captions turned on manually later in the call were never recorded.
    // CRITICAL DOM DEPENDENCY. Since Nov 2026 Meet has one "Captions and translation" button
    // (icon translate_cc) that opens a menu; captions need "Live captions" clicked in that menu.
    waitForCaptionsToggle(15000)
      .then(() => {
        chrome.storage.sync.get(["operationMode"], function (resultSyncUntyped) {
          const resultSync = /** @type {ResultSync} */ (resultSyncUntyped)
          if (resultSync.operationMode === "manual") {
            console.log("Manual mode selected, leaving transcript off")
          }
          else if (!claimCaptionsToggle("meeting-transcriber")) {
            console.log("Captions button owned by another extension, observing captions only")
          }
          else {
            turnOnCaptions().catch((err) => console.warn("Could not switch captions on automatically:", err))
          }
        })
      })
      .catch(() => console.warn("No captions button found within 15s; waiting for captions to be switched on by hand"))

    // Non-fatal reminder if captions are still off 20s in. Capture starts whenever they come on.
    let captionRegionFound = false
    setTimeout(() => {
      if (captionRegionFound || hasMeetingEnded) return
      console.warn("Captions still off 20s into the call — setting badge warning")
      chrome.runtime.sendMessage({ type: "cc_unavailable" })
      showNotification({ status: 400, message: "<strong>Captions are off</strong> <br /> Turn on Live captions (CC button) and recording starts straight away" })
    }, 20000)

    // Wait up to 4 hours: the region appears whenever captions are switched on.
    waitForElement(`div[role="region"][tabindex="0"]`, undefined, 4 * 60 * 60 * 1000)
      .then((targetNode) => {
        captionRegionFound = true
        // CRITICAL DOM DEPENDENCY. Grab the transcript element. This element is present, irrespective of captions ON/OFF, so this executes independent of operation mode.
        const transcriptTargetNode = targetNode

        if (transcriptTargetNode) {
          // Hide captions from view while keeping MutationObserver active.
          // Using visibility:hidden + position:absolute keeps the element in the DOM
          // so text nodes continue updating and the observer fires normally.
          const captionContainer = transcriptTargetNode.closest('div[role="region"]') || transcriptTargetNode.parentElement
          if (captionContainer) {
            captionContainer.style.cssText += '; opacity: 0 !important; position: absolute !important; pointer-events: none !important; height: 0 !important; overflow: hidden !important;'
          }

          // Hide Meet's caption panel and keep the video full size (2026-12-01).
          try {
            startStageFit(transcriptTargetNode)
          } catch (err) {
            console.warn("Stage fit failed, captions still recording:", err)
          }

          // Create transcript observer instance linked to the callback function. Registered irrespective of operation mode, so that any website transcript can be picked up during the meeting, independent of the operation mode.
          transcriptObserver = new MutationObserver(transcriptMutationCallback)

          // Start observing the transcript element and chat messages element for configured mutations
          transcriptObserver.observe(transcriptTargetNode, mutationConfig)

          // --- Caption disruption detection ---
          // Watch the caption container's parent for removal of the caption region.
          // If captions are disabled mid-meeting (user or Meet), show warning and preserve data.
          const captionParent = transcriptTargetNode.parentElement
          if (captionParent) {
            captionParentObserver = new MutationObserver((mutations) => {
              for (const mutation of mutations) {
                for (const removed of mutation.removedNodes) {
                  if (removed === transcriptTargetNode || (removed instanceof HTMLElement && removed.contains(transcriptTargetNode))) {
                    console.warn("Caption container removed — captions may have been disabled")
                    // Flush buffer to preserve partial transcript
                    if ((personNameBuffer !== "") && (transcriptTextBuffer !== "")) {
                      pushBufferToTranscript()
                    }
                    // Badge warning
                    chrome.runtime.sendMessage({ type: "caption_disrupted" })
                    showNotification({ status: 400, message: "<strong>Captions were disabled</strong> <br /> Partial transcript has been preserved. Re-enable captions to continue." })
                    return
                  }
                }
                // Check if caption container reappeared (re-enabled)
                for (const added of mutation.addedNodes) {
                  if (added instanceof HTMLElement && added.querySelector && added.querySelector(`div[role="region"][tabindex="0"]`)) {
                    console.log("Caption container reappeared — resuming observation")
                    const newTarget = added.querySelector(`div[role="region"][tabindex="0"]`)
                    if (newTarget && transcriptObserver) {
                      transcriptObserver.observe(newTarget, mutationConfig)
                      try { hideCaptionPanel(newTarget) } catch (err) { console.warn(err) }
                      chrome.runtime.sendMessage({ type: "new_meeting_started" })
                      showNotification({ status: 200, message: "<strong>Captions re-enabled</strong> <br /> Transcription resumed" })
                    }
                  }
                }
              }
            })
            captionParentObserver.observe(captionParent, { childList: true, subtree: true })
          }

          // Show confirmation message from extensionStatusJSON, once observation has started, based on operation mode
          chrome.storage.sync.get(["operationMode"], function (resultSyncUntyped) {
            const resultSync = /** @type {ResultSync} */ (resultSyncUntyped)
            if (resultSync.operationMode === "manual") {
              showNotification({ status: 400, message: "<strong>Meeting Transcriber is not running</strong> <br /> Turn on captions using the CC icon, if needed" })
            }
            else {
              showNotification(extensionStatusJSON)
            }
          })
        }
        else {
          throw new Error("Transcript element not found in DOM")
        }
      })
      .catch((err) => {
        console.error(err)
        isTranscriptDomErrorCaptured = true
        // If CC button was not found at all (timeout), show a specific warning
        if (err && err.message && err.message.includes("Timeout")) {
          console.warn("CC button not found or captions unavailable — setting badge warning")
          chrome.runtime.sendMessage({ type: "cc_unavailable" })
          showNotification({ status: 400, message: "<strong>Captions may be unavailable</strong> <br /> Try enabling captions manually using the CC button" })
        } else {
          showNotification(extensionStatusJSON_bug)
        }
        logError("001", err)
      })


    // REGISTER CHAT MESSAGES LISTENER
    // Wait for chat icon to be visible. When user is waiting in meeting lobbing for someone to let them in, the call end icon is visible, but the chat icon is still not visible.
    waitForElement(".google-symbols", "chat")
      .then(() => {
        const chatMessagesButton = selectElements(".google-symbols", "chat")[0]
        // Force open chat messages to make the required DOM to appear. Otherwise, the required chatMessages DOM element is not available.
        chatMessagesButton.click()

        // Allow DOM to be updated. Once updated, next "then" block will be executed.
        return waitForElement(`div[aria-live="polite"].Ge9Kpc`)
          .then(targetNode => ({ targetNode, chatMessagesButton }))
      })
      .then(({ targetNode, chatMessagesButton }) => {
        // Click again to close the chat messages 
        chatMessagesButton.click()
        // CRITICAL DOM DEPENDENCY. Grab the chat messages element. This element is present, irrespective of chat ON/OFF, once it appears for this first time.
        const chatMessagesTargetNode = targetNode

        // Create chat messages observer instance linked to the callback function. Registered irrespective of operation mode.
        if (chatMessagesTargetNode) {
          chatMessagesObserver = new MutationObserver(chatMessagesMutationCallback)
          chatMessagesObserver.observe(chatMessagesTargetNode, mutationConfig)
        }
        else {
          throw new Error("Chat messages element not found in DOM")
        }
      })
      .catch((err) => {
        console.error(err)
        isChatMessagesDomErrorCaptured = true
        showNotification(extensionStatusJSON_bug)

        logError("003", err)
      })

    //*********** MEETING END ROUTINES **********//
    try {
      // CRITICAL DOM DEPENDENCY. Event listener to capture meeting end button click by user
      selectElements(meetingEndIconData.selector, meetingEndIconData.text)[0].parentElement.parentElement.addEventListener("click", () => {
        // To suppress further errors
        hasMeetingEnded = true
        if (transcriptObserver) {
          transcriptObserver.disconnect()
        }
        if (chatMessagesObserver) {
          chatMessagesObserver.disconnect()
        }
        if (captionParentObserver) {
          captionParentObserver.disconnect()
        }

        // Push any data in the buffer variables to the transcript array, but avoid pushing blank ones. Needed to handle one or more speaking when meeting ends.
        if ((personNameBuffer !== "") && (transcriptTextBuffer !== "")) {
          pushBufferToTranscript()
        }
        // Save to chrome storage and send message to download transcript from background script
        overWriteChromeStorage(["transcript", "chatMessages"], true)
      })
    } catch (err) {
      console.error(err)
      showNotification(extensionStatusJSON_bug)

      logError("004", err)
    }
  })
}





//*********** CALLBACK FUNCTIONS **********//
/**
 * @description Callback function to execute when transcription mutations are observed.
 * @param {MutationRecord[]} mutationsList
 */
function transcriptMutationCallback(mutationsList) {
  mutationsList.forEach((mutation) => {
    try {
      if (mutation.type === "characterData") {
        const mutationTargetElement = mutation.target.parentElement
        const transcriptUIBlocks = [...mutationTargetElement?.parentElement?.parentElement?.children || []]
        const isLastButSecondElement = transcriptUIBlocks[transcriptUIBlocks.length - 3] === mutationTargetElement?.parentElement ? true : false

        // Pick up only last second element (the last and last but one are non transcript elements), since Meet mutates previous blocks to make minor corrections. Picking them up leads to repetitive transcript blocks in the result.
        if (isLastButSecondElement) {
          const currentPersonName = mutationTargetElement?.previousSibling?.textContent
          const currentTranscriptText = mutationTargetElement?.textContent

          if (currentPersonName && currentTranscriptText) {
            // Attempt to dim down the current transcript
            [...transcriptUIBlocks[transcriptUIBlocks.length - 3].children].forEach((item) => {
              item.setAttribute("style", "opacity:0.2")
            })

            // Starting fresh in a meeting or resume from no active transcript
            if (transcriptTextBuffer === "") {
              personNameBuffer = currentPersonName
              timestampBuffer = new Date().toISOString()
              transcriptTextBuffer = currentTranscriptText
            }
            // Some prior transcript buffer exists
            else {
              // New person started speaking 
              if (personNameBuffer !== currentPersonName) {
                // Push previous person's transcript as a block
                pushBufferToTranscript()

                // Update buffers for next mutation and store transcript block timestamp
                personNameBuffer = currentPersonName
                timestampBuffer = new Date().toISOString()
                transcriptTextBuffer = currentTranscriptText
              }
              // Same person speaking more
              else {
                // When the same person speaks for more than 30 min (approx), Meet drops very long transcript for current person and starts over, which is detected by current transcript string being significantly smaller than the previous one
                if ((currentTranscriptText.length - transcriptTextBuffer.length) < -250) {
                  // Push the long transcript
                  pushBufferToTranscript()

                  // Store transcript block timestamp for next transcript block of same person
                  timestampBuffer = new Date().toISOString()
                }

                // Update buffers for next mutation
                transcriptTextBuffer = currentTranscriptText
              }
            }
          }
          // No people found in transcript DOM
          else {
            // No transcript yet or the last person stopped speaking(and no one has started speaking next)
            console.log("No active transcript")
            // Push data in the buffer variables to the transcript array, but avoid pushing blank ones.
            if ((personNameBuffer !== "") && (transcriptTextBuffer !== "")) {
              pushBufferToTranscript()
            }
            // Update buffers for the next person in the next mutation
            personNameBuffer = ""
            transcriptTextBuffer = ""
          }
        }
      }

      // Logs to indicate that the extension is working
      if (transcriptTextBuffer.length > 125) {
        console.log(transcriptTextBuffer.slice(0, 50) + "   ...   " + transcriptTextBuffer.slice(-50))
      }
      else {
        console.log(transcriptTextBuffer)
      }
    } catch (err) {
      console.error(err)
      if (!isTranscriptDomErrorCaptured && !hasMeetingEnded) {
        console.log(reportErrorMessage)
        showNotification(extensionStatusJSON_bug)

        logError("005", err)
      }
      isTranscriptDomErrorCaptured = true
    }
  })
}

/**
 * @description Callback function to execute when chat messages mutations are observed.
 * @param {MutationRecord[]} mutationsList
 */
function chatMessagesMutationCallback(mutationsList) {
  mutationsList.forEach(() => {
    try {
      // CRITICAL DOM DEPENDENCY
      const chatMessagesElement = document.querySelector(`div[aria-live="polite"].Ge9Kpc`)
      // Attempt to parse messages only if at least one message exists
      if (chatMessagesElement && chatMessagesElement.children.length > 0) {
        // CRITICAL DOM DEPENDENCY. Get the last message that was sent/received.
        const chatMessageElement = chatMessagesElement.lastChild?.firstChild?.firstChild?.lastChild
        // CRITICAL DOM DEPENDENCY
        const personAndTimestampElement = chatMessageElement?.firstChild
        const personName = personAndTimestampElement?.childNodes.length === 1 ? userName : personAndTimestampElement?.firstChild?.textContent
        const timestamp = new Date().toISOString()
        // CRITICAL DOM DEPENDENCY
        const chatMessageText = chatMessageElement?.lastChild?.lastChild?.firstChild?.firstChild?.firstChild?.textContent

        if (personName && chatMessageText) {
          /**@type {ChatMessage} */
          const chatMessageBlock = {
            "personName": personName,
            "timestamp": timestamp,
            "chatMessageText": chatMessageText
          }

          // Lot of mutations fire for each message, pick them only once
          pushUniqueChatBlock(chatMessageBlock)
        }
      }
    }
    catch (err) {
      console.error(err)
      if (!isChatMessagesDomErrorCaptured && !hasMeetingEnded) {
        console.log(reportErrorMessage)
        showNotification(extensionStatusJSON_bug)

        logError("006", err)
      }
      isChatMessagesDomErrorCaptured = true
    }
  })
}










//*********** HELPER FUNCTIONS **********//
/**
 * @description Pushes data in the buffer to transcript array as a transcript block
 */
function pushBufferToTranscript() {
  transcript.push({
    "personName": personNameBuffer === "You" ? userName : personNameBuffer,
    "timestamp": timestampBuffer,
    "transcriptText": transcriptTextBuffer
  })
  overWriteChromeStorage(["transcript"], false)
}

/**
 * @description Pushes object to array only if it doesn't already exist.
 * @param {ChatMessage} chatBlock
 */
function pushUniqueChatBlock(chatBlock) {
  const isExisting = chatMessages.some(item =>
    (item.personName === chatBlock.personName) &&
    (item.chatMessageText === chatBlock.chatMessageText)
  )
  if (!isExisting) {
    console.log(chatBlock)
    chatMessages.push(chatBlock)
    overWriteChromeStorage(["chatMessages"], false)
  }
}

/**
 * @description Saves specified variables to chrome storage. Optionally, can send message to background script to download, post saving.
 * @param {Array<"meetingSoftware"  | "meetingTitle" | "meetingStartTimestamp" | "transcript" | "chatMessages">} keys
 * @param {boolean} sendDownloadMessage
 */
function overWriteChromeStorage(keys, sendDownloadMessage) {
  const objectToSave = {}
  // Hard coded list of keys that are accepted
  if (keys.includes("meetingSoftware")) {
    objectToSave.meetingSoftware = meetingSoftware
  }
  if (keys.includes("meetingTitle")) {
    objectToSave.meetingTitle = meetingTitle
  }
  if (keys.includes("meetingStartTimestamp")) {
    objectToSave.meetingStartTimestamp = meetingStartTimestamp
  }
  if (keys.includes("transcript")) {
    objectToSave.transcript = transcript
  }
  if (keys.includes("chatMessages")) {
    objectToSave.chatMessages = chatMessages
  }

  chrome.storage.local.set(objectToSave, function () {
    // Helps people know that the extension is working smoothly in the background
    pulseStatus()
    if (sendDownloadMessage) {
      /** @type {ExtensionMessage} */
      const message = {
        type: "meeting_ended"
      }
      chrome.runtime.sendMessage(message, (responseUntyped) => {
        const response = /** @type {ExtensionResponse} */ (responseUntyped)
        if ((!response.success) && (typeof response.message === 'object') && (response.message?.errorCode === "010")) {
          console.error(response.message.errorMessage)
        }
      })
    }
  })
}

/**
 * @description Provides a visual cue to indicate the extension is actively working.
 */
function pulseStatus() {
  const statusActivityCSS = `position: fixed;
    top: 0px;
    width: 100%;
    height: 4px;
    z-index: 100;
    transition: background-color 0.3s ease-in
  `

  /** @type {HTMLDivElement | null}*/
  let activityStatus = document.querySelector(`#meeting-transcriber-status`)
  if (!activityStatus) {
    let html = document.querySelector("html")
    activityStatus = document.createElement("div")
    activityStatus.setAttribute("id", "meeting-transcriber-status")
    activityStatus.style.cssText = `background-color: #2A9ACA; ${statusActivityCSS}`
    html?.appendChild(activityStatus)
  }
  else {
    activityStatus.style.cssText = `background-color: #2A9ACA; ${statusActivityCSS}`
  }

  setTimeout(() => {
    activityStatus.style.cssText = `background-color: transparent; ${statusActivityCSS}`
  }, 3000)
}


/**
 * @description Grabs updated meeting title, if available
 */
function updateMeetingTitle() {
  waitForElement(".u6vdEc").then((element) => {
    const meetingTitleElement = /** @type {HTMLDivElement} */ (element)
    meetingTitleElement?.setAttribute("contenteditable", "true")
    meetingTitleElement.title = "Edit meeting title for Meeting Transcriber"
    meetingTitleElement.style.cssText = `text-decoration: underline white; text-underline-offset: 4px;`

    meetingTitleElement?.addEventListener("input", handleMeetingTitleElementChange)

    // Pick up meeting name after a delay, since Google meet updates meeting name after a delay
    setTimeout(() => {
      handleMeetingTitleElementChange()
      if (location.pathname === `/${meetingTitleElement.innerText}`) {
        showNotification({ status: 200, message: "<b>Give this meeting a title?</b><br/>Edit the underlined text in the bottom left corner" })
      }
    }, 7000)

    function handleMeetingTitleElementChange() {
      meetingTitle = meetingTitleElement.innerText
      overWriteChromeStorage(["meetingTitle"], false)
    }
  })
}

/**
 * @description Finds Meet's captions toggle in either UI. Returns the element to click and whether
 * captions are already on, or null when no toggle is on the page yet.
 * @returns {{ button: HTMLElement, isOn: boolean } | null}
 */
function findCaptionsToggle() {
  // Nov 2026 UI: "Captions and translation" button, icon translate_cc, state in aria-pressed.
  // Anchored label match so "Open caption settings" and "Jump to most recent captions" never match.
  const newButton = /** @type {HTMLElement | undefined} */ (Array.from(document.querySelectorAll("button[aria-pressed]")).find((b) =>
    /^captions\b/i.test(b.getAttribute("aria-label") || "") ||
    Array.from(b.querySelectorAll(".google-symbols")).some((i) => i.textContent.trim() === "translate_cc")
  ))
  if (newButton) {
    return { button: newButton, isOn: newButton.getAttribute("aria-pressed") === "true" }
  }
  // Older UI: the icon text itself says whether captions are off.
  const offIcon = /** @type {HTMLElement | undefined} */ (selectElements(".google-symbols", /^closed_caption_off$/)[0])
  if (offIcon) {
    return { button: offIcon, isOn: false }
  }
  const onIcon = /** @type {HTMLElement | undefined} */ (selectElements(".google-symbols", /^closed_caption$/)[0])
  if (onIcon) {
    return { button: onIcon, isOn: true }
  }
  return null
}

/**
 * @description Makes Meet's whole caption panel (text, language picker, font/colour/settings row)
 * invisible and unclickable. It stays in the DOM, so caption text keeps updating for the observer.
 * @param {Element} region the caption region
 */
function hideCaptionPanel(region) {
  // .fJsklc is the absolutely positioned panel above the call controls (Nov 2026). Fallback: walk up
  // to the first ancestor that is positioned against the bottom of the window.
  let panel = region.closest(".fJsklc")
  if (!panel) {
    let el = region.parentElement
    for (let i = 0; el && i < 8; i++, el = el.parentElement) {
      const cs = getComputedStyle(el)
      if (cs.position === "absolute" && cs.bottom !== "auto") { panel = el; break }
    }
  }
  const target = /** @type {HTMLElement} */ (panel || region)
  target.style.setProperty("opacity", "0", "important")
  target.style.setProperty("pointer-events", "none", "important")
}

/**
 * @description With captions on, Meet shrinks the video to leave room for the caption panel, and it
 * does so in its own layout code, so hiding the panel does not give the space back. This scales the
 * video stage back up to fill the window (visual only: Meet's layout is untouched, clicks still map
 * correctly). Re-fits when Meet re-lays out or the window resizes, and leaves room for an open side
 * panel (chat, people). Tested by hand on a solo call 2026-12-01.
 * @param {Element} region the caption region
 */
function startStageFit(region) {
  hideCaptionPanel(region)
  const stage = /** @type {HTMLElement | null} */ (document.querySelector('main[jscontroller="izfDQc"]') || document.querySelector("main"))
  if (!stage) {
    console.warn("Stage fit: no <main> stage found")
    return
  }
  const TOP = 64
  const BOTTOM = 96 // call controls
  const SIDE = 16
  let lastWritten = ""

  // Left edge of an open side panel (chat, people, activities) on the right, if any.
  const sidePanelLeft = () => {
    let left = window.innerWidth
    for (const el of Array.from(document.querySelectorAll('aside,[role="complementary"],[role="dialog"]'))) {
      const r = el.getBoundingClientRect()
      if (r.width > 200 && r.height > 300 && r.left > window.innerWidth / 2 && r.left < left) left = r.left
    }
    return left
  }

  const fit = () => {
    stage.style.removeProperty("transform")
    const rects = Array.from(stage.querySelectorAll("[data-participant-id],video"))
      .map((e) => e.getBoundingClientRect())
      .filter((r) => r.width > 40 && r.height > 40)
    if (!rects.length) rects.push(stage.getBoundingClientRect())
    const L = Math.min(...rects.map((r) => r.left))
    const T = Math.min(...rects.map((r) => r.top))
    const w = Math.max(...rects.map((r) => r.right)) - L
    const h = Math.max(...rects.map((r) => r.bottom)) - T
    const availW = sidePanelLeft() - SIDE - SIDE
    const availH = window.innerHeight - TOP - BOTTOM
    const scale = Math.min(availW / w, availH / h)
    if (scale > 1.02 && isFinite(scale)) {
      const sr = stage.getBoundingClientRect()
      const tx = SIDE + (availW - w * scale) / 2 - (sr.left + (L - sr.left) * scale)
      const ty = TOP + (availH - h * scale) / 2 - (sr.top + (T - sr.top) * scale)
      stage.style.setProperty("transform-origin", "0 0", "important")
      stage.style.setProperty("transform", `translate(${tx}px, ${ty}px) scale(${scale})`, "important")
    }
    lastWritten = stage.getAttribute("style") || ""
  }

  let timer = 0
  const later = () => { clearTimeout(timer); timer = setTimeout(fit, 150) }
  new MutationObserver((records) => {
    // Ignore the style change fit() itself just made, or it would re-fit forever.
    const onlySelf = records.every((r) => r.target === stage && r.attributeName === "style") &&
      (stage.getAttribute("style") || "") === lastWritten
    if (!onlySelf) later()
    // Watch only the stage's inline styles: Meet re-lays out tiles (joins, leaves, side panel) by
    // rewriting them. Watching the whole page would also fire on every caption word.
  }).observe(stage, { attributes: true, subtree: true, attributeFilter: ["style"] })
  window.addEventListener("resize", later)
  fit()
  console.log("Stage fit on: caption panel hidden, video scaled to fill the window")
}

/**
 * @description Finds the "Live captions" item in the menu Meet's captions button opens (Nov 2026 UI).
 * @returns {{ item: HTMLElement, selected: boolean } | null}
 */
function findLiveCaptionsItem() {
  // Read from the live Meet page on 2026-12-01: the dialog's captions item is a <button> labelled
  // "Turn on captions" (text "closed_caption_off | Turn on captions") when off, and
  // "Turn off live captions" (text "check | Live captions") when on.
  for (const b of Array.from(document.querySelectorAll("button[aria-label]"))) {
    const aria = b.getAttribute("aria-label") || ""
    if (/^turn on (live )?captions$/i.test(aria)) return { item: /** @type {HTMLElement} */ (b), selected: false }
    if (/^turn off (live )?captions$/i.test(aria)) return { item: /** @type {HTMLElement} */ (b), selected: true }
  }
  // Fallback on visible text, ignoring the icon ligature on the first line.
  const candidates = document.querySelectorAll('[role="menuitemradio"],[role="menuitemcheckbox"],[role="menuitem"],[role="option"],[role="radio"],[role="switch"],button,li')
  for (const el of Array.from(candidates)) {
    const text = (/** @type {HTMLElement} */ (el).innerText || "").trim()
    // Icons are ligature text on their own line ("check", "closed_caption_off"); the label is last.
    const label = (text.split("\n").pop() || "").replace(/^(check|done|✓|✔)\s*/i, "").trim()
    if (label !== "Live captions" && label !== "Turn on captions") continue
    // Trust the ARIA state when Meet sets one; fall back to a visible tick only when it does not.
    const stateAttrs = ["aria-checked", "aria-selected", "aria-pressed"].filter((a) => el.hasAttribute(a))
    const selected = stateAttrs.length
      ? stateAttrs.some((a) => el.getAttribute(a) === "true")
      : /^(check|done|✓|✔)\b/i.test(text)
    return { item: /** @type {HTMLElement} */ (el), selected }
  }
  return null
}

/**
 * @description Switches captions on in either UI. Old UI: one click. Nov 2026 UI: click the captions
 * button, then "Live captions" in the menu it opens, then close the menu. Never clicks anything that
 * is already on, so it cannot switch captions off.
 */
async function turnOnCaptions() {
  const regionSelector = `div[role="region"][tabindex="0"]`
  if (document.querySelector(regionSelector)) {
    console.log("Captions are already on, nothing to press")
    return
  }
  const toggle = findCaptionsToggle()
  if (!toggle) throw new Error("captions button not found")
  if (!toggle.isOn) {
    toggle.button.click()
  }
  // Old UI: the click alone turns captions on. New UI: a menu opens. Wait up to 3s for either.
  const deadline = Date.now() + 3000
  while (Date.now() < deadline) {
    if (document.querySelector(regionSelector)) {
      console.log("Captions switched on")
      return
    }
    const live = findLiveCaptionsItem()
    if (live) {
      if (!live.selected) {
        live.item.click()
        console.log("Clicked Live captions in the captions menu")
      }
      // Close the menu so it does not sit over the call controls.
      await new Promise((resolve) => setTimeout(resolve, 400))
      if (findLiveCaptionsItem()) {
        const target = document.activeElement || document.body
        target.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", code: "Escape", keyCode: 27, bubbles: true }))
      }
      return
    }
    await new Promise((resolve) => setTimeout(resolve, 100))
  }
  throw new Error("captions did not come on and no Live captions menu item appeared within 3s")
}

/**
 * @description Waits until a captions toggle is on the page, in either UI.
 * @param {number} timeoutMs
 */
async function waitForCaptionsToggle(timeoutMs) {
  const deadline = Date.now() + timeoutMs
  while (!findCaptionsToggle()) {
    if (Date.now() > deadline) {
      throw new Error("Timeout waiting for the captions button (translate_cc or closed_caption_off)")
    }
    await new Promise((resolve) => requestAnimationFrame(resolve))
  }
}

/**
 * @description Returns all elements of the specified selector type and specified textContent. Return array contains the actual element as well as all the parents.
 * @param {string} selector
 * @param {string | RegExp} text
 */
function selectElements(selector, text) {
  var elements = document.querySelectorAll(selector)
  return Array.prototype.filter.call(elements, function (element) {
    return RegExp(text).test(element.textContent)
  })
}

/**
 * @description Efficiently waits until the element of the specified selector and textContent appears in the DOM. Polls only on animation frame change.
 * @param {string} selector
 * @param {string | RegExp} [text]
 * @param {number} [timeoutMs] - Optional timeout in milliseconds. Rejects if element not found within this time.
 */
async function waitForElement(selector, text, timeoutMs) {
  const deadline = timeoutMs ? Date.now() + timeoutMs : null
  if (text) {
    while (!Array.from(document.querySelectorAll(selector)).find(element => element.textContent === text)) {
      if (deadline && Date.now() > deadline) {
        throw new Error(`Timeout waiting for element ${selector} with text "${text}"`)
      }
      await new Promise((resolve) => requestAnimationFrame(resolve))
    }
  }
  else {
    while (!document.querySelector(selector)) {
      if (deadline && Date.now() > deadline) {
        throw new Error(`Timeout waiting for element ${selector}`)
      }
      await new Promise((resolve) => requestAnimationFrame(resolve))
    }
  }
  return document.querySelector(selector)
}

/**
 * @description Shows a responsive notification of specified type and message
 * @param {ExtensionStatusJSON} extensionStatusJSON
 */
function showNotification(extensionStatusJSON) {
  // Banner CSS
  let html = document.querySelector("html")
  let obj = document.createElement("div")
  let logo = document.createElement("img")
  let text = document.createElement("p")

  logo.setAttribute(
    "src",
    chrome.runtime.getURL("icons/icon-128.png")
  )
  logo.setAttribute("height", "32px")
  logo.setAttribute("width", "32px")
  logo.style.cssText = "border-radius: 4px"

  // Remove banner after 5s
  setTimeout(() => {
    obj.style.display = "none"
  }, 5000)

  if (extensionStatusJSON.status === 200) {
    obj.style.cssText = `color: #2A9ACA; ${commonCSS}`
    text.innerHTML = extensionStatusJSON.message
  }
  else {
    obj.style.cssText = `color: orange; ${commonCSS}`
    text.innerHTML = extensionStatusJSON.message
  }

  obj.prepend(text)
  obj.prepend(logo)
  if (html)
    html.append(obj)
}

// CSS for notification
const commonCSS = `background: rgb(255 255 255 / 100%); 
    backdrop-filter: blur(16px); 
    position: fixed;
    top: 5%; 
    left: 0; 
    right: 0; 
    margin-left: auto; 
    margin-right: auto;
    max-width: 780px;  
    z-index: 1000; 
    padding: 0rem 1rem;
    border-radius: 8px; 
    display: flex; 
    justify-content: center; 
    align-items: center; 
    gap: 16px;  
    font-size: 1rem; 
    line-height: 1.5; 
    font-family: "Google Sans",Roboto,Arial,sans-serif; 
    box-shadow: rgba(0, 0, 0, 0.16) 0px 10px 36px 0px, rgba(0, 0, 0, 0.06) 0px 0px 0px 1px;`


/**
 * @description Logs anonymous errors to a Google sheet for swift debugging
 * @param {string} code
 * @param {any} err
 */
function logError(code, err) {
  console.error(`[Meeting Transcriber] Error ${code}:`, err)
}

/**
 * @description Checks if the installed extension version meets the minimum required version.
 * @param {string} oldVer
 * @param {string} newVer
 */
function meetsMinVersion(oldVer, newVer) {
  const oldParts = oldVer.split('.')
  const newParts = newVer.split('.')
  for (var i = 0; i < newParts.length; i++) {
    const a = ~~newParts[i] // parse int
    const b = ~~oldParts[i] // parse int
    if (a > b) return false
    if (a < b) return true
  }
  return true
}

/**
 * @description Fetches extension status from GitHub and saves to chrome storage. Defaults to 200, if remote server is unavailable.
 */
function checkExtensionStatus() {
  return new Promise((resolve) => {
    // Always report as running — no remote status check for this private fork
    extensionStatusJSON = { status: 200, message: "<strong>Meeting Transcriber is running</strong> <br /> Do not turn off captions" }
    console.log("Extension status set to running")
    resolve("Extension status set to running")
  })
}

/**
 * @description Attempts to recover last meeting to the best possible extent.
 */
function recoverLastMeeting() {
  return new Promise((resolve, reject) => {
    /** @type {ExtensionMessage} */
    const message = {
      type: "recover_last_meeting",
    }
    chrome.runtime.sendMessage(message, function (responseUntyped) {
      const response = /** @type {ExtensionResponse} */ (responseUntyped)
      if (response.success) {
        resolve("Last meeting recovered successfully or recovery not needed")
      }
      else {
        reject(response.message)
      }
    })
  })
}




// CURRENT GOOGLE MEET TRANSCRIPT DOM. TO BE UPDATED.

{/* <div class="a4cQT kV7vwc eO2Zfd" jscontroller="D1tHje" jsaction="bz0DVc:HWTqGc;E18dRb:lUFH9b;QBUr8:lUFH9b;stc2ve:oh3Xke" style="">
  // CAPTION LANGUAGE SETTINGS. MAY OR MAY NOT HAVE CHILDREN
  <div class="NmXUuc  P9KVBf" jscontroller="rRafu" jsaction="F41Sec:tsH52e;OmFrlf:xfAI6e(zHUIdd)"></div>
  <div class="DtJ7e">
    <span class="frX3lc-vlkzWd  P9KVBf"></span>
    <div jsname="dsyhDe" class="iOzk7 uYs2ee " style="">
      //PERSON 1
      <div class="nMcdL bj4p3b" style="">
        <div class="adE6rb M6cG9d">
          <img alt="" class="Z6byG r6DyN" src="https://lh3.googleusercontent.com/a/some-url" data-iml="63197.699999999255">
            <div class="KcIKyf jxFHg">Person 1</div>
        </div>
        <div jsname="YSxPC" class="bYevke wY1pdd" style="height: 27.5443px;">
          <div jsname="tgaKEf" class="bh44bd VbkSUe">
            Some transcript text.
            Some more text.</div>
        </div>
      </div>
      //PERSON 2
      <div class="nMcdL bj4p3b" style="">
        <div class="adE6rb M6cG9d">
          <img alt="" class="Z6byG r6DyN" src="https://lh3.googleusercontent.com/a/some-url" data-iml="63197.699999999255">
            <div class="KcIKyf jxFHg">Person 2</div>
        </div>
        <div jsname="YSxPC" class="bYevke wY1pdd" style="height: 27.5443px;">
          <div jsname="tgaKEf" class="bh44bd VbkSUe">
            Some transcript text.
            Some more text.</div>
        </div>
      </div>
    </div>
    <div jsname="APQunf" class="iOzk7 uYs2ee" style="display: none;">
    </div>
  </div>
  <div jscontroller="mdnBv" jsaction="stc2ve:MO88xb;QBUr8:KNou4c">
  </div>
</div> */}

// CURRENT GOOGLE MEET CHAT MESSAGES DOM
{/* <div jsname="xySENc" aria-live="polite" jscontroller="Mzzivb" jsaction="nulN2d:XL2g4b;vrPT5c:XL2g4b;k9UrDc:ClCcUe"
  class="Ge9Kpc z38b6">
  <div class="Ss4fHf" jsname="Ypafjf" tabindex="-1" jscontroller="LQRnv"
    jsaction="JIbuQc:sCzVOd(aUCive),T4Iwcd(g21v4c),yyLnsd(iJEnyb),yFT8A(RNMM1e),Cg1Rgf(EZbOH)" style="order: 0;">
    <div class="QTyiie">
      <div class="poVWob">You</div>
      <div jsname="biJjHb" class="MuzmKe">17:00</div>
    </div>
    <div class="beTDc">
      <div class="er6Kjc chmVPb">
        <div class="ptNLrf">
          <div jsname="dTKtvb">
            <div jscontroller="RrV5Ic" jsaction="rcuQ6b:XZyPzc" data-is-tv="false">Hello</div>
          </div>
          <div class="pZBsfc">Hover over a message to pin it<i class="google-material-icons VfPpkd-kBDsod WRc1Nb"
              aria-hidden="true">keep</i></div>
          <div class="MMfG3b"><span tooltip-id="ucc-17"></span><span data-is-tooltip-wrapper="true"><button
                class="VfPpkd-Bz112c-LgbsSe yHy1rc eT1oJ tWDL4c Brnbv pFZkBd" jscontroller="soHxf"
                jsaction="click:cOuCgd; mousedown:UX7yZ; mouseup:lbsD7e; mouseenter:tfO1Yc; mouseleave:JywGue; touchstart:p6p2H; touchmove:FwuNnf; touchend:yfqBxc; touchcancel:JMtRjd; focus:AHmuwe; blur:O22p3e; contextmenu:mg9Pef;mlnRJb:fLiPzd"
                jsname="iJEnyb" data-disable-idom="true" aria-label="Pin message" data-tooltip-enabled="true"
                data-tooltip-id="ucc-17" data-tooltip-x-position="3" data-tooltip-y-position="2" role="button"
                data-message-id="1714476309237">
                <div jsname="s3Eaab" class="VfPpkd-Bz112c-Jh9lGc"></div>
                <div class="VfPpkd-Bz112c-J1Ukfc-LhBDec"></div><i class="google-material-icons VfPpkd-kBDsod VjEpdd"
                  aria-hidden="true">keep</i>
              </button>
              <div class="EY8ABd-OWXEXe-TAWMXe" role="tooltip" aria-hidden="true" id="ucc-17">Pin message</div>
            </span></div>
        </div>
      </div>
    </div>
  </div>
</div> */}