// @ts-check
/// <reference path="../types/chrome.d.ts" />
/// <reference path="../types/index.js" />

let isTeamsInjected = false

setInterval(() => {
  // Meeting lobby
  const isJoinButtonFound = document.querySelector("#prejoin-join-button")

  // On the meeting lobby and main teams function is not running, inject it
  // This won't cause multiple main teams injections into the current meeting because when the previous meeting ends, all UI elements are gone, destroying the corresponding event listeners
  if (isJoinButtonFound && !isTeamsInjected) {
    teams()
    isTeamsInjected = true
  }
  // Reset flag for next meeting lobby visit
  if (!isJoinButtonFound) {
    isTeamsInjected = false
  }
}, 2000)

function teams() {
  //*********** GLOBAL VARIABLES **********//
  /** @type {ExtensionStatusJSON} */
  const extensionStatusJSON_bug = {
    "status": 400,
    "message": `<strong>Meeting Transcriber encountered an error</strong> <br /> Please check the extension and try again.`
  }

  const reportErrorMessage = "Meeting Transcriber encountered a bug. Please check the extension console for details."
  /** @type {MutationObserverInit} */
  const mutationConfig = { childList: true, attributes: true, subtree: true, characterData: true }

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
  const meetingSoftware = "Teams"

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

      meetingRoutines()
    }
    else {
      // Show downtime message as extension status is 400
      showNotification(extensionStatusJSON)
    }
  })



  function meetingRoutines() {
    // CRITICAL DOM DEPENDENCY. Wait until the meeting end icon appears, used to detect meeting start
    waitForElement("#hangup-button").then(() => {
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
        if ((personNameBuffer !== "") && (transcriptTextBuffer !== "")) {
          pushBufferToTranscript()
        }
        // Best-effort write to storage. Do NOT send download message here — background's
        // tabs.onRemoved handler will process the saved data when the tab actually closes.
        overWriteChromeStorage(["transcript", "chatMessages"], false)
        console.log("Emergency save triggered — partial transcript saved")
      }

      window.addEventListener("beforeunload", emergencySave)
      document.addEventListener("visibilitychange", function () {
        if (document.visibilityState === "hidden" && hasMeetingStarted && !hasMeetingEnded) {
          emergencySave()
        }
      })

      // Fire captions shortcut based on operation mode. Async operation.
      chrome.storage.sync.get(["operationMode"], function (resultSyncUntyped) {
        const resultSync = /** @type {ResultSync} */ (resultSyncUntyped)
        if (resultSync.operationMode === "manual") {
          console.log("Manual mode selected, leaving transcript off")
          showNotification({ status: 400, message: "<strong>Meeting Transcriber is not running</strong> <br /> Turn on captions, if needed (More > Language > Captions)" })
        }
        else {
          // Allow keyboard event listener to be ready
          setTimeout(() => {
            dispatchLiveCaptionsShortcut()
            // Show message to enable because keyboard shortcut does not work in guest meetings
            showNotification(extensionStatusJSON)
          }, 2000)
        }
      })

      waitForElement(`.f419p8h`).then((element) => {
        // Reduce the height from 43% to 20%
        element?.setAttribute("style", "height:20%")
      })

      // **** REGISTER TRANSCRIPT LISTENER **** //
      /** @type {MutationObserver} */
      let transcriptObserver
      // Wait for transcript node to be visible
      waitForElement(`[data-tid="closed-caption-v2-virtual-list-content"]`).then((element) => {
        console.log("Found captions container")
        // CRITICAL DOM DEPENDENCY. Grab the transcript element.
        const transcriptTargetNode = element

        if (transcriptTargetNode) {
          // Hide captions from view while keeping MutationObserver active.
          // Using visibility:hidden + position:absolute keeps the element in the DOM
          // so text nodes continue updating and the observer fires normally.
          /** @type {HTMLElement} */ (transcriptTargetNode).style.cssText += '; opacity: 0 !important; position: absolute !important; pointer-events: none !important; height: 0 !important; overflow: hidden !important;'

          console.log(`Registering mutation observer on [data-tid="closed-caption-v2-virtual-list-content"]`)

          // Create transcript observer instance linked to the callback function. Registered irrespective of operation mode, so that any visible transcript can be picked up during the meeting, independent of the operation mode.
          transcriptObserver = new MutationObserver(transcriptMutationCallback)

          // Start observing the transcript element and chat messages element for configured mutations
          transcriptObserver.observe(transcriptTargetNode, mutationConfig)

          // --- Caption disruption detection ---
          // Watch the caption container's parent for removal of the caption region.
          // If captions are disabled mid-meeting, show warning and preserve data.
          const captionParent = transcriptTargetNode.parentElement
          if (captionParent) {
            captionParentObserver = new MutationObserver((mutations) => {
              for (const mutation of mutations) {
                for (const removed of mutation.removedNodes) {
                  if (removed === transcriptTargetNode || (removed instanceof HTMLElement && removed.contains && removed.contains(transcriptTargetNode))) {
                    console.warn("Caption container removed — captions may have been disabled")
                    if ((personNameBuffer !== "") && (transcriptTextBuffer !== "")) {
                      pushBufferToTranscript()
                    }
                    chrome.runtime.sendMessage({ type: "caption_disrupted" })
                    showNotification({ status: 400, message: "<strong>Captions were disabled</strong> <br /> Partial transcript has been preserved. Re-enable captions to continue." })
                    return
                  }
                }
              }
            })
            captionParentObserver.observe(captionParent, { childList: true, subtree: true })
          }
        }
        else {
          throw new Error("Transcript element not found in DOM")
        }
      })
        .catch((err) => {
          console.error(err)
          isTranscriptDomErrorCaptured = true
          showNotification(extensionStatusJSON_bug)

          logError("001", err)
        })


      //*********** MEETING END ROUTINES **********//
      waitForElement(`#hangup-button`).then(() => {
        // For some reason, capturing the reference to #hangup-button immediately is not working. Need to wait for a moment.
        setTimeout(() => {
          // CRITICAL DOM DEPENDENCY. Event listener to capture meeting end button click by user
          let endCallElement = document.querySelector("#hangup-button")
          if (endCallElement?.nextElementSibling?.tagName === "BUTTON") {
            endCallElement = /** @type {Element} */ (endCallElement?.parentElement)
          }
          endCallElement?.addEventListener("click", meetingEndRoutines)

          function meetingEndRoutines() {
            endCallElement?.removeEventListener("click", meetingEndRoutines)
            console.log("Meeting ended")
            // To suppress further errors
            hasMeetingEnded = true
            if (transcriptObserver) {
              transcriptObserver.disconnect()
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
          }
        }, 1000)
      })
    })
  }





  //*********** CALLBACK FUNCTIONS **********//
  /**
   * @description Callback function to execute when transcription mutations are observed.
   * @param {MutationRecord[]} mutationsList
   */
  function transcriptMutationCallback(mutationsList) {
    mutationsList.forEach(async (mutation) => {
      try {
        // const transcriptTargetNode = document.querySelector(`[data-tid="closed-caption-v2-virtual-list-content"]`)
        if (mutation.type === "characterData") {
          const mutationTarget = mutation.target.parentElement

          const currentPersonName = mutationTarget?.parentElement?.previousSibling?.textContent
          const currentTranscriptText = mutationTarget?.textContent

          if (currentPersonName && currentTranscriptText) {
            // Starting fresh in a meeting
            if (!transcriptTargetBuffer) {
              transcriptTargetBuffer = mutation.target.parentElement
              personNameBuffer = currentPersonName
              timestampBuffer = new Date().toISOString()
              transcriptTextBuffer = currentTranscriptText
            }
            // Some prior transcript buffer exists
            else {
              // New transcript UI block
              if (transcriptTargetBuffer !== mutation.target.parentElement) {
                // Push previous transcript block
                pushBufferToTranscript()

                // Update buffers for next mutation and store transcript block timestamp
                transcriptTargetBuffer = mutation.target.parentElement
                personNameBuffer = currentPersonName
                timestampBuffer = new Date().toISOString()
                transcriptTextBuffer = currentTranscriptText
              }
              // Same transcript UI block being appended
              else {
                // Update buffer for next mutation
                transcriptTextBuffer = currentTranscriptText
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
        }
      }
      catch (err) {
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









  //*********** HELPER FUNCTIONS **********//

  /**
    * @description Pushes data in the buffer to transcript array as a transcript block
    */
  function pushBufferToTranscript() {
    transcript.push({
      "personName": personNameBuffer,
      "timestamp": timestampBuffer,
      "transcriptText": transcriptTextBuffer
    })

    overWriteChromeStorage(["transcript"], false)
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
    setTimeout(() => {
      // NON CRITICAL DOM DEPENDENCY
      meetingTitle = document.title
      overWriteChromeStorage(["meetingTitle"], false)
    }, 5000)
  }

  /**
   * @description Efficiently waits until the element of the specified selector and textContent appears in the DOM. Polls only on animation frame change
   * @param {string} selector
   * @param {string | RegExp} [text]
   */
  async function waitForElement(selector, text) {
    if (text) {
      // loops for every animation frame change, until the required element is found
      while (!Array.from(document.querySelectorAll(selector)).find(element => element.textContent === text)) {
        await new Promise((resolve) => requestAnimationFrame(resolve))
      }
    }
    else {
      // loops for every animation frame change, until the required element is found
      while (!document.querySelector(selector)) {
        await new Promise((resolve) => requestAnimationFrame(resolve))
      }
    }
    return document.querySelector(selector)
  }


  function dispatchLiveCaptionsShortcut() {
    let key, code, modifiers

    // Mac: Command+Shift+A
    key = 'a'
    code = 'KeyA'
    modifiers = { metaKey: true, shiftKey: true, bubbles: true }

    let event = new KeyboardEvent('keydown', {
      key: key,
      code: code,
      ...modifiers
    })
    document.dispatchEvent(event)

    // Windows: Alt+Shift+C (defaulting non-Mac to Windows)
    key = 'c'
    code = 'KeyC'
    modifiers = { altKey: true, shiftKey: true, bubbles: true }

    event = new KeyboardEvent('keydown', {
      key: key,
      code: code,
      ...modifiers
    })
    document.dispatchEvent(event)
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
    text.style.cssText = "margin-top: 1rem; margin-bottom:1rem; font-size: medium"

    if (extensionStatusJSON.status === 200) {
      obj.style.cssText = `color: #2A9ACA; ${commonCSS}`
      text.innerHTML = extensionStatusJSON.message

      // Remove banner once transcript is on
      waitForElement(`[data-tid="closed-caption-renderer-wrapper"]`).then(() => {
        obj.style.display = "none"
      })
    }
    else {
      obj.style.cssText = `color: orange; ${commonCSS}`
      text.innerHTML = extensionStatusJSON.message

      setTimeout(() => {
        obj.style.display = "none"
      }, 5000)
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
    bottom: 5%;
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
    box-shadow: rgba(0, 0, 0, 0.16) 0px 10px 36px 0px, rgba(0, 0, 0, 0.06) 0px 0px 0px 1px;`


  /**
   * @description Logs errors locally. No remote logging in this private fork.
   * @param {string} code
   * @param {any} err
   */
  function logError(code, err) {
    console.error(`[Meeting Transcriber/Teams] Error ${code}:`, err)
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
   * @description Always reports the extension as running. No remote status check in this private fork.
   */
  function checkExtensionStatus() {
    return new Promise((resolve) => {
      extensionStatusJSON = { status: 200, message: "<b>Meeting Transcriber is ready, enabling captions...</b> <br /> Please enable manually if not successful (More > Language > Captions)" }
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
}
