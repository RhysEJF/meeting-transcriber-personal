// @ts-check
/// <reference path="../types/index.js" />

/**
 * Formats elapsed milliseconds as HH:MM:SS.
 * @param {number} ms - Elapsed milliseconds from meeting start
 * @returns {string} Formatted time string like "00:12:34"
 */
function formatElapsedTime(ms) {
    if (ms < 0 || !isFinite(ms)) ms = 0
    const totalSeconds = Math.floor(ms / 1000)
    const hours = Math.floor(totalSeconds / 3600)
    const minutes = Math.floor((totalSeconds % 3600) / 60)
    const seconds = totalSeconds % 60
    return String(hours).padStart(2, "0") + ":" +
        String(minutes).padStart(2, "0") + ":" +
        String(seconds).padStart(2, "0")
}

/**
 * Generates YAML frontmatter for a meeting transcript.
 * @param {Meeting} meeting - The meeting object from chrome.storage.local
 * @returns {string} YAML frontmatter block including opening/closing ---
 */
function generateFrontmatter(meeting) {
    const title = meeting.meetingTitle || meeting.title || "Untitled Meeting"

    const date = meeting.meetingStartTimestamp

    const startMs = new Date(meeting.meetingStartTimestamp).getTime()
    const endMs = new Date(meeting.meetingEndTimestamp).getTime()
    const durationMinutes = Math.max(1, Math.ceil((endMs - startMs) / 60000))

    // Collect unique speaker names from transcript entries that have actual content,
    // sort alphabetically (case-insensitive)
    const speakerSet = new Set()
    if (meeting.transcript && meeting.transcript.length > 0) {
        meeting.transcript.forEach(block => {
            if (!block.transcriptText || !block.transcriptText.trim()) return
            const name = block.personName && block.personName.trim()
                ? block.personName.trim()
                : "Unknown Speaker"
            speakerSet.add(name)
        })
    }
    const participants = Array.from(speakerSet).sort((a, b) =>
        String(a).localeCompare(String(b), undefined, { sensitivity: "base" })
    )

    // Map MeetingSoftware label to YAML platform slug
    /** @type {Record<string, string>} */
    const platformSlugMap = {
        "Google Meet": "google-meet",
        "Zoom": "zoom",
        "Teams": "microsoft-teams"
    }
    const platformSlug = platformSlugMap[meeting.meetingSoftware || ""] || "unknown"

    let yaml = "---\n"
    yaml += `title: "${title.replace(/"/g, '\\"')}"\n`
    yaml += `date: "${date}"\n`
    yaml += `duration: ${durationMinutes}\n`
    yaml += "participants:\n"
    participants.forEach(p => {
        yaml += `  - "${String(p).replace(/"/g, '\\"')}"\n`
    })
    yaml += "source: meeting-transcriber\n"
    yaml += `platform: ${platformSlug}\n`
    yaml += "---"

    return yaml
}

/**
 * Formats the transcript body from TranscriptBlock[] into the markdown body format.
 * Each entry becomes: **Speaker Name** [HH:MM:SS]: Caption text
 * Blank line between different speakers, no blank line between same speaker.
 * @param {TranscriptBlock[] | []} transcript - The transcript array
 * @param {string} meetingStartTimestamp - ISO timestamp of meeting start
 * @returns {string} Formatted transcript body
 */
function formatTranscriptBody(transcript, meetingStartTimestamp) {
    if (!transcript || transcript.length === 0) return ""

    const startMs = new Date(meetingStartTimestamp).getTime()
    const lines = []
    let previousSpeaker = null

    transcript.forEach(block => {
        // Skip empty/whitespace-only entries
        if (!block.transcriptText || !block.transcriptText.trim()) return

        const speaker = block.personName && block.personName.trim()
            ? block.personName.trim()
            : "Unknown Speaker"

        let elapsed
        const blockMs = new Date(block.timestamp).getTime()
        if (!block.timestamp || isNaN(blockMs)) {
            // Missing or unparseable timestamp
            lines.push("<!-- timestamp missing for following entry -->")
            elapsed = "00:00:00"
        } else {
            elapsed = formatElapsedTime(blockMs - startMs)
        }

        // Blank line between different speakers
        if (previousSpeaker !== null && previousSpeaker !== speaker && lines.length > 0) {
            lines.push("")
        }

        lines.push(`**${speaker}** [${elapsed}]: ${block.transcriptText}`)
        previousSpeaker = speaker
    })

    return lines.join("\n")
}

/**
 * Generates a complete markdown transcript string (frontmatter + body) from a Meeting object.
 * Returns empty string if the transcript array is empty (no-op).
 * @param {Meeting} meeting - The meeting object from chrome.storage.local
 * @returns {string} Complete markdown string, or empty string for empty transcripts
 */
function generateMarkdownTranscript(meeting) {
    // No-op on empty transcript array
    if (!meeting.transcript || meeting.transcript.length === 0) return ""

    const frontmatter = generateFrontmatter(meeting)
    const body = formatTranscriptBody(meeting.transcript, meeting.meetingStartTimestamp)

    return frontmatter + "\n\n" + body + "\n"
}
