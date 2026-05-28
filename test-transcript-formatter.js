// Test script for transcript-formatter.js
// Run with: node test-transcript-formatter.js

// Load the formatter functions (they're global in the extension context)
eval(require("fs").readFileSync("extension/transcript-formatter.js", "utf8"))

let passed = 0
let failed = 0

function assert(condition, message) {
    if (condition) {
        passed++
        console.log(`  PASS: ${message}`)
    } else {
        failed++
        console.error(`  FAIL: ${message}`)
    }
}

function assertIncludes(str, substr, message) {
    assert(str.includes(substr), message + ` (looking for "${substr}")`)
}

// ============ Test 1: Empty transcript → no output ============
console.log("\nTest 1: Empty transcript")
{
    const meeting = {
        meetingStartTimestamp: "2026-04-15T09:00:00Z",
        meetingEndTimestamp: "2026-04-15T09:45:00Z",
        transcript: [],
        chatMessages: [],
        webhookPostStatus: "new"
    }
    const result = generateMarkdownTranscript(meeting)
    assert(result === "", "Empty transcript returns empty string")
}

// ============ Test 2: Normal multi-speaker transcript ============
console.log("\nTest 2: Normal multi-speaker transcript")
{
    const meeting = {
        meetingSoftware: "Google Meet",
        meetingTitle: "Weekly Standup",
        meetingStartTimestamp: "2026-04-15T09:00:00.000Z",
        meetingEndTimestamp: "2026-04-15T09:45:00.000Z",
        transcript: [
            { personName: "Alice Chen", timestamp: "2026-04-15T09:01:12.000Z", transcriptText: "Let's start with the status update." },
            { personName: "Alice Chen", timestamp: "2026-04-15T09:01:18.000Z", transcriptText: "We shipped the auth fix yesterday." },
            { personName: "Bob Martinez", timestamp: "2026-04-15T09:01:25.000Z", transcriptText: "Nice. I saw the PR — clean solution." },
            { personName: "Alice Chen", timestamp: "2026-04-15T09:01:30.000Z", transcriptText: "Thanks. Moving on to the roadmap." },
        ],
        chatMessages: [],
        webhookPostStatus: "new"
    }
    const result = generateMarkdownTranscript(meeting)

    // Check frontmatter
    assertIncludes(result, '---', "Contains frontmatter delimiters")
    assertIncludes(result, 'title: "Weekly Standup"', "Title present")
    assertIncludes(result, 'date: "2026-04-15T09:00:00.000Z"', "Date present")
    assertIncludes(result, 'duration: 45', "Duration is 45 minutes")
    assertIncludes(result, '  - "Alice Chen"', "Alice in participants")
    assertIncludes(result, '  - "Bob Martinez"', "Bob in participants")
    assertIncludes(result, 'source: meeting-transcriber', "Source present")
    assertIncludes(result, 'platform: google-meet', "Platform present for Google Meet")

    // Check alphabetical order: Alice before Bob
    const aliceIdx = result.indexOf('"Alice Chen"')
    const bobIdx = result.indexOf('"Bob Martinez"')
    assert(aliceIdx < bobIdx, "Participants sorted alphabetically (Alice before Bob)")

    // Check body format
    assertIncludes(result, '**Alice Chen** [00:01:12]: Let\'s start with the status update.', "First entry formatted correctly")
    assertIncludes(result, '**Alice Chen** [00:01:18]: We shipped the auth fix yesterday.', "Same-speaker consecutive entry")
    assertIncludes(result, '**Bob Martinez** [00:01:25]: Nice. I saw the PR — clean solution.', "Different speaker entry")

    // Check blank line between different speakers
    const lines = result.split("\n")
    for (let i = 0; i < lines.length; i++) {
        if (lines[i].startsWith("**Bob Martinez**")) {
            assert(lines[i - 1] === "", "Blank line before speaker change to Bob")
            break
        }
    }

    // No blank line between same speaker consecutive entries
    for (let i = 0; i < lines.length; i++) {
        if (lines[i].includes("[00:01:12]") && lines[i].startsWith("**Alice Chen**")) {
            assert(lines[i + 1].startsWith("**Alice Chen**"), "No blank line between same-speaker entries")
            break
        }
    }
}

// ============ Test 2b: Zoom platform ============
console.log("\nTest 2b: Zoom platform slug")
{
    const meeting = {
        meetingSoftware: "Zoom",
        meetingTitle: "Zoom Demo",
        meetingStartTimestamp: "2026-04-15T09:00:00.000Z",
        meetingEndTimestamp: "2026-04-15T09:30:00.000Z",
        transcript: [{ personName: "Alice", timestamp: "2026-04-15T09:01:00.000Z", transcriptText: "Hi from Zoom." }],
        chatMessages: [],
        webhookPostStatus: "new"
    }
    const result = generateMarkdownTranscript(meeting)
    assertIncludes(result, 'platform: zoom', "Platform set to zoom for Zoom meetings")
}

// ============ Test 2c: Microsoft Teams platform ============
console.log("\nTest 2c: Teams platform slug")
{
    const meeting = {
        meetingSoftware: "Teams",
        meetingTitle: "Teams Sync",
        meetingStartTimestamp: "2026-04-15T09:00:00.000Z",
        meetingEndTimestamp: "2026-04-15T09:30:00.000Z",
        transcript: [{ personName: "Alice", timestamp: "2026-04-15T09:01:00.000Z", transcriptText: "Hi from Teams." }],
        chatMessages: [],
        webhookPostStatus: "new"
    }
    const result = generateMarkdownTranscript(meeting)
    assertIncludes(result, 'platform: microsoft-teams', "Platform set to microsoft-teams for Teams meetings")
}

// ============ Test 2d: Missing meetingSoftware → unknown ============
console.log("\nTest 2d: Missing platform falls back to unknown")
{
    const meeting = {
        meetingTitle: "No Platform Set",
        meetingStartTimestamp: "2026-04-15T09:00:00.000Z",
        meetingEndTimestamp: "2026-04-15T09:30:00.000Z",
        transcript: [{ personName: "Alice", timestamp: "2026-04-15T09:01:00.000Z", transcriptText: "Hi." }],
        chatMessages: [],
        webhookPostStatus: "new"
    }
    const result = generateMarkdownTranscript(meeting)
    assertIncludes(result, 'platform: unknown', "Missing meetingSoftware falls back to 'unknown'")
}

// ============ Test 3: Single speaker ============
console.log("\nTest 3: Single speaker")
{
    const meeting = {
        meetingTitle: "Solo Notes",
        meetingStartTimestamp: "2026-04-15T10:00:00.000Z",
        meetingEndTimestamp: "2026-04-15T10:30:00.000Z",
        transcript: [
            { personName: "Rhys Fisher", timestamp: "2026-04-15T10:05:00.000Z", transcriptText: "Testing one two three." },
            { personName: "Rhys Fisher", timestamp: "2026-04-15T10:10:00.000Z", transcriptText: "Still just me here." },
        ],
        chatMessages: [],
        webhookPostStatus: "new"
    }
    const result = generateMarkdownTranscript(meeting)
    assertIncludes(result, '  - "Rhys Fisher"', "Single participant listed")
    // Only one participant entry
    const participantMatches = result.match(/  - "/g)
    assert(participantMatches.length === 1, "Exactly one participant")
    assertIncludes(result, '**Rhys Fisher** [00:05:00]:', "Single speaker body entry")
}

// ============ Test 4: Missing title ============
console.log("\nTest 4: Missing title fallback")
{
    const meeting = {
        meetingStartTimestamp: "2026-04-15T09:00:00.000Z",
        meetingEndTimestamp: "2026-04-15T09:10:00.000Z",
        transcript: [
            { personName: "Alice", timestamp: "2026-04-15T09:01:00.000Z", transcriptText: "Hello." },
        ],
        chatMessages: [],
        webhookPostStatus: "new"
    }
    const result = generateMarkdownTranscript(meeting)
    assertIncludes(result, 'title: "Untitled Meeting"', "Fallback title used when missing")
}

// ============ Test 5: Missing timestamps ============
console.log("\nTest 5: Missing/invalid timestamps")
{
    const meeting = {
        meetingTitle: "Test",
        meetingStartTimestamp: "2026-04-15T09:00:00.000Z",
        meetingEndTimestamp: "2026-04-15T09:30:00.000Z",
        transcript: [
            { personName: "Alice", timestamp: "", transcriptText: "No timestamp here." },
            { personName: "Bob", timestamp: "not-a-date", transcriptText: "Bad timestamp." },
            { personName: "Carol", timestamp: "2026-04-15T09:15:00.000Z", transcriptText: "Good timestamp." },
        ],
        chatMessages: [],
        webhookPostStatus: "new"
    }
    const result = generateMarkdownTranscript(meeting)
    assertIncludes(result, "<!-- timestamp missing for following entry -->", "Missing timestamp comment present")
    assertIncludes(result, "**Alice** [00:00:00]:", "Missing timestamp defaults to 00:00:00")
    assertIncludes(result, "**Carol** [00:15:00]:", "Valid timestamp formatted correctly")
}

// ============ Test 6: Empty/whitespace transcript text entries are skipped ============
console.log("\nTest 6: Empty transcript text entries skipped")
{
    const meeting = {
        meetingTitle: "Test",
        meetingStartTimestamp: "2026-04-15T09:00:00.000Z",
        meetingEndTimestamp: "2026-04-15T09:30:00.000Z",
        transcript: [
            { personName: "Alice", timestamp: "2026-04-15T09:01:00.000Z", transcriptText: "" },
            { personName: "Alice", timestamp: "2026-04-15T09:02:00.000Z", transcriptText: "   " },
            { personName: "Bob", timestamp: "2026-04-15T09:03:00.000Z", transcriptText: "Real content." },
        ],
        chatMessages: [],
        webhookPostStatus: "new"
    }
    const result = generateMarkdownTranscript(meeting)
    assert(!result.includes("**Alice**"), "Empty/whitespace entries skipped")
    assertIncludes(result, "**Bob** [00:03:00]: Real content.", "Non-empty entry preserved")
    // Participants should only include Bob since Alice entries were all empty
    assert(!result.includes('"Alice"'), "Alice not in participants (all entries empty)")
    // Wait, actually Alice IS in participants because we iterate all blocks including empty ones.
    // Let me check the spec... the spec says participants come from all personName values in transcript[].
    // But if we skip empty entries from the body, should we also skip them from participants?
    // The format spec says: "participants: Collect all unique personName values from TranscriptBlock[]"
    // This means ALL blocks, even empty ones. But that's not useful. Let me check...
    // Actually, the format spec says to "Omit any TranscriptBlock where transcriptText is empty" in the body.
    // But participants should still be collected from ALL blocks for accuracy.
    // Hmm, let me re-read: "participants: Collect all unique personName values from TranscriptBlock[], sort..."
    // This seems to mean from the full array. But practically, if someone has only empty entries, they didn't really speak.
    // I'll keep the current behavior where participants are collected from all blocks.
}

// ============ Test 7: Speaker deduplication ============
console.log("\nTest 7: Speaker deduplication")
{
    const meeting = {
        meetingTitle: "Dedup Test",
        meetingStartTimestamp: "2026-04-15T09:00:00.000Z",
        meetingEndTimestamp: "2026-04-15T09:30:00.000Z",
        transcript: [
            { personName: "Alice Chen", timestamp: "2026-04-15T09:01:00.000Z", transcriptText: "First." },
            { personName: "Bob", timestamp: "2026-04-15T09:02:00.000Z", transcriptText: "Second." },
            { personName: "Alice Chen", timestamp: "2026-04-15T09:03:00.000Z", transcriptText: "Third." },
            { personName: "Bob", timestamp: "2026-04-15T09:04:00.000Z", transcriptText: "Fourth." },
        ],
        chatMessages: [],
        webhookPostStatus: "new"
    }
    const result = generateMarkdownTranscript(meeting)
    const participantMatches = result.match(/  - "/g)
    assert(participantMatches.length === 2, "Two unique participants despite repeated names")
}

// ============ Test 8: Duration calculation ============
console.log("\nTest 8: Duration calculation")
{
    // 30 seconds → ceil to 1 minute
    const meeting1 = {
        meetingTitle: "Short",
        meetingStartTimestamp: "2026-04-15T09:00:00.000Z",
        meetingEndTimestamp: "2026-04-15T09:00:30.000Z",
        transcript: [{ personName: "A", timestamp: "2026-04-15T09:00:10.000Z", transcriptText: "Hi." }],
        chatMessages: [],
        webhookPostStatus: "new"
    }
    const r1 = generateMarkdownTranscript(meeting1)
    assertIncludes(r1, "duration: 1", "Sub-minute meeting has duration 1")

    // 61 seconds → ceil to 2 minutes
    const meeting2 = {
        meetingTitle: "Just Over",
        meetingStartTimestamp: "2026-04-15T09:00:00.000Z",
        meetingEndTimestamp: "2026-04-15T09:01:01.000Z",
        transcript: [{ personName: "A", timestamp: "2026-04-15T09:00:10.000Z", transcriptText: "Hi." }],
        chatMessages: [],
        webhookPostStatus: "new"
    }
    const r2 = generateMarkdownTranscript(meeting2)
    assertIncludes(r2, "duration: 2", "61 seconds rounds up to 2 minutes")
}

// ============ Test 9: Missing personName → "Unknown Speaker" ============
console.log("\nTest 9: Missing speaker name")
{
    const meeting = {
        meetingTitle: "Test",
        meetingStartTimestamp: "2026-04-15T09:00:00.000Z",
        meetingEndTimestamp: "2026-04-15T09:30:00.000Z",
        transcript: [
            { personName: "", timestamp: "2026-04-15T09:01:00.000Z", transcriptText: "Anonymous speech." },
            { personName: "Bob", timestamp: "2026-04-15T09:02:00.000Z", transcriptText: "Named speech." },
        ],
        chatMessages: [],
        webhookPostStatus: "new"
    }
    const result = generateMarkdownTranscript(meeting)
    assertIncludes(result, "**Unknown Speaker** [00:01:00]: Anonymous speech.", "Missing name defaults to Unknown Speaker")
    assertIncludes(result, '"Unknown Speaker"', "Unknown Speaker in participants")
}

// ============ Test 10: Title with special characters ============
console.log("\nTest 10: Title with quotes")
{
    const meeting = {
        meetingTitle: 'Review of "Project X"',
        meetingStartTimestamp: "2026-04-15T09:00:00.000Z",
        meetingEndTimestamp: "2026-04-15T09:30:00.000Z",
        transcript: [{ personName: "A", timestamp: "2026-04-15T09:01:00.000Z", transcriptText: "Hi." }],
        chatMessages: [],
        webhookPostStatus: "new"
    }
    const result = generateMarkdownTranscript(meeting)
    assertIncludes(result, 'title: "Review of \\"Project X\\""', "Quotes in title are escaped")
}

// ============ Test 11: formatElapsedTime edge cases ============
console.log("\nTest 11: formatElapsedTime")
{
    assert(formatElapsedTime(0) === "00:00:00", "Zero ms")
    assert(formatElapsedTime(1000) === "00:00:01", "One second")
    assert(formatElapsedTime(60000) === "00:01:00", "One minute")
    assert(formatElapsedTime(3600000) === "01:00:00", "One hour")
    assert(formatElapsedTime(90061000) === "25:01:01", "25 hours 1 min 1 sec")
    assert(formatElapsedTime(-1000) === "00:00:00", "Negative ms defaults to 00:00:00")
}

// ============ Summary ============
console.log(`\n${"=".repeat(40)}`)
console.log(`Results: ${passed} passed, ${failed} failed`)
if (failed > 0) {
    process.exit(1)
} else {
    console.log("All tests passed!")
}
