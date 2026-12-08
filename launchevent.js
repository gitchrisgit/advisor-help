function onMessageSendHandler(event) {
    // =========================================================================
    // 0. GLOBAL GATEKEEPER — Target Advisor Email Address(es)
    // =========================================================================
    const targetAddress = "c.otaizaliebeskind@gmail.com";
    const item = Office.context.mailbox.item;

    // Helper functions to fetch email properties from Outlook asynchronously
    const getPropAsync = (prop, ...args) =>
        new Promise((resolve) => {
            prop.getAsync(...args, (result) => {
                resolve(result.status === Office.AsyncResultStatus.Succeeded ? result.value : null);
            });
        });

    const getAttachmentsAsync = () =>
        new Promise((resolve) => {
            item.getAttachmentsAsync((result) => {
                resolve(result.status === Office.AsyncResultStatus.Succeeded ? result.value : []);
            });
        });

    // Fetch To, CC, BCC, Subject, Body, and Attachments all at once
    Promise.all([
        getPropAsync(item.to),
        getPropAsync(item.cc),
        getPropAsync(item.bcc),
        getPropAsync(item.subject),
        getPropAsync(item.body, Office.CoercionType.Text),
        getAttachmentsAsync()
    ])
        .then(([toList, ccList, bccList, subject, body, attachments]) => {
            // Check if the email is being sent to the advising placeholder address
            const allRecipients = [...(toList || []), ...(ccList || []), ...(bccList || [])];
            const isTargetRecipient = allRecipients.some(
                (r) => r.emailAddress && r.emailAddress.toLowerCase() === targetAddress
            );

            // If not addressed to advising, skip all checks and send immediately
            if (!isTargetRecipient) {
                event.completed({ allowEvent: true });
                return;
            }

            // Combine subject and body for keyword/pattern scanning
            const fullText = `${subject || ""} ${body || ""}`;
            const hasAttachments = Array.isArray(attachments) && attachments.length > 0;
            const issues = [];
            let hasHardBlockIssue = false;

            // =========================================================================
            // 1. BASELINE COMPLETENESS — Missing 9-Digit Student ID (HARD BLOCK)
            // =========================================================================
            // Looks for any standalone 9-digit number (e.g., 101234567)
            const hasStudentId = /\b\d{9}\b/.test(fullText);
            if (!hasStudentId) {
                hasHardBlockIssue = true;
                issues.push(
                    "**Missing Student ID (Required):** Please include your 9-digit Carleton Student Number so an advisor can look up your file."
                );
            }

            // =========================================================================
            // 2. BUCKET 1: INCOMPLETE OVERRIDE REQUESTS
            // =========================================================================
            const isOverrideRequest = /\b(override|prerequisite|prereq|put me in|force register|course full|restriction|permission to register)\b/i.test(fullText);

            if (isOverrideRequest) {
                // --- General Override Video Nudge (SOFT NUDGE) ---
                if (/\boverride\b/i.test(fullText)) {
                    issues.push(
                        "**Trying to request an override?** Please review our short form video on [SPro](https://carleton.ca) to learn about the process to save you time and effort."
                    );
                }

                // --- Condition 2A: Missing Course Code (HARD BLOCK) ---
                const hasCourseCode = /\b[a-z]{4}\s?\d{4}\b/i.test(fullText);
                if (!hasCourseCode) {
                    hasHardBlockIssue = true;
                    issues.push(
                        "**Missing Course Code (Required):** Override requests require the exact 4-letter + 4-digit course code (e.g., BUSI 1001)."
                    );
                }

                // --- Condition 2B: Missing Section or 5-Digit CRN (HARD BLOCK) ---
                const hasSectionOrCrn = /\b(\d{5}|(section|sec\.?)\s+[a-z0-9]{1,3})\b/i.test(fullText);
                if (!hasSectionOrCrn) {
                    hasHardBlockIssue = true;
                    issues.push(
                        "**Missing Section or CRN (Required):** Please specify the exact Section (e.g., Section A) or 5-digit CRN for the class you want to join."
                    );
                }

                // --- Condition 2C: Missing Supporting Attachment (SOFT NUDGE) ---
                const mentionsProof = /\b(high school|transcript|transfer|took it|completed|equivalent|ap|ib)\b/i.test(fullText);
                if (mentionsProof && !hasAttachments) {
                    hasHardBlockIssue = true;
                    issues.push(
                        "**Missing Attachment:** You mentioned prior coursework or a prerequisite, but no file is attached. Please attach your transcript or proof before sending."
                    );
                }
            }

            // =========================================================================
            // 3. BUCKET 2: REGISTRATION NAVIGATION & REASSURANCE (SOFT NUDGE)
            // =========================================================================

            // --- Condition 3A: Schedule & Elective Confirmation ("Did I do this right?") ---
            const isReassuranceCheck = /\b(just want to make sure|confirm|did i do this right|check my schedule|wrong electives|graduate on time|supposed to take|what should i take|elective|electives)\b/i.test(fullText);
            if (isReassuranceCheck) {
                issues.push(
                    "**Double-Check Your Audit First:** You can verify your courses, electives, and graduation progress instantly using your degree audit! Find more information in our short form videos on [SPro](https://carleton.ca)."
                );
            }

            // --- Condition 3B: Basic "How Do I" Registration Steps ---
            // Only triggers if this is NOT already an override request
            const isBasicHowTo = /\b(how do i register|how to register|how do i drop|how do i add|time ticket|waitlist)\b/i.test(fullText);
            if (isBasicHowTo && !isOverrideRequest) {
                issues.push(
                    "Quick **explanatory videos** including step-by-step instructions for adding, dropping, and waitlists are available on [SPro](https://carleton.ca)."
                );
            }

            // =========================================================================
            // 4. BUCKET 3: FINDABLE DEADLINES VS. MISSED-DEADLINE EXCEPTIONS (SOFT NUDGE)
            // =========================================================================

            // --- Condition 4A: Findable Deadline Lookup ---
            // Only triggers if the student is NOT asking for a missed-deadline exception
            const mentionsDeadline = /\b(deadline|last day|when is|drop without|financial drop|academic drop|withdraw|transcript)\b/i.test(fullText);
            const isExceptionRequest = /\b(missed|exception|appeal|petition|late)\b/i.test(fullText);

            if (mentionsDeadline && !isExceptionRequest) {
                issues.push(
                    "**Looking for a Date?** All add, drop, and withdrawal dates are listed on the [Dates & Deadlines Calendar](https://carleton.ca)."
                );
            }

            // =========================================================================
            // 5. FINAL VERDICT — Two-Tier Blocking (SoftBlock vs. PromptUser)
            // =========================================================================
            if (issues.length > 0) {
                event.completed({
                    allowEvent: false,
                    errorMessage: hasHardBlockIssue
                        ? "Required details are missing. Please add them before sending."
                        : "Before you send, please review these quick tips and resources.",
                    errorMessageMarkdown: issues.join("\n\n"),
                    // SoftBlock removes "Send Anyway"; PromptUser keeps "Send Anyway"
                    sendModeOverride: hasHardBlockIssue
                        ? Office.MailboxEnums.SendModeOverride.SoftBlock
                        : Office.MailboxEnums.SendModeOverride.PromptUser
                });
            } else {
                event.completed({ allowEvent: true });
            }
        })
        .catch(() => {
            // Fail open so unexpected errors never block students from emailing
            event.completed({ allowEvent: true });
        });
}

// Required initialization hooks for Outlook on the Web and New Outlook for Mac
Office.onReady();
Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
