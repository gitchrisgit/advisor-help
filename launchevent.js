function onMessageSendHandler(event) {
    const targetAddress = "c.otaizaliebeskind@gmail.com";
    const item = Office.context.mailbox.item;

    // Helpers to wrap Office.js callbacks into Promises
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

    Promise.all([
        getPropAsync(item.to),
        getPropAsync(item.cc),
        getPropAsync(item.bcc),
        getPropAsync(item.subject),
        getPropAsync(item.body, Office.CoercionType.Text),
        getAttachmentsAsync()
    ])
        .then(([toList, ccList, bccList, subject, body, attachments]) => {
            // 1. Check if the target address is in To, CC, or BCC
            const allRecipients = [...(toList || []), ...(ccList || []), ...(bccList || [])];
            const isTargetRecipient = allRecipients.some(
                (r) => r.emailAddress && r.emailAddress.toLowerCase() === targetAddress
            );

            if (!isTargetRecipient) {
                event.completed({ allowEvent: true });
                return;
            }

            const fullText = `${subject || ""} ${body || ""}`;
            const issues = [];

            // 2. Check if the standalone word "ID" is missing
            // Uses \b word boundaries so words like "override" or "advisor" do not falsely match "id"
            const hasIdWord = /\bid\b/i.test(fullText);
            if (!hasIdWord) {
                issues.push("Please always include your student ID when mailing your Academic advisors.");
            }

            // 3. Check if "override" is mentioned without an attachment
            const hasOverrideWord = /\boverride\b/i.test(fullText);
            const hasAttachments = Array.isArray(attachments) && attachments.length > 0;
            if (hasOverrideWord && !hasAttachments) {
                issues.push("Your email mentions an override, but no file is attached. Please attach the required document.");
            }

            // 4. Trigger SoftBlock if either (or both) rules failed
            if (issues.length > 0) {
                event.completed({
                    allowEvent: false,
                    errorMessage: issues.join("\n\n"),
                    sendModeOverride: Office.MailboxEnums.SendModeOverride.SoftBlock
                });
            } else {
                event.completed({ allowEvent: true });
            }
        })
        .catch(() => {
            // Fail open so unexpected errors do not permanently block sending
            event.completed({ allowEvent: true });
        });
}

Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
