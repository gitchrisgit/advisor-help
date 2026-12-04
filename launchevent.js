function onMessageSendHandler(event) {
    const targetAddress = "c.otaizaliebeskind@gmail.com";
    const item = Office.context.mailbox.item;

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

            const hasIdWord = /\bid\b/i.test(fullText);
            if (!hasIdWord) {
                issues.push("Please always include your student ID when mailing your Academic advisors.");
            }

            const hasOverrideWord = /\boverride\b/i.test(fullText);
            const hasAttachments = Array.isArray(attachments) && attachments.length > 0;
            if (hasOverrideWord && !hasAttachments) {
                issues.push("Your email mentions an override, but no file is attached. Please attach the required document.");
            }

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
            event.completed({ allowEvent: true });
        });
}

Office.onReady(() => {
    Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
});
