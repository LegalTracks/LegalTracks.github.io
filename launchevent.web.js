/*
 * Legal Tracks signature add-in - handler for every client EXCEPT classic Outlook on Windows
 * (Outlook on the web, new Outlook on Windows, Outlook on Mac).
 *
 * It deliberately does nothing. In these clients the signature comes from the mailbox setting
 * (Set-MailboxMessageConfiguration -SignatureHtml / -AutoAddSignature), and this add-in must not
 * add a second one or switch the first one off.
 */
/* global Office */
Office.onReady(function () {});

function onNewMessageComposeHandler(event) {
  event.completed();
}

Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
