/* Legal Tracks PHONE signature add-in - classic Outlook on Windows loads this file (manifest Override).
   It does nothing: on the laptop the signature comes from the separate laptop add-in. */
/* global Office */
function onNewMessageComposeHandler(event) {
  event.completed();
}
Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
