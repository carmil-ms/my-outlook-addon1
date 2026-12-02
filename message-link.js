(function (root) {
  "use strict";

  const baseUrl = "https://outlook.office365.com/mail/deeplink?InternetMessageID=";

  function buildDeepLink(internetMessageId) {
    if (typeof internetMessageId !== "string" || !internetMessageId.trim()) {
      throw new Error("This message has no Internet Message ID. Open a received or sent message, not an unsent draft. For recently sent mail, wait and reopen the message.");
    }

    let id = internetMessageId.trim();
    if (!id.startsWith("<") && !id.endsWith(">")) {
      id = "<" + id + ">";
    }
    if (!/^<[^<>\s]+@[^<>\s]+>$/.test(id)) {
      throw new Error("This message has an invalid Internet Message ID.");
    }

    return baseUrl + encodeURIComponent(id);
  }

  function getMessageLink(office) {
    const item = office && office.context && office.context.mailbox && office.context.mailbox.item;
    if (!item || item.itemType !== office.MailboxEnums.ItemType.Message) {
      throw new Error("Select and open a single email message in Outlook first.");
    }
    return buildDeepLink(item.internetMessageId);
  }

  async function copyLink(link, navigatorObject, documentObject, field) {
    let clipboardError;
    if (navigatorObject.clipboard && typeof navigatorObject.clipboard.writeText === "function") {
      try {
        await navigatorObject.clipboard.writeText(link);
        return;
      } catch (error) {
        clipboardError = error;
      }
    }

    // Older Outlook webviews need a focused selection and a real button click.
    field.value = link;
    field.focus();
    field.select();
    field.setSelectionRange(0, link.length);
    try {
      if (typeof documentObject.execCommand === "function" && documentObject.execCommand("copy")) {
        return;
      }
    } catch (error) {
      clipboardError = error;
    }
    throw new Error(
      "Outlook blocked clipboard access. Click Copy link, or copy the selected link with Ctrl+C (Command+C on Mac).",
      { cause: clipboardError }
    );
  }

  const api = Object.freeze({ buildDeepLink, getMessageLink, copyLink });
  if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
  } else {
    root.MessageLink = api;
  }
})(globalThis);
