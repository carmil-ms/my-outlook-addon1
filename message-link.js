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

    return baseUrl + encodeURIComponent(id).replace(/[!'()*]/g, function (character) {
      return "%" + character.charCodeAt(0).toString(16).toUpperCase();
    });
  }

  function getMessageItem(office) {
    const item = office && office.context && office.context.mailbox && office.context.mailbox.item;
    if (!item || item.itemType !== office.MailboxEnums.ItemType.Message) {
      throw new Error("Select and open a single email message in Outlook first.");
    }
    return item;
  }

  function getMessageLink(office) {
    return buildDeepLink(getMessageItem(office).internetMessageId);
  }

  function sanitizeLinkText(value) {
    return value
      .replace(/[&<>"'`\\\[\](){}*_!#~|]/g, "")
      .replace(/[\u0000-\u001f\u007f-\u009f]/g, " ")
      .replace(/\s+/g, " ")
      .trim();
  }

  function buildLinkText(item) {
    const date = item.dateTimeCreated;
    if (!date || typeof date.getTime !== "function" || !Number.isFinite(date.getTime())) {
      throw new Error("The message date is unavailable. Copy the bare link instead.");
    }

    const from = item.from;
    const displayName = from && typeof from.displayName === "string" ? sanitizeLinkText(from.displayName) : "";
    const emailAddress = from && typeof from.emailAddress === "string" ? sanitizeLinkText(from.emailAddress) : "";
    const sender = displayName || emailAddress;
    if (!sender) {
      throw new Error("The sender name and email address are unavailable. Copy the bare link instead.");
    }

    const subject = typeof item.subject === "string" ? sanitizeLinkText(item.subject) : "";
    const label = [date.toISOString().slice(0, 10), sender, subject].filter(Boolean).join(" - ");
    return Array.from(label).slice(0, 50).join("").trimEnd();
  }

  function getMessageContent(office, format = "bare") {
    const item = getMessageItem(office);
    const url = buildDeepLink(item.internetMessageId);
    let text;
    switch (format) {
      case "bare":
        text = url;
        break;
      case "html":
        text = '<a href="' + url + '" target="_blank">' + buildLinkText(item) + "</a>";
        break;
      case "markdown":
        text = "[" + buildLinkText(item) + "](" + url + ")";
        break;
      default:
        throw new Error("Unknown copy format. Choose Bare link, HTML, or Markdown.");
    }
    return { url, text };
  }

  async function copyLink(text, navigatorObject, documentObject, field) {
    let clipboardError;
    if (navigatorObject.clipboard && typeof navigatorObject.clipboard.writeText === "function") {
      try {
        await navigatorObject.clipboard.writeText(text);
        return;
      } catch (error) {
        clipboardError = error;
      }
    }

    // Older Outlook webviews need a focused selection and a real button click.
    field.value = text;
    field.focus();
    field.select();
    field.setSelectionRange(0, text.length);
    try {
      if (typeof documentObject.execCommand === "function" && documentObject.execCommand("copy")) {
        return;
      }
    } catch (error) {
      clipboardError = error;
    }
    throw new Error(
      "Outlook blocked clipboard access. Click the copy button, or copy the selected text with Ctrl+C (Command+C on Mac).",
      { cause: clipboardError }
    );
  }

  const api = Object.freeze({ buildDeepLink, getMessageLink, getMessageContent, copyLink });
  if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
  } else {
    root.MessageLink = api;
  }
})(globalThis);
