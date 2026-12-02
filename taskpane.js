(function () {
  "use strict";

  const status = document.getElementById("status");
  const field = document.getElementById("message-link");
  const copy = document.getElementById("copy");
  const open = document.getElementById("open");
  const format = document.getElementById("copy-format");
  const copyLabels = { bare: "Copy link", html: "Copy HTML", markdown: "Copy Markdown" };

  function setStatus(message, state) {
    status.textContent = message;
    status.dataset.state = state;
  }

  function updateContent() {
    copy.textContent = copyLabels[format.value];
    // Re-read the current item for both format changes and copy clicks.
    const content = MessageLink.getMessageContent(Office, format.value);
    field.value = content.text;
    open.href = content.url;
    open.hidden = false;
    return content.text;
  }

  function showContentError(error) {
    field.value = "";
    open.hidden = true;
    open.removeAttribute("href");
    setStatus(error.message, "error");
  }

  function setBusy(busy) {
    copy.disabled = busy;
    format.disabled = busy;
  }

  async function copyCurrentMessage() {
    setBusy(true);
    let text;
    try {
      text = updateContent();
    } catch (error) {
      showContentError(error);
      setBusy(false);
      return;
    }
    try {
      await MessageLink.copyLink(text, navigator, document, field);
      setStatus("Copied! Paste the selected format wherever you need it.", "success");
    } catch (error) {
      setStatus(error.message, "error");
    } finally {
      setBusy(false);
    }
  }

  copy.addEventListener("click", copyCurrentMessage);
  format.addEventListener("change", function () {
    try {
      updateContent();
      setStatus("Preview ready. Click " + copyLabels[format.value] + " to copy it.", "ready");
    } catch (error) {
      showContentError(error);
    }
  });
  const readyTimeout = setTimeout(function () {
    setStatus("Outlook did not respond. Open this add-in from an email in Outlook and check that Office.js can load.", "error");
  }, 15000);

  if (typeof Office === "undefined") {
    clearTimeout(readyTimeout);
    setStatus("Office.js could not load. Open this add-in inside Outlook and allow appsforoffice.microsoft.com.", "error");
    return;
  }

  Office.onReady(function (info) {
    clearTimeout(readyTimeout);
    if (info.host !== Office.HostType.Outlook) {
      setStatus("Open this add-in from a message in Outlook.", "error");
      return;
    }
    format.value = "bare";
    setBusy(false);
    void copyCurrentMessage();
  });
})();
