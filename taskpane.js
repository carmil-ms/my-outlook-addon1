(function () {
  "use strict";

  const status = document.getElementById("status");
  const field = document.getElementById("message-link");
  const copy = document.getElementById("copy");
  const open = document.getElementById("open");

  function setStatus(message, state) {
    status.textContent = message;
    status.dataset.state = state;
  }

  async function copyCurrentMessage() {
    copy.disabled = true;
    let link;
    try {
      // Re-read the current item on every click, never copy a cached message ID.
      link = MessageLink.getMessageLink(Office);
    } catch (error) {
      field.value = "";
      open.hidden = true;
      open.removeAttribute("href");
      setStatus(error.message, "error");
      copy.disabled = false;
      return;
    }

    field.value = link;
    open.href = link;
    open.hidden = false;
    try {
      await MessageLink.copyLink(link, navigator, document, field);
      setStatus("Copied! Paste the link wherever you need it.", "success");
    } catch (error) {
      setStatus(error.message, "error");
    } finally {
      copy.disabled = false;
    }
  }

  copy.addEventListener("click", copyCurrentMessage);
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
    copy.disabled = false;
    void copyCurrentMessage();
  });
})();
