"use strict";

const { test } = require("node:test");
const assert = require("node:assert/strict");
const { buildDeepLink, getMessageLink, getMessageContent, copyLink } = require("../message-link.js");

test("uses the requested endpoint and encodes the complete Message-ID including brackets", () => {
  const id = "<OSLP153MB12477040DEBF02EBA3C441C9E47AA@OSLP153MB1247.APCP153.PROD.OUTLOOK.COM>";
  const link = buildDeepLink(id);
  assert.equal(link, "https://outlook.office365.com/mail/deeplink?InternetMessageID=%3COSLP153MB12477040DEBF02EBA3C441C9E47AA%40OSLP153MB1247.APCP153.PROD.OUTLOOK.COM%3E");
  assert.equal(new URL(link).searchParams.get("InternetMessageID"), id);
});

test("normalizes omitted brackets and surrounding whitespace without double wrapping", () => {
  assert.equal(buildDeepLink("  message@example.test \r\n"), buildDeepLink("<message@example.test>"));
  assert.equal(new URL(buildDeepLink(" <message@example.test> ")).searchParams.get("InternetMessageID"), "<message@example.test>");
});

test("encodes query delimiters, plus signs and percent signs without changing the ID", () => {
  const id = "<a+b&c?d#e=f%25@example.test>";
  const url = new URL(buildDeepLink(id));
  assert.equal(url.searchParams.get("InternetMessageID"), id);
  assert.equal([...url.searchParams].length, 1);
  assert.equal(url.hash, "");
});

test("rejects absent and malformed IDs instead of copying a broken link", () => {
  for (const id of [null, undefined, "", " ", 42, "<bad@example.test", "bad@example.test>", "no-domain", "<<a@b>>", "<a b@c>", "<a@b>\r\nBcc: other@example.test"]) {
    assert.throws(() => buildDeepLink(id), /Internet Message ID/);
  }
});

test("requires a selected message and re-reads the current item", () => {
  const office = {
    MailboxEnums: { ItemType: { Message: "message" } },
    context: { mailbox: { item: { itemType: "message", internetMessageId: "<first@example.test>" } } }
  };
  assert.equal(getMessageLink(office), buildDeepLink("<first@example.test>"));
  office.context.mailbox.item.internetMessageId = "<second@example.test>";
  assert.equal(getMessageLink(office), buildDeepLink("<second@example.test>"));
  office.context.mailbox.item.itemType = "appointment";
  assert.throws(() => getMessageLink(office), /single email/);
  assert.throws(() => getMessageLink(null), /single email/);
});

function createOffice(overrides = {}) {
  return {
    MailboxEnums: { ItemType: { Message: "message" } },
    context: {
      mailbox: {
        item: {
          itemType: "message",
          internetMessageId: "<message@example.test>",
          dateTimeCreated: new Date("2026-12-02T18:30:00Z"),
          from: { displayName: "Alice", emailAddress: "alice@example.test" },
          subject: "Project update",
          ...overrides
        }
      }
    }
  };
}

test("offers bare, HTML and Markdown versions of the same message link", () => {
  const office = createOffice();
  const url = buildDeepLink("<message@example.test>");
  const label = "2026-12-02 - Alice - Project update";
  assert.deepEqual(getMessageContent(office, "bare"), { url, text: url });
  assert.deepEqual(getMessageContent(office, "html"), {
    url, text: `<a href="${url}" target="_blank">${label}</a>`
  });
  assert.deepEqual(getMessageContent(office, "markdown"), {
    url, text: `[${label}](${url})`
  });
});

test("falls back to the sender email address when the display name is missing or sanitizes to empty", () => {
  for (const displayName of [undefined, "", "   ", "<>&[]"]) {
    const office = createOffice({
      from: { displayName, emailAddress: "alice@example.test" },
      subject: ""
    });
    assert.ok(getMessageContent(office, "markdown").text.startsWith("[2026-12-02 - alice@example.test]("));
  }
});

test("removes markup delimiters and normalizes whitespace in both sender and subject", () => {
  const office = createOffice({
    from: { displayName: "<Alice> & [Bob]", emailAddress: "alice@example.test" },
    subject: "\"Plan\" *draft*_(Q4)! \\\n"
  });
  const url = buildDeepLink("<message@example.test>");
  assert.equal(getMessageContent(office, "html").text,
    `<a href="${url}" target="_blank">2026-12-02 - Alice Bob - Plan draftQ4</a>`);
  assert.equal(getMessageContent(office, "markdown").text,
    `[2026-12-02 - Alice Bob - Plan draftQ4](${url})`);
});

test("caps the complete label at 50 characters at the boundary without adding an ellipsis", () => {
  const prefix = "2026-12-02 - Alice - ";
  for (const length of [49, 50, 51]) {
    const office = createOffice({ subject: "x".repeat(length - prefix.length) });
    const text = getMessageContent(office, "markdown").text;
    const label = text.slice(1, text.indexOf("]("));
    assert.equal(label, prefix + "x".repeat(Math.min(length, 50) - prefix.length));
  }
});

test("preserves Unicode names and truncates without splitting surrogate pairs", () => {
  const office = createOffice({
    from: { displayName: "\u674e", emailAddress: "sender@example.test" },
    subject: "\u{1F600}".repeat(60)
  });
  const text = getMessageContent(office, "markdown").text;
  const label = text.slice(1, text.indexOf("]("));
  assert.ok(label.startsWith("2026-12-02 - \u674e - "));
  assert.equal(Array.from(label).length, 50);
  assert.ok(label.endsWith("\u{1F600}"));
  assert.equal(label.isWellFormed(), true);
});

test("formats the message date in UTC rather than the browser timezone", () => {
  const office = createOffice({ dateTimeCreated: new Date("2026-12-03T00:30:00+02:00") });
  assert.ok(getMessageContent(office, "markdown").text.startsWith("[2026-12-02 - "));
});

test("keeps the bare link available when labeled-format metadata is unavailable", () => {
  for (const overrides of [
    { dateTimeCreated: null },
    { dateTimeCreated: new Date("invalid") },
    { from: null },
    { from: { displayName: "", emailAddress: "" } }
  ]) {
    const office = createOffice(overrides);
    assert.equal(getMessageContent(office, "bare").text, buildDeepLink("<message@example.test>"));
    for (const format of ["html", "markdown"]) {
      assert.throws(() => getMessageContent(office, format), /Copy the bare link instead/);
    }
  }
  assert.throws(() => getMessageContent(createOffice(), "unknown"), /Unknown copy format/);
});

test("encodes Message-ID punctuation that could close a Markdown destination", () => {
  const id = "<a(b)'*!@example.test>";
  const office = createOffice({ internetMessageId: id });
  const { url, text } = getMessageContent(office, "markdown");
  assert.doesNotMatch(url, /[!'()*]/);
  assert.equal(new URL(url).searchParams.get("InternetMessageID"), id);
  assert.equal(text, `[2026-12-02 - Alice - Project update](${url})`);
});

function createField() {
  return { value: "", focus() {}, select() {}, setSelectionRange(start, end) { this.range = [start, end]; } };
}

test("copies the exact link with the modern clipboard API", async () => {
  let copied;
  await copyLink("https://example.test", { clipboard: { async writeText(value) { copied = value; } } }, {}, createField());
  assert.equal(copied, "https://example.test");
});

test("falls back to a focused selection when clipboard permission is denied", async () => {
  const field = createField();
  let command;
  await copyLink("link", { clipboard: { async writeText() { throw new Error("Permission denied"); } } }, {
    execCommand(value) { command = value; return true; }
  }, field);
  assert.equal(command, "copy");
  assert.equal(field.value, "link");
  assert.deepEqual(field.range, [0, 4]);
});

test("supports legacy clipboard copying when the modern API is unavailable", async () => {
  await copyLink("link", {}, { execCommand: () => true }, createField());
});

test("reports blocked copying and leaves the link selected for manual copying", async () => {
  for (const documentObject of [{}, { execCommand: () => false }, { execCommand() { throw new Error("Blocked"); } }]) {
    const field = createField();
    await assert.rejects(copyLink("link", {}, documentObject, field), /Ctrl\+C/);
    assert.equal(field.value, "link");
    assert.deepEqual(field.range, [0, 4]);
  }
});
