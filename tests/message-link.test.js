"use strict";

const { test } = require("node:test");
const assert = require("node:assert/strict");
const { buildDeepLink, getMessageLink, copyLink } = require("../message-link.js");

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
