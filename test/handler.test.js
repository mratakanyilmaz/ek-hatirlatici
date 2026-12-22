// Outlook'un API'sini taklit ederek gönderim akışının tamamını dener.
const test = require("node:test");
const assert = require("node:assert");
const vm = require("node:vm");
const fs = require("node:fs");
const path = require("node:path");
const code = fs.readFileSync(path.join(__dirname, "../docs/launchevent.js"), "utf8");

function send({ body = "", html = body, subject = "", attachments = [], fail = null, throws = false }) {
  let handler, ready = false; const calls = [];
  const reply = (name, value, cb) => cb(fail === name ? { status: "failed" } : { status: "succeeded", value });
  const item = {
    getAttachmentsAsync: (cb) => { if (throws) throw new Error("x"); reply("attachments", attachments, cb); },
    subject: { getAsync: (cb) => reply("subject", subject, cb) },
    body: { getAsync: (type, cb) => reply(type, type === "html" ? html : body, cb) },
  };
  const Office = { onReady: () => { ready = true; }, context: { mailbox: { item } }, actions: { associate: (n, f) => { assert.equal(n, "onMessageSendHandler"); handler = f; } } };
  vm.runInNewContext(code, { Office }); // klasik Outlook gibi: window, document, module yok
  assert.ok(ready, "Office.onReady çağrılmazsa Outlook işleyiciyi hiç çalıştırmaz");
  handler({ completed: (o) => calls.push(o) });
  assert.equal(calls.length, 1, "completed tam bir kez çağrılmalı");
  return calls[0];
}
const file = { isInline: false }, inline = { isInline: true };

test("ek yoksa uyarır", () => {
  const r = send({ body: "Teklif ektedir." });
  assert.equal(r.allowEvent, false);
  assert.match(r.errorMessage, /"ektedir"/);
  assert.ok(r.errorMessage.length <= 500);
});
test("ek varsa gönderir", () => assert.equal(send({ body: "Teklif ektedir.", attachments: [inline, file] }).allowEvent, true));
test("imzadaki logo ek sayılmaz", () => assert.equal(send({ body: "Teklif ektedir.", attachments: [inline] }).allowEvent, false));
test("yapıştırılmış ekran görüntüsü", () => assert.equal(send({ body: "Ekran görüntüsünü gönderiyorum", attachments: [inline] }).allowEvent, true));
test("OneDrive linki ek sayılır", () => assert.equal(send({ body: "Dosya ekte", html: '<a href="https://1drv.ms/x">a</a>' }).allowEvent, true));
test("ekten söz edilmiyorsa gönderir", () => assert.equal(send({ body: "Merhaba" }).allowEvent, true));
for (const f of ["attachments", "subject", "text"]) test("hata olursa gönderir: " + f, () => assert.equal(send({ body: "ekte", fail: f }).allowEvent, true));
test("html okunamazsa yine uyarır", () => assert.equal(send({ body: "ekte", fail: "html" }).allowEvent, false));
test("istisna olursa gönderir", () => assert.equal(send({ throws: true }).allowEvent, true));
