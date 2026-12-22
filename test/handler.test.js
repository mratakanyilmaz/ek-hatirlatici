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

// Yanıtlar gerçek Outlook'taki gibi sonradan ve farklı sıralarla gelir.
function sendAsync(order, attachments) {
  let handler; const calls = [], pending = {}; let open = 0, peak = 0;
  const ask = (name, value) => (...args) => {
    peak = Math.max(peak, ++open);
    pending[name] = () => { open--; args[args.length - 1]({ status: "succeeded", value }); };
  };
  const item = {
    getAttachmentsAsync: ask("attachments", attachments),
    subject: { getAsync: ask("subject", "") },
    body: { getAsync: (type, cb) => ask(type, "Teklif ektedir.")(cb) },
  };
  const Office = { onReady() {}, context: { mailbox: { item } }, actions: { associate: (n, f) => { handler = f; } } };
  vm.runInNewContext(code, { Office });
  handler({ completed: (o) => calls.push(o) });
  const counts = order.map((name) => { if (pending[name]) pending[name](); return calls.length; });
  return { calls, counts, peak };
}
const ORDERS = [["attachments", "subject", "text"], ["attachments", "text", "subject"], ["subject", "attachments", "text"],
  ["subject", "text", "attachments"], ["text", "attachments", "subject"], ["text", "subject", "attachments"]];
for (const order of ORDERS) test("yanıt sırası: " + order.join(", "), () => {
  const missing = sendAsync([...order, "html"], []);
  assert.equal(missing.calls.length, 1);
  assert.equal(missing.calls[0].allowEvent, false);
  assert.ok(missing.peak <= 3, "Outlook en fazla 3 eşzamanlı çağrıya izin verir");
  const attached = sendAsync([...order, "html"], [file]);
  assert.equal(attached.calls.length, 1);
  assert.equal(attached.calls[0].allowEvent, true);
  assert.equal(attached.counts[order.indexOf("attachments")], 1, "ek bulununca diğer yanıtlar beklenmemeli");
});
