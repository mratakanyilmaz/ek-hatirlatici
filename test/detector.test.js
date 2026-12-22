const test = require("node:test");
const assert = require("node:assert");
const { analyze, htmlHasFileLink } = require("../docs/launchevent.js");
const hit = (b, s = "") => { const r = analyze(s, b); return !!r.mention && !r.hasFileLink; };

const WARN = [
  "Merhaba, teklifimiz ektedir.", "Dosya ekte.", "EKTEKİ dosyayı inceler misiniz?", "Raporu ek'te bulabilirsiniz.",
  "Fatura ek’tedir.", "Ekli dosyada detaylar var.", "Sözleşme EKLİDİR.", "Bu mailin ekinde fiyat listesi var.",
  "İLİŞİKTE sunulmuştur.", "ilisikteki belge", "Dosyayı iliştirdim.", "Ekler:\nteklif.pdf", "Ek-1'de görebilirsiniz.",
  "Raporu gönderiyorum, iyi çalışmalar.", "Teklifimizi iletiyorum.", "Faturayı ekledim.", "dosyayi gonderiyorum",
  "PDF'i paylaşıyorum.", "Attach'te bulabilirsin", "Dosyayı attach ettim", "Göndermiş olduğunuz form doldurulup ekte iletilmiştir.",
  "Gizlilik sözleşmesi ektedir.", "Please find attached the report.", "I've attached the invoice.", "See the attachment.",
  "PFA", "Attached is the contract.", "I'm attaching the file", "The file is attached.", "Bu maili ve ekteki dosyayı Ali'ye iletir misin?",
  "Raporu ekte gönderiyorum, acelesi yok.", "Raporu ekte gönderiyorum acelesi yok.", "Ekteki dosyada sorun yok.", "Merhaba Ayşe Hanım, istediğiniz belgeler ektedir, eksik yok.", "Güncel fiyat listemizi ekte bilginize sunarım.", "Imzali sozlesme ekte yer almaktadir",
  "Eklemeyi unutmuşum, dosya şimdi ekte.", "Ekran görüntüsünü gönderiyorum",
  "Teklifimiz ektedir\n\nSaygılarımla\nBu e-posta ve ekleri gizlidir.",
  "Teklif ekte\u0301dir ekte".normalize("NFD"), "Sunumu atıyorum".normalize("NFD"),
];
const QUIET = [
  "", "Merhaba, yarın görüşelim.", "Ek olarak şunu belirteyim: toplantı 3'te.", "Sizi gruba ekledim.", "Ahmet'i CC'ye ekledim.",
  "Toplantıyı takviminize ekledim.", "Raporu takvime ekledim.", "Ekip olarak hazırız, ekiple konuştum.", "Ekim ayında ekonomi", "Ekin Bey aradı, Ekin'de kaldı",
  "Ekranda görünüyor, ekmek aldım", "Ek süre talep ediyoruz, ek 2 gün yeterli.", "Bilgilerinizi iletiyorum.", "Selamlarımı iletiyorum",
  "Raporu dün göndermiştim.", "Dosyayı bekliyorum, gönderir misiniz?", "Ekte dosya yok, tekrar atar mısınız?", "Ekte bir şey göremedim.",
  "Ek gelmemiş.", "Ekte herhangi bir dosya bulamadım.", "Mailde ek yok sanırım", "Eki açamadım", "Seneye tek teklif bekliyoruz", "Yeni özellikler ekledik", "Eklenti kurulumunu anlatır mısın?", "There was no attachment.", "I can't open the attachment", "He is very attached to the idea.",
  "Raporu şu linkten paylaşıyorum", "Dosyayı paylaşıyorum:\nhttps://example.com/x", "Dosyayı sisteme ekledim.",
  "Teşekkürler.\n\nBu e-posta ve ekleri gizlidir, yalnızca alıcısına özeldir.",
  "Teşekkürler.\nYASAL UYARI: Bu mesajın ekinde yer alan bilgiler gizlidir.",
  "Tamam\nBu elektronik posta mesajı ve ekleri kişiye özel ve gizli olup",
  "Tamam\nBu mesajı yanlışlıkla aldıysanız ekli dosyaları siliniz.",
  "OK\nThis e-mail and any attachments are confidential.", "Ok\nThis message, including any attachments, is intended only for the recipient",
  "Tamamdır.\n\nKimden: Ali <a@x.com>\nGönderildi: 1 Aralık 2026\nKime: B\nKonu: Teklif\n\nTeklif ektedir.",
  "Ok, thanks\n\nFrom: Ali\nSent: Monday\nTo: B\nSubject: X\n\nPlease find attached",
  "Tamam\n\nAli <a@x.com>, 5 Oca 2026 Pzt, 10:00 tarihinde şunu yazdı:\n> ekte", "Ok\nOn Mon, Jan 5, 2026 at 10:00 Ali <a@x.com> wrote:\nattached is",
  "Tamam\n-----Özgün İleti-----\nektedir", "Dosya ekte: https://firma.sharepoint.com/:x:/s/abc",
];
for (const b of WARN) test("uyarır: " + b.slice(0, 60), () => assert.equal(hit(b), true));
for (const b of QUIET) test("susar: " + b.slice(0, 60), () => assert.equal(hit(b), false));

test("konu yalnızca yeni mailde", () => {
  assert.equal(hit("Merhaba", "Teklif ektedir"), true);
  assert.equal(hit("Merhaba", "YNT: Teklif ektedir"), false);
  assert.equal(hit("Merhaba", "İLT: Teklif ektedir"), false);
});
test("ifade özgün yazımıyla döner", () => assert.equal(analyze("", "Belge İLİŞİKTE sunulur").mention.phrase, "İLİŞİKTE"));
test("html bulut linki", () => {
  const l = '<a href="https://firma-my.sharepoint.com/x">T.docx</a>';
  assert.equal(htmlHasFileLink(l, false), true);
  assert.equal(htmlHasFileLink('<p>a</p><div id="divRplyFwdMsg">' + l, true), false);
  assert.equal(htmlHasFileLink("<p>a</p>" + l, true), false);
});
test("çok uzun metin hızlı işlenir", () => {
  for (const chunk of ["tarihinde ", "kimden: ", "on ", "e-posta ve ekleri ", "a", "\n", "ekte yok ", "ekte iyorum ", "> x\n", "kimden:\n"]) {
    const t = Date.now(); analyze("", chunk.repeat(Math.ceil(300000 / chunk.length)));
    assert.ok(Date.now() - t < 2000, JSON.stringify(chunk) + " " + (Date.now() - t) + "ms");
  }
});
