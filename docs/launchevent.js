/*
 * Ek Hatırlatıcı: gönderim anında, ekten söz eden ama eki olmayan mailleri yakalar.
 *
 * Bu dosya klasik Outlook'ta (Windows) tarayıcısız bir ortamda çalışır. Bu yüzden
 * DOM, import, async/await kullanılmaz ve sözdizimi ES5 düzeyinde tutulur. Klasik
 * Outlook'un eski sürümleri koşullu (? :) işleci içeren dosyayı yükleyemediği için o da kullanılmaz.
 * Mail içeriği hiçbir yere gönderilmez; tüm kontrol kullanıcının Outlook'unda yapılır.
 */
var EkHatirlatici = (function () {
  "use strict";

  // ---------------------------------------------------------------- metin hazırlığı

  var CHAR_MAP = {
    "İ": "i", "I": "i", "ı": "i", "Ş": "s", "ş": "s", "Ğ": "g", "ğ": "g",
    "Ü": "u", "ü": "u", "Ö": "o", "ö": "o", "Ç": "c", "ç": "c", "Â": "a", "â": "a",
    "Î": "i", "î": "i", "Û": "u", "û": "u",
    "\u2019": "'", "\u2018": "'", "\u00B4": "'", "`": "'",
    "\u00A0": " ", "\u2010": "-", "\u2011": "-", "\u2013": "-", "\r": "\n"
  };

  function compose(text) {
    text = String(text || "");
    if (text.normalize) return text.normalize("NFC");
    return text;
  }

  // Türkçe karakterleri sadeleştirir. Uzunluk değişmez; böylece eşleşmenin yeri
  // özgün metinde de aynıdır ve kullanıcıya kendi yazdığı ifade gösterilebilir.
  function fold(text) {
    var out = "";
    for (var i = 0; i < text.length; i++) {
      var ch = text.charAt(i);
      var mapped = ch.toLowerCase();
      if (CHAR_MAP.hasOwnProperty(ch)) mapped = CHAR_MAP[ch];
      if (mapped.length !== 1) mapped = ch;
      out += mapped;
    }
    return out;
  }

  // ------------------------------------------- alıntı, imza ve gizlilik notunu ayıklama

  var QUOTE_MARKERS = [
    /^[ \t>*_]*-{2,} ?(original message|forwarded message|ozgun ileti|orijinal ileti|orijinal mesaj|iletilen mesaj|iletilmis ileti)/m,
    // "Kimden: ... Gönderildi: ... Kime: ..." başlık bloğu
    /^[ \t>*_]*(from|kimden|gonderen)[*_ ]*:[\s\S]{1,300}?\b(sent|date|to|subject|gonderildi|gonderilme tarihi|gonderim tarihi|tarih|kime|konu)[*_ ]*:/m,
    /^[ \t>*_]*on [^\n]{5,200}\n?[^\n]{0,100}\bwrote:/m,
    /^[^\n]{5,250}\btarihinde\b[^\n]{0,200}\n?[^\n]{0,100}\byazdi:/m,
    /^>/m
  ];

  var FOOTER_MARKERS = [
    /^-- ?$/m,
    /^[ \t*_]*(yasal uyari|yasal bildirim|gizlilik (notu|bildirimi|uyarisi)|disclaimer|confidentiality notice|legal notice)[ \t*_]*(:|$)/m,
    // "Bu e-posta ve ekleri gizlidir..." gibi kalıplar: aynı yerde hem "mesaj ve ekleri" hem gizlilik dili aranır.
    /\b(e-?postalar|e-?posta|elektronik posta|e-?mail|mail|mesaj|mesaji|ileti|iletisi)(,| ve| ile| veya| ve\/veya| ya da) ?(varsa )?(ekleri|eklerinde|ekinde|ekindeki|ekli|ekteki|eki)\b[^\n]{0,300}\b(gizli|gizlidir|yasal|hukuki|sorumlu|sorumluluk|yetkili|yetkisiz|muhatab|muhatap|alicisi|alicisina|kisiye ozel|virus)/,
    /\b(e-?mail|message|communication)( message)?,? (and|or|including|with)( any| all| its)?( of its)? (attachments?|attached|enclosures?)\b[^\n]{0,300}\b(confidential|privileged|intended|unauthori[sz]ed|virus|recipient)/,
    /\b(bu|isbu) (e-?posta|mail|mesaj|ileti)[a-z]* (yanlislikla|sehven|hataen)\b/,
    /\breceived this (e-?mail|message|communication)[^\n]{0,30} in error\b/
  ];

  function earliest(folded, markers) {
    var cut = folded.length;
    for (var i = 0; i < markers.length; i++) {
      var m = markers[i].exec(folded);
      if (m && m.index < cut) cut = m.index;
    }
    return cut;
  }

  // ------------------------------------------------------------------- ifade kuralları

  // Tek başına ek anlamı taşıyan ifadeler.
  var STRONG = [
    /\bek'?[td]e(ki(ler)?(ni|nde|ne)?|dir|dirler|ydi)?\b/,                 // ekte, ek'te, ekteki, ektedir
    /\bekler'?de(ki(ler)?(ni)?|dir)?\b/,                                    // eklerde, eklerdeki
    /\bek(ler)?inde(ki(ler)?(ni)?|dir)?\b/,                                 // (mailin) ekinde, eklerinde
    /\bekli(dir)?( olarak| halde)?\b/,                                      // ekli dosya, eklidir
    /\bek(ler)?i? (inceleyebilir|inceleyiniz|incelemenizi|bulabilir|gorebilir|bakabilir)/,
    /\bekleri(ni)? (inceleyebilir|inceleyiniz|incelemenizi|bulabilir|gorebilir)/,
    /\bilisik(te(ki|dir)?|tir)\b/,                                          // ilişikte, ilişiktedir
    /\bilistir(dim|dik|iyorum|iyoruz|ilmistir|ildi)\b/,                     // iliştirdim
    /^[ \t]*ek(ler)?([ -]?\d{1,2})?[ \t]*[:)]/m,                            // "Ek: teklif.pdf", "Ek-1:"
    /\bek-\d{1,2}\b/,
    /\bek \d{1,2}'/,                                                        // Ek 1'de
    /\bat(t)?ach(ment)?( |')?(ta|te|da|de|taki|teki|daki|deki|li|ladim|liyorum|ledim|liyorum)\b/,
    /\bat(t)?ach(ment)? (ettim|ediyorum|ettik|ediyoruz)\b/,
    /\b(please|pls) (find|see|check|review)[^.\n]{0,40}\b(attach(ed|ment|ments)|enclosed)\b/,
    /\b(see|find|i have|i've|we have|we've|i|we) attached\b/,
    /\battached (is|are|you|please|here|file|files|document|documents|report|invoice|proposal|contract|pdf|excel|spreadsheet|presentation|image|images|photo|photos|picture|screenshot|copy|version|draft|for)\b/,
    /\b(is|are|it's) (also )?attached(?! to)\b/,
    /\b(i am|i'm|we are|we're|am) attaching\b/,
    /^[ \t]*attached\b/m,
    /\b(in|as|see|the|open|review|check) (an |the )?attachments?\b/,
    /\bpfa\b/,
    /\benclosed (is|are|please|you|file|document)\b/
  ];

  // Fiil tek başına yeterli değil: "sizi gruba ekledim", "bilgi iletiyorum" gibi
  // cümlelerde uyarmamak için aynı cümlede bir belge adı da aranır.
  var DOCUMENT_NOUN = /\b(dosya|belge|dokuman|evrak|rapor|teklif(?!te bulun)|fatura|proforma|irsaliye|sozlesme|sunum|tablo|excel|pdf|word|liste|form(?!at|ul)|dekont|cizim|katalog|sartname|tutanak|ozgecmis|cv|fotograf|resim|resmi(?! )|resmini|gorsel|ekran goruntu|brosur|makbuz|ekstre|bordro|sertifika|taslag|taslak|numune formu)[a-z]*('[a-z]+)?\b/;
  var IMAGE_NOUN = /\b(fotograf|resim|resmini|gorsel|ekran goruntu)/;
  var SEND_VERB = /\b(ekledim|ekledik|ekliyorum|ekliyoruz|eklenmistir|gonderiyorum|gonderiyoruz|yolluyorum|yolluyoruz|iletiyorum|iletiyoruz|paylasiyorum|paylasiyoruz|sunuyorum|sunuyoruz|sunariz|sunarim|atiyorum)\b/;

  // Belge başka bir yerden paylaşılıyor ya da başka bir yere ekleniyorsa uyarma.
  var ELSEWHERE = /https?:|www\.|\b(link|baglanti)[a-z]*\b|\b(drive|onedrive|sharepoint|teams|whatsapp|wetransfer|dropbox|sistem|portal|takvim|grub|grup|klasor)[a-z]*('[a-z]+)?\b/;

  // "Ekte dosya yok", "eki göremedim", "no attachment": karşı tarafın unuttuğu ekten söz ediliyor.
  var NEGATED = [
    /\bek(te|ler|leri|lerde|i|inde)?\b(?![^.\n,]{0,30}(iyor(um|uz)|dir|dim|dik)\b[^.\n,]{0,30} yok)[^.\n,]{0,30}\b(yok|yoktu|goremedim|goremedik|goremiyorum|bulamadim|bulamadik|gelmemis|gelmedi|gorunmuyor|acilmiyor|acilmadi|acamadim|acamiyorum|unutmussunuz|unutmussun)\b/,
    /\b(no|without( an| any)?|missing|forgot the|didn't (find|see|get)( the| any)?|don't see( the| any)?|can(no|')t (open|see|find)( the| any)?) attach(ment|ments|ed)\b/,
    /\bekli (degil|olmayan)/
  ];

  var FILE_LINK = /https?:\/\/[^\s"'<>]*(1drv\.ms|sharepoint\.com|onedrive\.live\.com|drive\.google\.com|docs\.google\.com|dropbox\.com|wetransfer\.com|we\.tl|icloud\.com)/i;

  function sentences(folded) {
    var parts = [], re = /[.!?]+(?=\s)|\n+/g, start = 0, m;
    while ((m = re.exec(folded))) {
      parts.push({ start: start, text: folded.slice(start, m.index) });
      start = m.index + m[0].length;
    }
    parts.push({ start: start, text: folded.slice(start) });
    return parts;
  }

  function anyMatch(text, patterns) {
    for (var i = 0; i < patterns.length; i++) {
      var m = patterns[i].exec(text);
      if (m) return m;
    }
    return null;
  }

  function scan(original) {
    var folded = fold(original), parts = sentences(folded), weak = null;
    for (var i = 0; i < parts.length; i++) {
      var s = parts[i], m;
      if (anyMatch(s.text, NEGATED)) continue;
      m = anyMatch(s.text, STRONG);
      if (m) return result(original, s.start + m.index, m[0], false);
      if (!weak) {
        var verb = SEND_VERB.exec(s.text);
        // İki nokta ile biten cümlenin ardından gelen satır da (genelde link) hesaba katılır.
        var next = "";
        if (/:\s*$/.test(s.text) && parts[i + 1]) next = parts[i + 1].text;
        if (verb && DOCUMENT_NOUN.test(s.text) && !ELSEWHERE.test(s.text) && !ELSEWHERE.test(next)) {
          weak = result(original, s.start + verb.index, verb[0], IMAGE_NOUN.test(s.text));
        }
      }
    }
    return weak;
  }

  function result(original, index, matched, aboutImage) {
    var phrase = original.substr(index, matched.length).replace(/\s+/g, " ").replace(/^ | ?[:)]?$/g, "");
    return { phrase: phrase, aboutImage: aboutImage };
  }

  /**
   * Yazılan metinde ekten söz edilip edilmediğini bulur.
   * @returns {{mention: ?{phrase: string, aboutImage: boolean}, hasQuote: boolean, hasFileLink: boolean}}
   */
  function analyze(subject, body) {
    var text = compose(body), folded = fold(text);
    var quoteAt = earliest(folded, QUOTE_MARKERS);
    var end = Math.min(quoteAt, earliest(folded.slice(0, quoteAt), FOOTER_MARKERS));
    var own = text.slice(0, end);
    var mention = scan(own);

    // Yanıtlarda konu satırı eski yazışmadan gelir; yalnızca yeni maillerde bakılır.
    var subj = compose(subject);
    if (!mention && !/^\s*(re|fw|fwd|ynt|yan|ilt|cvp)\s*:/.test(fold(subj))) mention = scan(subj);

    return { mention: mention, hasQuote: quoteAt < folded.length, hasFileLink: FILE_LINK.test(own) };
  }

  // OneDrive/SharePoint ekleri maile bağlantı olarak girer ve düz metinde adresi görünmeyebilir.
  function htmlHasFileLink(html, hasQuote) {
    html = String(html || "");
    var marker = /divRplyFwdMsg|appendonsend|gmail_quote|mail-editor-reference-message-container|<blockquote|border-top:\s*solid #(E1E1E1|B5C4DF)/i.exec(html);
    if (hasQuote && !marker) return false; // eski yazışmadaki bir link bizi yanıltmasın
    if (marker) html = html.slice(0, marker.index);
    return FILE_LINK.test(html);
  }

  function warningFor(mention) {
    return "Mailinizde \"" + mention.phrase + "\" ifadesi geçiyor ama ekli dosya yok. " +
      "Eki unuttuysanız göndermeyi iptal edip dosyayı ekleyin. " +
      "Ek gerekmiyorsa maili bu haliyle gönderebilirsiniz.";
  }

  // ------------------------------------------------------------------- Outlook bağlantısı

  function onMessageSendHandler(event) {
    var item, finished = false, attachments, subject, body;

    function finish(options) {
      if (finished) return;
      finished = true;
      event.completed(options);
    }
    function allow() { finish({ allowEvent: true }); }

    // Beklenmeyen her hatada maile izin verilir: hatırlatıcı, gönderimi asla engellememeli.
    function guard(callback) {
      return function (res) {
        if (finished) return;
        try {
          if (res.status !== "succeeded") return allow();
          callback(res.value);
        } catch (e) {
          allow();
        }
      };
    }

    function decide() {
      if (attachments === undefined || subject === undefined || body === undefined) return;
      var found = analyze(subject, body);
      if (!found.mention || found.hasFileLink) return allow();
      if (found.mention.aboutImage && attachments.length > 0) return allow(); // görsel metne yapıştırılmış
      item.body.getAsync("html", function (res) {
        var linked = false;
        try {
          linked = res.status === "succeeded" && htmlHasFileLink(res.value, found.hasQuote);
        } catch (e) { /* bağlantı kontrolü yapılamadıysa uyarı yine gösterilir */ }
        if (linked) return allow();
        finish({ allowEvent: false, errorMessage: warningFor(found.mention) });
      });
    }

    // Beklemeyi kısaltmak için üç bilgi aynı anda istenir (Outlook'un eşzamanlı çağrı sınırı 3'tür).
    // Gerçek bir ek bulunursa diğer yanıtlar beklenmeden mail gönderilir.
    try {
      item = Office.context.mailbox.item;
      item.getAttachmentsAsync(guard(function (value) {
        for (var i = 0; i < value.length; i++) {
          if (!value[i].isInline) return allow();
        }
        attachments = value; // yalnızca metin içi görseller
        decide();
      }));
      item.subject.getAsync(guard(function (value) { subject = value || ""; decide(); }));
      item.body.getAsync("text", guard(function (value) { body = value || ""; decide(); }));
    } catch (e) {
      allow();
    }
  }

  return { analyze: analyze, htmlHasFileLink: htmlHasFileLink, onMessageSendHandler: onMessageSendHandler };
})();

if (typeof Office !== "undefined") {
  // Web, Mac ve yeni Outlook'ta Office.js, bu çağrı yapılmadan başlatmayı tamamlamaz;
  // o zaman olay işleyicisi hiç çalışmaz ve Outlook "beklenenden uzun sürüyor" der.
  Office.onReady();
  Office.actions.associate("onMessageSendHandler", EkHatirlatici.onMessageSendHandler);
}
if (typeof module !== "undefined" && module.exports) {
  module.exports = EkHatirlatici;
}
