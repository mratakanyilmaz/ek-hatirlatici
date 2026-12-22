# Ek Hatırlatıcı

Mailde "ektedir", "ekteki dosya", "raporu gönderiyorum", "please find attached" gibi bir ifade geçiyor ama ekli dosya yoksa, Gönder'e basıldığında uyaran Outlook eklentisi. Uyarıya rağmen mail olduğu gibi gönderilebilir.

*English: an Outlook add-in that warns you before sending when your message mentions an attachment (in Turkish or English) but has none. The warning text is in Turkish. To install, download the [manifest](https://mratakanyilmaz.github.io/ek-hatirlatici/manifest.xml) and add it as a custom add-in at <https://aka.ms/olksideload>.*

> İlk sürüm: web'deki Outlook'ta denendi. Windows ve Mac uygulamalarında henüz denenmedi.

## Nerede çalışır?

Microsoft 365 (Exchange Online) hesabıyla: web'deki Outlook, yeni Outlook (Windows), klasik Outlook (Windows, sürüm 2206 ve sonrası) ve Outlook (Mac, 16.65 ve sonrası). Telefon uygulamalarında çalışmaz; Microsoft gönderim anı kontrolünü mobilde desteklemiyor.

## Kurulum

### Kendi hesabınıza

1. [manifest.xml](https://mratakanyilmaz.github.io/ek-hatirlatici/manifest.xml) dosyasını indirin (sağ tık > Farklı kaydet).
2. Tarayıcıda <https://aka.ms/olksideload> adresini açın. Web'deki Outlook ve birkaç saniye sonra eklenti penceresi açılır.
3. **My add-ins** (Eklentilerim) > **Custom Addins** (Özel eklentiler) > **Add a custom add-in** > **Add from File** yolunu izleyip dosyayı seçin.
4. Kendinize "Rapor ektedir" yazan, eki olmayan bir mail gönderin. Uyarı çıkmalıdır.

Eklenti masaüstü Outlook'a da gelir; klasik Outlook'ta görünmesi 24 saati bulabilir. Seçenek görünmüyorsa yöneticiniz özel eklentileri kapatmış olabilir.

### Tüm şirkete

Microsoft 365 yöneticisi, yönetim merkezinde **Settings > Integrated apps > Upload custom apps** ile aynı dosyayı yükler.

### Kendi adresinizden yayınlamak

Yukarıdaki dosyayla kurulan eklenti, kodunu bu deponun GitHub Pages adresinden yükler; buradaki güncellemeler kullanıcılara kendiliğinden ulaşır. Kodu kendiniz denetlemek isterseniz depoyu çatallayın (fork), `docs` klasörünü kendi https adresinizde yayınlayın ve manifest dosyasını yeniden üretin:

```
node scripts/manifest-olustur.js https://ADRESINIZ
npx office-addin-manifest validate docs/manifest.xml
```

## Nasıl karar verir?

- İmzadaki logolar ve metne yapıştırılmış görseller ek sayılmaz. OneDrive, SharePoint, Google Drive, Dropbox ve WeTransfer bağlantıları ek sayılır.
- Yanıtlardaki eski yazışmalar ve "Bu e-posta ve ekleri gizlidir" türü notlar dikkate alınmaz.
- Alıntılanan mailin altına veya arasına yazılan yanıtlar kontrol edilmez.
- Bir hata olursa mail engellenmez.
- Mail içeriği hiçbir sunucuya gönderilmez. Eklentinin izni yalnızca açık olan maili okumaktır (`ReadItem`).

Yeni ifade eklemek için `docs/launchevent.js` içindeki `STRONG`, `DOCUMENT_NOUN` ve `SEND_VERB` listelerini düzenleyip `npm test` çalıştırın.

## Lisans

[MIT](LICENSE)
