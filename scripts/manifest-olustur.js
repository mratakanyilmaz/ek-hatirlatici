// Kullanım: node scripts/manifest-olustur.js https://ornek.com/ek-hatirlatici
const fs = require("node:fs");
const path = require("node:path");

const url = (process.argv[2] || "").replace(/\/+$/, "");
if (!/^https:\/\/[^\s"'<>&]+$/.test(url)) {
  console.error("docs klasörünün yayınlandığı https:// adresini verin.");
  process.exit(1);
}
const root = path.join(__dirname, "..");
const xml = fs.readFileSync(path.join(root, "kurulum/manifest.sablon.xml"), "utf8").replaceAll("@@URL@@", url);
fs.writeFileSync(path.join(root, "docs/manifest.xml"), xml);
console.log("docs/manifest.xml oluşturuldu: " + url);
