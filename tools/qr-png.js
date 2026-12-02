// Erzeugt QR-Code-PNGs: node qr-png.js <Zielordner> <TOKEN> [<TOKEN> ...]
const QRCode = require("qrcode");
const path = require("path");
const [dir, ...tokens] = process.argv.slice(2);
(async () => {
  for (const t of tokens) {
    if (!/^HD-[0-9A-F]+$/.test(t)) throw new Error("Ungültiger Token: " + t);
    await QRCode.toFile(path.join(dir, t + ".png"), t, { width: 400, margin: 2, errorCorrectionLevel: "M" });
  }
})().catch(e => { console.error(e.message); process.exit(1); });
