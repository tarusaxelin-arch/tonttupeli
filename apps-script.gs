/**
 * Etsi tontut! - pisteiden tallennus ja lähetys sähköpostiin.
 *
 * Asennus:
 * 1. Avaa uusi Google Sheet (sheets.new) ja nimeä se esim. "Tonttupeli tulokset".
 * 2. Laajennukset > Apps Script. Poista valmis koodi ja liitä tämä tilalle. Tallenna.
 * 3. Ota käyttöön > Uusi käyttöönotto > tyyppi "Verkkosovellus".
 *    - Suorita käyttäjänä: Minä
 *    - Käyttöoikeus: Kuka tahansa
 * 4. Hyväksy oikeudet (Sheet + sähköpostin lähetys) ja kopioi verkkosovelluksen URL.
 */

const PELIN_OSOITE = "https://tarusaxelin-arch.github.io/tonttupeli/";
const LAHETTAJAN_NIMI = "Etsi tontut!";

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const email = String(data.email || "").trim().toLowerCase();
    const max = clampInt(data.max, 1, 100);
    const score = clampInt(data.score, 0, max);

    if (!/^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(email) || email.length > 120) {
      return json({ ok: false, error: "email" });
    }

    // Sama osoite voi lähettää korkeintaan kerran 30 sekunnissa (roskapostisuoja)
    const cache = CacheService.getScriptCache();
    if (cache.get(email)) return json({ ok: false, error: "wait" });
    cache.put(email, "1", 30);

    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheets()[0];
    if (sheet.getLastRow() === 0) sheet.appendRow(["Aika", "Sähköposti", "Pisteet", "Maksimi"]);
    sheet.appendRow([new Date(), email, score, max]);

    MailApp.sendEmail({
      to: email,
      name: LAHETTAJAN_NIMI,
      subject: `Tonttupelin pisteesi: ${score}/${max}`,
      htmlBody: viesti(score, max),
    });
    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: "server" });
  }
}

function viesti(score, max) {
  const r = score / max;
  const kommentti =
    r === 1  ? "Täydellinen tulos! Yksikään tonttu ei jäänyt piiloon." :
    r >= .75 ? "Tarkat silmät! Melkein kaikki tontut löytyivät." :
    r >= .5  ? "Hyvä suoritus! Saisitko seuraavalla kerralla vielä enemmän?" :
               "Tontut olivat tällä kertaa ovelia. Kokeile uudelleen!";
  return `
    <div style="font-family:Arial,sans-serif;max-width:480px;margin:auto;text-align:center;color:#12261c">
      <h1 style="color:#c1121f">Etsi tontut!</h1>
      <p style="font-size:18px">Löysit</p>
      <p style="font-size:56px;font-weight:bold;margin:0;color:#c1121f">${score}/${max}</p>
      <p style="font-size:18px">tonttua.</p>
      <p style="font-size:16px">${kommentti}</p>
      <p><a href="${PELIN_OSOITE}" style="display:inline-block;background:#e63946;color:#fff;padding:12px 28px;border-radius:999px;text-decoration:none;font-weight:bold">Pelaa uudelleen</a></p>
      <p style="font-size:14px;color:#666">Hyvää joulua!</p>
    </div>`;
}

function clampInt(v, min, max) {
  const n = Math.round(Number(v));
  return isNaN(n) ? min : Math.min(max, Math.max(min, n));
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
