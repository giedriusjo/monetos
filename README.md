# 2 € monetų kolekcija

- `index.html` – kolekcijos puslapis (metai kaip akordeonai, spalvos: balta → pilka → žalia, kainos įvedimas ilgai palaikius kainos langelį,
  monetų nuotraukos iš I stulpelio su mygtuku „Nuotraukos“ joms įjungti/išjungti).
- `Code.gs` – Google Apps Script, prikabintas prie lentelės (Extensions → Apps Script):
  naujienų tikrinimas, perkėlimas į „Euro“, savaitinis laikmatis ir Web app puslapiui.
- `apple-touch-icon.png`, `favicon.png` – ikonos.

## Kaip puslapis jungiasi prie lentelės
- Claude viduje – per Claude jungtis.
- GitHub'e – per Apps Script Web app (doGet skaito, doPost įrašo).

### Web app įjungimas (vieną kartą)
1. Lentelėje: Extensions → Apps Script → įklijuok `Code.gs` → 💾.
2. Deploy → New deployment → ⚙ Web app.
   Execute as: **Me**, Who has access: **Anyone** → Deploy → leisk prieigą.
3. Nukopijuok Web app URL (baigiasi `/exec`).
4. Lentelėje: meniu „2 € monetos“ → „Puslapio (Web app) slaptažodis“ – nusikopijuok slaptažodį.
5. Atidaryk puslapį, paspausk „Sheets: neprijungta…“ ir įvesk URL bei slaptažodį.
   Arba vieną kartą atidaryk: `…/index.html#api=<URL>&key=<slaptažodis>`.

Pakeitus `Code.gs`: Deploy → Manage deployments → ✏ → Version: New version → Deploy (URL nesikeičia).
