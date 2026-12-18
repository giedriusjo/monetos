# 2 € monetų kolekcija

- `index.html` – kolekcijos puslapis (GitHub Pages). Veikia ir be interneto (`sw.js`).
  Spalvos: dvigubas bakstelėjimas ant kainos – balta → pilka → žalia.
  Kaina: ilgai palaikyk kainos langelį → atsidaro klaviatūra; kaina visada su €.
  Trynimas: brauk eilutę į kairę → „Ištrinti“ (5 s galima atšaukti); arba „Redaguoti“ → „Ištrinti“.
  Nuotraukos: „Nustatymai“ → „Rodyti monetų nuotraukas“; paspaudus nuotrauką – padidinta.
- `sw.js` – darbas be interneto. Pakeitus failus, jame padidink `VERSION`.
- `Code.gs` – Google Apps Script prie lentelės (Extensions → Apps Script):
  - A dalis: tarpininkas puslapiui (doGet/doPost, slaptas raktas), nuotraukų pildymas iš ECB (`fillPhotos`);
  - B dalis: meniu „2 € monetos“ – naujienų tikrinimas (zwei-euro.com) į skirtuką „Naujienos“,
    pažymėtų monetų perkėlimas į „Euro“, savaitinis tikrinimas.

## Pirmas įdiegimas
1. Lentelėje: Extensions → Apps Script → įklijuok `Code.gs` → 💾.
2. Paleisk `setup()` (Run) – žurnale bus slaptas raktas (vėliau jį rodo ir meniu „2 € monetos“ → „Puslapio slaptas raktas“).
3. Deploy → New deployment → Web app: Execute as **Me**, Who has access **Anyone** → nukopijuok /exec nuorodą.
4. Puslapyje: „Nustatymai“ → įvesk nuorodą ir raktą.

## Atnaujinus `Code.gs`
Deploy → Manage deployments → ✏️ → Version: **New version** → Deploy (nuoroda nesikeičia).
