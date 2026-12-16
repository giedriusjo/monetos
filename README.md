# 2 € monetų kolekcija

- `index.html` – kolekcijos puslapis (akordeonai pagal metus, būsenos spalvos, kainos įvedimas ilgai palaikius kainos langelį telefone).
  Sinchronizacija su Google Sheets veikia, kai puslapis atidarytas Claude viduje (per Claude jungtis).
- `Code.gs` – Google Apps Script, prikabintas prie lentelės (Extensions → Apps Script):
  - „Patikrinti naujienas dabar“ – renka zwei-euro.com naujienas į skirtuką „Naujienos“;
  - „Perkelti pažymėtas į „Euro““ – perkelia pažymėtas monetas į skirtuką „Euro“;
  - „Įjungti savaitinį tikrinimą“ – automatinis tikrinimas pirmadieniais.

Pastaba: veikia tik kodas, įklijuotas Apps Script lange prie lentelės; `Code.gs` čia yra kopija.
