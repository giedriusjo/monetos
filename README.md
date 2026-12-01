# 2 € proginių monetų kolekcija

Statinis puslapis (GitHub Pages), kuris rodo ir keičia tavo Google Sheets lentelę („Euro“ lapą) per Google Apps Script. Claude nereikia.

- Kainos langelis: paspaudus keičiasi spalva: balta (neturiu) → žalia (turiu) → pilka (laukiu).
- Tema: paspaudus galima ją pakeisti (Enter išsaugo, Esc atšaukia).
- „Redaguoti“: paspaudus eilutę galima keisti visus laukus.
- Pakeitimai iš karto įrašomi į Google Sheets. Jei ryšio nėra, jie palaukia ir išsiunčiami vėliau.
- Ateities metai paslėpti, juos įjungia mygtukas „Ateities metai“.
- Monetų nuo 2026 m. nuotraukos: maža apvali nuotrauka prie temos, paspaudus – didelė.
- Galima įdiegti telefone kaip programėlę. Ji veikia ir be interneto: rodo paskutinę kopiją, o pakeitimus išsiunčia atsiradus ryšiui.

## Failai

| Failas | Kam skirtas |
|---|---|
| `index.html` | Pats puslapis (keliamas į GitHub) |
| `Code.gs` | Google Apps Script kodas (įklijuojamas į lentelę, į GitHub kelti nebūtina) |
| `manifest.webmanifest`, `sw.js`, `icon-*.png`, `apple-touch-icon.png` | Programėlės diegimui telefone ir darbui be interneto |

## 1. Google Apps Script (vieną kartą)

1. Atidaryk savo Google Sheets lentelę → **Plėtiniai (Extensions) → Apps Script**.
2. Ištrink, kas parašyta `Code.gs`, ir įklijuok šios saugyklos `Code.gs` turinį. Išsaugok (Ctrl+S).
3. Viršuje funkcijų sąraše pasirink **setup** ir spausk **Run**. Google paprašys leidimo:
   - pasirink savo paskyrą;
   - jei rodo „Google hasn't verified this app“, spausk **Advanced → Go to … (unsafe)**. Tai tavo paties scenarijus;
   - spausk **Allow**.
4. Apačioje, **Execution log**, bus eilutė `Slaptas raktas: …`. Nusikopijuok tą raktą.
5. **Deploy → New deployment**, tipas **Web app**:
   - *Execute as*: **Me**
   - *Who has access*: **Anyone**
   - **Deploy**, tada nusikopijuok **Web app URL** (baigiasi `/exec`).

> Pakeitus `Code.gs`, reikia **Deploy → Manage deployments → ✎ → Version: New version → Deploy**, kad pakeitimai įsigaliotų. Nuoroda lieka ta pati.

## 2. GitHub Pages

1. GitHub'e sukurk naują saugyklą (pvz., `monetos`) ir įkelk **visus** failus, išskyrus `Code.gs` (jį galima, bet nebūtina).
2. **Settings → Pages → Source: Deploy from a branch**, šaka `main`, aplankas `/ (root)` → **Save**.
3. Po minutės puslapis bus adresu `https://<tavo-vardas>.github.io/monetos/`.

## 3. Prijungimas

Atidaryk puslapį. Pirmą kartą atsidarys „Prijungimas prie Google Sheets“. Įrašyk:
- **Apps Script nuorodą** (…/exec)
- **Slaptą raktą**

Jie išsaugomi tik toje naršyklėje, todėl kiekviename įrenginyje (telefone, kompiuteryje) juos reikia įvesti vieną kartą. Vėliau juos galima pakeisti mygtuku **Nustatymai**.

Jei nenori kiekvienąkart vesti nuorodos, ją gali įrašyti `index.html` faile, eilutėje `const CONFIG={API_URL:''}`. **Slapto rakto į failą nerašyk**, nes vieša GitHub saugykla matoma visiems.

## 4. Įdiegimas telefone (programėlė)

- **Android (Chrome):** atidaryk puslapį → meniu ⋮ → **Įdiegti programą** / **Pridėti prie pradžios ekrano**.
- **iPhone (Safari):** atidaryk puslapį → **Bendrinti** → **Pridėti prie pradžios ekrano**.

Programėlė atsidaro be naršyklės juostos. Be interneto ji rodo paskutinį kartą įkeltą sąrašą. Pakeitimai palaukia ir išsiunčiami, kai atsiranda ryšys.

> Pakeitus `index.html` ar kitus failus GitHub'e, `sw.js` faile padidink `VERSION` (pvz., `v2`). Tada telefonas tikrai gaus naujausią versiją.

## Nuotraukos

- Nuotraukų nuorodos laikomos „Euro“ lapo **I stulpelyje**. Jos rodomos tik 2026 m. ir vėlesnėms monetoms.
- `setup()` įjungia savaitinį automatinį pildymą (pirmadieniais apie 6 val.). Apps Script peržiūri oficialų ECB puslapį `comm_<metai>` ir įrašo nuotrauką ten, kur I langelis tuščias, o šalis ir tema sutampa.
- Iš karto užpildyti galima per **Nustatymai → Užpildyti nuotraukas dabar**.
- Ateities monetų ECB dažnai dar neturi. Tada nuotraukos nebus, kol jos nepaskelbs. Bet kokią nuorodą (pvz., iš Numista) gali įrašyti ir ranka: I stulpelyje arba puslapyje per **Redaguoti → Nuotraukos nuoroda**.
- Ranka įrašytų nuorodų automatinis pildymas neliečia.

## Saugumas

- Be slapto rakto Apps Script nieko neparodo ir nieko nekeičia.
- Puslapis keičia tik „Euro“ lapo langelius A–D (ir E–H vienai dvigubai eilutei). Prieš kiekvieną pakeitimą patikrina, ar toje eilutėje vis dar ta pati šalis. Jei eilutės pasislinko, pakeitimas praleidžiamas.
- Jei raktas nutekėtų: Apps Script → **Project Settings → Script Properties**, ištrink `TOKEN`, vėl paleisk `setup()` ir įvesk naują raktą puslapyje.

## Naujos monetos

Puslapis rodo viską, kas yra „Euro“ lape. Naują metų skyrių ar monetą pridėk lentelėje tuo pačiu formatu:

- eilutė `Year 2027 total:`, tuščia eilutė, eilutė su `2027` A stulpelyje;
- monetų eilutės: A pastaba / data, B šalis, C kaina (fono spalva = būsena), D tema;
- Vokietijai 5 eilutės su raidėmis A, D, G, J, F C stulpelyje.

Puslapyje spausk **Atnaujinti** arba tiesiog grįžk į jį.
