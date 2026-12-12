# Execuție bugetară — machetă CAS

Aplicație statică (fără server) pentru completarea machetei lunare de raportare a plăților din FNUASS
pe unități sanitare cu paturi, cu validare în timp real și export în formatul original `.xlsx`.

Rulează integral în browser. Se publică pe GitHub Pages.

## Ce face

- **Completare asistată** a celor 121 de rânduri (8–128) ale foii `BC`. Rândurile de sinteză se calculează automat după arborele de agregare din machetă; se completează doar frunzele.
- **Mod „delta"** — după ce încarci luna precedentă, completezi doar plățile lunii (col. 7) și delta cheltuielilor efective; coloanele cumulate (3, 5, 6, 8) se calculează singure. Col. 4 (credite de angajament) urmează col. 3 pe fiecare rând până tastezi o valoare în ea (celulă cu chenar punctat); golirea celulei o readuce la col. 3. Așa face și contabilul: col. 4 se reface lunar din col. 3, cu câteva rânduri rotunjite în sus la mii. La fel, coloana Δ (cheltuiala lunii pentru col. 8) urmează plata lunii (col. 7) până tastezi o valoare: în machetele reale col. 8 = col. 6 pe rândurile de personal, hrană și capital; diferă doar pe bunuri și servicii, unde există facturi înregistrate și neplătite.
- **Lista de control** rulează la fiecare tastă:
  1. corelația cu fișa BC39 (r.8 col.3 × 1000 = Bugetar, col.4 × 1000 = Angajament);
  2. r.8: col.3 = col.5 = col.6;
  3. cumulat monoton față de luna precedentă (eroare în modul cumulat; în delta avertisment, pentru că scăderea vine dintr-un minus tastat în luna curentă — restituire sau mutare între rânduri);
  4. plăți cumulate ≤ credite de angajament (col.6 ≤ col.4);
  5. cheltuieli efective ≥ plăți (col.8 ≥ col.6), cu decalajul accrual–cash;
  6. integritatea șablonului (formula `I117`);
  7. formatul fișei BC39 (numărul coloanelor de valori diferă între luni);
  8. luna precedentă este chiar luna dinainte; în ianuarie cumulatele pornesc de la zero („Pornește de la zero");
  9. în modul cumulat, col. 7 = col. 6 − col. 6 din luna precedentă, pe fiecare rând;
  10. CAM pe lună (r.39, col. 7) = 2,25% din salariile brute în bani ale lunii (r.13, col. 7), la leu, cu o toleranță de 5 lei pentru rotunjirea pe salariați;
  11. niciun cumulat negativ (r.128, sume recuperate, nu intră în verificare).

  Cât timp există erori, „Export .xlsx" cere confirmare („Înapoi la verificări" / „Exportă oricum"); avertismentele nu opresc exportul.

  În panoul „Verificări" apar ca elemente proprii doar corelația BC39, verificarea col. 8 și cele picate;
  verificările trecute care nu spun nimic nou (coloane legate, cumulat în delta, șablon, format BC39, CAM) se strâng
  într-o singură linie „Trec fără observații". Verificările 4, 5 și 10 sunt avertismente, nu erori: machetele reale
  le-au încălcat pe câte un rând (verificarea 10: r.13 poate conține și sume fără CAM). Când nicio Δ nu e tastată, verificarea 5 e informativă: spune că col. 8 urmează col. 7 și pe ce rânduri luna precedentă avea facturi neplătite.
- **Export `.xlsx` identic cu macheta CAS.** Aplicația nu generează un fișier nou: deschide șablonul original, scrie doar valorile și lasă neatinse formatarea, formulele, înălțimile de rând și setările de tipărire. Lângă fiecare formulă scrie și totalul calculat, ca previzualizările (Quick Look, e-mail) să arate cifrele; Excel le recalculează oricum la deschidere.
- **Col. 4 dintr-un clic**: „repartizează" în rândul-țintă BC39 rotunjește în sus la mii întregi câteva rânduri din col. 4, ca la contabil, până la ținta din fișă.
- **Lipire din Excel**: mai multe celule copiate se așază pe rândurile machetei, de la celula selectată în jos.
- **Tipărire / PDF** direct din browser (A4 landscape), cu antetul și rubricile de semnătură.
- **Salvarea lunii** dintr-un singur buton („Salvează luna" sau Ctrl/Cmd+S): luna intră în arhiva din browser și, dacă ai configurat depozitul, și în GitHub. Din „Luni salvate…" redeschizi oricare lună, o modifici și o salvezi din nou; poți folosi o lună salvată ca lună precedentă sau o poți exporta ca JSON.
- **Folder de salvare pe disc, fără token**: în Chrome sau Edge alegi o dată un folder (meniul ⋯ → „Folder de salvare…"), iar „Salvează luna" scrie acolo `AAAA-LL.json`; „Export .xlsx" pune în același folder și macheta `Macheta Executie spital <LUNA> <AN>.xlsx`. PDF-ul îl salvezi din fereastra de tipărire („Salvează ca PDF"): numele fișierului e propus de aplicație, folderul îl alegi tu prima dată, iar browserul îl ține minte. Dacă folderul e sincronizat cu OneDrive, Google Drive sau Dropbox, ai backup și acces de pe alt calculator fără nicio configurare.
- **Persistență**: ciornă automată în browser, export/import JSON, „Descarcă toate lunile" / „Importă lunile din fișier…" și, opțional, un depozit GitHub ca bază de date. Aplicația întreabă înainte să înlocuiască un formular cu modificări nesalvate sau să suprascrie altă lună salvată.

## Cum se completează corect

1. Încarcă luna precedentă (în ianuarie: „Pornește de la zero") și lucrează în modul „delta".
2. Trece în col. 7 plățile lunii, fiecare pe rândul pe care s-a plătit. Cumulatele se calculează singure.
3. O mutare între rânduri sau o restituire se trece tot în col. 7: minus pe rândul de pe care pleacă suma, plus pe cel pe care ajunge. Nu corecta doar cumulatul (col. 6): coloana lunii ar rămâne pe repartizarea veche.
4. În coloana Δ trece cheltuiala lunii doar pe rândurile cu facturi înregistrate și neplătite (sau plătite din lunile trecute).
5. Ia CAM-ul (r.39) din plata efectivă; verificarea 10 îl compară cu 2,25% din salariile lunii.
6. Importă fișa BC39 și apasă „repartizează" pentru col. 4.
7. Exportă când lista de control nu are erori.

Regulile complete, cu felul în care le respectă aplicația: `CLAUDE.md`, „Ce cere macheta".

## Baza de date în GitHub

GitHub Pages servește doar fișiere statice — nu există server și nici bază de date clasică.
Varianta folosită aici: **depozitul este baza de date**. Fiecare lună se salvează ca `data/AAAA-LL.json`
prin GitHub Contents API, iar istoricul commit-urilor devine jurnal de modificări (cine, când, ce s-a schimbat).

Configurare recomandată — **două depozite**:

| Depozit | Vizibilitate | Conținut |
|---|---|---|
| `executie-bugetara` | public | aplicația, publicată prin GitHub Pages |
| `executie-bugetara-date` | **privat** | doar `data/*.json` — cifrele de execuție |

Datele nu ajung niciodată în depozitul public. Aplicația citește și scrie în cel privat, prin API, cu un token pe care îl introduci tu în ecranul „Bază de date (GitHub)".

### Token

Setări GitHub → Developer settings → Personal access tokens → **Fine-grained tokens**:

- **Repository access**: doar `executie-bugetara-date`
- **Permissions → Repository permissions → Contents**: `Read and write`
- **Expiration**: cât mai scurtă (30–90 zile)

**Domeniu propriu.** Pe `<user>.github.io`, toate site-urile publicate din același cont împart memoria browserului (localStorage), deci orice script de pe celelalte site-uri ar putea citi tokenul și lunile salvate. Pune aplicația pe un domeniu propriu (Settings → Pages → Custom domain, plus o înregistrare CNAME la furnizorul domeniului) înainte să salvezi un token. Înainte de mutare: „Luni salvate… → Descarcă toate lunile", apoi, pe adresa nouă, „Importă lunile din fișier…" și alege din nou folderul de salvare.

Tokenul se păstrează în `localStorage`, în browserul tău. Oricine are acces la acel profil de browser îl poate extrage — de aceea trebuie limitat la un singur depozit și reînnoit periodic. Fără token, aplicația funcționează complet local (import/export de fișiere); citirea fără token merge doar dintr-un depozit public.

Dacă preferi să nu ții niciun token în browser: lasă secțiunea GitHub necompletată și folosește **Export JSON** + commit manual în depozitul de date. Rezultatul în istoric este identic.

## Publicare pe GitHub Pages

```bash
git init
git add .
git commit -m "Aplicație execuție bugetară"
git branch -M main
git remote add origin git@github.com:<user>/executie-bugetara.git
git push -u origin main
```

Apoi: **Settings → Pages → Source: Deploy from a branch → `main` / `(root)`**.

O singură dată, după clonare: `git config core.hooksPath .githooks`. Hook-ul pune la fiecare commit o versiune
nouă în adresele fișierelor JS și CSS, altfel browserul continuă să ruleze codul vechi din cache după publicare.
Versiunea încărcată apare în meniul ⋯.
Adresa va fi `https://<user>.github.io/executie-bugetara/`. Toate căile din aplicație sunt relative, deci funcționează și sub un subdirector.

## Structura

```
index.html               interfața
assets/app.js            logica de completare, agregare, validare
assets/xlsx.js           citire/scriere .xlsx prin editarea directă a XML-ului din pachet
assets/store.js          GitHub Contents API + localStorage
assets/rows.js           modelul celor 121 de rânduri, generat din macheta CAS
assets/num.js            parsare/formatare numerică românească
assets/jszip.min.js      JSZip 3.10.1 (local, fără CDN)
template/macheta.xlsx    formularul CAS original (decembrie 2025), cu valorile golite
```

## Șablonul

`template/macheta.xlsx` este formularul CAS original, gol (ediția „decembrie 2025, cu 3 zecimale"), pregătit cu
`tools/pregateste-sablon.mjs`: valorile golite, cache-ul formulelor șters (`fullCalcOnLoad`, Excel recalculează la
deschidere), autorul scos din proprietățile fișierului. Numerele au formatul formularului, `#,##0.000` (3 zecimale, cu
separator de mii), ca pe ecranul aplicației și în PDF.

Formularul original e corect. Machetele completate de contabil au abateri — unele încă din decembrie 2025 —, pe care
unealta le corectează dacă apar într-un fișier nou:

- `I117` avea `=H117` (coloana „Luna curentă" copia cumulatul) — forma corectă este `=+I119+I118` (din 2026);
- `J50`, `J63`, `J115` trimiteau la coloana `K`, care nu există în machetă — devin celule de valoare;
- `H54`, `H58`, `H59`, `H63` aveau formule acolo unde toate celelalte rânduri au valori statice — devin celule de valoare;
- o valoare scrisă static pe un rând de sinteză (ex. r.32 col. 4 în aprilie și mai 2026) se golește — rândul se calculează din copii.

**Când CAS trimite o machetă nouă**:

```bash
node tools/pregateste-sablon.mjs "Macheta CAS noua.xlsx" template/macheta.xlsx   # golește, corectează, listează ce a schimbat
node tools/genereaza-rows.mjs            # verifică dacă structura rândurilor s-a schimbat
node tools/genereaza-rows.mjs --scrie    # doar dacă s-a schimbat: rescrie assets/rows.js
npm test
```

Pregătirea aplicată pe formularul CAS din decembrie 2025 produce exact șablonul din depozit; aplicată pe macheta completată din iulie 2026, găsește `I117`, `H54`/`H63` și `J50`/`J63` și produce aceleași formule.

## Teste

`npm test` (Node 22+, fără instalare). Cu machetele reale, ținute în afara depozitului: `MACHETE_DIR=<folder> npm test`.
Abaterile cunoscute din fișierele sursă sunt trecute ca excepții în `tests/reale.test.js`, pe lună și rând, ca o abatere nouă să pice testul.

## Limite

- Nu semnează digital. Semnarea rămâne pas separat, pe PDF-ul exportat.
- Nu generează fișa BC39; o importă pentru verificare și afișează valorile calculate în lei, pentru comparație.
- Nu validează încadrarea pe articole de clasificație — verifică doar coerența internă și corelațiile descrise mai sus.
