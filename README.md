# iPhone Extractor

Aplicație Windows care copiază **toate pozele și filmările de pe un iPhone** pe un hard extern sau pe PC, fără să se blocheze ca Explorer-ul când sunt zeci de mii de fișiere.

*English: a small Windows tool that copies all photos and videos from an iPhone to a drive, one file at a time, with resume after disconnects and optional HEIC → JPEG conversion.*

## Ce face
- Copiază **fișier cu fișier** (nu foldere întregi), cu motorul de copiere din Windows.
- **Reia automat** după deconectări sau erori. Ține un jurnal, deci la a doua rulare sare peste ce a copiat deja.
- Organizează pe `An/An-Luna`.
- Opțional **convertește HEIC → JPEG** (păstrează EXIF, orientarea și data) și poate păstra și originalele HEIC.
- Filmările (`.MOV`) se copiază neschimbate.
- Interfață în **română și engleză**: meniul „Limba / Language" din dreapta-sus (implicit după limba Windows; alegerea se ține minte).
- **Nu șterge nimic de pe telefon.**

## Cerințe
- Windows 10 / 11
- Python 3.10+ (pentru varianta din sursă)
- „Apple Devices" (Microsoft Store) sau iTunes instalat, ca Windows să recunoască iPhone-ul

## Pregătire (important)
1. Pe iPhone: **Setări → Fotografii →** jos de tot **„Transfer pe Mac sau PC" → „Păstrează originalele"**. Altfel telefonul convertește fiecare poză din mers, ceea ce încetinește mult copierea.
2. Conectează iPhone-ul direct în laptop (fără hub), cu un cablu bun. Deblochează-l și apasă **Trust / Permite**.
3. Dacă ai schimbat setarea de la pasul 1 cât telefonul era conectat, **scoate și reconectează cablul**.

## Pornire
- Din sursă: dublu-click pe `Porneste.bat` (instalează dependențele la prima rulare) sau `pip install -r requirements.txt` și `python iphone_extractor.py`.
- Ca `.exe`: rulează `build_exe.bat` (are nevoie de Python) și folosește `dist\iPhoneExtractor\iPhoneExtractor.exe`.

Alege telefonul și folderul de destinație, apoi **Start**. Pentru zeci de mii de fișiere scanarea inițială durează câteva minute, iar copierea poate dura ore. Poți s-o oprești și să o pornești din nou oricând.

## Sfaturi
- Ține telefonul deblocat și laptopul fără repaus cât rulează.
- Înainte să ștergi ceva de pe telefon, verifică: ultima linie din jurnal („Copiate … esuate: 0"), câteva poze deschise, mărimea totală și, ideal, o a doua copie.
- Jurnalul e în `_iphone_extractor_log.txt`, iar progresul în `_iphone_extractor_jurnal.json`, în folderul de destinație.

## Limitări
- Testat pe Windows 10 cu un iPhone 12 Pro. Pe alte configurații poate fi nevoie de ajustări; deschide un issue cu textul din fereastră.
- Mărimile fișierelor nu pot fi citite de la telefon prin Windows, deci integritatea nu se verifică octet cu octet.
- Programul poate fi marcat greșit de unele antivirusuri sau de SmartScreen dacă îl faci `.exe` (frecvent la programe făcute cu PyInstaller).

## Licență
MIT, vezi `LICENSE`. Folosește `pywin32`, `Pillow` și `pillow-heif` (acesta din urmă include biblioteci LGPL, între care libheif), fiecare cu propria licență.

**Programul este oferit „ca atare", fără nicio garanție. Folosește-l pe propria răspundere și păstrează o copie a pozelor.**

## ❤️ Support the Project

If you find this project useful and would like to support its development, you can donate via Revolut.

**[☕ Support me on Revolut](https://revolut.me/gabriemh3r)**

Every contribution is greatly appreciated! ❤️
