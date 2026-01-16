# Distribucija Excel AI Assistant Add-ina

## Korak 1: Hostaj `dist` folder

Sadrzaj `dist` foldera treba biti dostupan na HTTPS URL-u.

### Opcija A: Vercel (Preporuceno - Besplatno)

1. Idi na https://vercel.com i napravi racun (mozes koristiti GitHub)
2. Klikni "Add New..." -> "Project"
3. Klikni "Upload" tab
4. Prevuci cijeli `dist` folder
5. Klikni "Deploy"
6. Sacekaj deployment - dobices URL poput `https://tvoj-projekt.vercel.app`

### Opcija B: Netlify (Besplatno)

1. Idi na https://netlify.com i napravi racun
2. Prevuci `dist` folder na "Sites" stranicu
3. Dobices URL poput `https://random-name.netlify.app`

### Opcija C: GitHub Pages (Besplatno)

1. Napravi novi GitHub repo
2. Uploaduj sadrzaj `dist` foldera
3. Settings -> Pages -> Deploy from branch (main)
4. URL ce biti `https://username.github.io/repo-name`

---

## Korak 2: Azuriraj manifest

1. Otvori `dist/manifest-production.xml`
2. Zamijeni SVE instance `YOUR_URL_HERE` sa tvojim URL-om

   Primjer: ako je URL `https://excel-ai.vercel.app`, zamijeni:
   - `YOUR_URL_HERE/taskpane.html` -> `https://excel-ai.vercel.app/taskpane.html`
   - `YOUR_URL_HERE/assets/icon-32.png` -> `https://excel-ai.vercel.app/assets/icon-32.png`
   - itd.

3. Snimi fajl kao `manifest.xml`

---

## Korak 3: Instalacija kod primatelja

Posalji primatelju `manifest.xml` fajl i ove instrukcije:

### Windows Excel Desktop

1. Otvori Excel
2. File -> Options -> Trust Center -> Trust Center Settings
3. Trusted Add-in Catalogs
4. Dodaj putanju do foldera gdje ces spremiti manifest
   (npr. `C:\Users\ImeKorisnika\ExcelAddins`)
5. Stavi kvacicu na "Show in Menu"
6. OK -> OK
7. Spremi `manifest.xml` u taj folder
8. Insert -> My Add-ins -> Shared Folder -> Excel AI Assistant

### Alternativa: Sideload (jednostavnije za testiranje)

1. Otvori Excel
2. Insert -> Get Add-ins -> Upload My Add-in
3. Izaberi `manifest.xml` fajl
4. Add-in ce se pojaviti u ribbon-u

### Excel Online (Office 365)

1. Otvori Excel Online
2. Insert -> Office Add-ins -> Upload My Add-in
3. Izaberi `manifest.xml`

---

## Napomena o API kljucu

Korisnik mora unijeti svoj Anthropic API kljuc u Settings:
1. Otvori add-in
2. Klikni Settings (zupcanik)
3. Unesi API kljuc
4. Spremi

API kljuc se cuva lokalno u browseru korisnika i nikada se ne salje nikome osim Anthropic-u.

---

## Troubleshooting

### "ADD-IN ERROR - Sorry we couldn't..."
- Provjeri da je URL HTTPS (ne HTTP)
- Provjeri da manifest ima ispravne URL-ove
- Provjeri da je hosting aktivan (posjetis URL u browseru)

### Add-in se ne pojavljuje
- Restartuj Excel
- Ocisti Office cache: `%LOCALAPPDATA%\Microsoft\Office\16.0\Wef`

### CORS greske
- Vercel/Netlify automatski handlaju CORS
- Ako hostiras sam, dodaj CORS headers za `*.office.com`
