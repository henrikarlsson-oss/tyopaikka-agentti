# Työpaikka-agentti

Agentti lukee CV:si, etsii siihen sopivat avoimet työpaikat verkosta, pisteyttää ne 1–10
ja lähettää tuloksen Excel-liitteenä sähköpostiisi. Se toimii ajastettuna arkiaamuisin
GitHubissa tai käsin omalla koneellasi.

- **Oma kopio jokaiselle.** Jokainen tekee itselleen oman yksityisen repon tästä pohjasta.
  Kenenkään tiedot eivät kulje toisen kautta.
- **Ei tallennusta.** CV luetaan muistiin ajon ajaksi. Excel tehdään väliaikaiseen kansioon,
  joka poistetaan heti lähetyksen jälkeen. Tuloksia ei kirjoiteta repoon eikä lokeihin.
- **Ei kaapimista.** Haku tehdään Clauden verkkohaulla. Agentti ei kirjaudu sivustoille
  eikä ohita niiden estoja.

---

## Mihin tietosi menevät

| Tieto | Missä se on | Tallentuuko |
|---|---|---|
| CV | GitHubin salattu salaisuus (Secret) vain omassa repossasi, tai tiedostona omalla koneellasi | Vain sinne, minne itse sen laitat |
| CV ajon aikana | Lähetetään Anthropicin API:lle käsittelyyn | Anthropicin API-ehtojen mukaan (tarkista ne itse) |
| Työpaikkalista | Sähköpostiisi liitteenä | Vain sähköpostiisi |
| Sähköpostin tunnukset | GitHubin salattu salaisuus omassa repossasi | Vain omaan repoosi |

GitHubin salaisuuksia ei näe kukaan muu, eivätkä ne kopioidu, kun joku tekee pohjasta oman reponsa.
Pidä repo **yksityisenä** (Private).

## Mitä tarvitset

1. **GitHub-tili** (ilmainen)
2. **Claude API -avain** osoitteesta platform.claude.com (maksullinen, käytön mukaan).
   Yksi ajo tekee enintään 12 verkkohakua. Verkkohaku maksaa 10 dollaria tuhannelta haulta,
   ja lisäksi tulee mallin käytön hinta. Aseta konsolissa kuukausiraja, niin kulut pysyvät hallinnassa.
3. **Sähköpostitili, josta agentti lähettää viestin.** Gmailissa tarvitset sovellussalasanan
   (ohje alla). Älä käytä tavallista salasanaasi.

---

## Käyttöönotto GitHubissa (noin 15 min)

### 1. Tee oma kopio
Avaa tämän pohjan sivu GitHubissa → **Use this template** → **Create a new repository**
→ anna nimi (esim. `tyopaikat`) → valitse **Private** → **Create repository**.

### 2. Muuta CV tekstiksi
Helpoin tapa: avaa CV-PDF, valitse kaikki teksti (Cmd/Ctrl+A), kopioi ja liitä tekstieditoriin.
Tarkista, että teksti näyttää järkevältä.

Vaihtoehto: jos sinulla on Python, aja omalla koneellasi `python cv_tekstiksi.py oma_cv.pdf`.

### 3. Lisää salaisuudet
Omassa repossasi: **Settings → Secrets and variables → Actions → New repository secret**.
Lisää nämä yksi kerrallaan:

| Nimi | Arvo |
|---|---|
| `ANTHROPIC_API_KEY` | Claude API -avain |
| `CV_TEXT` | CV:si tekstinä (vaihe 2) |
| `SMTP_HOST` | Gmail: `smtp.gmail.com` · Outlook: `smtp.office365.com` · oma domain: palveluntarjoajan ohjeista |
| `SMTP_PORT` | Gmail: `465` · Outlook: `587` |
| `SMTP_USER` | Sähköpostiosoite, josta lähetetään |
| `SMTP_PASSWORD` | Sovellussalasana (ei tavallinen salasana) |
| `MAIL_TO` | Osoite, johon Excel tulee (voi olla sama) |

### 4. Valitse hakuehdot
Avaa asetussivu: https://claude.ai/artifact/Athn7rZk9BM3KMrQBBT4Db
(tai tiedosto `asetukset.html` tästä reposta omalla koneellasi).

Valitse listoista alueet, roolit, asiat joita et halua, työpaikan tyyppi ja lähteet →
**Kopioi config.yaml** → avaa omassa repossasi `config.yaml` → kynä-ikoni → korvaa koko sisältö →
**Commit changes**. Asetussivu ei tallenna valintojasi minnekään.

Kun haluat myöhemmin muuttaa asetuksia, liitä nykyinen `config.yaml` asetussivun kohtaan
"Muokkaa vanhoja asetuksia", niin valinnat palautuvat. CV:tä ei laiteta tähän tiedostoon.

### 5. Kokeile
**Actions**-välilehti → **Työpaikka-agentti** → **Run workflow**. Muutaman minuutin päästä
sähköpostiisi tulee viesti ja Excel. Sen jälkeen agentti ajaa itsensä joka arkiaamu.

Ajastuksen saa muutettua tiedostosta `.github/workflows/tyopaikat.yml` (rivi `cron`).

---

## Käyttö omalla koneella (ei GitHubia)

Tämä on yksityisin tapa: CV pysyy koneellasi.

```bash
pip install -r requirements.txt
export ANTHROPIC_API_KEY="..."            # Windows: set ANTHROPIC_API_KEY=...
python agentti.py --cv oma_cv.pdf --ei-postia --tallenna tyopaikat.xlsx
```

Jos haluat tuloksen sähköpostiin, aseta lisäksi `SMTP_*`- ja `MAIL_TO`-muuttujat ja jätä
`--ei-postia` pois.

Testi ilman API-avainta: `python agentti.py --demo --ei-postia --tallenna demo.xlsx`

---

## Gmailin sovellussalasana

1. Ota Google-tililläsi käyttöön kaksivaiheinen tunnistautuminen.
2. Avaa myaccount.google.com → hae "Sovellussalasanat" (App passwords).
3. Luo uusi salasana nimellä "Työpaikka-agentti" ja kopioi 16 merkin salasana
   `SMTP_PASSWORD`-salaisuudeksi.

Sovellussalasanan voi poistaa milloin tahansa, jolloin agentti ei enää pääse lähettämään viestejä.

## Ongelmia?

- **Ajo epäonnistuu heti:** jokin salaisuus puuttuu tai on kirjoitettu väärin. Nimet ovat
  kirjainkoon suhteen tarkkoja.
- **Sähköposti ei lähde:** tarkista `SMTP_HOST`, `SMTP_PORT` ja sovellussalasana.
- **Osumia on vähän:** lisää rooleja `config.yaml`-tiedostoon tai nosta `julkaistu_paivia`-arvoa.
- **Haluat lopettaa:** Actions → Työpaikka-agentti → ⋯ → **Disable workflow**. Poista lopuksi
  salaisuudet ja API-avain.

Agentti etsii ja ehdottaa. Tarkista aina ilmoitus itse ennen hakemista.
