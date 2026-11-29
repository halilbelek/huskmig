# Husk Mig 2.0 – opsætning af mobil og synkronisering

Pc-appen virker som før, også uden denne opsætning. Følg trinene her for at få Husk Mig på iPhonen og synkroniseret på tværs. Det tager ca. 15 minutter, og du gør det kun én gang.

```
 iPhone (webapp, Siri, del-menu, mail)        Pc (Ctrl+Alt+H i Outlook)
              \                                   /
               ->  Din egen Google-konto  <-------
                   · Google Sheet "Husk Mig data"   (dine påmindelser)
                   · Apps Script-webapp             (ingen AI, kun faste regler)
                   · Kalender "Husk Mig"            (giver notifikation på telefonen)
```

Der bruges ingen AI. Alt ligger i din egen Google-konto, og kun den, der har dit personlige link med nøglen, kan se dine påmindelser.

---

## Trin 1 – Google (på pc'en, 8 min)

1. Gå til **script.google.com** (logget ind på din private Gmail), og klik **Nyt projekt**. Giv det navnet **Husk Mig** øverst til venstre.
2. Slet indholdet i `Kode.gs`, og indsæt indholdet af filen **`google/Kode.gs`**.
3. Klik **+** ved *Filer* → **Script**. Kald den `Tolk`, og indsæt **`google/Tolk.gs`**.
4. Klik **+** → **HTML**. Kald den `Index` (præcis sådan), og indsæt **`google/Index.html`**.
5. Gå til ⚙ **Projektindstillinger**, og slå **"Vis manifestfilen appsscript.json"** til. Gå tilbage til editoren, åbn `appsscript.json`, og erstat indholdet med **`google/appsscript.json`**.
6. Klik **Gem** (💾). Vælg funktionen **`opsaet`** i rullemenuen øverst, og klik **Kør**.
   - Google spørger om tilladelser (Sheets, Gmail, Kalender). Vælg din konto. Kommer der en advarsel om "Google har ikke bekræftet appen", så klik **Avanceret → Gå til Husk Mig**. Det er din egen kode, så det er helt i orden.
7. Klik **Udrul → Ny udrulning** → tandhjulet → **Webapp**:
   - *Udfør som:* **Mig**
   - *Hvem har adgang:* **Alle**. Der kræves stadig din hemmelige nøgle.
   - Klik **Udrul**.
8. Vælg funktionen **`visMitLink`**, og klik **Kør**. I *Udførelseslog* nederst står nu tre ting, som du skal bruge:
   - **Webadresse** (slutter på `/exec`)
   - **Nøgle**
   - **Dit personlige link** = webadresse + `?k=` + nøgle

> Retter du senere i koden, skal du gøre det sådan: **Udrul → Administrer udrulninger → ✏️ → Version: Ny version → Udrul**. Så bevarer du den samme webadresse.

## Trin 2 – Pc-appen (2 min)

1. Luk den gamle Husk Mig (højreklik på ikonet → **Afslut**).
2. Kopiér de nye filer fra mappen **`pc`** over de gamle, og dobbeltklik **`Installer (autostart).cmd`**. Det installerer også `huskmig:`-linket, så knappen **↗ Outlook** i webappen kan åbne mailen i Outlook.
3. Højreklik på ikonet → **⚙ Indstillinger**, og udfyld:
   ```
   "webUrl":  "https://script.google.com/macros/s/....../exec",
   "noegle":  "din-nøgle-fra-visMitLink",
   ```
   Gem, og genstart appen (Afslut → `Start Husk Mig.cmd`).
4. Klik på ikonet ved uret. Nu åbner webappen som sit eget vindue. Dine gamle påmindelser bliver sendt med op ved første synk.

## Trin 3 – iPhone (5 min)

**Webappen på hjemmeskærmen**
1. Send dit personlige link til dig selv, og åbn det i **Safari**.
2. Tryk **Del** (□↑) → **Føj til hjemmeskærm** → **Tilføj**.

**Notifikationer på telefonen**
Påmindelser lægges i kalenderen **"Husk Mig"** i din Google-konto med en notifikation på tidspunktet. Du kan få dem frem på to måder:
- Installér appen **Google Kalender**, og slå notifikationer til. Det er nemmest.
- Eller brug iPhonens egen Kalender: Gå til *Indstillinger → Kalender → Konti → Gmail*, og slå *Kalendere* til. Gå derefter i Safari ind på **calendar.google.com/calendar/syncselect**, og sæt flueben ved *Husk Mig*.

**"Hej Siri, husk mig"** (diktér en påmindelse)
1. Åbn appen **Genveje** → **+**. Kald genvejen **Husk mig**.
2. Tilføj handlingen **Diktér tekst**.
3. Tilføj **Hent indhold af URL**:
   - URL: din **webadresse** (…/exec)
   - Tryk på pilen → *Metode*: **POST**, *Anmodningstekst*: **JSON**, og tilføj tre tekstfelter:
     - `k` = din nøgle
     - `handling` = `ny`
     - `tekst` = vælg variablen **Dikteret tekst**
     - (valgfrit) `kilde` = `siri`, så får påmindelsen et 🎙️-ikon
4. Tilføj **Hent ordbogsværdi** → nøgle `besked`. Tilføj til sidst **Vis resultat**, eller **Tal tekst**.
5. Prøv det: sig *"Hej Siri, husk mig"* og derefter *"ring til Jens i morgen klokken 10"*. Siri svarer *"Husket: Ring til Jens · i morgen kl. 10:00"*.

**Send beskeder, noter og links fra andre apps (del-menuen)**
1. Lav en ny genvej, **Send til Husk Mig**. Under ⓘ slår du **Vis i delingsark** til, og under *Typer* vælger du *Tekst* og *URL'er*.
2. Tilføj **Hent indhold af URL** som ovenfor, men med `tekst` = **Genvejsinput** og `kilde` = `del`. Tilføj derefter **Hent ordbogsværdi** `besked` → **Vis meddelelse**.
3. Brug: i Beskeder holder du fingeren på en besked → **Kopiér**. Åbn så genvejen, eller marker teksten i Noter/Safari/Mail → **Del** → **Send til Husk Mig**.
   Den første linje bliver titlen, resten bliver noten.

**Mails**
Send eller videresend en mail til **dit-navn+husk@gmail.com**. Adressen står nederst i webappen.
- Emnet bliver titlen. Står der et tidspunkt i emnet, bruges det, fx *"Tilbud fra Spæncom fredag kl 9"*.
- Afsenderen på en videresendt mail bliver fundet automatisk.
- Mailen arkiveres og får mærkatet *HuskMig*. Knappen **↗ Åbn mail** i webappen åbner den igen.
- Det virker fra alle mailkonti, også fra telefonen. Det tager op til 5 minutter, før påmindelsen dukker op.

---

## Sådan forstår Husk Mig dine tidspunkter (uden AI)

| Du skriver | Det bliver |
|---|---|
| ring til Jens **i morgen kl 10** | i morgen 10:00 |
| send tilbud **om 2 timer** / **om et kvarter** | om 2 timer / om 15 min |
| møde med Ole **fredag eftermiddag** | fredag 13:00 |
| køb mælk **i aften** | i dag 19:00 |
| betal regning **15/12** **!** | 15. dec. 08:00, ❗ vigtig |
| fødselsdag **den 3. januar** | 3. jan. 08:00 |
| **husk at** aflevere papirer **på mandag** | "Aflevere papirer", mandag 08:00 |
| (intet tidspunkt) | om 1 time, eller næste morgen hvis det er sent |

Ordene *vigtigt:* eller et **!** til sidst gør påmindelsen vigtig. Mens du skriver i webappen, kan du se, hvad den har forstået.

Tidspunkterne for morgen, eftermiddag og aften kan rettes øverst i `Kode.gs` (`INDST`).

---

## Hvis noget ikke virker

| Problem | Løsning |
|---|---|
| Pc: "⚠ synk: Forkert nøgle" i den lokale liste | `noegle` i indstillingerne skal være præcis som i `visMitLink`. |
| Pc: "uventet svar fra Google" | `webUrl` skal være adressen, der slutter på **/exec**, ikke `/dev` og ikke dit personlige link. |
| Pc: synk virker ikke på arbejds-pc'en | Firmaets netværk kan blokere script.google.com. Det kan kun IT ændre. Påmindelserne virker stadig lokalt, og de synkroniseres, så snart der er forbindelse. |
| Webapp: "Linket mangler din nøgle" | Brug dit **personlige link** (med `?k=`). |
| Ændringer i koden slår ikke igennem | Lav en **ny version** af udrulningen (se boksen i trin 1). |
| Ingen notifikation på telefonen | Tjek, at kalenderen *Husk Mig* er synlig, og at notifikationer er slået til i Google Kalender. |
| Mails bliver ikke til påmindelser | Kør `tjekMails` én gang manuelt, og se i *Udførelser*. Kør `opsaet` igen, hvis udløseren mangler. |
| Linket er kommet ud | Kør `nyNoegle`, og ret nøglen i pc-appen og i genvejene. |

*Version 2.0 – 29.11.2026*
