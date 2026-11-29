# Husk Mig 2.0 – påmindelser fra Outlook, på pc og iPhone

> **Nyt i 2.0:** mørkt design, webapp til iPhone, Siri, del-menu, mails til `dit-navn+husk@gmail.com` og synkronisering via din egen Google-konto. Opsætningen står i **OPSÆTNING.md**. Uden den virker pc-appen som før, bare lokalt.

Husk Mig er en lille app, der ligger ved uret og minder dig om:

- **mails, du skal følge op på**: dem sender du selv til appen med en genvejstast
- **dine kalenderaftaler**: dem læser appen fra Outlook på din egen pc
- **mails, du har flaget** til opfølgning i Outlook (fra din indbakke)
- **noter og opgaver**, du selv skriver ind

Der bruges ingen AI. Uden synk foregår alt lokalt. Med synk ligger dine påmindelser i din egen Google-konto. Appen er skrevet i PowerShell, som allerede findes på alle Windows-pc'er, så du skal ikke installere noget.

---

## 1. Kom i gang (2 minutter)

1. Pak zip-filen ud i en fast mappe, fx `Dokumenter\Programmer\HuskMig`.
2. Dobbeltklik på **`Installer (autostart).cmd`**.
   Appen starter nu med det samme, og fremover starter den, når du logger på Windows.
   (Vil du bare prøve den først, så brug **`Start Husk Mig.cmd`**.)
3. Der kommer et blåt **H** frem nede ved uret. Kan du ikke se det, så klik på den lille pil **^** ved uret og træk ikonet ud på proceslinjen.

## 2. Sådan bruger du den

### Bliv mindet om en mail eller aftale
1. Marker mailen (eller aftalen) i Outlook, eller åbn den.
2. Tryk **Ctrl+Alt+H**.
3. Vinduet "ny påmindelse" kommer frem med emne og afsender udfyldt. Vælg et tidspunkt med én af hurtigknapperne (*Om 1 time, I eftermiddag, Næste arbejdsdag, Om 3 dage, Næste mandag*) eller i datofeltet, og skriv evt. en note. Tryk **Gem**.

En mail fra **Sendt post** bliver til "Til: … – Venter på svar". Så kan du bruge appen til at følge op på mails, du endnu ikke har fået svar på.

Har du allerede en aktiv påmindelse om den samme mail, åbner Ctrl+Alt+H den i stedet for at lave en ny.

### En løs note (uden Outlook)
Tryk **Ctrl+Alt+H**, mens du er i et andet program end Outlook, eller brug **+ Ny påmindelse**. Knappen *Indsæt fra udklipsholder* sætter kopieret tekst ind.

### Når påmindelsen kommer
Nederst til højre dukker en boks op med en lyd. Den har knapperne:

| Knap | Virkning |
|---|---|
| **Åbn** | åbner mailen/aftalen i Outlook |
| **15 min / 1 time / I morgen** | udsætter påmindelsen |
| **Udført** | færdig, så forsvinder den fra listen |
| **X** (luk) | udsætter 30 min. Påmindelsen bliver altså ikke glemt |

Ikonet ved uret bliver **rødt med et tal**, når du har forfaldne påmindelser.

Kalenderaftaler giver en boks 10 minutter før start. Heldagsaftaler og aftaler, du har afslået, giver ingen boks.

### Oversigten
Klik på ikonet ved uret. Med synk sat op åbner webappen (samme som på iPhonen) i sit eget vindue. Uden synk, eller via højreklik → **📋 Lokal liste på pc'en**, får du den lokale liste. Listen er delt op i **Forfaldne, I dag, Kommende, Kalender (7 dage), Flagede mails** og evt. **Udført**.

- **Dobbeltklik**: ret en påmindelse eller åbn en aftale/mail i Outlook
- **Mellemrum**: udført (eller fortryd)  · **Delete**: slet  · **Højreklik**: alle handlinger
- *Ret / påmind* på en aftale eller en flaget mail laver en påmindelse ud fra den
- Lukker du vinduet med X, kører appen videre ved uret. Den lukkes helt via højreklik på ikonet → **Afslut**.

---

## 3. Valgfrit: en knap i Outlooks bånd

Genvejstasten er nok for de fleste. Vil du hellere have en knap:

1. I Outlook: tryk **Alt+F11** → menuen **Filer → Importer fil…** → vælg `HuskMig_Outlook.bas`. Luk VBA-vinduet.
2. **Filer → Indstillinger → Tilpas båndet** (eller *Værktøjslinjen Hurtig adgang*) → vælg kommandoer fra **Makroer** → tilføj `Project1.HuskMig` og giv den et ikon.

Hvis IT har slået makroer fra i Outlook, virker knappen ikke. Det gør genvejstasten stadig.

---

## 4. Indstillinger

Højreklik på ikonet → **Indstillinger (tekstfil)**. Filen åbner i Notesblok. Ret, gem, og genstart appen (Afslut → start igen).

| Indstilling | Standard | Betydning |
|---|---|---|
| `genvej` | `Ctrl+Alt+H` | fx `Ctrl+Shift+F12` eller `Win+Alt+H` |
| `morgenKlokken` | `08:00` | tidspunkt for "næste arbejdsdag", "i morgen" osv. |
| `eftermiddagKlokken` | `13:00` | tidspunkt for "i eftermiddag" |
| `udsaetMinutter` | `30` | hvor længe der udsættes, når en boks lukkes med X |
| `visKalender` | `true` | vis kalenderaftaler |
| `kalenderDage` | `7` | hvor mange dage frem kalenderen vises |
| `kalenderMinutterFoer` | `10` | minutter før en aftale, boksen kommer (0 = ingen boks) |
| `visFlagedeMails` | `true` | vis flagede mails fra indbakken |
| `beholdUdfoerteDage` | `90` | udførte påmindelser slettes efter så mange dage |

## 5. Dine data

Alt ligger i **`Dokumenter\HuskMig`** (højreklik på ikonet → *Åbn datamappen*):

- `opgaver.json`: dine påmindelser (almindelig tekst, kan tages backup af)
- `indstillinger.json`: indstillingerne
- `fejl.log`: skrives kun, hvis noget går galt. Send den til mig, hvis noget driller.

---

## 6. Hvis noget ikke virker

| Problem | Løsning |
|---|---|
| Der sker intet ved dobbeltklik på .cmd | Højreklik på zip-filen → Egenskaber → **Fjern blokering**, før du pakker ud. `Installer` gør det også selv. |
| "Genvejen bruges allerede" | Et andet program bruger Ctrl+Alt+H. Vælg en anden genvej i indstillingerne. |
| Outlook spørger "Et program forsøger at få adgang til e-mailadresser…" | Outlooks egen sikkerhed. Vælg *Tillad*. Det sker kun, hvis antivirus ikke er registreret i Windows. |
| Kalender/flagede mails er tomme | Outlook skal være åben. Appen starter ikke Outlook selv, men opdaterer hvert 5. minut og når du trykker *Opdater*. |
| "Elementet blev ikke fundet" ved Åbn | Mailen er slettet eller flyttet til et arkiv/en anden postkasse. Påmindelsen virker stadig som note. |
| Du bruger **"nye Outlook"** (knappen "Ny Outlook" er slået til) | Nye Outlook kan ikke tale med andre programmer på pc'en. Påmindelser og noter virker, men Ctrl+Alt+H kan ikke hente mailen, og kalenderen vises ikke. Brug klassisk Outlook, eller kopiér emnet og brug *Indsæt fra udklipsholder*. |
| PowerShell er spærret af IT | Så kan appen ikke køre på den pc. Spørg IT, om PowerShell-scripts må køres for din bruger. |

**Selvtest:** `Selvtest.cmd` kontrollerer appens datalogik (gem/indlæs, datoer, æøå). Den rører ikke dine rigtige data.

*Version 2.0 – 29.11.2026*
