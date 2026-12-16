# README og kommentarer laget med hjelp av AI

# Boligvelgeren – prosjekter og leiligheter

All informasjon om et prosjekt ligger i én Excel-fil: `data/<prosjektnavn>.xlsx`.
Nettsiden leser Excel-filen direkte. HTML-sidene og `script.js` inneholder ingen prosjektdata.

Første ark i Excel-filen, «Slik fyller du ut», forklarer hvordan filen fylles ut.

## Legge til et nytt prosjekt

1. Kopier `data/lilleby-hage.xlsx` og gi kopien prosjektets navn med små bokstaver og bindestrek,
   f.eks. `solsiden-park.xlsx`. Filnavnet blir en del av lenken.
2. Fyll ut de gule cellene i arkene **Prosjekt**, **Leiligheter** og **Nærområdet**.
   Slett radene fra Lilleby Hage som ikke gjelder. Leilighetene navngis etter bygg, etasje og nummer: A-302 er bygg A, 3. etasje, leilighet nr. 2 fra venstre.
3. Legg bildene i `img/`-mappen. Skriv filnavnet (f.eks. `stue-kveldssol-park.png`) i kolonnen «Bildefil». Bruk .jpg, .png eller .webp. Flere leiligheter kan bruke samme bilde.
4. Legg Excel-filen i `data/`-mappen og last opp mappen til nettstedet.
5. Åpne `start.html?project=solsiden-park`.

## Soltider

I arket **Leiligheter** kan du skrive når balkongen får sol, i hele timer:
«Sol sommer fra/til» og «Sol vinter fra/til». 15 og 23 betyr sol kl. 15–23.
Skriv «ingen» hvis balkongen ikke får sol den årstiden.
Står soltidene tomme, brukes vanlige tider for valget i «Sol» (Morgen, Kveld eller Hele dagen).

## Garasjeplass

Kolonnen «Garasjeplass» i arket **Leiligheter** har Ja eller Nei. Står den tom, regnes det som Nei.
Kunden kan filtrere på garasjeplass. Har ingen leiligheter garasjeplass, vises ikke det valget i filteret.

## Sammenlignbare boliger

I arket **Sammenlignbare boliger** skriver du inn boliger som er solgt i området, én per rad.
Bolig, Areal og Pris må fylles ut. Soverom, Etasje, Byggeår, Solgt og Avstand kan stå tomme.
På leilighetssiden kan kunden da trykke «Sammenlign med boliger i området» og se leiligheten ved siden av
snittet i området eller én av de solgte boligene. Er arket tomt eller borte, vises ikke den knappen.

## Endre et prosjekt

Åpne Excel-filen, endre, lagre og last opp filen på nytt. Nettsiden henter alltid den nyeste versjonen.

## Hvis noe er feil

Øverst på siden vises en boks som sier hva som er galt, med ark og radnummer:

- **Rød boks:** noe må rettes. En leilighet med feil vises ikke før feilen er rettet.
  Resten av leilighetene vises som vanlig.
- **Oransje boks:** siden virker, men noe bør sjekkes (f.eks. et bilde som mangler,
  eller en pris som ikke er lavere enn markedsprisen).

Ikke gi nytt navn til arkene eller kolonneoverskriftene, for nettsiden finner dataene ved hjelp av dem.
Kolonnene kan flyttes, og egne kolonner kan legges til (de blir ignorert).

## Hva som regnes ut automatisk

Dette skal ikke skrives inn: besparelse og prosent, megler- og utbyggerandel, snittbesparelsen for prosjektet,
og hvilke leiligheter som er «best» på hvert punkt. Merkelappene «Lavest pris», «Størst areal», «Mest sol» og
«Størst besparelse» settes ut fra hvilke leiligheter kjøperen har som favoritter.

## For utvikleren

- `xlsx-reader.js` leser .xlsx i nettleseren uten eksterne biblioteker (unzip + XML).
- Standard soltider og når solen står opp/går ned står i `SUN` og `DAYLIGHT` i `script.js`.
- `script.js` → `PROJECT_FIELDS`, `APARTMENT_COLUMNS` og `NEARBY_COLUMNS` bestemmer hvilke rader og kolonner
  som leses, og hva de heter i Excel. Nye valg for Sol og Utsikt legges i `SUN` og `VIEW`, og i det skjulte
  arket «Lister» i Excel-filen.
- Sidene laster data med `fetch`, så de må åpnes via en webserver, ikke som fil.
  Lokalt: `python3 -m http.server` i mappen, eller Live Server i VS Code.
- Bruk ikke .svg til leilighetsbilder: Live Server i VS Code legger sitt eget skript inn i .svg-filer,
  og da vises de ikke. (Et vanlig webhotell gjør ikke dette, men .jpg/.png/.webp virker overalt.)
- `data/demo-buyer.json` er en demo-kjøper (navn, køplass, kvittering) som hører til `lilleby-hage`.
  Vil du teste et nytt prosjekt med køplass, endre `projectId` der.
- Filtrene (pris totalt eller per m², soverom, størrelse, etasjer, garasjeplass) og favorittene velges av kunden og lagres
  i nettleseren for økten (`sessionStorage`). Kunden starter uten filtre og uten favoritter.
  Valgene for soverom og etasjer lages ut fra Excel-filen.
- Stegene øverst (Velg, Sammenlign, Ranger, Send) er lenker. Uten favoritter viser Sammenlign, Ranger og Send
  en melding i stedet for å åpne siden. Send åpner kvitteringen først når kunden har trykket «Send valget».
- På Ranger er de tre øverste favorittene valget som sendes (boksen). Resten vises gråtonet under boksen.
  Kvitteringen viser bare de tre. Antallet står i `CHOICES` i `script.js`.
  I en ekte løsning skal kjøperdata og rangeringen komme fra en server, ikke fra en fil.
