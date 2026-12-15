# B4P Agenda-controle (Outlook Smart Alerts)

Controleert bij het opslaan/versturen van een afspraak:
1. Locatie ingevuld (anders blokkeren).
2. Eindtijd na begintijd (anders blokkeren).
3. Teams-meeting: Meeting Room toevoegen óf "Online"/"Thuis" in de locatie.
4. Externe locatie: reistijd vanaf Hoogeveen en eventuele overnachting vermelden (waarschuwing, "Toch verzenden" kan).

Verlof, thuiswerken, ziek, jarig en privé-afspraken worden overgeslagen.

## 1. Hosten (HTTPS verplicht)
Zet `commands.html`, `launchevent.js`, `icon-64.png` en `icon-128.png` in één HTTPS-map, bijvoorbeeld:
- een map op de website (https://www.build4performance.com/outlook-addin/), of
- GitHub Pages / Azure Static Web Apps (gratis).

Vervang in `manifest.xml` overal `https://HOST` door die map (zonder slash aan het eind).

## 2. Uitrollen naar iedereen
Microsoft 365-beheercentrum → Instellingen → Geïntegreerde apps → Aangepaste apps uploaden → "Office-invoegtoepassing" → manifest.xml uploaden → toewijzen aan "Iedereen" (of de groep medewerkers). Na maximaal 24 uur zichtbaar in nieuwe Outlook, Outlook op het web en klassieke Outlook (versie 2308 of nieuwer).

## Let op
- Werkt niet in Outlook op iOS of Android, en niet voor afspraken die via Teams worden aangemaakt.
- De reistijd wordt niet automatisch berekend door de add-in. Dat doet de dagelijkse agendacontrole om 07:47: die maakt conceptmails met de voorgestelde reistijd.
