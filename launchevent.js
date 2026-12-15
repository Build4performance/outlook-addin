/*
 * Build4Performance – Agenda-controle bij opslaan/versturen (Outlook Smart Alerts)
 * Draait op OnAppointmentSend. Blokkeert of waarschuwt als:
 *  1. de locatie leeg is;
 *  2. de duur 0 minuten is of de eindtijd voor de begintijd ligt;
 *  3. er een Teams-meeting is zonder keuze: Meeting Room / Showroom of "online/thuis";
 *  4. de locatie extern is en er geen reistijd/overnachting is vermeld.
 * Een gebruiker kan bij een waarschuwing (SoftBlock) altijd "Toch verzenden" kiezen,
 * behalve bij regel 1 en 2 (harde fouten).
 */

const ROOMS = ["meetingroom@build4performance.com", "spreekkamer@build4performance.com", "showroom@build4performance.com"];
const OFFICE_WORDS = ["build4performance", "showroom", "meeting room", "spreekkamer", "industrieweg 25", "kantoor"];
const ONLINE_WORDS = ["online", "thuis", "remote", "teams-only", "alleen teams"];
const TRAVEL_WORDS = ["reistijd", "overnacht", "hotel"];
const SKIP_WORDS = ["vrij", "verlof", "thuiswerken", "ziek", "jarig", "privé", "prive", "afwezig"];

function getAsync(obj, opts) {
  return new Promise((resolve) => {
    const cb = (r) => resolve(r.status === Office.AsyncResultStatus.Succeeded ? r.value : null);
    opts ? obj.getAsync(opts, cb) : obj.getAsync(cb);
  });
}

function has(text, words) {
  const t = (text || "").toLowerCase();
  return words.some((w) => t.includes(w));
}

async function onAppointmentSendHandler(event) {
  try {
    const item = Office.context.mailbox.item;
    const [subject, location, start, end, body, required, optional] = await Promise.all([
      getAsync(item.subject),
      getAsync(item.location),
      getAsync(item.start),
      getAsync(item.end),
      getAsync(item.body, { coercionType: Office.CoercionType.Text }),
      getAsync(item.requiredAttendees),
      getAsync(item.optionalAttendees),
    ]);

    // Verlof / thuiswerken / privé: geen controle
    if (has(subject, SKIP_WORDS)) return event.completed({ allowEvent: true });

    const attendees = [...(required || []), ...(optional || [])].map((a) => (a.emailAddress || "").toLowerCase());
    const hasRoom = attendees.some((a) => ROOMS.includes(a)) || has(location, ["meeting room", "spreekkamer", "showroom"]);
    const isTeams = has(body, ["teams.microsoft.com", "microsoft teams"]) || has(location, ["microsoft teams"]);
    const loc = (location || "").trim();

    // 1. Locatie verplicht
    if (!loc) {
      return event.completed({
        allowEvent: false,
        errorMessage:
          "Vul eerst een locatie in. Kies 'Meeting Room' of 'Showroom' als het op kantoor is, 'Online/thuis' voor een Teams-call zonder ruimte, of het adres van de klant bij een installatie of bezoek.",
      });
    }

    // 2. Tijden moeten kloppen
    if (start && end && end.getTime() <= start.getTime()) {
      return event.completed({
        allowEvent: false,
        errorMessage: "De eindtijd ligt niet na de begintijd. Vul de juiste begin- en eindtijd in.",
      });
    }

    // 3. Teams-call: room nodig of niet?
    if (isTeams && !hasRoom && !has(loc, ONLINE_WORDS)) {
      return event.completed({
        allowEvent: false,
        errorMessage:
          "Dit is een Teams-meeting. Heb je de Meeting Room nodig? Voeg dan 'Meeting Room' toe als ruimte. Zo niet, zet 'Online' of 'Thuis' in de locatie.",
      });
    }

    // 4. Externe locatie: reistijd en overnachting
    const external = !has(loc, OFFICE_WORDS) && !has(loc, ONLINE_WORDS) && !has(loc, ["microsoft teams"]) && !hasRoom;
    if (external && !has(subject, TRAVEL_WORDS) && !has(body, TRAVEL_WORDS)) {
      return event.completed({
        allowEvent: false,
        errorMessage:
          "Externe locatie: plan ook de reistijd vanaf Hoogeveen in (aparte afspraak 'Reistijd' ervoor en erna). Overnacht je om op tijd te zijn of om de volgende dag terug te rijden? Zet 'overnachting' in de titel of beschrijving. Klik op 'Toch verzenden' als het al geregeld is.",
      });
    }

    event.completed({ allowEvent: true });
  } catch (e) {
    // Bij een technische fout nooit blokkeren
    event.completed({ allowEvent: true });
  }
}

Office.actions.associate("onAppointmentSendHandler", onAppointmentSendHandler);
