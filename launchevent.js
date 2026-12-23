/*
 * Build4Performance – Agenda-controle bij opslaan/versturen (Outlook Smart Alerts)
 * Draait op OnAppointmentSend. Blokkeert of waarschuwt als:
 *  1. de locatie leeg is;
 *  2. de duur 0 minuten is of de eindtijd voor de begintijd ligt;
 *  3. er een Teams-meeting is zonder keuze: Meeting Room / Showroom of "online/thuis";
 *  4. de locatie extern is en er geen reistijd/overnachting is vermeld.
 *
 * LET OP: classic Outlook voor Windows draait dit bestand in een beperkte JavaScript-runtime.
 * Daarom bewust ES5: geen async/await, geen arrow functions, geen spread, geen Promise.
 * Met async/await loopt de controle in classic Outlook vast (time-out).
 */

var ROOMS = ["meetingroom@build4performance.com", "spreekkamer@build4performance.com", "showroom@build4performance.com"];
var OFFICE_WORDS = ["build4performance", "showroom", "meeting room", "spreekkamer", "industrieweg 25", "kantoor"];
var ONLINE_WORDS = ["online", "thuis", "remote", "teams-only", "alleen teams"];
var TRAVEL_WORDS = ["reistijd", "overnacht", "hotel"];
var SKIP_WORDS = ["vrij", "verlof", "thuiswerken", "ziek", "jarig", "privé", "prive", "afwezig"];

function has(text, words) {
  var t = (text || "").toLowerCase();
  for (var i = 0; i < words.length; i++) {
    if (t.indexOf(words[i]) !== -1) return true;
  }
  return false;
}

// Haalt alle velden op met callbacks (geen Promises) en roept daarna done(values) aan.
function collect(item, done) {
  var keys = ["subject", "location", "start", "end", "body", "required", "optional"];
  var values = {};
  var pending = keys.length;
  function finish(key) {
    return function (r) {
      values[key] = r && r.status === Office.AsyncResultStatus.Succeeded ? r.value : null;
      pending--;
      if (pending === 0) done(values);
    };
  }
  function safe(fn, key) {
    try { fn(finish(key)); } catch (e) { finish(key)(null); }
  }
  safe(function (cb) { item.subject.getAsync(cb); }, "subject");
  safe(function (cb) { item.location.getAsync(cb); }, "location");
  safe(function (cb) { item.start.getAsync(cb); }, "start");
  safe(function (cb) { item.end.getAsync(cb); }, "end");
  safe(function (cb) { item.body.getAsync(Office.CoercionType.Text, cb); }, "body");
  safe(function (cb) { item.requiredAttendees.getAsync(cb); }, "required");
  safe(function (cb) { item.optionalAttendees.getAsync(cb); }, "optional");
}

function onAppointmentSendHandler(event) {
  var finished = false;
  function complete(opts) {
    if (finished) return;
    finished = true;
    event.completed(opts);
  }
  // Vangnet: na 4 seconden doorlaten (Outlook toont na 5 seconden "duurt langer dan verwacht" en blokkeert dan).
  setTimeout(function () { complete({ allowEvent: true }); }, 4000);

  try {
    collect(Office.context.mailbox.item, function (v) {
      try {
        var subject = v.subject || "";
        var loc = (v.location || "").trim();
        var body = v.body || "";

        // Verlof / thuiswerken / privé: geen controle
        if (has(subject, SKIP_WORDS)) return complete({ allowEvent: true });

        var people = (v.required || []).concat(v.optional || []);
        var hasRoom = has(loc, ["meeting room", "spreekkamer", "showroom"]);
        for (var i = 0; i < people.length && !hasRoom; i++) {
          if (ROOMS.indexOf(((people[i] && people[i].emailAddress) || "").toLowerCase()) !== -1) hasRoom = true;
        }
        var isTeams = has(body, ["teams.microsoft.com", "microsoft teams"]) || has(loc, ["microsoft teams"]);

        // 1. Locatie verplicht
        if (!loc && !hasRoom) {
          return complete({
            allowEvent: false,
            errorMessage:
              "Vul eerst een locatie in. Kies 'Meeting Room' of 'Showroom' als het op kantoor is, 'Online/thuis' voor een Teams-call zonder ruimte, of het adres van de klant bij een installatie of bezoek."
          });
        }

        // 2. Tijden moeten kloppen
        if (v.start && v.end && v.end.getTime() <= v.start.getTime()) {
          return complete({
            allowEvent: false,
            errorMessage: "De eindtijd ligt niet na de begintijd. Vul de juiste begin- en eindtijd in."
          });
        }

        // 3. Teams-call: room nodig of niet?
        if (isTeams && !hasRoom && !has(loc, ONLINE_WORDS)) {
          return complete({
            allowEvent: false,
            errorMessage:
              "Dit is een Teams-meeting. Heb je de Meeting Room nodig? Voeg dan 'Meeting Room' toe als ruimte. Zo niet, zet 'Online' of 'Thuis' in de locatie."
          });
        }

        // 4. Externe locatie: reistijd en overnachting (waarschuwing, toch verzenden mag)
        var external = loc && !has(loc, OFFICE_WORDS) && !has(loc, ONLINE_WORDS) && !has(loc, ["microsoft teams"]) && !hasRoom;
        if (external && !has(subject, TRAVEL_WORDS) && !has(body, TRAVEL_WORDS)) {
          var opts = {
            allowEvent: false,
            errorMessage:
              "Externe locatie: plan ook de reistijd vanaf Hoogeveen in (aparte afspraak 'Reistijd' ervoor en erna). Overnacht je? Zet 'overnachting' in de titel of beschrijving. Is het al geregeld, kies dan 'Toch verzenden'."
          };
          if (Office.context.requirements && Office.context.requirements.isSetSupported("Mailbox", "1.14")) {
            opts.sendModeOverride = Office.MailboxEnums.SendModeOverride.PromptUser;
          } else {
            opts = { allowEvent: true }; // oudere Outlook: niet hard blokkeren op een waarschuwing
          }
          return complete(opts);
        }

        complete({ allowEvent: true });
      } catch (e) {
        complete({ allowEvent: true });
      }
    });
  } catch (e) {
    // Bij een technische fout nooit blokkeren
    complete({ allowEvent: true });
  }
}

if (typeof Office !== "undefined" && Office.actions) {
  Office.actions.associate("onAppointmentSendHandler", onAppointmentSendHandler);
}
