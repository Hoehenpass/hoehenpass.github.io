// =====================================================================
//  kern.js  –  Das "Einsetzen" der Mitarbeiterdaten in die Vorlage
// ---------------------------------------------------------------------
//  Wird vom Arbeiter (launchevent.js) UND von der Vorschau-Seite benutzt,
//  damit die Vorschau garantiert genauso aussieht wie die echte Mail.
// =====================================================================

// Welche Platzhalter die Agentur benutzen darf und woher der Wert kommt.
// Links: so steht es in der Vorlage (%%DisplayName%%)
// Rechts: so heißt das Feld in den Kontaktinfos (Microsoft 365 / Entra)
export const PLATZHALTER = {
  DisplayName: "displayName",          // Anzeigename, z.B. "Max Mustermann"
  FirstName: "givenName",              // Vorname
  LastName: "surname",                 // Nachname
  Title: "jobTitle",                   // Position
  Department: "department",            // Abteilung
  Company: "companyName",              // Firma
  Office: "officeLocation",            // Büro
  Phone: "phone",                      // Telefon (erste geschäftliche Nummer)
  MobilePhone: "mobilePhone",          // Handy
  WindowsEmailAddress: "mail",         // E-Mail-Adresse
  Street: "streetAddress",             // Straße
  City: "city",                        // Ort
  PostalCode: "postalCode",            // PLZ
};

// Sonderzeichen unschädlich machen, damit z.B. ein "&" im Namen
// das HTML der Signatur nicht kaputt macht.
export function escapeHtml(text) {
  return String(text ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

// Telefonnummer säubern: Leerzeichen und alte, von Hand eingetippte
// Trennstriche "|" am Anfang/Ende entfernen (z.B. "0261 9534340 |").
function saubereNummer(text) {
  return String(text ?? "").replace(/^[\s|]+|[\s|]+$/g, "");
}

// Sonder-Platzhalter: %%PhoneSeparator%% wird nur dann zu " | ",
// wenn Festnetz UND Handy vorhanden sind. Sonst bleibt er leer.
const TRENNER = "&nbsp;|&nbsp;";

// Ersetzt alle %%Platzhalter%% in der Vorlage durch die Daten der Person.
// Unbekannte oder leere Platzhalter werden einfach leer gelassen.
export function fuelleVorlage(vorlageHtml, person) {
  const p = { ...person, phone: saubereNummer(person.phone), mobilePhone: saubereNummer(person.mobilePhone) };
  return vorlageHtml.replace(/%%(\w+)%%/g, (_ganz, name) => {
    if (name === "PhoneSeparator") return p.phone && p.mobilePhone ? TRENNER : "";
    const feld = PLATZHALTER[name];
    return feld ? escapeHtml(p[feld]) : "";
  });
}

// Macht aus der Antwort von Microsoft Graph (/me) eine einfache Person.
export function personAusGraph(g) {
  return {
    displayName: g.displayName,
    givenName: g.givenName,
    surname: g.surname,
    jobTitle: g.jobTitle,
    department: g.department,
    companyName: g.companyName,
    officeLocation: g.officeLocation,
    phone: (g.businessPhones && g.businessPhones[0]) || "",
    mobilePhone: g.mobilePhone,
    mail: g.mail,
    streetAddress: g.streetAddress,
    city: g.city,
    postalCode: g.postalCode,
  };
}

// Welche Vorlagen-Datei gerade dran ist, laut config.json.
// "aktiv": 0 bedeutet: gar keine Signatur einfügen.
export function vorlagenPfad(config) {
  const nr = Number(config.aktiv);
  if (!nr) return null;
  return `vorlagen/signatur${nr}.html`;
}
