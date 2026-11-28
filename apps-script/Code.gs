/**
 * A1 Abschluss-Test – Google Apps Script (Web-App)
 *
 * Was es macht, wenn ein Schüler den Test absendet:
 *  1. Speichert die Audioaufnahme (falls vorhanden) in Google Drive
 *     (Ordner "A1-Test-Aufnahmen") und legt einen Link dazu in die E-Mail.
 *  2. Schickt dem Lehrer eine E-Mail mit allen Antworten + Link zur Aufnahme.
 *  3. Schickt dem Schüler eine Danke-E-Mail (deutsch).
 *
 * EINRICHTUNG (einmalig):
 *  1. script.google.com öffnen -> das bestehende Projekt öffnen
 *     (das Projekt, aus dem die aktuelle APPS_SCRIPT_URL stammt)
 *     oder ein neues Projekt erstellen und diesen Code einfügen.
 *  2. TEACHER_EMAIL unten anpassen (falls nötig).
 *  3. Bereitstellen -> Neue Bereitstellung -> Typ: Web-App
 *     Ausführen als: Ich | Zugriff: Jeder
 *  4. Beim ersten Bereitstellen die Berechtigungen erlauben
 *     (Google Drive + Gmail senden).
 *  5. Bei einer bestehenden Bereitstellung: Bereitstellen ->
 *     Bereitstellungen verwalten -> Bearbeiten -> Version: Neue Version ->
 *     Bereitstellen. Die /exec-URL bleibt dann gleich, die Seite
 *     (index.html) muss nicht geändert werden.
 */

const TEACHER_EMAIL = "ahmadnady638@gmail.com";
const AUDIO_FOLDER_NAME = "A1-Test-Aufnahmen";
const SHEET_ID = "1_r2OpC6OrjIwQ34z-8LPj1vj4oTrFacur_RvqXrIHMg"; // "Antworten vom A1 Abschluss-Test"

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);

    // --- 1. Audioaufnahme in Drive speichern ---
    let audioLink = "Keine Aufnahme";
    if (data.audioBase64) {
      const folder = getOrCreateFolder(AUDIO_FOLDER_NAME);
      const mime = data.audioMime || "audio/webm";
      const filename = data.audioFilename || "aufnahme.webm";
      const blob = Utilities.newBlob(
        Utilities.base64Decode(data.audioBase64),
        mime,
        filename
      );
      const file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      audioLink = file.getUrl();
    }

    // --- 2. E-Mail an den Lehrer ---
    const lines = [];
    lines.push("Neues A1-Abschluss-Test-Ergebnis");
    lines.push("");
    lines.push("Name: " + (data.name || ""));
    lines.push("E-Mail: " + (data.email || ""));
    lines.push(
      "Multiple-Choice: " +
        data.dropdownScore +
        " von " +
        data.totalDropdown +
        " richtig (" +
        data.percentage +
        " %)"
    );
    lines.push("");
    lines.push("Audioaufnahme: " + audioLink);
    lines.push("");
    lines.push("Alle Antworten:");
    const responses = data.responses || {};
    Object.keys(responses).forEach(function (k) {
      const v = responses[k];
      lines.push("  " + k + ": " + (Array.isArray(v) ? v.join(", ") : v));
    });
    lines.push("");
    lines.push("Freies Schreiben:");
    lines.push(data.freeWriting || "(leer)");
    lines.push("");
    lines.push("Audio aufgenommen: " + (data.hasRecordedAudio ? "Ja" : "Nein"));

    // --- 1b. Antwort in der Tabelle loggen (optional, schlägt nie fehl) ---
    try {
      const ss = SpreadsheetApp.openById(SHEET_ID);
      const sheet = ss.getSheets()[0];
      if (sheet.getLastRow() === 0) {
        sheet.appendRow([
          "Zeit",
          "Name",
          "E-Mail",
          "Multiple-Choice (richtig)",
          "Multiple-Choice (gesamt)",
          "Prozent",
          "Audio-Link",
          "Freies Schreiben",
          "Audio aufgenommen",
        ]);
      }
      sheet.appendRow([
        new Date(),
        data.name || "",
        data.email || "",
        data.dropdownScore,
        data.totalDropdown,
        data.percentage,
        audioLink,
        data.freeWriting || "",
        data.hasRecordedAudio ? "Ja" : "Nein",
      ]);
    } catch (sheetErr) {
      // Sheet-Logging ist optional; E-Mails gehen trotzdem raus.
    }

    MailApp.sendEmail({
      to: TEACHER_EMAIL,
      subject:
        "Neue A1-Test-Antwort: " +
        (data.name || "") +
        " (" +
        data.dropdownScore +
        "/" +
        data.totalDropdown +
        ")",
      body: lines.join("\n"),
    });

    // --- 3. Danke-E-Mail an den Schüler ---
    if (data.email) {
      MailApp.sendEmail({
        to: data.email,
        subject: "Vielen Dank für deine Teilnahme – A1 Abschluss-Test",
        body:
          "Hallo " +
          (data.name || "") +
          ",\n\n" +
          "vielen Dank für deine Teilnahme am A1 Abschluss-Test! " +
          "Wir haben deine Antworten erhalten. Die offenen Aufgaben " +
          "werden jetzt ausgewertet. Du bekommst dein Ergebnis bald.\n\n" +
          "Viel Erfolg!\n" +
          "German Capsules – Herr Ahmed Nady",
      });
    }

    return ContentService.createTextOutput(
      JSON.stringify({ ok: true, audioLink: audioLink })
    ).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(
      JSON.stringify({ ok: false, error: String(err) })
    ).setMimeType(ContentService.MimeType.JSON);
  }
}

function getOrCreateFolder(name) {
  const folders = DriveApp.getFoldersByName(name);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(name);
}
