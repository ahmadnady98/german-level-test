/**
 * A1 Abschluss-Test – Google Apps Script (Web-App)
 *
 * Was es macht, wenn ein Schüler den Test absendet:
 *  1. Speichert die Audioaufnahme (falls vorhanden) in Google Drive
 *     (Ordner "A1-Test-Aufnahmen") und legt einen Link dazu in die E-Mail.
 *  2. Schickt dem Lehrer eine E-Mail mit allen Antworten + Link zur Aufnahme.
 *     Falsche Antworten (wrongKeys aus dem Modelltest) erscheinen rot
 *     mit der richtigen Lösung daneben. Alte Payloads ohne wrongKeys
 *     (alter Test) erzeugen eine normale E-Mail ohne Rot.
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
    const sectionScores =
      data.sectionScores && typeof data.sectionScores === "object"
        ? data.sectionScores
        : null;
    if (sectionScores) {
      lines.push(
        "Hören: " + (sectionScores.hoeren || "-") +
          " · Lesen: " + (sectionScores.lesen || "-") +
          " · Formular: " + (sectionScores.formular || "-")
      );
    }
    lines.push("");
    lines.push("Audioaufnahme: " + audioLink);
    lines.push("");
    lines.push("Alle Antworten:");
    const responses = data.responses || {};
    const wrongKeys = Array.isArray(data.wrongKeys) ? data.wrongKeys : [];
    const correctAnswers =
      data.correctAnswers && typeof data.correctAnswers === "object"
        ? data.correctAnswers
        : {};
    Object.keys(responses).forEach(function (k) {
      const v = responses[k];
      let line = "  " + k + ": " + (Array.isArray(v) ? v.join(", ") : v);
      if (wrongKeys.indexOf(k) !== -1) {
        line += "  ✗ falsch — richtig: " + (correctAnswers[k] || "");
      }
      lines.push(line);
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
      htmlBody: buildTeacherEmailHtml_(data, audioLink),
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

function escapeHtml_(value) {
  return String(value == null ? "" : value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

// HTML-Version der Lehrer-E-Mail. Falsche Antworten (data.wrongKeys) werden
// rot dargestellt, mit der richtigen Lösung (data.correctAnswers) daneben.
// Fehlen diese Felder (alter Test), ist die E-Mail ganz normal ohne Rot.
function buildTeacherEmailHtml_(data, audioLink) {
  const responses = data.responses || {};
  const wrongKeys = Array.isArray(data.wrongKeys) ? data.wrongKeys : [];
  const correctAnswers =
    data.correctAnswers && typeof data.correctAnswers === "object"
      ? data.correctAnswers
      : {};
  const sectionScores =
    data.sectionScores && typeof data.sectionScores === "object"
      ? data.sectionScores
      : null;

  const html = [];
  html.push('<div style="font-family: Arial, Helvetica, sans-serif; font-size: 14px; color: #222;">');
  html.push("<h2>Neues A1-Abschluss-Test-Ergebnis</h2>");
  html.push("<p><strong>Name:</strong> " + escapeHtml_(data.name || "") + "<br>");
  html.push("<strong>E-Mail:</strong> " + escapeHtml_(data.email || "") + "<br>");
  html.push(
    "<strong>Multiple-Choice:</strong> " +
      escapeHtml_(data.dropdownScore) +
      " von " +
      escapeHtml_(data.totalDropdown) +
      " richtig (" +
      escapeHtml_(data.percentage) +
      " %)"
  );
  if (sectionScores) {
    html.push(
      "<br><strong>Hören:</strong> " + escapeHtml_(sectionScores.hoeren || "-") +
        " &middot; <strong>Lesen:</strong> " + escapeHtml_(sectionScores.lesen || "-") +
        " &middot; <strong>Formular:</strong> " + escapeHtml_(sectionScores.formular || "-")
    );
  }
  html.push("</p>");
  if (audioLink && audioLink !== "Keine Aufnahme") {
    html.push(
      '<p><strong>Audioaufnahme:</strong> <a href="' +
        escapeHtml_(audioLink) +
        '">' +
        escapeHtml_(audioLink) +
        "</a></p>"
    );
  } else {
    html.push("<p><strong>Audioaufnahme:</strong> Keine Aufnahme</p>");
  }

  html.push("<h3>Alle Antworten:</h3>");
  html.push('<table style="border-collapse: collapse;">');
  Object.keys(responses).forEach(function (k) {
    const v = responses[k];
    const value = Array.isArray(v) ? v.join(", ") : v;
    if (wrongKeys.indexOf(k) !== -1) {
      html.push(
        '<tr style="color: #b00020; background-color: #fdecea;">' +
          '<td style="padding: 4px 10px 4px 4px; vertical-align: top;">' +
          escapeHtml_(k) +
          "</td>" +
          '<td style="padding: 4px; vertical-align: top;"><strong>' +
          escapeHtml_(value) +
          "</strong> ✗ falsch — richtig: <strong>" +
          escapeHtml_(correctAnswers[k] || "") +
          "</strong></td></tr>"
      );
    } else {
      html.push(
        '<tr><td style="padding: 4px 10px 4px 4px; vertical-align: top;">' +
          escapeHtml_(k) +
          '</td><td style="padding: 4px; vertical-align: top;">' +
          escapeHtml_(value) +
          "</td></tr>"
      );
    }
  });
  html.push("</table>");

  html.push("<h3>Freies Schreiben:</h3>");
  html.push(
    '<div style="white-space: pre-wrap; border: 1px solid #ddd; padding: 10px;">' +
      escapeHtml_(data.freeWriting || "(leer)") +
      "</div>"
  );
  html.push(
    "<p><strong>Audio aufgenommen:</strong> " +
      (data.hasRecordedAudio ? "Ja" : "Nein") +
      "</p>"
  );
  html.push("</div>");
  return html.join("\n");
}
