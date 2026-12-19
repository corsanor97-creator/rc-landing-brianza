/* ============================================================
   LEAD -> GOOGLE SHEET  (Google Apps Script)
   Riceve i dati del form della landing e scrive una riga nel
   foglio. Invia anche una email di notifica a ogni nuova lead.

   COME ATTIVARLO (una volta sola):
   1. Crea un nuovo Google Sheet (sheets.new).
   2. Menu: Estensioni -> Apps Script.
   3. Cancella tutto il codice di esempio e incolla QUESTO file.
   4. (Opzionale) Cambia NOTIFY_EMAIL con l'indirizzo dove vuoi
      ricevere gli avvisi. Lascia "" per non ricevere email.
   5. Salva (icona floppy).
   6. In alto: Distribuisci -> Nuova distribuzione.
   7. Tipo -> "App web".
        - Esegui come: Me
        - Chi ha accesso: Chiunque
   8. Distribuisci -> autorizza l'accesso (accetta i permessi).
   9. Copia l'"URL dell'app web" (finisce con /exec).
   10. L'URL va nel sito, nella riga var SHEET_ENDPOINT = '...';

   NB: se in futuro modifichi questo script, vai su
   "Distribuisci -> Gestisci distribuzioni" e pubblica una
   nuova versione (l'URL resta lo stesso).
   ============================================================ */

var NOTIFY_EMAIL = "corsano.r97@gmail.com"; // <- avvisi via email (metti "" per disattivare)
var SHEET_NAME   = "Lead";                  // nome della scheda dove salvare

function doPost(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);

    // intestazioni alla prima esecuzione
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["Data", "Nome e cognome", "Azienda", "P.IVA", "Email", "Telefono", "Messaggio", "Fonte"]);
    }

    var p = (e && e.parameter) ? e.parameter : {};

    // il sito invia "azienda | obiettivo" nello stesso campo: li separo
    var azienda = p.azienda || "";
    var messaggio = p.messaggio || "";
    if (!messaggio && azienda.indexOf(" | ") > -1) {
      messaggio = azienda.substring(azienda.indexOf(" | ") + 3);
      azienda = azienda.substring(0, azienda.indexOf(" | "));
    }

    sheet.appendRow([
      new Date(),
      p.nome     || "",
      azienda,
      p.piva     || "",
      p.email    || "",
      p.telefono || "",
      messaggio,
      p.fonte    || ""
    ]);

    if (NOTIFY_EMAIL) {
      var campi = [
        ["Nome e cognome", p.nome],
        ["Azienda e settore", azienda],
        ["Obiettivo", messaggio],
        ["Email", p.email],
        ["Telefono", p.telefono]
      ];
      var testo = "Nuova richiesta da riccardocorsano.it\n\n";
      var html = '<div style="font-family:Arial,sans-serif;font-size:15px;color:#16151A;line-height:1.5">' +
                 '<p style="margin:0 0 18px;font-size:17px"><b>Nuova richiesta da riccardocorsano.it</b></p>';
      for (var i = 0; i < campi.length; i++) {
        var v = campi[i][1] || "-";
        testo += campi[i][0].toUpperCase() + "\n" + v + "\n\n";
        html += '<p style="margin:0 0 14px"><span style="font-size:12px;color:#7D7983;text-transform:uppercase;letter-spacing:.08em">' +
                campi[i][0] + '</span><br>' + String(v).replace(/</g, "&lt;") + '</p>';
      }
      html += '</div>';
      MailApp.sendEmail({
        to: NOTIFY_EMAIL,
        subject: "Nuova richiesta dal sito: " + (p.nome || "senza nome"),
        body: testo,
        htmlBody: html,
        replyTo: p.email || NOTIFY_EMAIL
      });
    }

    return ContentService
      .createTextOutput(JSON.stringify({ result: "ok" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ result: "error", error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
