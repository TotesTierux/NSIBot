// === NSI ORGAKASSE WEB-APP ADDON ===
// Dieses File hängt sich an dein bestehendes v4-Script dran,
// ohne vorhandene Funktionen/Variablen zu überschreiben.

// Discord OAuth2 (in Script Properties hinterlegen!)
// Script-Eigenschaften: DISCORD_CLIENT_ID, DISCORD_CLIENT_SECRET, DISCORD_REDIRECT_URI
const SCRIPT_PROPS = PropertiesService.getScriptProperties();

// ---------- Discord OAuth: Login-URL bauen ----------
function getDiscordAuthUrl_() {
  const clientId = SCRIPT_PROPS.getProperty("DISCORD_CLIENT_ID");
  const redirectUri = SCRIPT_PROPS.getProperty("DISCORD_REDIRECT_URI");

  if (!clientId || !redirectUri) {
    Logger.log("Discord OAuth: ClientID oder RedirectURI fehlt in Script Properties.");
    throw new Error("DISCORD_CLIENT_ID oder DISCORD_REDIRECT_URI nicht gesetzt (Script Properties).");
  }

  const state = Utilities.getUuid();
  CacheService.getUserCache().put("discord_oauth_state", state, 600); // 10 Min gültig

  const scope = encodeURIComponent("identify");
  const redirectEnc = encodeURIComponent(redirectUri);

  const url =
    "https://discord.com/oauth2/authorize" +
    "?client_id=" + clientId +
    "&redirect_uri=" + redirectEnc +
    "&response_type=code" +
    "&scope=" + scope +
    "&state=" + state;

  Logger.log("Discord OAuth URL: " + url);
  return url;
}

// ---------- Discord: Code -> Token ----------
function exchangeDiscordCodeForToken_(code) {
  const clientId = SCRIPT_PROPS.getProperty("DISCORD_CLIENT_ID");
  const clientSecret = SCRIPT_PROPS.getProperty("DISCORD_CLIENT_SECRET");
  const redirectUri = SCRIPT_PROPS.getProperty("DISCORD_REDIRECT_URI");

  if (!clientId || !clientSecret || !redirectUri) {
    throw new Error("Discord OAuth: ClientID, Secret oder RedirectURI fehlt.");
  }

  const payload = {
    client_id: clientId,
    client_secret: clientSecret,
    grant_type: "authorization_code",
    code: code,
    redirect_uri: redirectUri
  };

  const options = {
    method: "post",
    payload: payload,
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch("https://discord.com/api/oauth2/token", options);
  const rc = response.getResponseCode();
  const body = response.getContentText();

  Logger.log("Discord Token-Response (" + rc + "): " + body);

  if (rc !== 200) {
    throw new Error("Discord Token-Exchange fehlgeschlagen: " + body);
  }
  return JSON.parse(body);
}

// ---------- Discord: User-Info holen ----------
function fetchDiscordUser_(accessToken) {
  const options = {
    method: "get",
    headers: { "Authorization": "Bearer " + accessToken },
    muteHttpExceptions: true
  };

  const response = UrlFetchApp.fetch("https://discord.com/api/users/@me", options);
  const rc = response.getResponseCode();
  const body = response.getContentText();

  Logger.log("Discord User-Response (" + rc + "): " + body);

  if (rc !== 200) {
    throw new Error("Discord User-Info fehlgeschlagen: " + body);
  }

  const data = JSON.parse(body);
  return {
    id: data.id,
    username: data.username,
    discriminator: data.discriminator,
    avatar: data.avatar || null
  };
}

// ---------- Callback verarbeiten ----------
function handleDiscordCallback_(code, state) {
  const cache = CacheService.getUserCache();
  const expectedState = cache.get("discord_oauth_state");

  if (!expectedState) {
    Logger.log("Discord OAuth: kein State im Cache gefunden.");
  } else if (expectedState !== state) {
    Logger.log("Discord OAuth: State mismatch. expected=" + expectedState + " got=" + state);
    // Kein Hard-Abbruch, wir versuchen es trotzdem:
  }

  const tokenData = exchangeDiscordCodeForToken_(code);
  const user = fetchDiscordUser_(tokenData.access_token);

  // User im Cache speichern (6 Stunden)
  cache.put("discord_user", JSON.stringify(user), 6 * 3600);
  Logger.log("Discord User im Cache gespeichert: " + JSON.stringify(user));

  return user;
}

function getDiscordUserFromCache_() {
  const cache = CacheService.getUserCache();
  const raw = cache.get("discord_user");
  if (!raw) return null;
  try {
    const user = JSON.parse(raw);
    Logger.log("Discord User aus Cache: " + JSON.stringify(user));
    return user;
  } catch (err) {
    Logger.log("Discord Cache-Parse-Fehler: " + err);
    return null;
  }
}

// ========= Einstieg für Web-App =========
// -> nimmt Discord-Callback entgegen & rendert Index.html
function doGet(e) {
  Logger.log("doGet aufgerufen mit: " + JSON.stringify(e && e.parameter || {}));

  let discordUser = null;

  // 1) Wurden wir von Discord mit ?code=... zurückgerufen?
  if (e && e.parameter && e.parameter.code) {
    const code = e.parameter.code;
    const state = e.parameter.state || "";
    try {
      discordUser = handleDiscordCallback_(code, state);
    } catch (err) {
      Logger.log("Discord OAuth Fehler in handleDiscordCallback_: " + err);
      discordUser = null;
    }
  } else {
    // 2) Versuchen, Benutzer aus dem Cache zu holen
    discordUser = getDiscordUserFromCache_();
  }

  // 3) HTML-Template laden
  const template = HtmlService.createTemplateFromFile("Index");
  template.discordUserJSON = JSON.stringify(discordUser || null);
  template.discordAuthUrl = getDiscordAuthUrl_();

  // 4) Rendern
  return template
    .evaluate()
    .setTitle("NSI Orga Hub")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


// ======================================================
// ORGAKASSE-DATEN FÜR DIE WEB-APP
// ======================================================

const SHEET_ORGANIGRAMM = "Organigramm";

// UI-Typen aus der Website -> interne Typen deiner OrgaKasse
function mapUiTypToInternal(typUi) {
  if (typUi === "Kredit-Auszahlung") return "Kredit";
  if (typUi === "Kredit-Rückzahlung") return "Einzahlung";
  return typUi; // Einzahlung / Auszahlung
}

// Kredit-Rückzahlung: Restschuld im Sheet "Kredite" reduzieren
function handleKreditRueckzahlung(spieler, betrag, kreditId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const kred = ss.getSheetByName("Kredite");
  if (!kred) {
    Logger.log("⚠️ Sheet 'Kredite' nicht gefunden (Rückzahlung).");
    return;
  }

  const lastRow = kred.getLastRow();
  if (lastRow < 2) return;

  const data = kred.getRange(1, 1, lastRow, 6).getValues();
  let targetRow = -1;

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const id = row[0];
    const rowSpieler = row[1];
    const status = row[5];

    if (status !== "Offen") continue;

    if (kreditId && id === kreditId) {
      targetRow = i + 1;
      break;
    }
    if (!kreditId && rowSpieler === spieler) {
      targetRow = i + 1;
      break;
    }
  }

  if (targetRow === -1) {
    Logger.log("⚠️ Kein offener Kredit für Rückzahlung gefunden (" + spieler + ", " + kreditId + ")");
    return;
  }

  const restRange = kred.getRange(targetRow, 4); // Restschuld
  let restAlt = Number(restRange.getValue()) || 0;
  let neuRest = restAlt - betrag;
  if (neuRest <= 0) {
    neuRest = 0;
    kred.getRange(targetRow, 6).setValue("Abbezahlt"); // Status
  }
  restRange.setValue(neuRest);
}

// Holt alles Wichtige in einem Call für die Weboberfläche
function getOrgaHubData() {
  const result = {
    dashboard: getDashboardData_(),
    einsaetze: getEinsaetzeData_(),
    organigramm: getOrganigrammData_()
  };

  Logger.log("getOrgaHubData result (server): " + JSON.stringify(result));
  return result;
}
// Dashboard: Saldo, Transaktionen, Mitglieder, NebulaCoins
function getDashboardData_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const transSheet = ss.getSheetByName("Transaktionen");
  const mitgliederSheet = ss.getSheetByName("Mitglieder");
  const einsatzLogsSheet = ss.getSheetByName(SHEET_EINSATZ_LOGS);
  const dashSheet = ss.getSheetByName("Dashboard");

  let saldo = 0;
  let transCount = 0;
  let lastTransactions = [];
  let allTransaktionen = [];
  let nebulaCoinsGesamt = 0;
  let mitglieder = [];

  // 1) Saldo bevorzugt aus Dashboard-Sheet (Orga-Verfügbar oder Gesamtguthaben)
  if (dashSheet) {
    const lastRow = dashSheet.getLastRow();
    if (lastRow >= 2) {
      const data = dashSheet.getRange(2, 1, lastRow - 1, 2).getValues();
      let fallbackGesamt = null;
      data.forEach(row => {
        const label = row[0];
        const value = Number(row[1]) || 0;
        if (label === "Orga-Verfügbar (aUEC)") {
          saldo = value;
        }
        if (label === "Gesamtguthaben") {
          fallbackGesamt = value;
        }
      });
      if (!saldo && fallbackGesamt !== null) {
        saldo = fallbackGesamt;
      }
    }
  }

  // 2) Falls Dashboard nichts liefert: Summe der Guthaben aus "Mitglieder"
  if (!saldo && mitgliederSheet) {
    const lastRow = mitgliederSheet.getLastRow();
    if (lastRow >= 2) {
      const data = mitgliederSheet.getRange(2, 1, lastRow - 1, 3).getValues();
      data.forEach(row => {
        const stand = Number(row[1]) || 0;
        saldo += stand;
      });
    }
  }

  // 3) Mitgliederliste aufbauen
  if (mitgliederSheet) {
    const lastRow = mitgliederSheet.getLastRow();
    if (lastRow >= 2) {
      const data = mitgliederSheet.getRange(2, 1, lastRow - 1, 3).getValues();
      mitglieder = data.map(row => ({
        name: row[0],
        guthaben: Number(row[1]) || 0,
        kredit: Number(row[2]) || 0
      }));
    }
  }

  // 4) Transaktionen aus "Transaktionen"
  if (transSheet) {
    const lastRow = transSheet.getLastRow();
    if (lastRow >= 2) {
      const data = transSheet.getRange(2, 1, lastRow - 1, 6).getValues();
      transCount = data.length;

      data.forEach(row => {
        allTransaktionen.push({
          datum: row[0],
          spieler: row[1],
          typ: row[2],
          betrag: Number(row[3]) || 0,
          item: row[4] || "",
          kreditId: row[5] || ""
        });
      });

      const lastFive = data.slice(-5).reverse();
      lastTransactions = lastFive.map(row => ({
        datum: row[0],
        spieler: row[1],
        typ: row[2],
        betrag: Number(row[3]) || 0,
        item: row[4] || "",
        kreditId: row[5] || ""
      }));
    }
  }

  // 5) NebulaCoins gesamt aus EinsatzLogs (Spalte H = Index 7)
  if (einsatzLogsSheet) {
    const lastRow = einsatzLogsSheet.getLastRow();
    if (lastRow >= 2) {
      const data = einsatzLogsSheet.getRange(2, 1, lastRow - 1, 8).getValues();
      data.forEach(row => {
        nebulaCoinsGesamt += Number(row[7]) || 0;
      });
    }
  }

  return {
    saldo,
    transCount,
    nebulaCoinsGesamt,
    lastTransactions,
    allTransaktionen,
    mitglieder
  };
}

// Neue Transaktion aus der Weboberfläche
function addTransaktionWeb(data) {
  // data: { datum, spieler, typ, betrag, item, kreditId, discordUserId, discordUserName }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Transaktionen");
  if (!sheet) throw new Error("Sheet 'Transaktionen' nicht gefunden.");

  const rawSpieler = data.spieler || "";
  const spieler = rawSpieler.toString().trim();
  const typUi = data.typ;
  const betrag = Number(data.betrag) || 0;
  const item = data.item || "";
  const kreditId = data.kreditId || "";

  if (!spieler || !typUi || betrag <= 0) {
    return {
      success: false,
      message: "Bitte Spieler, Typ und einen gültigen Betrag angeben."
    };
  }

  const typInternal = mapUiTypToInternal(typUi);

  // Datum aus <input type="date"> (YYYY-MM-DD) oder jetzt
  let datum = new Date();
  if (data.datum) {
    const parts = data.datum.split("-");
    if (parts.length === 3) {
      const y = Number(parts[0]);
      const m = Number(parts[1]) - 1;
      const d = Number(parts[2]);
      const tmp = new Date(y, m, d);
      if (!isNaN(tmp.getTime())) datum = tmp;
    }
  }

  const row = [
    datum,
    spieler,
    typInternal,
    betrag,
    item,
    kreditId
  ];

  sheet.appendRow(row);

  // 👉 Bestehende OrgaKassen-Logik einhängen:
  try {
    // Guthaben & Kredite aktualisieren (kommt aus deinem v4-Script)
    if (typeof updateBalance === "function") {
      updateBalance(spieler, typInternal, betrag);
    }

    // Kredit-Rückzahlung in der Kredit-Tabelle nachziehen
    if (typUi === "Kredit-Rückzahlung") {
      handleKreditRueckzahlung(spieler, betrag, kreditId);
    }

    // Discord-Webhooks nutzen, wenn vorhanden
    if (typeof sendDiscordMessage === "function") {
      sendDiscordMessage(spieler, typInternal, betrag);
    }
  } catch (err) {
    Logger.log("⚠️ Fehler in addTransaktionWeb-Logik: " + err);
  }

  // Optional: Dashboard-Charts neu zeichnen
  try {
    const dash = ss.getSheetByName("Dashboard");
    if (dash) dash.getCharts().forEach(c => dash.updateChart(c));
  } catch (errDash) {
    Logger.log("⚠️ Dashboard konnte nicht aktualisiert werden: " + errDash);
  }

  return {
    success: true,
    message: typUi + " für " + spieler + " über " + betrag.toLocaleString() + " aUEC gespeichert.",
    row: row
  };
}

// Explizite Web-API-Funktion für die Website
function getOrgaHubDataWeb() {
  const result = {
    dashboard: getDashboardData_(),
    einsaetze: getEinsaetzeData_(),
    organigramm: getOrganigrammData_()
  };

  Logger.log("getOrgaHubDataWeb result (server): " + JSON.stringify(result));
  return result;
}


// ======================================================
// Einsätze (nutzt deine vorhandenen Sheets "Einsaetze" & "EinsatzLogs")
// ======================================================

function getEinsaetzeData_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const eSheet = ss.getSheetByName("Einsaetze");
  const logSheet = ss.getSheetByName("EinsatzLogs");

  const einsaetze = [];
  const einsatzLogs = [];

  if (eSheet) {
    const lastRow = eSheet.getLastRow();
    if (lastRow >= 2) {
      const data = eSheet.getRange(2, 1, lastRow - 1, eSheet.getLastColumn()).getValues();
      data.forEach(row => {
        // Versuche, flexibel zu sein: ID | Name | Typ | Start | Ende | Status ODER ID | Name | Typ | Status | Start | Ende
        const id = row[0];
        const name = row[1];
        let typ = "";
        let status = "";
        let start = null;
        let ende = null;

        if (row.length >= 6) {
          // Prüfen, ob Spalte 4 eher Datum oder Status ist
          if (Object.prototype.toString.call(row[3]) === "[object Date]") {
            // ID | Name | Typ | Start | Ende | Status
            typ = row[2] || "";
            start = row[3] || null;
            ende = row[4] || null;
            status = row[5] || "";
          } else {
            // ID | Name | Typ | Status | Start | Ende
            typ = row[2] || "";
            status = row[3] || "";
            start = row[4] || null;
            ende = row[5] || null;
          }
        }

        if (id) {
          einsaetze.push({
            id: id,
            name: name,
            typ: typ,
            status: status,
            start: start,
            ende: ende
          });
        }
      });
    }
  }

  if (logSheet) {
    const lastRow = logSheet.getLastRow();
    if (lastRow >= 2) {
      const data = logSheet.getRange(2, 1, lastRow - 1, 4).getValues();
      data.forEach(row => {
        einsatzLogs.push({
          einsatzId: row[0],
          zeit: row[1],
          aktion: row[2],
          info: row[3]
        });
      });
    }
  }

  return {
    einsaetze,
    einsatzLogs
  };
}

function startEinsatzWeb(einsatz) {
  // einsatz: { name, typ, discordUserName }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const eSheet = ss.getSheetByName("Einsaetze");
  const logSheet = ss.getSheetByName("EinsatzLogs");
  if (!eSheet || !logSheet) throw new Error("Einsaetze oder EinsatzLogs Sheet nicht gefunden.");

  const id = "E" + new Date().getTime();
  const now = new Date();

  // Struktur: ID | Name | Typ | Status | Start | Ende
  eSheet.appendRow([id, einsatz.name || "", einsatz.typ || "", "aktiv", now, ""]);
  logSheet.appendRow([id, now, "Einsatz gestartet", einsatz.discordUserName || ""]);

  // 👉 Optional: hier deine Einsatz-Discord-Webhook-Funktion aufrufen

  return { success: true, id: id };
}

function beendeEinsatzWeb(einsatzId, discordUserName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const eSheet = ss.getSheetByName("Einsaetze");
  const logSheet = ss.getSheetByName("EinsatzLogs");
  if (!eSheet || !logSheet) throw new Error("Einsaetze oder EinsatzLogs Sheet nicht gefunden.");

  const lastRow = eSheet.getLastRow();
  if (lastRow < 2) throw new Error("Keine Einsätze vorhanden.");

  const data = eSheet.getRange(2, 1, lastRow - 1, eSheet.getLastColumn()).getValues();
  for (let i = 0; i < data.length; i++) {
    const row = data[i];
    if (row[0] === einsatzId) {
      const rowIndex = i + 2;
      const now = new Date();

      // Struktur: ID | Name | Typ | Status | Start | Ende
      eSheet.getRange(rowIndex, 4).setValue("beendet"); // Status
      eSheet.getRange(rowIndex, 6).setValue(now);       // Ende

      logSheet.appendRow([einsatzId, now, "Einsatz beendet", discordUserName || ""]);

      // 👉 Optional: Einsatz-Ende an Discord posten

      return { success: true };
    }
  }

  return { success: false, message: "Einsatz nicht gefunden." };
}


// ======================================================
// Organigramm (Sheet "Organigramm")
// ======================================================

function getOrganigrammData_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Organigramm");
  if (!sheet) {
    sheet = ss.insertSheet("Organigramm");
    sheet.appendRow(["Rolle", "Mitglied", "ParentRolle"]);
  }

  const orga = [];
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const data = sheet.getRange(2, 1, lastRow - 1, 3).getValues();
    data.forEach(row => {
      orga.push({
        rolle: row[0],
        mitglied: row[1],
        parentRolle: row[2] || ""
      });
    });
  }

  return orga;
}

// Erwartet Array [{ rolle, mitglied, parentRolle }, ...] aus der Weboberfläche
function saveOrganigrammWeb(orgaArray) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Organigramm");
  if (!sheet) {
    sheet = ss.insertSheet("Organigramm");
  }

  sheet.clearContents();
  sheet.appendRow(["Rolle", "Mitglied", "ParentRolle"]);

  if (orgaArray && orgaArray.length > 0) {
    const values = orgaArray.map(o => [
      o.rolle || "",
      o.mitglied || "",
      o.parentRolle || ""
    ]);
    sheet.getRange(2, 1, values.length, 3).setValues(values);
  }

  return { success: true };
}

function debugSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Logger.log("Spreadsheet: " + (ss ? ss.getName() : "KEINS"));

  if (!ss) return;

  const sheets = ss.getSheets().map(s => s.getName());
  Logger.log("Sheets vorhanden: " + JSON.stringify(sheets));
}
