// === NSI ORGAKASSE v4.0 ===
// Autor: ChatGPT & Tim Wiegert
// Enthält Setup, Dropdowns, Dashboard, Discord, Einsätze & NebulaCoins

// ===== Konstanten =====
const SHEET_EINSAETZE = "Einsaetze";
const SHEET_EINSATZ_LOGS = "EinsatzLogs";
const NEBULA_AUEC = 250000; // 1 NebulaCoin = 250.000 aUEC

// ===== Namen normalisieren (für Vergleiche) =====
function normalizeName(name) {
  return (name || "")
    .toString()
    .toLowerCase()
    .replace(/\s+/g, ""); // alle Leerzeichen raus
}

// ===== Datumsparser für Format "TT.MM.JJJJ HH:MM" =====
function parseGermanDate(dateString) {
  const [datum, zeit] = (dateString || "").split(" ");
  if (!datum || !zeit) return new Date("Invalid");

  const [tag, monat, jahr] = datum.split(".");
  const [stunden, minuten] = zeit.split(":");

  return new Date(
    Number(jahr),
    Number(monat) - 1,
    Number(tag),
    Number(stunden),
    Number(minuten)
  );
}

// ======================================================
// 🧩 1️⃣ SETUP – Erstellt alle Tabellen & Dropdowns
// ======================================================
function setupOrgaKasse() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetNames = ["Transaktionen", "Mitglieder", "Kredite", "Items", "Dashboard"];
  sheetNames.forEach(name => { if (!ss.getSheetByName(name)) ss.insertSheet(name); });

  // === Transaktionen ===
  const trans = ss.getSheetByName("Transaktionen");
  trans.clear();
  trans.appendRow(["Datum", "Spieler", "Typ", "Betrag", "Item", "KreditID"]);
  trans.getRange("A1:F1")
    .setFontWeight("bold")
    .setBackground("#1d1d1d")
    .setFontColor("#00ff88");

  // 🗓️ Datum (Kalender + Format)
  const dateCol = trans.getRange("A2:A");
  dateCol.setNumberFormat("dd.MM.yyyy");

   // 👥 Spieler-Spalte: freie Eingabe (Discord-/Befehl liefert den Namen)
  const spielerRange = trans.getRange("B2:B");
  spielerRange.clearDataValidations();
  spielerRange.setNote("Spielername wird vom Discord-/befehl übergeben (freie Texteingabe).");


  // 🔁 Typ-Dropdown
  const TYPEN = ["Einzahlung", "Auszahlung", "Kredit"];
  const typRange = trans.getRange("C2:C");
  const ruleTyp = SpreadsheetApp.newDataValidation()
    .requireValueInList(TYPEN, true)
    .setAllowInvalid(false)
    .build();
  typRange.setDataValidation(ruleTyp);

  // 💸 Betrag-Spalte
  trans.getRange("D2:D").setNumberFormat("#,##0");

  // === Mitglieder ===
  const mit = ss.getSheetByName("Mitglieder");
  mit.clear();
  mit.appendRow(["Spieler", "Guthaben", "Kredit", "Letzte Zahlung"]);
  mit.getRange("A1:D1")
    .setFontWeight("bold")
    .setBackground("#1d1d1d")
    .setFontColor("#00ff88");

  // === Kredite ===
  const kred = ss.getSheetByName("Kredite");
  kred.clear();
  kred.appendRow(["KreditID","Spieler","Betrag","Restschuld","Rate","Status"]);
  kred.getRange("A1:F1")
    .setFontWeight("bold")
    .setBackground("#1d1d1d")
    .setFontColor("#00ff88");

  // === Items ===
  const items = ss.getSheetByName("Items");
  items.clear();
  items.appendRow(["Item","Besitzer","Wert","Standort","Beschreibung"]);
  items.getRange("A1:E1")
    .setFontWeight("bold")
    .setBackground("#1d1d1d")
    .setFontColor("#00ff88");

  // === Dashboard ===
  const dash = ss.getSheetByName("Dashboard");
  dash.clear();
  dash.appendRow(["Kategorie","Wert"]);
  dash.appendRow(["Gesamtguthaben","=SUM(Mitglieder!B2:B)"]);
  dash.appendRow(["Offene Kredite","=SUM(Kredite!D2:D)"]);
  dash.appendRow(["Gesamtwert Items","=SUM(Items!C2:C)"]);
  dash.appendRow(["Anzahl Mitglieder","=COUNTA(Mitglieder!A2:A)-1"]);

  dash.getRange("A1:B1")
    .setFontWeight("bold")
    .setBackground("#1d1d1d")
    .setFontColor("#00ff88");
  dash.getRange("A2:A5").setFontColor("#d9d9d9");
  dash.getRange("B2:B5").setFontColor("#00ff88").setNumberFormat("#,##0");

  // === Diagramm 1: Bilanzübersicht ===
  dash.insertChart(
    dash.newChart()
      .setChartType(Charts.ChartType.PIE)
      .addRange(dash.getRange("A2:B4"))
      .setOption("title", "NSI Orga Bilanzübersicht")
      .setOption("backgroundColor", "#121212")
      .setOption("titleTextStyle", { color: "#00ff88", fontSize: 14 })
      .setOption("legend", { textStyle: { color: "#bfbfbf" } })
      .setPosition(8, 1, 0, 0)
      .build()
  );

  // === Diagramm 2: Einzahlungsanteile nach Mitglied ===
  const mitSheet = ss.getSheetByName("Mitglieder");
  const lastRow = Math.max(mitSheet.getLastRow(), 2);
  const mitDataRange = (lastRow > 1)
    ? mitSheet.getRange(2, 1, lastRow - 1, 2)
    : mitSheet.getRange("A1:B1");

  dash.insertChart(
    dash.newChart()
      .setChartType(Charts.ChartType.PIE)
      .addRange(mitDataRange)
      .setOption("title", "Einzahlungsanteile nach Mitglied")
      .setOption("backgroundColor", "#121212")
      .setOption("titleTextStyle", { color: "#00ff88", fontSize: 14 })
      .setOption("pieSliceText", "percentage")
      .setOption("legend", { position: "right", textStyle: { color: "#bfbfbf" } })
      .setPosition(8, 6, 0, 0)
      .build()
  );

  // === Diagramm 3: Kredite & Auszahlungen nach Mitglied ===
  const transSheet = ss.getSheetByName("Transaktionen");
  const transData = transSheet.getDataRange().getValues();
  const kreditMap = {};
  const auszahlMap = {};

  for (let i = 1; i < transData.length; i++) {
    const spieler = transData[i][1];
    const typ = transData[i][2];
    const betrag = Number(transData[i][3]);
    if (!spieler || !betrag) continue;
    if (typ === "Kredit") kreditMap[spieler] = (kreditMap[spieler] || 0) + betrag;
    if (typ === "Auszahlung") auszahlMap[spieler] = (auszahlMap[spieler] || 0) + betrag;
  }

  let tempSheet = ss.getSheetByName("_TempCharts");
  if (!tempSheet) tempSheet = ss.insertSheet("_TempCharts");
  tempSheet.clear();
  tempSheet.hideSheet();

  // Kredite eintragen
  tempSheet.getRange("A1").setValue("Spieler");
  tempSheet.getRange("B1").setValue("Kreditbetrag");
  let r = 2;
  for (let [name, sum] of Object.entries(kreditMap)) {
    tempSheet.getRange(r, 1).setValue(name);
    tempSheet.getRange(r, 2).setValue(sum);
    r++;
  }

  // Auszahlungen eintragen (unterhalb)
  let start = r + 2;
  tempSheet.getRange(start, 1).setValue("Spieler");
  tempSheet.getRange(start, 2).setValue("Auszahlung");
  r = start + 1;
  for (let [name, sum] of Object.entries(auszahlMap)) {
    tempSheet.getRange(r, 1).setValue(name);
    tempSheet.getRange(r, 2).setValue(sum);
    r++;
  }

  // Diagramm: Kredite nach Mitglied
  if (Object.keys(kreditMap).length > 0) {
    const kreditCount = Object.keys(kreditMap).length;
    const kreditRangeA1 = "A2:B" + (1 + kreditCount);

    dash.insertChart(
      dash.newChart()
        .setChartType(Charts.ChartType.PIE)
        .addRange(tempSheet.getRange(kreditRangeA1))
        .setOption("title", "Kreditanteile nach Mitglied")
        .setOption("backgroundColor", "#121212")
        .setOption("titleTextStyle", { color: "#00ff88", fontSize: 14 })
        .setOption("pieSliceText", "percentage")
        .setOption("legend", { position: "right", textStyle: { color: "#bfbfbf" } })
        .setPosition(8, 11, 0, 0)
        .build()
    );
  }

  // Diagramm: Auszahlungen nach Mitglied
  if (Object.keys(auszahlMap).length > 0) {
    const auszahlCount = Object.keys(auszahlMap).length;
    const auszahlRangeA1 = "A" + (start + 1) + ":B" + (start + auszahlCount);

    dash.insertChart(
      dash.newChart()
        .setChartType(Charts.ChartType.PIE)
        .addRange(tempSheet.getRange(auszahlRangeA1))
        .setOption("title", "Auszahlungen nach Mitglied")
        .setOption("backgroundColor", "#121212")
        .setOption("titleTextStyle", { color: "#00ff88", fontSize: 14 })
        .setOption("pieSliceText", "percentage")
        .setOption("legend", { position: "right", textStyle: { color: "#bfbfbf" } })
        .setPosition(20, 1, 0, 0)
        .build()
    );
  }

  trans.autoResizeColumns(1,6);
  ss.toast("✅ NSI OrgaKasse vollständig erstellt & formatiert!");
}

// ======================================================
// 🧩 1b️⃣ SETUP – Einsätze (einmalig ausführen)
// ======================================================
function setupEinsaetze() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let einsaetze = ss.getSheetByName(SHEET_EINSAETZE);
  if (!einsaetze) einsaetze = ss.insertSheet(SHEET_EINSAETZE);
  einsaetze.clear();
  einsaetze.appendRow(["EinsatzID", "Name", "Start", "Ende", "Status"]);

  let logs = ss.getSheetByName(SHEET_EINSATZ_LOGS);
  if (!logs) logs = ss.insertSheet(SHEET_EINSATZ_LOGS);
  logs.clear();
  logs.appendRow(["Datum", "EinsatzID", "Spieler", "CheckIn", "CheckOut", "DauerMin", "EingetragenVon", "NebulaCoins"]);
}

// ======================================================
// 🕒 2️⃣ EINSATZ-TRACKING – Check-In / Check-Out / Admin-Log / Coins
// ======================================================
function checkIn(spielerName, einsatzId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_EINSATZ_LOGS);
  const now = new Date();

  if (!sheet) {
    return {
      success: false,
      message: "Sheet '" + SHEET_EINSATZ_LOGS + "' nicht gefunden."
    };
  }

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rEinsatzId = row[1];
    const rSpieler = row[2];
    const rCheckOut = row[4];

    if (rEinsatzId === einsatzId && rSpieler === spielerName && !rCheckOut) {
      return {
        success: false,
        message: spielerName + " ist für Einsatz " + einsatzId + " bereits eingecheckt."
      };
    }
  }

  sheet.appendRow([
    now,          // Datum
    einsatzId,    // EinsatzID
    spielerName,  // Spieler
    now,          // CheckIn
    "",           // CheckOut
    "",           // DauerMin
    "auto",       // EingetragenVon
    ""            // NebulaCoins (wird beim Checkout gesetzt)
  ]);

  return {
    success: true,
    message: spielerName + " hat für Einsatz " + einsatzId + " eingecheckt."
  };
}

function checkOut(spielerName, einsatzId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_EINSATZ_LOGS);
  const now = new Date();

  if (!sheet) {
    return {
      success: false,
      message: "Sheet '" + SHEET_EINSATZ_LOGS + "' nicht gefunden."
    };
  }

  const data = sheet.getDataRange().getValues();
  let lastOpenRowIndex = -1;

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const rEinsatzId = row[1];
    const rSpieler = row[2];
    const rCheckIn = row[3];
    const rCheckOut = row[4];

    if (rEinsatzId === einsatzId && rSpieler === spielerName && !rCheckOut && rCheckIn) {
      lastOpenRowIndex = i + 1; // +1 wegen Kopfzeile
    }
  }

  if (lastOpenRowIndex === -1) {
    return {
      success: false,
      message: "Keine offene Session für " + spielerName + " in Einsatz " + einsatzId + " gefunden."
    };
  }

  const checkInTime = sheet.getRange(lastOpenRowIndex, 4).getValue(); // Spalte D
  const durationMin = Math.round((now - checkInTime) / 1000 / 60);
  const coins = Math.floor(durationMin / 60); // 1 NC pro 60 Minuten

  sheet.getRange(lastOpenRowIndex, 5).setValue(now);          // CheckOut (E)
  sheet.getRange(lastOpenRowIndex, 6).setValue(durationMin);  // DauerMin (F)
  sheet.getRange(lastOpenRowIndex, 8).setValue(coins);        // NebulaCoins (H)

  return {
    success: true,
    message: spielerName + " hat für Einsatz " + einsatzId + " ausgecheckt. Dauer: " + durationMin + " Minuten. NebulaCoins: " + coins
  };
}

function adminLogTime(spielerName, einsatzId, startIso, endIso, adminName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_EINSATZ_LOGS);

  if (!sheet) {
    return {
      success: false,
      message: "Sheet '" + SHEET_EINSATZ_LOGS + "' nicht gefunden."
    };
  }

  const start = parseGermanDate(startIso); // TT.MM.JJJJ HH:MM
  const end = parseGermanDate(endIso);

  if (isNaN(start.getTime()) || isNaN(end.getTime()) || end <= start) {
    return {
      success: false,
      message: "Ungültige Zeiten. Format: TT.MM.JJJJ HH:MM"
    };
  }

  const durationMin = Math.round((end - start) / 1000 / 60);
  const coins = Math.floor(durationMin / 60);

  sheet.appendRow([
    start,        // Datum
    einsatzId,
    spielerName,
    start,        // CheckIn
    end,          // CheckOut
    durationMin,
    "admin:" + (adminName || ""),
    coins         // NebulaCoins
  ]);

  return {
    success: true,
    message: "Admin hat " + durationMin + " Minuten (" + coins + " NebulaCoins) für " + spielerName + " in Einsatz " + einsatzId + " eingetragen."
  };
}

// NebulaCoins gesamt für einen Spieler (nur Spalte H, mit normalizeName)
function getNebulaCoins(spielerName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_EINSATZ_LOGS);

  if (!sheet) {
    Logger.log("getNebulaCoins: Sheet '" + SHEET_EINSATZ_LOGS + "' nicht gefunden");
    return 0;
  }

  if (!spielerName) {
    Logger.log("getNebulaCoins: Spielername ist leer/undefined, breche ab.");
    return 0;
  }

  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) {
    Logger.log("getNebulaCoins: keine Daten in EinsatzLogs");
    return 0;
  }

  const target = normalizeName(spielerName);
  let total = 0;

  Logger.log(
    "getNebulaCoins: Suche Coins für Spieler='" +
    spielerName + "' (normalisiert='" + target + "')"
  );

  for (let i = 1; i < data.length; i++) {
    const row = data[i];

    const rawName = row[2];              // Spalte C = Spieler
    const coins   = Number(row[7]) || 0; // **Index 7 = Spalte H (NebulaCoins)**
    const norm    = normalizeName(rawName);

    Logger.log(
      "Row " + (i + 1) +
      " | SpielerRaw='" + rawName +
      "', norm='" + norm +
      "', coins=" + coins
    );

    if (norm === target) {
      total += coins;
    }
  }

  Logger.log("getNebulaCoins: Gesamtcoins für '" + spielerName + "' = " + total);
  return total;
}


// ======================================================
// 🪙 ON-EDIT – erkennt neue Transaktionen, aktualisiert Mitglieder, Dashboard & Discord
// ======================================================
function onEdit(e) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getActiveSheet();
    if (!sheet) return;

    if (sheet.getName() !== "Transaktionen") return;

    const row = e?.range ? e.range.getRow() : sheet.getActiveCell().getRow();
    if (row < 2) return;

    const spieler = sheet.getRange(row, 2).getValue();
    const typ = sheet.getRange(row, 3).getValue();
    const betrag = Number(sheet.getRange(row, 4).getValue());

    if (!spieler || !betrag || isNaN(betrag)) return;
    if (!["Einzahlung", "Auszahlung", "Kredit"].includes(typ)) return;

    updateBalance(spieler, typ, betrag);

    try {
      const dash = ss.getSheetByName("Dashboard");
      if (dash) dash.getCharts().forEach(c => dash.updateChart(c));
    } catch (err) {
      Logger.log("⚠️ Dashboard konnte nicht aktualisiert werden: " + err);
    }

    const props = PropertiesService.getScriptProperties();
    props.setProperty('lastSpieler', spieler);
    props.setProperty('lastTyp', typ);
    props.setProperty('lastBetrag', betrag.toString());

    ScriptApp.newTrigger("sendDiscordDelayed")
      .timeBased()
      .after(2000)
      .create();

    ss.toast(`💾 ${spieler}: ${typ} über ${betrag.toLocaleString()} aUEC verbucht`, "Transaktion", 5);

  } catch (err) {
    Logger.log("❌ Fehler in onEdit(): " + err);
    SpreadsheetApp.getActiveSpreadsheet().toast("❌ Fehler in onEdit(): " + err, "Fehler", 5);
  }
}

// ======================================================
// ⏱️ Zeitbasierter Trigger ruft Discord-Nachricht mit Rechten auf
// ======================================================
function sendDiscordDelayed() {
  try {
    const props = PropertiesService.getScriptProperties();
    const spieler = props.getProperty('lastSpieler');
    const typ = props.getProperty('lastTyp');
    const betrag = Number(props.getProperty('lastBetrag'));

    if (spieler && typ && betrag) {
      sendDiscordMessage(spieler, typ, betrag);
      Logger.log(`✅ Discord-Nachricht gesendet für ${spieler} (${typ}, ${betrag})`);
    } else {
      Logger.log("⚠️ Keine Transaktionsdaten gefunden – Nachricht nicht gesendet");
    }

    const triggers = ScriptApp.getProjectTriggers();
    for (let t of triggers) {
      if (t.getHandlerFunction() === "sendDiscordDelayed") {
        ScriptApp.deleteTrigger(t);
      }
    }
  } catch (err) {
    Logger.log("❌ Fehler in sendDiscordDelayed(): " + err);
  }
}

// ======================================================
// 💰 3️⃣ GUTHABEN AKTUALISIEREN (mit Kredit-Erfassung)
// ======================================================
function updateBalance(spieler, typ, betrag) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const mit = ss.getSheetByName("Mitglieder");
  const data = mit.getDataRange().getValues();
  const props = PropertiesService.getScriptProperties();

  const lastOp = props.getProperty('lastOp');
  const currentOp = `${spieler}-${typ}-${betrag}`;
  if (lastOp === currentOp) {
    Logger.log("⏭️ Doppelter Aufruf erkannt, übersprungen.");
    return;
  }
  props.setProperty('lastOp', currentOp);

  let found = false;
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === spieler) {
      let guthaben = Number(data[i][1]);
      if (typ === "Einzahlung") guthaben += betrag;
      if (typ === "Auszahlung" || typ === "Kredit") guthaben -= betrag;
      mit.getRange(i + 1, 2).setValue(guthaben);
      mit.getRange(i + 1, 4).setValue(new Date());
      found = true;
      break;
    }
  }

  if (!found) {
    const startSaldo = typ === "Einzahlung" ? betrag : -betrag;
    mit.appendRow([spieler, startSaldo, 0, new Date()]);
  }

  if (typ === "Kredit") {
    handleKredit(spieler, betrag);
  }

  ss.toast(`💾 ${spieler}: ${typ} über ${betrag.toLocaleString()} aUEC gespeichert 📊`);
}

// ======================================================
// 🏦 3b️⃣ KREDIT-VERWALTUNG
// ======================================================
function handleKredit(spieler, betrag) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const kred = ss.getSheetByName("Kredite");
  if (!kred) {
    Logger.log("⚠️ Sheet 'Kredite' nicht gefunden.");
    return;
  }

  const lastRow = Math.max(kred.getLastRow(), 1);
  const data = kred.getRange(1, 1, lastRow, 6).getValues();

  const kreditID = "K-" + new Date().getFullYear() + "-" + ("0000" + (data.length)).slice(-4);

  let found = false;
  for (let i = 1; i < data.length; i++) {
    const rowSpieler = data[i][1];
    const status = data[i][5];
    if (rowSpieler === spieler && status === "Offen") {
      const alterBetrag = Number(data[i][2]) || 0;
      const neueSumme = alterBetrag + betrag;
      kred.getRange(i + 1, 3).setValue(neueSumme);
      kred.getRange(i + 1, 4).setValue(neueSumme);
      found = true;
      Logger.log(`💳 Kredit von ${spieler} aktualisiert (${neueSumme})`);
      break;
    }
  }

  if (!found) {
    kred.appendRow([
      kreditID,
      spieler,
      betrag,
      betrag,
      Math.round(betrag / 10),
      "Offen"
    ]);
    Logger.log(`💳 Neuer Kredit für ${spieler} angelegt (${betrag})`);
  }

  ss.toast(`🏦 Kredit für ${spieler} über ${betrag.toLocaleString()} aUEC erfasst.`);
}

// ======================================================
// 💬 4️⃣ DISCORD WEBHOOK + VISUELLES FEEDBACK
// ======================================================
const DISCORD_WEBHOOK_URL = "https://discord.com/api/webhooks/1437347271065862147/ziaxtRa61-3Qfr03peGekbXbnvjK3sQ8nx84FW26yk3c6mk_Jhe5uABZeJTPN8geSu1P";

function sendDiscordMessage(spieler, typ, betrag) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    if (!DISCORD_WEBHOOK_URL) {
      ss.toast("⚠️ Kein gültiger Discord Webhook eingetragen!", "Webhook-Fehler", 5);
      Logger.log("⚠️ Kein gültiger Discord Webhook eingetragen.");
      return;
    }

    const emoji =
      typ === "Einzahlung" ? "💰" :
      typ === "Auszahlung" ? "💸" :
      typ === "Kredit" ? "💳" : "📄";

    const betragText = (typeof betrag === "number" && !isNaN(betrag))
      ? betrag.toLocaleString()
      : "[ungültiger Betrag]";

    const msg = {
      content: `${emoji} **${spieler}** hat eine **${typ}** über **${betragText} aUEC** getätigt.`
    };

    UrlFetchApp.fetch(DISCORD_WEBHOOK_URL, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify(msg)
    });

    ss.toast(`✅ ${spieler} – ${typ} über ${betragText} aUEC erfolgreich verbucht!`, "Erfolg", 5);

  } catch (err) {
    ss.toast("❌ Fehler beim Senden an Discord.", "Fehler", 5);
    Logger.log("❌ Fehler beim Senden an Discord: " + err);
  }
}

// ======================================================
// 🔁 5️⃣ MANUELLE NEUBERECHNUNG
// ======================================================
function refreshAllBalances(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const trans=ss.getSheetByName("Transaktionen");
  const mit=ss.getSheetByName("Mitglieder");
  const data=trans.getDataRange().getValues();
  const saldo={};
  for(let i=1;i<data.length;i++){
    const spieler=data[i][1];const typ=data[i][2];const betrag=Number(data[i][3]);
    if(!spieler||!betrag)continue;if(!saldo[spieler])saldo[spieler]=0;
    if(typ==="Einzahlung")saldo[spieler]+=betrag;
    if(typ==="Auszahlung"||typ==="Kredit")saldo[spieler]-=betrag;
  }
  const mitData=mit.getDataRange().getValues();
  for(let i=1;i<mitData.length;i++){
    const name=mitData[i][0];
    if(saldo[name]!==undefined){mit.getRange(i+1,2).setValue(saldo[name]);}
  }
  ss.toast("✅ Guthaben neu berechnet!");
}

function testDiscordWebhook() {
  const msg = {
    content: "✅ Testnachricht – NSI OrgaKasse Verbindung erfolgreich!"
  };

  const options = {
    method: "post",
    muteHttpExceptions: true,
    headers: { "Content-Type": "application/json" },
    payload: JSON.stringify(msg)
  };

  try {
    const response = UrlFetchApp.fetch(DISCORD_WEBHOOK_URL, options);
    Logger.log("Discord response: " + response.getContentText());
    SpreadsheetApp.getActiveSpreadsheet().toast("📨 Testnachricht an Discord gesendet!");
  } catch (err) {
    Logger.log("❌ Fehler beim Senden: " + err);
    SpreadsheetApp.getActiveSpreadsheet().toast("❌ Fehler – siehe Logs!");
  }
}

// ======================================================
// 🌐 6️⃣ doPost – Discord-Bot Schnittstelle
// ======================================================
function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents ? e.postData.contents : "{}";
    const data = JSON.parse(raw);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    Logger.log("doPost – Payload: " + raw);

    // === Einsatz-Tracking ===
    if (data.action === "checkin") {
      const result = checkIn(data.spieler, data.einsatzId);
      return ContentService
        .createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (data.action === "checkout") {
      const result = checkOut(data.spieler, data.einsatzId);
      return ContentService
        .createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }

    if (data.action === "adminlog") {
      const result = adminLogTime(
        data.spieler,
        data.einsatzId,
        data.start,
        data.ende,
        data.admin
      );
      return ContentService
        .createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // === NebulaCoins abfragen ===
    if (data.action === "getCoins") {
      Logger.log("doPost getCoins – Payload: " + JSON.stringify(data));

      const rawName =
        data.spieler ||
        data.discordName ||
        data.name ||
        "";

      Logger.log("doPost getCoins – verwendeter Name: '" + rawName + "'");

      const coins = getNebulaCoins(rawName);
      const valueAUEC = coins * NEBULA_AUEC;

      const result = {
        success: true,
        spieler: rawName,
        coins: coins,
        valueAUEC: valueAUEC
      };

      return ContentService
        .createTextOutput(JSON.stringify(result))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // === OrgaKasse Standard-Fall (keine action oder Fremd-Request) ===
    const spieler = data.spieler;
    const typ = data.typ;
    const betragRaw = data.betrag;

    // Eingaben prüfen
    if (!spieler || !typ || betragRaw === undefined || betragRaw === null || isNaN(Number(betragRaw))) {
      const errMsg =
        "❌ Ungültige Daten für OrgaKasse: " +
        `spieler='${spieler}', typ='${typ}', betrag='${betragRaw}'`;
      Logger.log(errMsg);
      return ContentService
        .createTextOutput(errMsg)
        .setMimeType(ContentService.MimeType.TEXT);
    }

    const betrag = Number(betragRaw);

    const sheet = ss.getSheetByName("Transaktionen");
    if (!sheet) throw new Error("Sheet 'Transaktionen' nicht gefunden!");

    // Zeile hinzufügen
    sheet.appendRow([new Date(), spieler, typ, betrag, "", ""]);

    // 💰 Mitglieder-Guthaben aktualisieren
    updateBalance(spieler, typ, betrag);

    // Dashboard aktualisieren (Charts neu zeichnen)
    try {
      const dash = ss.getSheetByName("Dashboard");
      if (dash) dash.getCharts().forEach(c => dash.updateChart(c));
    } catch (errDash) {
      Logger.log("⚠️ Dashboard konnte nicht aktualisiert werden: " + errDash);
    }

    // ✅ Antwort an den Bot
    const msg =
      `✅ ${typ} für ${spieler} über ${betrag.toLocaleString()} aUEC ` +
      `eingetragen & Guthaben aktualisiert.`;
    return ContentService.createTextOutput(msg)
      .setMimeType(ContentService.MimeType.TEXT);

  } catch (err) {
    Logger.log("❌ Fehler in doPost(): " + err);
    return ContentService.createTextOutput("❌ Fehler beim Verarbeiten der Anfrage.")
      .setMimeType(ContentService.MimeType.TEXT);
  }
}
