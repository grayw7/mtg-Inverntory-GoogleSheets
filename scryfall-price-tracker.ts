/**
 * SCRYFALL PRICE TRACKER
 * ----------------------
 * Fills in card details + prices in a "Cards" sheet based on Set Code + Collector Number,
 * and logs a snapshot of prices to a "Price History" sheet every time it runs.
 *
 * SETUP:
 * 1. In your Google Sheet, create a tab named exactly "Cards" with this header row (row 1):
 *    Set Code | Collector Number | Name | Set Name | Rarity | Mana Cost | Type | USD | USD Foil | EUR | Last Updated
 *
 * 2. Create a second tab named exactly "Price History" with this header row (row 1):
 *    Timestamp | Set Code | Collector Number | Name | USD | USD Foil | EUR
 *
 * 3. Go to Extensions > Apps Script, delete any starter code, and paste this whole file in.
 * 4. Save (the disk icon), then reload your spreadsheet.
 * 5. A new menu "Scryfall Tools" will appear. Use it to run a refresh or set up daily auto-refresh.
 * 6. The first time you run it, Google will ask you to authorize the script — this is normal,
 *    it's just Apps Script asking permission to call the Scryfall website and edit your sheet.
 *
 * USAGE:
 * - Just type a Set Code (e.g. "mrd") and Collector Number (e.g. "150") in a new row under Cards.
 * - Run "Scryfall Tools > Refresh Now" (or wait for the daily auto-refresh) and everything else fills in.
 */

const CARDS_SHEET_NAME = "Cards";
const HISTORY_SHEET_NAME = "Price History";
const HEADER_ROW = 1;
const BATCH_SIZE = 75; // Scryfall's /cards/collection endpoint accepts up to 75 identifiers per request

// Column positions in the "Cards" sheet (1-indexed, matches the header row above)
const COL = {
  SET_CODE: 1,
  COLLECTOR_NUM: 2,
  NAME: 3,
  SET_NAME: 4,
  RARITY: 5,
  MANA_COST: 6,
  TYPE: 7,
  USD: 8,
  USD_FOIL: 9,
  EUR: 10,
  LAST_UPDATED: 11
};

/**
 * Adds the "Scryfall Tools" menu when the spreadsheet is opened.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Scryfall Tools")
    .addItem("Refresh Now", "refreshAllCards")
    .addItem("Set Up Daily Auto-Refresh", "createDailyTrigger")
    .addItem("Remove Auto-Refresh", "removeDailyTrigger")
    .addToUi();
}

/**
 * Main function: reads every row in "Cards", fetches data from Scryfall in batches,
 * writes the results back, and appends a row per card to "Price History".
 */
function refreshAllCards() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cardsSheet = ss.getSheetByName(CARDS_SHEET_NAME);
  if (!cardsSheet) {
    throw new Error('No sheet named "' + CARDS_SHEET_NAME + '" found.');
  }

  const lastRow = cardsSheet.getLastRow();
  if (lastRow <= HEADER_ROW) {
    return; // no data rows yet
  }

  const numRows = lastRow - HEADER_ROW;
  const range = cardsSheet.getRange(HEADER_ROW + 1, 1, numRows, COL.LAST_UPDATED);
  const values = range.getValues();

  // Build a list of {set, collector_number, rowIndex} for every row that has both values
  const lookups = [];
  values.forEach(function (row, i) {
    const setCode = String(row[COL.SET_CODE - 1]).trim().toLowerCase();
    const collectorNum = String(row[COL.COLLECTOR_NUM - 1]).trim();
    if (setCode && collectorNum) {
      lookups.push({ set: setCode, collector_number: collectorNum, rowIndex: i });
    }
  });

  if (lookups.length === 0) {
    SpreadsheetApp.getUi().alert("No rows with both a Set Code and Collector Number were found.");
    return;
  }

  // Scryfall's collection endpoint takes up to 75 identifiers per call, so we batch.
  const historyRows = [];
  const timestamp = new Date();

  for (let start = 0; start < lookups.length; start += BATCH_SIZE) {
    const batch = lookups.slice(start, start + BATCH_SIZE);
    const identifiers = batch.map(function (item) {
      return { set: item.set, collector_number: item.collector_number };
    });

    const response = UrlFetchApp.fetch("https://api.scryfall.com/cards/collection", {
      method: "post",
      contentType: "application/json",
      headers: {
        "User-Agent": "GoogleSheetsPriceTracker/1.0",
        "Accept": "application/json"
      },
      payload: JSON.stringify({ identifiers: identifiers }),
      muteHttpExceptions: true
    });

    const responseCode = response.getResponseCode();
    const result = JSON.parse(response.getContentText());

    if (responseCode !== 200) {
      Logger.log(
        "Scryfall request failed with status " + responseCode + ": " + response.getContentText()
      );
      SpreadsheetApp.getUi().alert(
        "Scryfall returned an error (status " + responseCode + "). Check View > Logs for details."
      );
      continue; // skip this batch, try the next one
    }

    const foundCards = result.data || [];
    if (result.not_found && result.not_found.length > 0) {
      Logger.log("Not found on Scryfall: " + JSON.stringify(result.not_found));
    }

    // Match each returned card back to its row by set + collector number
    batch.forEach(function (item) {
      const card = foundCards.find(function (c) {
        return c.set.toLowerCase() === item.set && c.collector_number === item.collector_number;
      });

      if (!card) {
        // Card not found — leave existing data alone but note it in Name column if empty
        return;
      }

      const prices = card.prices || {};
      const rowNum = HEADER_ROW + 1 + item.rowIndex;

      cardsSheet.getRange(rowNum, COL.NAME).setValue(card.name || "");
      cardsSheet.getRange(rowNum, COL.SET_NAME).setValue(card.set_name || "");
      cardsSheet.getRange(rowNum, COL.RARITY).setValue(card.rarity || "");
      cardsSheet.getRange(rowNum, COL.MANA_COST).setValue(card.mana_cost || "");
      cardsSheet.getRange(rowNum, COL.TYPE).setValue(card.type_line || "");
      cardsSheet.getRange(rowNum, COL.USD).setValue(prices.usd ? Number(prices.usd) : "");
      cardsSheet.getRange(rowNum, COL.USD_FOIL).setValue(prices.usd_foil ? Number(prices.usd_foil) : "");
      cardsSheet.getRange(rowNum, COL.EUR).setValue(prices.eur ? Number(prices.eur) : "");
      cardsSheet.getRange(rowNum, COL.LAST_UPDATED).setValue(timestamp);

      historyRows.push([
        timestamp,
        card.set.toUpperCase(),
        card.collector_number,
        card.name,
        prices.usd ? Number(prices.usd) : "",
        prices.usd_foil ? Number(prices.usd_foil) : "",
        prices.eur ? Number(prices.eur) : ""
      ]);
    });

    // Small pause between batches to be polite to Scryfall's API
    if (start + BATCH_SIZE < lookups.length) {
      Utilities.sleep(150);
    }
  }

  // Append this run's prices to the Price History sheet
  const historySheet = ss.getSheetByName(HISTORY_SHEET_NAME);
  if (historySheet && historyRows.length > 0) {
    historySheet
      .getRange(historySheet.getLastRow() + 1, 1, historyRows.length, historyRows[0].length)
      .setValues(historyRows);
  }
}

/**
 * Sets up a trigger to run refreshAllCards() automatically once a day (between 6-7am).
 */
function createDailyTrigger() {
  removeDailyTrigger(); // avoid duplicate triggers if run more than once
  ScriptApp.newTrigger("refreshAllCards")
    .timeBased()
    .everyDays(1)
    .atHour(6)
    .create();
  SpreadsheetApp.getUi().alert("Daily auto-refresh is set up. Prices will update every morning.");
}

/**
 * Removes any existing daily triggers for refreshAllCards().
 */
function removeDailyTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function (trigger) {
    if (trigger.getHandlerFunction() === "refreshAllCards") {
      ScriptApp.deleteTrigger(trigger);
    }
  });
}
