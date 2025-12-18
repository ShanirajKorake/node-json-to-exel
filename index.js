const fs = require("fs");
const XLSX = require("xlsx");

// ---- CONFIG ----
const DATA_ROOT_KEYS = ["measurements", "alarms"];

const KEEP_TOP_LEVEL_KEYS = [
    "device_id",
    "device_timestamp_utc",
    "processing_timestamp_utc"
];
// -----------------

function extractSignalData(record) {
    const row = {};

    // Keep selected top-level keys (timestamps, device_id)
    for (const key of KEEP_TOP_LEVEL_KEYS) {
        if (record[key]) {
            if (
                typeof record[key] === "object" &&
                record[key].value !== undefined
            ) {
                row[key] = record[key].value;
            } else {
                row[key] = record[key];
            }
        }
    }

    // Extract measurements & alarms WITHOUT prefix
    for (const rootKey of DATA_ROOT_KEYS) {
        if (!record[rootKey]) continue;

        for (const signal in record[rootKey]) {
            row[signal] = record[rootKey][signal];
        }
    }

    return row;
}

// Read JSON array
const records = JSON.parse(fs.readFileSync("data.json", "utf-8"));

if (!Array.isArray(records)) {
    throw new Error("Expected an array of objects");
}

// Transform records
const rows = records.map(extractSignalData);

// Create Excel
const worksheet = XLSX.utils.json_to_sheet(rows);
const workbook = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(workbook, worksheet, "Signals");

XLSX.writeFile(workbook, "signals_clean.xlsx");

console.log("✅ Excel created: signals_clean.xlsx");
