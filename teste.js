import pkg from "xlsx";
const XLSX = pkg;

const wb = XLSX.readFile("./dados/status.xlsx");
const ws = wb.Sheets["Pedidos"];
const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });

console.log(rows);