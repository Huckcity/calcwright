import { Workbook } from "calcwright";
import { readFileSync, writeFileSync } from "node:fs";

const wb = Workbook.fromBytes(readFileSync("pricing-model.xlsx"));
wb.set("Inputs!B2", 120000);
console.log(wb.get("Quote!C10"));
writeFileSync("quote.xlsx", wb.toBytes());
