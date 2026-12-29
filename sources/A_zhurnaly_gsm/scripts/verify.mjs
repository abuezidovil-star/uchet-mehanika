const base = process.env.BASE_URL ?? "http://127.0.0.1:38471";
import ExcelJS from "exceljs";
import fs from "fs";
import path from "path";

function assert(condition, message) {
  if (!condition) throw new Error(message);
}

async function json(url, options) {
  const response = await fetch(url, options);
  const text = await response.text();
  let body;
  try {
    body = JSON.parse(text);
  } catch {
    body = { raw: text.slice(0, 300) };
  }
  return { response, body };
}

async function upload(filename, buffer) {
  const form = new FormData();
  form.append("file", new File([buffer], filename));
  return json(`${base}/api/upload`, { method: "POST", body: form });
}

async function workbookBuffer(build) {
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet("ГСМ");
  const headers = ["Место", "Дата", "№ путевого листа", "ФИО водителя", "Госномер"];
  headers.forEach((header, index) => {
    sheet.getRow(1).getCell(index + 1).value = header;
  });
  build(sheet);
  return Buffer.from(await workbook.xlsx.writeBuffer());
}

const state = await json(`${base}/api/state`);
assert(state.response.ok, `state ${state.response.status} ${JSON.stringify(state.body)}`);
assert(state.body.lastPeriod === "2026-07", `expected july, got ${state.body.lastPeriod}`);
assert(state.body.waybills.length === 127, `july rows ${state.body.waybills.length}`);
assert(state.body.departures.length === 127, `july departures ${state.body.departures.length}`);
assert(state.body.uploads[0].departureCount === 127, "opening departure count");
assert(state.body.nextPeriod === "2026-08", "next should be august");

const julyGsm = fs.readFileSync(path.join(process.cwd(), "samples", "gsm-daily-july.xlsx"));
const check = await upload("7.НОВЫЙ ГСМ ежедневный июль.xlsx", julyGsm);
assert(check.response.status === 422, `july reupload ${JSON.stringify(check.body).slice(0, 400)}`);
assert(check.body.error.includes("уже есть"), check.body.error);
const untouched = await json(`${base}/api/state`);
assert(untouched.body.uploads.length === 1, "closed month must not add a month");
assert(untouched.body.waybills.length === 127, "closed month must not add waybills");
assert(untouched.body.departures.length === 127, "closed month must not add departures");

const june = await workbookBuffer((sheet) => {
  sheet.getRow(2).getCell(1).value = "борзой";
  sheet.getRow(2).getCell(2).value = "15.06.2026";
  sheet.getRow(2).getCell(3).value = "0090";
  sheet.getRow(2).getCell(4).value = "ДАДАЕВ А. Р.";
  sheet.getRow(2).getCell(5).value = "В 244 УВ 26";
});
const mayBad = await workbookBuffer((sheet) => {
  sheet.getRow(2).getCell(1).value = "борзой";
  sheet.getRow(2).getCell(2).value = "02.05.2026";
  sheet.getRow(2).getCell(3).value = "0200";
  sheet.getRow(2).getCell(4).value = "ДАДАЕВ А. Р.";
  sheet.getRow(2).getCell(5).value = "В 244 УВ 26";
});
const wrongOrder = await upload("май-позже.xlsx", mayBad);
assert(wrongOrder.response.ok, wrongOrder.body.error || "early high number should take a free slot");
assert(wrongOrder.body.warnings?.some((item) => item.includes("свободный")), `expected a free number ${wrongOrder.body.warnings}`);
const removedMay = await json(`${base}/api/uploads/${wrongOrder.body.upload.id}`, { method: "DELETE" });
assert(removedMay.body.ok, removedMay.body.error);
const previous = await upload("июнь.xlsx", june);
assert(previous.response.ok, previous.body.error || JSON.stringify(previous.body));
const juneBad = await workbookBuffer((sheet) => {
  sheet.getRow(2).getCell(1).value = "борзой";
  sheet.getRow(2).getCell(2).value = "02.06.2026";
  sheet.getRow(2).getCell(3).value = "0080";
  sheet.getRow(2).getCell(4).value = "ДАДАЕВ А. Р.";
  sheet.getRow(2).getCell(5).value = "В 244 УВ 26";
});
const repeatJune = await upload("июнь-ещё.xlsx", juneBad);
assert(repeatJune.response.status === 422, repeatJune.body.error || "june repeat should fail");
assert(repeatJune.body.error.includes("уже есть"), repeatJune.body.error);
const juneUpload = (await json(`${base}/api/state`)).body.uploads.find((item) => item.period === "2026-06");
const removedJune = await json(`${base}/api/uploads/${juneUpload.id}`, { method: "DELETE" });
assert(removedJune.body.ok, removedJune.body.error);
const againJune = await upload("июнь-снова.xlsx", june);
assert(againJune.response.ok, againJune.body.error || JSON.stringify(againJune.body));
const removedJuneAgain = await json(`${base}/api/uploads/${againJune.body.upload.id}`, { method: "DELETE" });
assert(removedJuneAgain.body.ok, removedJuneAgain.body.error);

const august = fs.readFileSync(path.join(process.cwd(), "samples", "gsm-daily-august.xlsx"));
const first = await upload("8.НОВЫЙ ГСМ ежедневный август.xlsx", august);
assert(first.response.ok, `august upload ${JSON.stringify(first.body)}`);
assert(first.body.upload.waybillCount === 105, `waybills ${first.body.upload.waybillCount}`);
assert(first.body.upload.departureCount === 105, `departures ${first.body.upload.departureCount}`);
assert(!first.body.warnings?.some((item) => item.includes("остановился")), `unexpected gap ${first.body.warnings}`);
const augustState = await json(`${base}/api/state`);
const firstBorzoy = augustState.body.departures.find(
  (row) => row.inventoryNumber === "865133100" && row.departDate === "2026-08-03",
);
assert(firstBorzoy, "august borzoy departure missing");
assert(firstBorzoy.odoStart === 328147, `odo start ${firstBorzoy.odoStart}`);
assert(firstBorzoy.odoEnd === 328147 + firstBorzoy.mileageKm, `odo end ${firstBorzoy.odoEnd}`);

const again = await upload("8.НОВЫЙ ГСМ ежедневный август.xlsx", august);
assert(again.response.status === 422, `reupload status ${again.response.status}`);
assert(again.body.error.includes("Повторная загрузка отклонена"), again.body.error);
assert(again.body.error.includes("август 2026"), again.body.error);

const otherAugust = await workbookBuffer((sheet) => {
  sheet.getRow(2).getCell(1).value = "борзой";
  sheet.getRow(2).getCell(2).value = "04.08.2026";
  sheet.getRow(2).getCell(3).value = "0300";
  sheet.getRow(2).getCell(4).value = "ДАДАЕВ А. Р.";
  sheet.getRow(2).getCell(5).value = "В 111 УВ 26";
});
const closed = await upload("другой-август.xlsx", otherAugust);
assert(closed.response.status === 422, `closed month ${JSON.stringify(closed.body).slice(0, 400)}`);
assert(closed.body.error.includes("уже есть"), closed.body.error);
const stillAugust = await json(`${base}/api/state`);
assert(stillAugust.body.uploads.length === 2, "repeat must not replace august");

const october = await workbookBuffer((sheet) => {
  sheet.getRow(2).getCell(1).value = "борзой";
  sheet.getRow(2).getCell(2).value = "01.10.2026";
  sheet.getRow(2).getCell(3).value = "0200";
  sheet.getRow(2).getCell(4).value = "ДАДАЕВ А. Р.";
  sheet.getRow(2).getCell(5).value = "В 244 УВ 26";
});
const skipped = await upload("октябрь.xlsx", october);
assert(skipped.response.ok, skipped.body.error || JSON.stringify(skipped.body));
assert(skipped.body.warnings?.some((item) => item.includes("пропуск") || item.includes("не вошли")), `expected a gap warning ${skipped.body.warnings}`);

const collision = await workbookBuffer((sheet) => {
  sheet.getRow(2).getCell(1).value = "борзой";
  sheet.getRow(2).getCell(2).value = "01.09.2026";
  sheet.getRow(2).getCell(3).value = "0118";
  sheet.getRow(2).getCell(4).value = "ДАДАЕВ А. Р.";
  sheet.getRow(2).getCell(5).value = "В 244 УВ 26";
});
const hit = await upload("сентябрь-повтор.xlsx", collision);
assert(hit.response.ok, hit.body.error || "taken number should be replaced");
assert(hit.body.warnings?.some((item) => item.includes("свободный")), `expected a free number ${hit.body.warnings}`);
const removedHit = await json(`${base}/api/uploads/${hit.body.upload.id}`, { method: "DELETE" });
assert(removedHit.body.ok, removedHit.body.error);

const duplicateInside = await workbookBuffer((sheet) => {
  for (const row of [2, 3]) {
    sheet.getRow(row).getCell(1).value = "борзой";
    sheet.getRow(row).getCell(2).value = "01.09.2026";
    sheet.getRow(row).getCell(3).value = "0140";
    sheet.getRow(row).getCell(4).value = "ДАДАЕВ А. Р.";
    sheet.getRow(row).getCell(5).value = "В 244 УВ 26";
  }
});
const inside = await upload("дубль.xlsx", duplicateInside);
assert(inside.response.status === 422, inside.body.error);
assert(inside.body.error.includes("дважды"), inside.body.error);

const mixed = await workbookBuffer((sheet) => {
  sheet.getRow(2).getCell(1).value = "борзой";
  sheet.getRow(2).getCell(2).value = "31.08.2026";
  sheet.getRow(2).getCell(3).value = "0991";
  sheet.getRow(2).getCell(4).value = "ДАДАЕВ А. Р.";
  sheet.getRow(2).getCell(5).value = "В 999 УВ 26";
  sheet.getRow(3).getCell(1).value = "борзой";
  sheet.getRow(3).getCell(2).value = "01.09.2026";
  sheet.getRow(3).getCell(3).value = "0992";
  sheet.getRow(3).getCell(4).value = "ДАДАЕВ А. Р.";
  sheet.getRow(3).getCell(5).value = "В 998 УВ 26";
});
const months = await upload("два-месяца.xlsx", mixed);
assert(months.response.status === 422, months.body.error);
assert(months.body.error.includes("разных месяцев"), months.body.error);

const blank = new ExcelJS.Workbook();
blank.addWorksheet("Пусто").getCell("A1").value = "привет";
const unknown = await upload("пусто.xlsx", Buffer.from(await blank.xlsx.writeBuffer()));
assert(unknown.response.status === 422, unknown.body.error);
assert(unknown.body.error.includes("не найден ежедневник"), unknown.body.error);

const september = await workbookBuffer((sheet) => {
  sheet.getRow(2).getCell(1).value = "борзой";
  sheet.getRow(2).getCell(2).value = "01.09.2026";
  sheet.getRow(2).getCell(3).value = "0140";
  sheet.getRow(2).getCell(4).value = "ДАДАЕВ А. Р.";
  sheet.getRow(2).getCell(5).value = "В 244 УВ 26";
  sheet.getRow(2).getCell(6).value = "";
});
const okSeptember = await upload("сентябрь.xlsx", september);
assert(okSeptember.response.ok, okSeptember.body.error || JSON.stringify(okSeptember.body));

const waybillFile = await fetch(`${base}/api/export/waybills?period=2026-08`);
assert(waybillFile.ok, `export waybill ${waybillFile.status}`);
const waybillBook = new ExcelJS.Workbook();
await waybillBook.xlsx.load(Buffer.from(await waybillFile.arrayBuffer()));
const waybillSheet = waybillBook.worksheets[0];
assert(waybillSheet.getRow(1).getCell(2).value === "номер путевого листа", "header");
const numbers = [];
waybillSheet.eachRow((row, index) => {
  if (index === 1) return;
  const value = row.getCell(2).value;
  if (value == null || value === "") return;
  const text = String(value);
  numbers.push(/^\d+$/.test(text) ? text.padStart(4, "0") : text);
});
assert(numbers.includes("0119"), `missing 0119 in ${numbers.slice(0, 5)}`);
assert(!numbers.includes("0097"), "july number leaked into august");
assert(numbers.length === 105, `export count ${numbers.length}`);

const julyFile = await fetch(`${base}/api/export/waybills?period=2026-07`);
const julyBook = new ExcelJS.Workbook();
await julyBook.xlsx.load(Buffer.from(await julyFile.arrayBuffer()));
let rangeSeen = false;
let julyCount = 0;
julyBook.worksheets[0].eachRow((row, index) => {
  if (index === 1) return;
  const number = row.getCell(2).value;
  if (number) julyCount += 1;
  const date = String(row.getCell(3).value ?? "");
  if (date.includes("16") && date.includes("17")) rangeSeen = true;
});
assert(julyCount === 127, `july export ${julyCount}`);
assert(rangeSeen, "date range was lost");

const after = await json(`${base}/api/state`);
const septemberUpload = after.body.uploads.find((item) => item.period === "2026-09");
const removed = await json(`${base}/api/uploads/${septemberUpload.id}`, { method: "DELETE" });
assert(removed.body.ok, removed.body.error);
const augustUpload = (await json(`${base}/api/state`)).body.uploads.find((item) => item.period === "2026-08");
const removedAugust = await json(`${base}/api/uploads/${augustUpload.id}`, { method: "DELETE" });
assert(removedAugust.body.ok, removedAugust.body.error);

const restored = await upload("8.НОВЫЙ ГСМ ежедневный август.xlsx", august);
assert(restored.response.ok, restored.body.error || JSON.stringify(restored.body));
const restoredState = await json(`${base}/api/state`);
const restoredAugust = restoredState.body.uploads.find((item) => item.period === "2026-08");
const removedAgain = await json(`${base}/api/uploads/${restoredAugust.id}`, { method: "DELETE" });
assert(removedAgain.body.ok, removedAgain.body.error);

const beforeFinal = await json(`${base}/api/state`);
for (const upload of beforeFinal.body.uploads) {
  if (upload.period === "2026-07") continue;
  const gone = await json(`${base}/api/uploads/${upload.id}`, { method: "DELETE" });
  assert(gone.body.ok, gone.body.error || `delete ${upload.period}`);
}
const finalState = await json(`${base}/api/state`);
assert(finalState.body.lastPeriod === "2026-07", `final ${finalState.body.lastPeriod}`);
assert(finalState.body.waybills.length === 127, "july must remain");
assert(finalState.body.departures.length === 127, "july departures must remain");
console.log("verify ok");
