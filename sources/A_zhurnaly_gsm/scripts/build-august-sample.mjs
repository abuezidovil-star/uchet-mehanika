import ExcelJS from "exceljs";
import path from "path";

const places = [
  { place: "борзой", driver: "ДАДАЕВ А. Р.", tab: "СКФ0001679", inv: "865133100", plate: "В 244 УВ 26", make: "УАЗ", last: 118 },
  { place: "калинов.", driver: "ИДРИСОВ У.И.", tab: "СКФ0000188", inv: "865133091", plate: "В 248 УВ 26", make: "УАЗ", last: 133 },
  { place: "офис", driver: "Шахидов С.Б.", tab: "СКФ0001227", inv: "865286877", plate: "Н 679 КМ 126", make: "УРАЛ", last: 268 },
  { place: "ханкала", driver: "Баталов Т.Н", tab: "СКФ0001297", inv: "865327445", plate: "Р 324 ХН 126", make: "СОБОЛЬ", last: 249 },
  { place: "шали", driver: "Бисултанов В. А.", tab: "СКФ0001226", inv: "865327447", plate: "Р 316 ХН 126", make: "СОБОЛЬ", last: 132 },
];

function weekdays(year, month) {
  const days = [];
  const last = new Date(Date.UTC(year, month, 0)).getUTCDate();
  for (let day = 1; day <= last; day += 1) {
    const date = new Date(Date.UTC(year, month - 1, day));
    const weekday = date.getUTCDay();
    if (weekday !== 0 && weekday !== 6) days.push(date);
  }
  return days;
}

const days = weekdays(2026, 8);
const tires = {
  "борзой|2026-08-03": { brand: "Кама-219 185/75R16C", year: 2024, km: 128450, note: "замена, передняя левая" },
  "шали|2026-08-10": { brand: "Белшина Бел-277 185/75R16C", year: 2025, km: 90320, note: "замена, задняя правая" },
};

const workbook = new ExcelJS.Workbook();
const sheet = workbook.addWorksheet("ГСМ");
sheet.getCell("A1").value = "АО «Оборонэнерго» — ежедневник ГСМ";
sheet.getCell("A2").value = "Август 2026";
const headers = [
  "Место",
  "Дата",
  "№ путевого листа",
  "ФИО водителя",
  "Табельный номер",
  "Инвентарный номер",
  "Госномер",
  "Марка ТС",
  "Пробег за день, км",
  "Марка автошины",
  "Год выпуска автошины",
  "Дата установки автошины",
  "Пробег при установке, км",
  "Примечание",
];
headers.forEach((header, index) => {
  const cell = sheet.getRow(4).getCell(index + 1);
  cell.value = header;
  cell.font = { bold: true };
});

let rowNumber = 5;
for (const fleet of places) {
  fleet.lastCursor = fleet.last;
  for (const date of days) {
    fleet.lastCursor += 1;
    const iso = date.toISOString().slice(0, 10);
    const number = String(fleet.lastCursor).padStart(4, "0");
    const tire = tires[`${fleet.place}|${iso}`];
    const daily = 40 + ((date.getUTCDate() * 17 + fleet.last) % 90);
    const row = sheet.getRow(rowNumber);
    row.getCell(1).value = fleet.place;
    row.getCell(2).value = date;
    row.getCell(2).numFmt = "DD.MM.YYYY";
    row.getCell(3).value = number;
    row.getCell(3).numFmt = "@";
    row.getCell(4).value = fleet.driver;
    row.getCell(5).value = fleet.tab;
    row.getCell(6).value = fleet.inv;
    row.getCell(7).value = fleet.plate;
    row.getCell(8).value = fleet.make;
    row.getCell(9).value = daily;
    if (tire) {
      row.getCell(10).value = tire.brand;
      row.getCell(11).value = tire.year;
      row.getCell(12).value = date;
      row.getCell(12).numFmt = "DD.MM.YYYY";
      row.getCell(13).value = tire.km;
      row.getCell(14).value = tire.note;
    }
    rowNumber += 1;
  }
}

const target = path.join(process.cwd(), "samples", "gsm-daily-august.xlsx");
await workbook.xlsx.writeFile(target);
console.log(target, "rows", rowNumber - 5);
