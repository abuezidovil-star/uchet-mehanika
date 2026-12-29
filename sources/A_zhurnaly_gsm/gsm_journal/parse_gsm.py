# -*- coding: utf-8 -*-
from __future__ import annotations

import re

from gsm_journal.dates import parse_date_value
from gsm_journal.errors import ImportRejected
from gsm_journal.excelutil import as_number, as_text, load_book, read_cell
from gsm_journal.format import format_short_date, format_waybill, vehicle_key

COLUMN_LABELS = {
    "issueDate": "дата",
    "waybill": "номер путевого листа",
    "driver": "водитель",
    "personnel": "табельный номер",
    "place": "место",
    "vehicleCombined": "рег. знак и инвентарный номер",
    "inventory": "инвентарный номер",
    "plate": "госномер",
    "vehicle": "автомобиль",
    "vehicleMake": "марка ТС",
    "mileage": "пробег за день",
    "note": "примечание",
    "driverReceipt": "подпись водителя",
    "dispatcher": "приёмка диспетчера",
}

MONTH_HINT = re.compile(r"январ|феврал|март|апрел|май|июн|июл|август|сентябр|октябр|ноябр|декабр")


def norm(value):
    text = str(value or "").lower().replace("ё", "е").replace(".", "")
    text = re.sub(r"[«»\"'`]", "", text)
    text = re.sub(r"[^a-zа-я0-9]+", " ", text, flags=re.IGNORECASE)
    return re.sub(r"\s+", " ", text).strip()


def match_header(raw):
    n = norm(raw)
    if not n or "шин" in n:
        return None
    if ("диспеч" in n or "прием" in n) and ("лист" in n or "дат" in n or "подпис" in n or "док" in n):
        return "dispatcher"
    if "получен" in n and ("путев" in n or "лист" in n or "водител" in n):
        return "driverReceipt"
    if ("рег" in n or "гос" in n) and ("ивент" in n or "инвент" in n or "гараж" in n):
        return "vehicleCombined"
    if "дата" in n or n == "день":
        return "issueDate"
    if "путев" in n or "номер листа" in n or "п л" in n:
        return "waybill"
    if "табел" in n:
        return "personnel"
    if "водител" in n or "фио" in n:
        return "driver"
    if n == "место" or n.startswith("место ") or "участок" in n or "подраздел" in n or "площад" in n:
        return "place"
    if "пробег" in n or "спидометр" in n:
        return "mileage"
    if "марка" in n:
        return "vehicleMake"
    if "инвент" in n or "ивент" in n or "гараж" in n:
        return "inventory"
    if "госномер" in n or "гос номер" in n or "регзнак" in n or "рег номер" in n or ("гос" in n and "номер" in n):
        return "plate"
    if "транспорт" in n or "автомобил" in n or n == "тс" or "машина" in n:
        return "vehicle"
    if "примечан" in n:
        return "note"
    return None


def is_generic_sheet(name):
    n = norm(name)
    if not n:
        return True
    if re.match(r"^лист\d*$", n) or re.match(r"^sheet\d*$", n):
        return True
    return n in {
        "гсм",
        "ежедневник",
        "ежедневный",
        "данные",
        "путевые",
        "путевые листы",
        "журнал",
        "шины",
        "автошины",
        "учет шин",
        "новый гсм",
    }


def header_text(ws, row, col):
    return read_cell(ws, row, col)["text"]


def score_headers(labels):
    mapping = {}
    used = set()
    for index, label in enumerate(labels):
        key = match_header(label)
        if not key or key in used:
            continue
        used.add(key)
        mapping[index + 1] = key
    keys = list(used)
    strong = "issueDate" in used or "waybill" in used
    identity = any(key in used for key in ("driver", "vehicle", "vehicleCombined", "plate", "inventory", "place", "personnel", "waybill", "issueDate"))
    if len(keys) < 2 or not strong or not identity:
        return None
    return {"map": mapping, "keys": keys}


def row_labels(ws, row_number, width):
    return [header_text(ws, row_number, col) for col in range(1, width + 1)]


def combined_labels(ws, row_number, width):
    top = row_labels(ws, row_number, width)
    bottom = row_labels(ws, row_number + 1, width)
    labels = []
    for index, left in enumerate(top):
        right = bottom[index] if index < len(bottom) else ""
        if not left:
            labels.append(right)
        elif not right:
            labels.append(left)
        elif norm(left) == norm(right):
            labels.append(left)
        else:
            labels.append("%s %s" % (left, right))
    return labels


def find_header(ws):
    width = min(max(ws.max_column or 0, 12), 40)
    last = min(ws.max_row or 0, 40)
    best = None
    for row in range(1, last + 1):
        single = score_headers(row_labels(ws, row, width))
        combined = score_headers(combined_labels(ws, row, width)) if row < last else None
        candidates = []
        if single:
            candidates.append({"row": row, "span": 1, "map": single["map"], "keys": single["keys"], "score": len(single["keys"])})
        if combined:
            candidates.append({"row": row, "span": 2, "map": combined["map"], "keys": combined["keys"], "score": len(combined["keys"])})
        for candidate in candidates:
            if best is None or candidate["score"] > best["score"] or (candidate["score"] == best["score"] and candidate["span"] < best["span"]):
                best = candidate
    return best


def waybill_text(cell):
    if not cell:
        return None
    value = cell.get("value")
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        number = as_number(cell)
        if number is None:
            return None
        return format_waybill(str(int(number)))["display"]
    text = (cell.get("text") or "").strip()
    if not text:
        return None
    return format_waybill(text)["display"]


def sheet_place(name):
    if is_generic_sheet(name):
        return None
    if MONTH_HINT.search(norm(name)):
        return None
    return str(name).strip()


def leading_place(ws, header_row):
    width = min(max(ws.max_column or 0, 1), 20)
    for row_number in range(1, header_row):
        parts = []
        for col in range(1, width + 1):
            text = read_cell(ws, row_number, col)["text"].strip()
            if text:
                parts.append(text)
        line = " ".join(parts)
        match = re.search(r"(?:место|участок|подразделение)\s*[:\-–]?\s*(.+)$", line, flags=re.IGNORECASE)
        if match:
            place = match.group(1).strip()
            if place and len(place) < 60 and not match_header(place):
                return place
    return None


def preview(ws):
    found = []
    last = min(ws.max_row or 0, 8)
    for row_number in range(1, last + 1):
        for col in range(1, 13):
            text = header_text(ws, row_number, col)
            if text:
                found.append(text)
            if len(found) >= 12:
                return found
    return found


def compose_vehicle(fields):
    combined = as_text(fields.get("vehicleCombined"))
    if combined:
        return re.sub(r"\s+", " ", combined).strip()
    inventory = as_text(fields.get("inventory"))
    plate = as_text(fields.get("plate"))
    vehicle = as_text(fields.get("vehicle"))
    ident = " ".join([part for part in (inventory, plate) if part])
    if vehicle and ident:
        if plate and vehicle_key(plate) in vehicle_key(vehicle):
            return re.sub(r"\s+", " ", vehicle).strip()
        return re.sub(r"\s+", " ", "%s %s" % (vehicle, ident)).strip()
    return re.sub(r"\s+", " ", vehicle or ident).strip()


def sheet_title(ws):
    for row_number in range(1, 9):
        for col in range(1, 4):
            text = re.sub(r"\s+", " ", read_cell(ws, row_number, col)["text"]).strip()
            if re.search(r"автотранспорт|электростан|агрегат", text, flags=re.IGNORECASE):
                return text
    return ""


def is_fuel_workbook(workbook):
    for ws in workbook.worksheets:
        last = min(ws.max_row or 0, 20)
        width = min(max(ws.max_column or 0, 1), 30)
        waybill = False
        odo = False
        for row in range(1, last + 1):
            for col in range(1, width + 1):
                n = norm(header_text(ws, row, col))
                if "путев" in n:
                    waybill = True
                if "спидометр" in n or "общий пробег" in n:
                    odo = True
        if waybill and odo:
            return True
    return False


def find_fuel_columns(ws):
    width = min(max(ws.max_column or 0, 1), 30)
    last = min(ws.max_row or 0, 20)
    for row in range(1, last + 1):
        labels = [norm(label) for label in row_labels(ws, row, width)]
        if not any("путев" in label for label in labels):
            continue
        sub = row_labels(ws, row + 1, width) if row < last else []
        group = ""
        cols = {"header": row, "date": 0, "waybill": 0, "odoStart": 0, "odoEnd": 0, "mileage": 0, "activity": 0}
        for col in range(1, width + 1):
            top = norm(header_text(ws, row, col))
            if top:
                group = top
            bottom = norm(sub[col - 1] if col - 1 < len(sub) else "")
            if not cols["date"] and ("дата" in top or bottom == "дата" or bottom.startswith("дата ")):
                cols["date"] = col
            if not cols["waybill"] and ("путев" in top or "путев" in bottom):
                cols["waybill"] = col
            if not cols["odoStart"] and "остаток" in group and "начал" in group and "спидометр" in bottom:
                cols["odoStart"] = col
            if not cols["odoEnd"] and "текущ" in group and "спидометр" in bottom:
                cols["odoEnd"] = col
            if not cols["mileage"] and ("общий пробег" in group or "общий пробег" in bottom or "общий пробег" in top):
                cols["mileage"] = col
            if not cols["activity"] and ("вид деятельности" in group or "вид деятельности" in top):
                cols["activity"] = col
        if cols["date"] and cols["waybill"] and cols["odoStart"] and cols["odoEnd"]:
            return cols
    return None


def parse_fleet(workbook):
    fleet = {}
    for ws in workbook.worksheets:
        if "свод" not in norm(ws.title):
            continue
        width = min(max(ws.max_column or 0, 1), 12)
        header = 0
        driver_col = 2
        make_col = 3
        plate_col = 4
        last = min(ws.max_row or 0, 15)
        for row in range(1, last + 1):
            labels = [norm(label) for label in row_labels(ws, row, width)]
            if not any("водител" in label or "фамил" in label for label in labels):
                continue
            header = row
            for index, label in enumerate(labels):
                if "водител" in label or "фамил" in label:
                    driver_col = index + 1
                if "марка" in label:
                    make_col = index + 1
                if "гос" in label:
                    plate_col = index + 1
            break
        if not header:
            continue
        for row_number in range(header + 2, (ws.max_row or 0) + 1):
            driver = as_text(read_cell(ws, row_number, driver_col))
            plate = as_text(read_cell(ws, row_number, plate_col))
            if not plate or "начальник" in norm(driver) or "механик" in norm(driver):
                break
            if not driver or re.match(r"^\d+$", driver):
                continue
            fleet[vehicle_key(plate)] = {"driver": driver, "make": as_text(read_cell(ws, row_number, make_col))}
    return fleet


def parse_fuel_workbook(workbook):
    fleet = parse_fleet(workbook)
    trips = []
    recognized = []
    for ws in workbook.worksheets:
        title = sheet_title(ws)
        if not re.search(r"автотранспорт", title, flags=re.IGNORECASE):
            continue
        cols = find_fuel_columns(ws)
        if not cols:
            continue
        before = len(trips)
        plate_match = re.search(r"гос\.?\s*номер\s+(.+)$", title, flags=re.IGNORECASE)
        plate = re.sub(r"\s+", " ", plate_match.group(1) if plate_match else "").strip()
        make_match = re.search(r"автотранспорт\s+(.+?)\s+гос", title, flags=re.IGNORECASE)
        title_make = re.sub(r"\s+", " ", make_match.group(1) if make_match else "").strip()
        card = fleet.get(vehicle_key(plate))
        days = []
        last_row = min(ws.max_row or 0, 200)
        for row_number in range(cols["header"] + 1, last_row + 1):
            date_cell = read_cell(ws, row_number, cols["date"])
            bill_cell = read_cell(ws, row_number, cols["waybill"])
            probe = "%s %s %s" % (
                as_text(date_cell),
                as_text(bill_cell),
                as_text(read_cell(ws, row_number, cols["mileage"])) if cols["mileage"] else "",
            )
            if re.search(r"итог", probe, flags=re.IGNORECASE):
                break
            issue = parse_date_value(date_cell["value"], date_cell["text"])
            if not issue:
                continue
            waybill_number = waybill_text(bill_cell)
            if not waybill_number:
                continue
            days.append({
                "row": row_number,
                "issue": issue,
                "waybill": waybill_number,
                "odoStart": as_number(read_cell(ws, row_number, cols["odoStart"])),
                "odoEnd": as_number(read_cell(ws, row_number, cols["odoEnd"])),
                "mileage": as_number(read_cell(ws, row_number, cols["mileage"])) if cols["mileage"] else None,
                "activity": as_text(read_cell(ws, row_number, cols["activity"])) if cols["activity"] else "",
            })
        index = 0
        while index < len(days):
            first = days[index]
            last = first
            mileage = 0 if first["mileage"] is None else first["mileage"]
            mileage_seen = first["mileage"] is not None
            index += 1
            while index < len(days) and days[index]["waybill"] == first["waybill"]:
                last = days[index]
                if last["mileage"] is not None:
                    mileage += last["mileage"]
                    mileage_seen = True
                index += 1
            end = last["issue"]
            if first["issue"]["iso"] == end["iso"]:
                issue = first["issue"]
            else:
                if first["issue"]["iso"][:7] == end["iso"][:7]:
                    label = "%s-%s.%s.%s" % (
                        first["issue"]["iso"][8:10],
                        end["iso"][8:10],
                        first["issue"]["iso"][5:7],
                        first["issue"]["iso"][0:4],
                    )
                else:
                    label = "%s\u2013%s" % (format_short_date(first["issue"]["iso"]), format_short_date(end["iso"]))
                issue = {
                    "iso": first["issue"]["iso"],
                    "endIso": end["iso"],
                    "label": label,
                    "period": first["issue"]["period"],
                }
            trips.append({
                "sheet": ws.title,
                "row": first["row"],
                "place": "",
                "waybillNumber": first["waybill"],
                "issue": issue,
                "driverName": card["driver"] if card else "",
                "personnelNumber": "",
                "vehicleReg": plate,
                "inventoryNumber": "",
                "plate": plate,
                "vehicleMake": (card["make"] if card and card.get("make") else "") or title_make,
                "driverReceipt": "",
                "dispatcherAccept": "",
                "mileageKm": mileage if mileage_seen else None,
                "odoStart": first["odoStart"],
                "odoEnd": last["odoEnd"],
                "purpose": last["activity"] or first["activity"],
            })
        if len(trips) > before:
            recognized.append({
                "sheet": ws.title,
                "columns": ["дата", "номер путевого листа", "спидометр выезд", "спидометр возврат", "пробег за день"],
            })
    if not trips:
        raise ImportRejected(
            "Загрузка отклонена: в ежедневнике ГСМ нет строк автотранспорта с номером путевого листа. Листы электростанций и триммеров в журналы путевых и выхода не попадают."
        )
    return {"trips": trips, "recognized": recognized, "assignWaybillNumbers": False}


def meaningful(cell):
    if not cell:
        return False
    if (cell.get("text") or "").strip():
        return True
    value = cell.get("value")
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return True
    import datetime as dt

    return isinstance(value, (dt.date, dt.datetime))


def parse_simple(workbook):
    trips = []
    recognized = []
    previews = []
    sheets_with_waybill = 0
    sheets_with_trips = 0
    for ws in workbook.worksheets:
        header = find_header(ws)
        if not header:
            cells = preview(ws)
            if cells:
                previews.append("«%s»: %s" % (ws.title, "; ".join(cells)))
            continue
        labels = [COLUMN_LABELS[key] for key in header["keys"]]
        recognized.append({"sheet": ws.title, "columns": labels})
        has_waybill = "waybill" in header["keys"]
        if has_waybill:
            sheets_with_waybill += 1
        fallback_place = leading_place(ws, header["row"]) or sheet_place(ws.title)
        empty_run = 0
        sheet_trips = 0
        last_row = min(ws.max_row or 0, 20000)
        for row_number in range(header["row"] + header["span"], last_row + 1):
            fields = {}
            for col, key in header["map"].items():
                fields[key] = read_cell(ws, row_number, col)
            if not any(meaningful(cell) for cell in fields.values()):
                empty_run += 1
                if empty_run >= 15 and (sheet_trips > 0 or trips):
                    break
                continue
            empty_run = 0
            place = as_text(fields.get("place")) or fallback_place or "не указано"
            driver_name = as_text(fields.get("driver"))
            personnel_number = as_text(fields.get("personnel"))
            vehicle_reg = compose_vehicle(fields)
            waybill_number = waybill_text(fields.get("waybill"))
            issue_cell = fields.get("issueDate")
            issue = parse_date_value(issue_cell["value"], issue_cell["text"]) if issue_cell else None
            if issue_cell and ((issue_cell.get("text") or "") or _is_date(issue_cell.get("value"))) and not issue:
                shown = issue_cell.get("text") or "без текста"
                raise ImportRejected(
                    "Загрузка отклонена: лист «%s», строка %s: дата «%s» не разобрана. Ожидается вид 03.08.2026 или диапазон 16-17.07.2026."
                    % (ws.title, row_number, shown)
                )
            joined = " ".join(as_text(cell) for cell in fields.values()).strip()
            joined_norm = norm(joined)
            if re.match(r"^итог", joined, flags=re.IGNORECASE) or joined_norm.startswith("итого") or joined_norm.startswith("всего"):
                continue
            looks_like_header = match_header(waybill_number) == "waybill" if waybill_number else False
            if looks_like_header:
                continue
            wants_trip = bool(waybill_number) or (bool(issue) and bool(driver_name or vehicle_reg))
            if not wants_trip:
                continue
            if not issue:
                raise ImportRejected(
                    "Загрузка отклонена: лист «%s», строка %s: нет даты выдачи. Без даты строка не ставится в журнал."
                    % (ws.title, row_number)
                )
            if issue["period"] != issue["endIso"][:7]:
                raise ImportRejected(
                    "Загрузка отклонена: лист «%s», строка %s: запись %s попадает на два месяца. Разделите её — ежедневник загружается за один месяц."
                    % (ws.title, row_number, issue["label"])
                )
            if has_waybill and not waybill_number:
                raise ImportRejected(
                    "Загрузка отклонена: лист «%s», строка %s: пустой номер путевого листа. Если номера в ежедневнике не ведутся, уберите колонку номера — тогда журнал сам продолжит нумерацию с последнего номера участка."
                    % (ws.title, row_number)
                )
            if not driver_name and not vehicle_reg and not waybill_number:
                raise ImportRejected(
                    "Загрузка отклонена: лист «%s», строка %s: на %s нет ни водителя, ни автомобиля, ни номера путевого листа."
                    % (ws.title, row_number, issue["label"])
                )
            trips.append({
                "sheet": ws.title,
                "row": row_number,
                "place": place,
                "waybillNumber": waybill_number,
                "issue": issue,
                "driverName": driver_name,
                "personnelNumber": personnel_number,
                "vehicleReg": vehicle_reg,
                "inventoryNumber": as_text(fields.get("inventory")),
                "plate": as_text(fields.get("plate")),
                "vehicleMake": as_text(fields.get("vehicleMake")),
                "driverReceipt": as_text(fields.get("driverReceipt")),
                "dispatcherAccept": as_text(fields.get("dispatcher")),
                "mileageKm": as_number(fields.get("mileage")),
                "odoStart": None,
                "odoEnd": None,
                "purpose": "",
            })
            sheet_trips += 1
        if sheet_trips > 0:
            sheets_with_trips += 1
    if not trips:
        where = (" В начале книги встретились подписи: %s." % " | ".join(previews)) if previews else ""
        raise ImportRejected(
            "Загрузка отклонена: в книге не найден ежедневник. Нужна строка заголовков с датой и ещё хотя бы одним столбцом: номер путевого листа, водитель, автомобиль или участок.%s"
            % where
        )
    if len(trips) > 10000:
        raise ImportRejected("Загрузка отклонена: в файле больше 10 000 строк. Оставьте в ежедневнике один месяц.")
    assign = len(trips) > 0 and sheets_with_waybill == 0
    if not assign and sheets_with_trips > sheets_with_waybill and sheets_with_waybill > 0:
        raise ImportRejected(
            "Загрузка отклонена: на части листов есть колонка номера путевого листа, на части её нет. Нумерация должна быть одинаковой во всём файле."
        )
    return {"trips": trips, "recognized": recognized, "assignWaybillNumbers": assign}


def _is_date(value):
    import datetime as dt

    return isinstance(value, (dt.date, dt.datetime))


def parse_gsm(data):
    workbook = load_book(
        data,
        "Загрузка отклонена: файл не открывается как книга Excel .xlsx. Сохраните ежедневник в формате .xlsx (не .xls) и загрузите снова.",
    )
    try:
        if is_fuel_workbook(workbook):
            return parse_fuel_workbook(workbook)
        return parse_simple(workbook)
    finally:
        workbook.close()
