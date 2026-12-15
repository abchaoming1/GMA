import json
import math
import os
import re
from copy import deepcopy
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook


MONTH_LABELS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
CURRENT_MONTH = datetime.now().month
FIRST_PAYMENT_RATE = 0.2375


def to_float(value):
    if value is None or value == "":
        return 0.0
    if isinstance(value, (int, float)):
        if math.isnan(value) if isinstance(value, float) else False:
            return 0.0
        return float(value)
    text = str(value).replace("$", "").replace(",", "").strip()
    match = re.search(r"-?\d+(?:\.\d+)?", text)
    return float(match.group(0)) if match else 0.0


def to_text(value):
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, date):
        return value.isoformat()
    return str(value)


def normalize_2025_date(value):
    text = to_text(value)
    if text.startswith("2026-"):
        return "2025-" + text[5:]
    return text


def rows_from_sheet(workbook, sheet_name):
    ws = workbook[sheet_name]
    ws.reset_dimensions()
    rows = list(ws.iter_rows(values_only=True))
    return rows[2:]


def parse_price(value):
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value or "")
    numbers = re.findall(r"\d+(?:\.\d+)?", text)
    if not numbers:
        return 0.0
    return float(numbers[-1])


def parse_2025(rows):
    parsed = []
    current_group = None
    group_id = 0
    for idx, row in enumerate(rows, start=1):
        if not any(v not in (None, "") for v in row):
            continue
        month = int(to_float(row[2])) if len(row) > 2 and to_float(row[2]) else 0
        sku = to_text(row[4]) if len(row) > 4 else ""
        if not sku:
            continue

        qty = to_float(row[9]) if len(row) > 9 else 0.0
        group_total_qty = to_float(row[10]) if len(row) > 10 else 0.0
        gross = to_float(row[11]) if len(row) > 11 else 0.0
        group_total_income = to_float(row[12]) if len(row) > 12 else 0.0
        group_first_payment = to_float(row[13]) if len(row) > 13 else 0.0
        group_returns_ratio = to_float(row[14]) if len(row) > 14 else 0.0
        group_returns_amount = to_float(row[15]) if len(row) > 15 else 0.0
        group_second_payment = to_float(row[16]) if len(row) > 16 else 0.0
        group_actual_rev = to_float(row[17]) if len(row) > 17 else 0.0
        is_group_start = bool(group_total_income or group_actual_rev or group_first_payment or group_second_payment)
        if is_group_start:
            group_id += 1
            current_group = {
                "id": f"2025-g{group_id}",
                "total_income": group_total_income or gross,
                "total_qty": group_total_qty or qty,
                "first_payment": group_first_payment,
                "returns_ratio": group_returns_ratio,
                "returns_amount": group_returns_amount,
                "second_payment": group_second_payment,
                "actual_rev": group_actual_rev,
                "month": month,
            }
        elif current_group:
            group_total_qty = current_group["total_qty"]
            group_total_income = current_group["total_income"]
            group_first_payment = current_group["first_payment"]
            group_returns_ratio = current_group["returns_ratio"]
            group_returns_amount = current_group["returns_amount"]
            group_second_payment = current_group["second_payment"]
            group_actual_rev = current_group["actual_rev"]
        allocation_weight = 1.0
        if current_group and current_group["total_income"]:
            allocation_weight = gross / current_group["total_income"]
        net_allocated = 0.0
        if current_group and current_group["actual_rev"] and current_group["total_income"]:
            net_allocated = current_group["actual_rev"] * allocation_weight
        elif group_actual_rev:
            net_allocated = group_actual_rev
        first_allocated = (current_group["first_payment"] * allocation_weight) if current_group else 0.0
        second_allocated = (current_group["second_payment"] * allocation_weight) if current_group else 0.0

        parsed.append(
            {
                "year": 2025,
                "groupId": current_group["id"] if current_group else f"2025-g{group_id}",
                "isGroupStart": is_group_start,
                "month": month,
                "type": to_text(row[1]) if len(row) > 1 else "",
                "date": normalize_2025_date(row[3]) if len(row) > 3 else "",
                "sku": sku,
                "model": to_text(row[5]) if len(row) > 5 else "",
                "priceText": to_text(row[6]) if len(row) > 6 else "",
                "promoPrice": to_float(row[7]) if len(row) > 7 else parse_price(row[6] if len(row) > 6 else ""),
                "inventory": to_float(row[8]) if len(row) > 8 else 0.0,
                "qty": qty,
                "totalQty": group_total_qty,
                "grossRev": gross,
                "totalIncome": gross,
                "groupTotalIncome": group_total_income,
                "originalFirstPayment": group_first_payment,
                "originalReturnsRatio": group_returns_ratio,
                "originalReturnsAmount": group_returns_amount,
                "originalSecondPayment": group_second_payment,
                "originalActualRev": group_actual_rev,
                "firstPayment": first_allocated,
                "secondPayment": second_allocated,
                "returnsRatio": current_group["returns_ratio"] if current_group else 0.0,
                "returnsAmount": current_group["returns_amount"] if current_group else 0.0,
                "actualRev": net_allocated,
                "netRev": net_allocated,
            }
        )
    return parsed


def parse_2026(rows):
    parsed = []
    current_group_rows = []
    groups = []

    def flush_group():
        nonlocal current_group_rows
        if current_group_rows:
            groups.append(current_group_rows)
            current_group_rows = []

    for idx, row in enumerate(rows, start=1):
        if not any(v not in (None, "") for v in row):
            continue
        month = int(to_float(row[2])) if len(row) > 2 and to_float(row[2]) else 0
        uses_new_layout = len(row) > 18 and bool(to_text(row[3])) and bool(to_text(row[8]))
        if uses_new_layout:
            status = to_text(row[3])
            start_date = to_text(row[4])
            end_date = to_text(row[5])
            sku = to_text(row[8])
            model = to_text(row[7])
            price = to_float(row[10])
            promo = parse_price(row[11])
            begin_inventory = to_float(row[12])
            end_inventory = to_float(row[13])
            qty = to_float(row[14])
            ach_rate = to_float(row[15])
            total_qty = to_float(row[16])
            group_total_income = to_float(row[17])
            group_actual_rev = to_float(row[18])
        else:
            status = ""
            start_date = to_text(row[3]) if len(row) > 3 else ""
            end_date = to_text(row[4]) if len(row) > 4 else ""
            sku = to_text(row[5]) if len(row) > 5 else ""
            model = to_text(row[6]) if len(row) > 6 else ""
            price = to_float(row[7]) if len(row) > 7 else 0.0
            promo = parse_price(row[8] if len(row) > 8 else "")
            begin_inventory = to_float(row[9]) if len(row) > 9 else 0.0
            end_inventory = to_float(row[10]) if len(row) > 10 else 0.0
            qty = to_float(row[11]) if len(row) > 11 else 0.0
            ach_rate = to_float(row[12]) if len(row) > 12 else 0.0
            total_qty = to_float(row[13]) if len(row) > 13 else 0.0
            group_total_income = to_float(row[14]) if len(row) > 14 else 0.0
            group_actual_rev = to_float(row[15]) if len(row) > 15 else 0.0
        if not sku:
            continue
        type_name = to_text(row[1]) if len(row) > 1 else ""

        starts_actual_group = bool(group_actual_rev or total_qty or group_total_income)
        if starts_actual_group:
            flush_group()

        row_total_income = qty * promo if qty and promo else 0.0

        item = {
            "id": f"r{idx}",
            "year": 2026,
            "month": month,
            "type": type_name,
            "status": status,
            "startDate": start_date,
            "endDate": end_date,
            "sku": sku,
            "model": model,
            "price": price,
            "promoPrice": promo,
            "beginInventory": begin_inventory,
            "endInventory": end_inventory,
            "qty": qty,
            "achRate": ach_rate,
            "groupQty": total_qty,
            "groupGross": group_total_income,
            "groupTotalIncome": group_total_income,
            "groupNet": group_actual_rev,
            "groupActualRev": group_actual_rev,
            "grossRev": row_total_income,
            "totalIncome": row_total_income,
            "firstPayment": 0.0,
            "secondPayment": 0.0,
            "actualRev": 0.0,
            "netRev": 0.0,
            "forecastQty": 0.0,
            "forecastTotalIncome": 0.0,
            "forecastFirstPayment": 0.0,
            "forecastSecondPayment": 0.0,
            "forecastActualRev": 0.0,
            "forecastNet": 0.0,
            "allocationWeight": 0.0,
            "isActual": False,
        }
        parsed.append(item)
        current_group_rows.append(item)
    flush_group()

    for group in groups:
        group_actual_rev = next((item["groupActualRev"] for item in group if item["groupActualRev"]), 0.0)
        group_total_income = next((item["groupTotalIncome"] for item in group if item["groupTotalIncome"]), 0.0)
        group_qty = next((item["groupQty"] for item in group if item["groupQty"]), 0.0)
        qty_sum = sum(item["qty"] for item in group)
        gross_sum = sum(item["qty"] * item["promoPrice"] for item in group)
        if not group_actual_rev and not group_total_income:
            continue
        group_first_payment = group_total_income * FIRST_PAYMENT_RATE if group_total_income else 0.0
        group_second_payment = max(group_total_income - group_first_payment - group_actual_rev, 0.0)
        for item in group:
            weight = 0.0
            if gross_sum:
                weight = (item["qty"] * item["promoPrice"]) / gross_sum
            elif group_qty:
                weight = item["qty"] / group_qty
            elif qty_sum:
                weight = item["qty"] / qty_sum
            item["totalIncome"] = (group_total_income * weight) if group_total_income else item["grossRev"]
            item["firstPayment"] = group_first_payment * weight
            item["secondPayment"] = group_second_payment * weight
            item["actualRev"] = group_actual_rev * weight
            item["netRev"] = item["actualRev"]
            item["isActual"] = item["netRev"] > 0
            if item["qty"] and item["promoPrice"]:
                item["grossRev"] = item["qty"] * item["promoPrice"]

    return parsed


def parse_inventory(rows):
    parsed = []
    for idx, row in enumerate(rows, start=1):
        if not any(v not in (None, "") for v in row):
            continue
        sku = to_text(row[4]) if len(row) > 4 else ""
        if not sku:
            continue
        parsed.append(
            {
                "month": int(to_float(row[2])) if len(row) > 2 and to_float(row[2]) else 0,
                "date": to_text(row[3]) if len(row) > 3 else "",
                "sku": sku,
                "model": to_text(row[5]) if len(row) > 5 else "",
                "originalInventory": to_float(row[6]) if len(row) > 6 else 0.0,
                "transferInventory": to_float(row[7]) if len(row) > 7 else 0.0,
                "totalInventory": to_float(row[8]) if len(row) > 8 else 0.0,
            }
        )
    return parsed


def sum_by_month(rows, field):
    result = {str(m): 0.0 for m in range(1, 13)}
    for row in rows:
        month = int(row.get("month") or 0)
        if 1 <= month <= 12:
            result[str(month)] += to_float(row.get(field))
    return result


def enrich_forecast(rows_2025, rows_2026, target_growth):
    baseline_by_month = {str(m): 0.0 for m in range(1, 13)}
    for row in rows_2025:
        month = int(row.get("month") or 0)
        if 1 <= month <= 12 and row.get("isGroupStart"):
            baseline_by_month[str(month)] += to_float(row.get("groupTotalIncome"))
    annual_baseline = sum(baseline_by_month.values())
    annual_target = annual_baseline * (1 + target_growth)
    actual_income = sum(row.get("totalIncome", 0.0) for row in rows_2026)
    remaining = max(annual_target - actual_income, 0.0)
    net_ratio = sum(row.get("netRev", 0.0) for row in rows_2025) / max(sum(row.get("totalIncome", 0.0) for row in rows_2025), 1.0)
    historical_second_payment_rate = sum(row.get("secondPayment", 0.0) for row in rows_2025) / max(
        sum(row.get("totalIncome", 0.0) for row in rows_2025), 1.0
    )
    actual_2026_income = sum(row.get("totalIncome", 0.0) for row in rows_2026 if row.get("isActual"))
    actual_2026_second = sum(row.get("secondPayment", 0.0) for row in rows_2026 if row.get("isActual"))
    second_payment_rate = (
        actual_2026_second / actual_2026_income if actual_2026_income else historical_second_payment_rate
    )
    profit_rate = max(1 - FIRST_PAYMENT_RATE - second_payment_rate, 0.01)
    known_prices = [row["promoPrice"] for row in rows_2026 if row.get("promoPrice")] + [
        row["promoPrice"] for row in rows_2025 if row.get("promoPrice")
    ]
    avg_promo_price = sum(known_prices) / len(known_prices) if known_prices else 80.0

    for row in rows_2026:
        row.setdefault("effectivePromoPrice", row.get("promoPrice") or row.get("price") or avg_promo_price)
        row["forecastQty"] = 0.0
        row["forecastTotalIncome"] = 0.0
        row["forecastFirstPayment"] = 0.0
        row["forecastSecondPayment"] = 0.0
        row["forecastActualRev"] = 0.0
        row["forecastNet"] = 0.0
        row["allocationWeight"] = 0.0

    return {
        "annualBaseline": annual_baseline,
        "annualTarget": annual_target,
        "actualIncome": actual_income,
        "remainingTarget": remaining,
        "netRatio": net_ratio,
        "firstPaymentRate": FIRST_PAYMENT_RATE,
        "secondPaymentRate": second_payment_rate,
        "profitRate": profit_rate,
        "avgPromoPrice": avg_promo_price,
        "baselineByMonth": baseline_by_month,
    }


def build_state(workbook_path):
    wb = load_workbook(workbook_path, data_only=True, read_only=True)
    rows_2025 = parse_2025(rows_from_sheet(wb, "2025-GMA"))
    rows_2026 = parse_2026(rows_from_sheet(wb, "2026-GMA"))
    inventory = parse_inventory(rows_from_sheet(wb, "2026-GMA-仍有库存"))
    target_growth = 0.5
    metrics = enrich_forecast(rows_2025, rows_2026, target_growth)

    monthly_expectations = {}
    average_monthly_target = metrics["annualTarget"] / 12
    for month in range(1, 13):
        actual = sum(row["totalIncome"] for row in rows_2026 if row["month"] == month)
        baseline = sum(row["groupTotalIncome"] for row in rows_2025 if row["month"] == month and row.get("isGroupStart"))
        monthly_expectations[str(month)] = {
            "month": month,
            "label": MONTH_LABELS[month - 1],
            "baselineIncome": baseline,
            "rawTarget": baseline * (1 + target_growth),
            "actualIncome": actual,
            "expectation": average_monthly_target,
            "manual": False,
        }

    return {
        "source": {
            "file": workbook_path.name,
            "generatedAt": datetime.now().strftime("%Y-%m-%d %H:%M"),
            "currentMonth": CURRENT_MONTH,
        },
        "targetGrowth": target_growth,
        "rows2025": rows_2025,
        "rows2026": rows_2026,
        "inventory2026": inventory,
        "monthly": monthly_expectations,
        "skuTargets": {},
        "skuIncomeTargets": {},
        "metrics": metrics,
    }


def load_sales_updates():
    path = Path(__file__).with_name("sales_updates.json")
    updates = json.loads(path.read_text(encoding="utf-8")) if path.exists() else []
    for update in updates:
        for field, total in update["totals"].items():
            actual = sum(Decimal(str(row[field])) for row in update["rows"])
            if actual != Decimal(str(total)):
                raise ValueError(f'{update["id"]}: {field} does not reconcile')
        for row in update["rows"]:
            if row["beginInventory"] - row["qty"] != row["endInventory"]:
                raise ValueError(f'{row["sku"]}: inventory does not reconcile')
        update["rows"] = [dict(
            update["common"], **row,
            id=f'{update["id"]}-{row["sku"]}',
            reportId=update["id"], grossRev=row["totalIncome"],
        ) for row in update["rows"]]
    return updates


def html_template(initial_state):
    initial_state = deepcopy(initial_state)
    updates = load_sales_updates()
    applied = initial_state.setdefault("appliedSalesUpdates", [])
    for update in updates:
        if update["id"] in applied:
            continue
        for incoming in update["rows"]:
            if not any(row.get("id") == incoming["id"] or all(
                row.get(field) == incoming[field]
                for field in ("year", "type", "sku", "startDate", "endDate")
            ) for row in initial_state["rows2026"]):
                initial_state["rows2026"].append(deepcopy(incoming))
        applied.append(update["id"])
        initial_state["source"]["manualUpdatedAt"] = update["recordedAt"]
        initial_state["source"]["currentMonth"] = max(
            initial_state["source"].get("currentMonth", 1), update["common"]["month"])
    root = Path(__file__).resolve().parent

    def read(name):
        return (root / name).read_text(encoding="utf-8")

    def embed(data):
        return json.dumps(data, ensure_ascii=False).replace("<", "\\u003c")

    # Inline local assets so the same build works on Pages and when opened offline.
    return "\n".join([
        '<!doctype html><html lang="zh-CN"><head><meta charset="UTF-8">',
        '<meta name="viewport" content="width=device-width,initial-scale=1">',
        '<title>GMA 2026 销售看板</title><link rel="icon" href="data:,">',
        '<style>', read("dashboard.css"), '</style></head><body>',
        '<header id="header"></header><main id="main"></main>',
        '<dialog id="editor"></dialog><div id="toast" role="status"></div>',
        '<input id="importFile" type="file" accept=".json" hidden>',
        '<script>', read("assets/write-excel-file.min.js"), '</script>',
        '<script>', 'const INITIAL_STATE = ' + embed(initial_state) + ';',
        'const SALES_UPDATES = ' + embed(updates) + ';',
        'const ICONS = ' + read("assets/icons.json") + ';',
        read("model.js"), read("dashboard.js"), '</script></body></html>',
    ])


def main():
    if os.environ.get("XLSX_PATH"):
        workbook_path = Path(os.environ["XLSX_PATH"])
        state = build_state(workbook_path)
        output_path = workbook_path.parent / "GMA_2026_销售预测看板.html"
    else:
        output_path = Path(__file__).with_name("index.html")
        previous = output_path.read_text(encoding="utf-8")
        state = json.loads(re.search(r"const INITIAL_STATE = (.*);", previous)[1])
    output_path.write_text(html_template(state), encoding="utf-8")
    print(output_path)


if __name__ == "__main__":
    main()
