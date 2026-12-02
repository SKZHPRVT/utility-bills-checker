#!/usr/bin/env python3
"""
Детерминированный скрипт сверки начислений за электроэнергию с нормативами
для ИИ-агента на платформе GigaCowork.
Использует только стандартную библиотеку Python 3 и openpyxl.
"""

from __future__ import annotations

import argparse
import calendar
import datetime as dt
import json
import re
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill

DEVIATIONS_HEADERS: list[str] = [
    "ID магазина",
    "Период",
    "Потребление, кВт·ч",
    "Начислено без НДС, руб.",
    "Норматив, кВт·ч",
    "Норматив, руб.",
    "Версия норматива",
    "Отклонение, кВт·ч",
    "Отклонение, % (кВт·ч)",
    "Отклонение, руб.",
    "Отклонение, % (руб.)",
    "Статус",
    "Обоснование",
]

EXCEPTIONS_HEADERS: list[str] = [
    "Строка в файле",
    "ID магазина",
    "Период",
    "Номер документа",
    "Тип начисления",
    "Статус",
    "Причина",
    "Рекомендуемое действие",
]

LOG_HEADERS: list[str] = [
    "Строка в файле",
    "ID магазина",
    "Период",
    "Сработавшее правило",
    "Статус",
    "Основание решения",
]


def load_config(config_path: Path | None) -> dict[str, Any]:
    """Загружает конфигурацию правил и синонимов заголовков."""
    if config_path is None:
        config_path = Path(__file__).resolve().parent.parent / "references" / "rules_config.json"
    with open(config_path, encoding="utf-8") as fh:
        return json.load(fh)


def normalize_store_id(raw: Any, norm_cfg: dict[str, Any]) -> str:
    """Приводит ID магазина к каноническому виду (регистр, пробелы, знаки, ведущие нули)."""
    if raw is None:
        return ""
    text = str(raw).strip()
    if not text:
        return ""
    if norm_cfg.get("to_upper", True):
        text = text.upper()
    for ch in norm_cfg.get("remove_chars", [" ", "-", "_", "."]):
        text = text.replace(ch, "")
    if norm_cfg.get("strip_leading_zeros", True):
        m = re.match(r"^([А-ЯA-Z]*?)0*(\d+)$", text)
        if m:
            prefix, digits = m.groups()
            text = f"{prefix}{digits}"
    return text


def normalize_period(raw: Any) -> str:
    """Нормализует период к формату YYYY-MM."""
    if raw is None:
        return ""
    if isinstance(raw, (dt.datetime, dt.date)):
        return f"{raw.year:04d}-{raw.month:02d}"
    s = str(raw).strip()
    if not s:
        return ""
    m = re.match(r"^(\d{4})[-./](\d{1,2})(?:[-./]\d{1,2})?$", s)
    if m:
        return f"{int(m.group(1)):04d}-{int(m.group(2)):02d}"
    m2 = re.match(r"^(\d{1,2})[-./](\d{4})$", s)
    if m2:
        return f"{int(m2.group(2)):04d}-{int(m2.group(1)):02d}"
    return s


def parse_date(raw: Any) -> dt.date | None:
    """Преобразует значение ячейки Excel в объект datetime.date."""
    if raw is None:
        return None
    if isinstance(raw, dt.datetime):
        return raw.date()
    if isinstance(raw, dt.date):
        return raw
    s = str(raw).strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y", "%Y/%m/%d"):
        try:
            return dt.datetime.strptime(s[:10], fmt).date()
        except ValueError:
            continue
    return None


def parse_float(raw: Any) -> float | None:
    """Аккуратно парсит числовое значение без подстановки дефолтов."""
    if raw is None or isinstance(raw, bool):
        return None
    if isinstance(raw, (int, float)):
        return float(raw)
    s = str(raw).strip().replace("\u00a0", "").replace(" ", "").replace(",", ".")
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def is_full_calendar_month(period_ym: str, d_start: dt.date | None, d_end: dt.date | None) -> bool:
    """Проверяет, покрывают ли даты начала и конца полный календарный месяц."""
    if d_start is None or d_end is None:
        return True
    m = re.match(r"^(\d{4})-(\d{2})$", period_ym)
    if not m:
        return d_start.day == 1 and d_end.day == calendar.monthrange(d_end.year, d_end.month)[1]
    year, month = int(m.group(1)), int(m.group(2))
    last_day = calendar.monthrange(year, month)[1]
    return d_start == dt.date(year, month, 1) and d_end == dt.date(year, month, last_day)


def _match_header(header_val: Any, aliases: list[str]) -> bool:
    if header_val is None:
        return False
    h = re.sub(r"\s+", " ", str(header_val).strip().lower())
    return any(re.sub(r"\s+", " ", a.strip().lower()) == h for a in aliases)


def read_excel_table(xlsx_path: Path, columns_cfg: dict[str, Any], required_keys: list[str]) -> list[dict[str, Any]]:
    """Читает первый непустой лист Excel, находя нужные колонки по заголовкам, а не по индексу."""
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb.active
    for name in wb.sheetnames:
        candidate = wb[name]
        if candidate.max_row and candidate.max_row >= 2:
            ws = candidate
            break

    header_row_idx = 1
    col_map: dict[str, int] = {}
    for r_idx in range(1, min(10, ws.max_row + 1)):
        row_vals = [ws.cell(r_idx, c_idx).value for c_idx in range(1, ws.max_column + 1)]
        found: dict[str, int] = {}
        for key, spec in columns_cfg.items():
            aliases = spec.get("aliases", [])
            for c_idx, val in enumerate(row_vals, start=1):
                if _match_header(val, aliases):
                    found[key] = c_idx
                    break
        if all(k in found for k in required_keys):
            header_row_idx = r_idx
            col_map = found
            break

    records: list[dict[str, Any]] = []
    for r_idx in range(header_row_idx + 1, ws.max_row + 1):
        raw_row = {
            key: ws.cell(r_idx, c_idx).value
            for key, c_idx in col_map.items()
        }
        if all(v is None or str(v).strip() == "" for v in raw_row.values()):
            continue
        raw_row["_row_num"] = r_idx
        records.append(raw_row)
    return records


def verify_bills(
    charges_path: Path,
    norms_path: Path,
    stores_path: Path,
    output_path: Path,
    config_path: Path | None = None,
) -> dict[str, Any]:
    """Выполняет полную сверку начислений по 8 правилам и формирует выходной Excel-отчёт."""
    cfg = load_config(config_path)
    threshold: float = float(cfg.get("deviation_threshold", 0.10))
    cols_cfg: dict[str, Any] = cfg["columns"]
    store_norm_cfg: dict[str, Any] = cfg.get("normalization", {}).get("store_id", {})
    compat_units = {u.strip().lower() for u in cfg.get("compatible_units", {}).get("compatible", ["квт·ч", "квтч"])}

    charges = read_excel_table(charges_path, cols_cfg, ["store_id", "period", "consumption"])
    norms = read_excel_table(norms_path, cols_cfg, ["store_id", "period", "norm_consumption"])
    stores = read_excel_table(stores_path, cols_cfg, ["store_id"])

    known_stores: set[str] = {
        normalize_store_id(s.get("store_id"), store_norm_cfg)
        for s in stores
        if normalize_store_id(s.get("store_id"), store_norm_cfg)
    }
    numeric_to_store: dict[str, str] = {}
    for ks in known_stores:
        m_num = re.match(r"^[А-ЯA-Z]+(\d+)$", ks)
        if m_num:
            num_key = m_num.group(1)
            numeric_to_store[num_key] = "" if num_key in numeric_to_store else ks

    norms_by_key: dict[tuple[str, str], list[dict[str, Any]]] = {}
    for n in norms:
        sid = normalize_store_id(n.get("store_id"), store_norm_cfg)
        per = normalize_period(n.get("period"))
        if sid and per:
            norms_by_key.setdefault((sid, per), []).append(n)

    seen_docs: set[tuple[str, str, str, str]] = set()
    deviations_rows: list[list[Any]] = []
    exceptions_rows: list[list[Any]] = []
    log_rows: list[list[Any]] = []

    stats = {"total": 0, "ok": 0, "exceeded": 0, "exceptions": 0, "clarify": 0}
    exceeded_details: list[str] = []

    for row in charges:
        stats["total"] += 1
        row_num = row["_row_num"]
        raw_sid = row.get("store_id")
        sid_disp = str(raw_sid).strip() if raw_sid is not None else ""
        sid_norm = normalize_store_id(raw_sid, store_norm_cfg)
        per_norm = normalize_period(row.get("period"))
        cons_val = parse_float(row.get("consumption"))
        amount_val = parse_float(row.get("amount_no_vat"))
        doc_num = str(row.get("document_number") or "").strip()
        charge_type = str(row.get("charge_type") or "Основное").strip()
        unit_raw = str(row.get("unit") or "").strip()
        d_start = parse_date(row.get("date_start"))
        d_end = parse_date(row.get("date_end"))

        def record_non_calc(rule_name: str, status: str, reason: str, action: str, is_clarify: bool) -> None:
            if is_clarify:
                stats["clarify"] += 1
            else:
                stats["exceptions"] += 1
            deviations_rows.append([
                sid_disp or None, per_norm or None, cons_val, amount_val,
                None, None, None, None, None, None, None, status, reason,
            ])
            exceptions_rows.append([
                row_num, sid_disp or "(пусто)", per_norm or "(пусто)",
                doc_num or "(пусто)", charge_type, status, reason, action,
            ])
            log_rows.append([row_num, sid_disp or "(пусто)", per_norm or "(пусто)", rule_name, status, reason])

        # Правило 1: нет ID магазина, периода или потребления
        missing_fields: list[str] = []
        if not sid_norm:
            missing_fields.append("ID магазина")
        if not per_norm:
            missing_fields.append("периода")
        if cons_val is None:
            missing_fields.append("потребления")
        if missing_fields:
            reason = f"нет {', '.join(missing_fields)}"
            record_non_calc("Правило 1", "Требуется уточнение", reason, "Запросить недостающие реквизиты у поставщика/сотрудника", True)
            continue

        if sid_norm not in known_stores and sid_norm.isdigit() and numeric_to_store.get(sid_norm):
            sid_norm = numeric_to_store[sid_norm]

        # Правило 2: магазин не найден в справочнике
        if sid_norm not in known_stores:
            reason = f"магазин не найден ({sid_disp})"
            record_non_calc("Правило 2", "Требуется уточнение", reason, "Проверить привязку лицевого счёта или добавить ТТ в справочник", True)
            continue

        # Правило 3: дубль
        dup_key = (sid_norm, per_norm, doc_num.lower(), charge_type.lower())
        if dup_key in seen_docs:
            reason = f"дубль документа №{doc_num} за период {per_norm}"
            record_non_calc("Правило 3", "Исключение: дубль", reason, "Исключить повторную строку из согласования на оплату", False)
            continue
        seen_docs.add(dup_key)

        # Правило 4: перерасчёт
        if charge_type.lower() in ("перерасчёт", "перерасчет"):
            reason = f"тип начисления «{charge_type}» — с месячным нормативом не сравнивается"
            record_non_calc("Правило 4", "Исключение: перерасчёт", reason, "Проверить основание корректировки за прошлый период вручную", False)
            continue

        # Правило 5: неполный месяц
        if not is_full_calendar_month(per_norm, d_start, d_end):
            reason = f"неполный месяц ({d_start} — {d_end})"
            record_non_calc("Правило 5", "Исключение: неполный месяц", reason, "Согласовать по фактическим дням работы счётчика/магазина", False)
            continue

        # Правило 6: выбор действующей версии норматива (Действует с <= 1-го числа периода)
        period_first_day = dt.date.fromisoformat(f"{per_norm}-01") if re.match(r"^\d{4}-\d{2}$", per_norm) else None
        candidates = norms_by_key.get((sid_norm, per_norm), [])
        valid_norms: list[dict[str, Any]] = []
        for cand in candidates:
            eff_date = parse_date(cand.get("norm_effective_from"))
            if period_first_day is None or eff_date is None or eff_date <= period_first_day:
                valid_norms.append(cand)

        if not valid_norms:
            reason = f"нет норматива для {sid_disp} на период {per_norm}"
            record_non_calc("Правило 6", "Требуется уточнение", reason, "Передать ответственному специалисту для добавления норматива", True)
            continue

        valid_norms.sort(
            key=lambda x: (
                parse_date(x.get("norm_effective_from")) or dt.date.min,
                parse_float(x.get("norm_version")) or 0.0,
            )
        )
        active_norm = valid_norms[-1]

        # Правило 7: несовпадение единиц измерения
        norm_unit = str(active_norm.get("unit") or "кВт·ч").strip()
        if unit_raw and unit_raw.lower() not in compat_units:
            reason = f"несовпадение единиц: в начислении «{unit_raw}», в нормативе «{norm_unit}»"
            record_non_calc("Правило 7", "Требуется уточнение", reason, "Запросить корректный объём потребления в кВт·ч у поставщика", True)
            continue

        # Правило 8: расчёт отклонений (без НДС)
        norm_kwh = parse_float(active_norm.get("norm_consumption"))
        norm_rub = parse_float(active_norm.get("norm_amount"))
        norm_ver = active_norm.get("norm_version") if active_norm.get("norm_version") is not None else 1

        if norm_kwh is None or norm_kwh == 0:
            reason = f"некорректный норматив кВт·ч для {sid_disp} за {per_norm}"
            record_non_calc("Правило 6", "Требуется уточнение", reason, "Проверить значение норматива в справочнике", True)
            continue

        dev_kwh = round(cons_val - norm_kwh, 2)
        dev_kwh_pct = round((dev_kwh / norm_kwh) * 100.0, 2)

        if amount_val is not None and norm_rub is not None and norm_rub > 0:
            dev_rub: float | None = round(amount_val - norm_rub, 2)
            dev_rub_pct: float | None = round((dev_rub / norm_rub) * 100.0, 2)
        else:
            dev_rub = None
            dev_rub_pct = None

        exceeded_kwh = (dev_kwh / norm_kwh) > threshold
        exceeded_rub = (dev_rub is not None and norm_rub is not None and (dev_rub / norm_rub) > threshold)

        if exceeded_kwh or exceeded_rub:
            status = "Превышение"
            stats["exceeded"] += 1
            reason = (
                f"Превышение порога {int(threshold * 100)}%: факт {cons_val:.1f} кВт·ч vs норматив v{norm_ver} "
                f"{norm_kwh:.1f} кВт·ч ({dev_kwh_pct:+.2f}%)"
                + (
                    f"; сумма без НДС {amount_val:.2f} руб. vs норматив {norm_rub:.2f} руб. ({dev_rub_pct:+.2f}%)"
                    if dev_rub_pct is not None
                    else ""
                )
            )
            exceeded_details.append(f"- {sid_disp} ({per_norm}): {reason}")
        else:
            status = "В норме"
            stats["ok"] += 1
            reason = (
                f"В пределах порога {int(threshold * 100)}%: факт {cons_val:.1f} кВт·ч vs норматив v{norm_ver} "
                f"{norm_kwh:.1f} кВт·ч ({dev_kwh_pct:+.2f}%)"
                + (
                    f"; сумма без НДС {amount_val:.2f} руб. vs норматив {norm_rub:.2f} руб. ({dev_rub_pct:+.2f}%)"
                    if dev_rub_pct is not None
                    else ""
                )
            )

        deviations_rows.append([
            sid_disp, per_norm, cons_val, amount_val, norm_kwh, norm_rub, norm_ver,
            dev_kwh, dev_kwh_pct, dev_rub, dev_rub_pct, status, reason,
        ])
        log_rows.append([row_num, sid_disp, per_norm, "Правило 8", status, reason])

    out_wb = openpyxl.Workbook()
    ws_dev = out_wb.active
    ws_dev.title = "Отклонения"
    ws_exc = out_wb.create_sheet("Реестр исключений")
    ws_log = out_wb.create_sheet("Журнал решений")

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)

    for ws, headers, data_rows in (
        (ws_dev, DEVIATIONS_HEADERS, deviations_rows),
        (ws_exc, EXCEPTIONS_HEADERS, exceptions_rows),
        (ws_log, LOG_HEADERS, log_rows),
    ):
        ws.append(headers)
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font
        for r in data_rows:
            ws.append(r)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    out_wb.save(output_path)

    return {
        "stats": stats,
        "exceeded_details": exceeded_details,
        "output_path": str(output_path),
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Сверка начислений за электроэнергию с нормативами")
    parser.add_argument("--charges", required=True, type=Path)
    parser.add_argument("--norms", required=True, type=Path)
    parser.add_argument("--stores", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--config", required=False, type=Path, default=None)
    args = parser.parse_args()

    res = verify_bills(args.charges, args.norms, args.stores, args.output, args.config)
    st = res["stats"]
    print(f"Проверено строк: {st['total']}")
    print(f"В норме: {st['ok']} | Превышение: {st['exceeded']} | Исключения: {st['exceptions']} | Требуется уточнение: {st['clarify']}")
    if res["exceeded_details"]:
        print("\nВыявленные превышения:")
        for line in res["exceeded_details"]:
            print(line)


if __name__ == "__main__":
    main()
