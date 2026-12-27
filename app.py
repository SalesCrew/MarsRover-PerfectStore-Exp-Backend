from io import BytesIO
from typing import Any, Dict, List, Tuple
from collections import OrderedDict, defaultdict
import logging
import re
import sys
import time
import unicodedata

from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import Response
from pydantic import BaseModel, Field
import xlsxwriter


app = FastAPI(title="Perfectstore Export Backend", version="1.0.0")
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(name)s %(message)s",
    stream=sys.stdout,
)
logger = logging.getLogger("perfectstore-export")


@app.on_event("startup")
async def log_startup() -> None:
    logger.info("Perfectstore export backend started")


@app.middleware("http")
async def log_requests(request: Request, call_next):
    started = time.perf_counter()
    logger.info("request start method=%s path=%s", request.method, request.url.path)
    try:
        response = await call_next(request)
    except Exception:
        elapsed_ms = int((time.perf_counter() - started) * 1000)
        logger.exception("request failed method=%s path=%s elapsed_ms=%s", request.method, request.url.path, elapsed_ms)
        raise

    elapsed_ms = int((time.perf_counter() - started) * 1000)
    logger.info(
        "request end method=%s path=%s status=%s elapsed_ms=%s",
        request.method,
        request.url.path,
        response.status_code,
        elapsed_ms,
    )
    return response


class ExportPayload(BaseModel):
    generatedAt: str | None = None
    fragebogen: List[Dict[str, str]] = Field(default_factory=list)
    selectedChains: List[str] = Field(default_factory=list)
    selectedQuestionIds: List[str] = Field(default_factory=list)
    selectedQuestions: List[Dict[str, Any]] = Field(default_factory=list)
    selectedTargetFilter: str | None = None
    quarterCompression: Dict[str, Any] = Field(default_factory=dict)
    dateRange: Dict[str, Any] = Field(default_factory=dict)
    quarterBasis: str | None = None
    historicalAnalysis: bool = False
    rows: List[Dict[str, Any]] = Field(default_factory=list)


def unique_months(rows: List[Dict[str, Any]]) -> List[Tuple[str, str]]:
    month_map: "OrderedDict[str, str]" = OrderedDict()
    for row in sorted(rows, key=lambda item: str(item.get("monthKey", ""))):
        month_key = str(row.get("monthKey", "")).strip()
        if not month_key:
            continue
        month_label = str(row.get("monthLabel", "")).strip() or month_key
        if month_key not in month_map:
            month_map[month_key] = month_label
    return list(month_map.items())


def target_filter_label(value: Any) -> str:
    normalized = str(value or "all").strip().lower()
    if normalized == "distribution":
        return "Distributionsziel"
    if normalized == "quality":
        return "Qualitätsziel"
    return "Alle"


def is_quarter_compression_enabled(value: Any) -> bool:
    return isinstance(value, dict) and value.get("enabled") is True


def parse_year_month(month_key: str) -> Tuple[int, int] | None:
    parts = month_key.strip().split("-")
    if len(parts) != 2:
        return None
    if not (parts[0].isdigit() and parts[1].isdigit()):
        return None
    year = int(parts[0])
    month = int(parts[1])
    if month < 1 or month > 12:
        return None
    return year, month


def derive_quarter(month_key: str, month_label: str) -> Tuple[str, str]:
    parsed = parse_year_month(month_key)
    if parsed is not None:
        year, month = parsed
        quarter = ((month - 1) // 3) + 1
        return f"{year}-Q{quarter}", f"Q{quarter} {year}"

    fallback = month_label.strip()
    if "." in fallback:
        label_parts = fallback.split(".")
        if len(label_parts) == 2 and label_parts[0].isdigit() and label_parts[1].isdigit():
            month = int(label_parts[0])
            year = int(label_parts[1])
            if month >= 1 and month <= 12:
                quarter = ((month - 1) // 3) + 1
                return f"{year}-Q{quarter}", f"Q{quarter} {year}"

    fallback_key = month_key.strip() or fallback or "unknown-quarter"
    return fallback_key, fallback_key


def quarter_sort_key(quarter_key: str) -> Tuple[int, int, str]:
    cleaned = quarter_key.strip().replace(" ", "")
    if "-Q" in cleaned:
        parts = cleaned.split("-Q")
        if len(parts) == 2 and parts[0].isdigit() and parts[1].isdigit():
            return int(parts[0]), int(parts[1]), cleaned
    return 9999, 99, cleaned


def unique_quarters(rows: List[Dict[str, Any]]) -> List[Tuple[str, str]]:
    quarter_map: Dict[str, str] = {}
    for row in rows:
        quarter_key = str(row.get("quarterKey", "")).strip()
        quarter_label = str(row.get("quarterLabel", "")).strip()
        if not quarter_key:
            month_key = str(row.get("monthKey", "")).strip()
            month_label = str(row.get("monthLabel", "")).strip() or month_key
            quarter_key, quarter_label = derive_quarter(month_key, month_label)
        if quarter_key and quarter_key not in quarter_map:
            quarter_map[quarter_key] = quarter_label or quarter_key

    return sorted(quarter_map.items(), key=lambda item: quarter_sort_key(item[0]))


def week_sort_key(week_key: str) -> Tuple[int, int, str]:
    cleaned = week_key.strip().replace(" ", "")
    if "-W" in cleaned:
        parts = cleaned.split("-W")
        if len(parts) == 2 and parts[0].isdigit() and parts[1].isdigit():
            return int(parts[0]), int(parts[1]), cleaned
    return 9999, 99, cleaned


def unique_weeks(rows: List[Dict[str, Any]]) -> List[Tuple[str, str]]:
    week_map: Dict[str, str] = {}
    for row in rows:
        week_key = str(row.get("weekKey", "")).strip()
        if not week_key:
            continue
        week_label = str(row.get("weekLabel", "")).strip() or week_key
        if week_key not in week_map:
            week_map[week_key] = week_label
    return sorted(week_map.items(), key=lambda item: week_sort_key(item[0]))


def normalize_question_label(value: Any) -> str:
    normalized = unicodedata.normalize("NFKC", str(value or "")).casefold()
    return re.sub(r"[\W_]+", " ", normalized, flags=re.UNICODE).strip()


def question_analysis_parts(row: Dict[str, Any], historical_analysis: bool) -> Tuple[str, str]:
    source_id = str(row.get("questionId", "")).strip()
    source_label = str(row.get("questionLabel", "")).strip() or source_id
    if not historical_analysis:
        return source_id, source_label

    analysis_label = str(row.get("analysisQuestionLabel", "")).strip() or source_label
    analysis_key = str(row.get("analysisQuestionKey", "")).strip()
    if not analysis_key:
        normalized_label = normalize_question_label(analysis_label)
        analysis_key = f"yesno:{normalized_label}" if normalized_label else source_id
    return analysis_key, analysis_label


def row_quarter(row: Dict[str, Any]) -> Tuple[str, str]:
    quarter_key = str(row.get("quarterKey", "")).strip()
    quarter_label = str(row.get("quarterLabel", "")).strip()
    if not quarter_key:
        month_key = str(row.get("monthKey", "")).strip()
        quarter_key, quarter_label = derive_quarter(month_key, str(row.get("monthLabel", "")).strip() or month_key)
    return quarter_key, quarter_label or quarter_key


def new_counts() -> Dict[str, int]:
    return {"yes": 0, "total": 0}


def quarter_target_scores(rows: List[Dict[str, Any]], group_field: str) -> List[Dict[str, Any]]:
    """Distribution and quality scores per reporting quarter and group (GL or chain).

    An answer counts towards the distribution score when its question is a
    Distributionsziel and towards the quality score when it is a Qualitaetsziel.
    Questions without either target do not belong to any score.
    """
    quarter_labels: Dict[str, str] = {}
    scores: Dict[Tuple[str, str], Dict[str, Dict[str, int]]] = defaultdict(
        lambda: {"distribution": new_counts(), "quality": new_counts()}
    )
    for row in rows:
        quarter_key, quarter_label = row_quarter(row)
        quarter_labels.setdefault(quarter_key, quarter_label)
        group = str(row.get(group_field, "")).strip() or "Unbekannt"
        yes = 1 if bool(row.get("answerBoolean", False)) else 0
        for target, flag in (("distribution", "distributionsziel"), ("quality", "qualitaetsziel")):
            if bool(row.get(flag, False)):
                counts = scores[(quarter_key, group)][target]
                counts["total"] += 1
                counts["yes"] += yes

    ordered = sorted(scores.items(), key=lambda item: (quarter_sort_key(item[0][0]), item[0][1].casefold()))
    return [
        {"quarterKey": quarter_key, "quarterLabel": quarter_labels[quarter_key], "group": group, **counts}
        for (quarter_key, group), counts in ordered
    ]


def quarter_item_scores(
    rows: List[Dict[str, Any]],
    item_of: Any,
    item_order: List[str],
) -> List[Dict[str, Any]]:
    """Score per reporting quarter and item, with the target the item counts towards."""
    quarter_labels: Dict[str, str] = {}
    item_labels: Dict[str, str] = {}
    scores: Dict[Tuple[str, str], Dict[str, Any]] = {}
    for row in rows:
        quarter_key, quarter_label = row_quarter(row)
        quarter_labels.setdefault(quarter_key, quarter_label)
        item_key, item_label = item_of(row)
        item_labels.setdefault(item_key, item_label)
        entry = scores.setdefault(
            (quarter_key, item_key),
            {"yes": 0, "total": 0, "distribution": False, "quality": False},
        )
        entry["total"] += 1
        entry["yes"] += 1 if bool(row.get("answerBoolean", False)) else 0
        entry["distribution"] = entry["distribution"] or bool(row.get("distributionsziel", False))
        entry["quality"] = entry["quality"] or bool(row.get("qualitaetsziel", False))

    position = {key: index for index, key in enumerate(item_order)}
    ordered = sorted(
        scores.items(),
        key=lambda item: (
            quarter_sort_key(item[0][0]),
            position.get(item[0][1], len(position)),
            item_labels[item[0][1]].casefold(),
        ),
    )
    result = []
    for (quarter_key, item_key), entry in ordered:
        targets = [label for flag, label in (("distribution", "Distribution"), ("quality", "Qualität")) if entry[flag]]
        result.append({
            "quarterKey": quarter_key,
            "quarterLabel": quarter_labels[quarter_key],
            "item": item_labels[item_key],
            "target": " + ".join(targets) or "Ohne Ziel",
            "yes": entry["yes"],
            "total": entry["total"],
        })
    return result


def score_cells(counts: Dict[str, int]) -> List[Any]:
    """Ja, Gesamt and share; empty when the quarter has no answers for this score."""
    total = counts.get("total", 0)
    if total <= 0:
        return [None, None, None]
    yes = counts.get("yes", 0)
    return [yes, total, yes / total]


def build_workbook_bytes(payload: Dict[str, Any]) -> bytes:
    output = BytesIO()
    rows: List[Dict[str, Any]] = payload.get("rows", []) or []
    selected_questions: List[Dict[str, Any]] = payload.get("selectedQuestions", []) or []
    fragebogen_list: List[Dict[str, str]] = payload.get("fragebogen", []) or []
    selected_chains: List[str] = payload.get("selectedChains", []) or []
    selected_target_filter = target_filter_label(payload.get("selectedTargetFilter"))
    quarter_compression_enabled = is_quarter_compression_enabled(payload.get("quarterCompression"))
    historical_analysis = payload.get("historicalAnalysis") is True

    question_label_by_id: Dict[str, str] = {
        str(q.get("id", "")): str(q.get("label", "") or q.get("id", ""))
        for q in selected_questions
        if q.get("id")
    }
    question_order: List[str] = [str(q.get("id", "")) for q in selected_questions if q.get("id")]

    for row in rows:
        qid, qlabel = question_analysis_parts(row, historical_analysis)
        if qid and qid not in question_label_by_id:
            question_label_by_id[qid] = qlabel or qid
            question_order.append(qid)

    def canonical_question_label(row: Dict[str, Any]) -> str:
        question_key, fallback_label = question_analysis_parts(row, historical_analysis)
        return question_label_by_id.get(question_key, fallback_label)

    workbook = xlsxwriter.Workbook(output, {"in_memory": True})

    fmt_header = workbook.add_format({"bold": True, "bg_color": "#D9E1F2", "border": 1})
    fmt_percent = workbook.add_format({"num_format": "0.00%"})
    fmt_note = workbook.add_format({"font_color": "#4B5563"})
    fmt_title = workbook.add_format({"bold": True, "font_size": 14})
    fmt_label = workbook.add_format({"bold": True})

    raw_sheet = workbook.add_worksheet("RawData")
    raw_headers = [
        "MonthKey",
        "Monat",
        "QuarterKey",
        "Quartal",
        "Fragebogen",
        "FrageId",
        "Frage",
        "JaFlag",
        "Antwort",
        "Kunde",
        "Interne Markt ID",
        "Handelskette",
        "AD-Mitarbeiter",
        "ResponseId",
        "Distributionsziel",
        "Qualitätsziel",
        "ZielMatch",
        "WeekKey",
        "KW",
        "Datum",
        "Originaldatum",
        "Datum angepasst",
    ]
    if historical_analysis:
        raw_headers.append("Historische Frage")
    raw_sheet.write_row(0, 0, raw_headers, fmt_header)

    raw_rows = sorted(
        rows,
        key=lambda item: (
            str(item.get("dateKey", "")),
            str(item.get("monthKey", "")),
            str(item.get("chain", "")),
            canonical_question_label(item),
            str(item.get("marketName", "")),
            str(item.get("marketInternalId", "")),
        ),
    )

    for row in raw_rows:
        month_key = str(row.get("monthKey", "")).strip()
        month_label = str(row.get("monthLabel", "")).strip() or month_key
        quarter_key = str(row.get("quarterKey", "")).strip()
        quarter_label = str(row.get("quarterLabel", "")).strip()
        if not quarter_key:
            quarter_key, quarter_label = derive_quarter(month_key, month_label)
        row["quarterKey"] = quarter_key
        row["quarterLabel"] = quarter_label or quarter_key

    for idx, row in enumerate(raw_rows, start=1):
        raw_values = [
            str(row.get("monthKey", "")),
            str(row.get("monthLabel", "")),
            str(row.get("quarterKey", "")),
            str(row.get("quarterLabel", "")),
            str(row.get("fragebogenName", "")),
            str(row.get("questionId", "")),
            str(row.get("questionLabel", "")),
            1 if bool(row.get("answerBoolean", False)) else 0,
            "Ja" if bool(row.get("answerBoolean", False)) else "Nein",
            str(row.get("marketName", "")),
            str(row.get("marketInternalId", "")),
            str(row.get("chain", "")),
            str(row.get("glName", "")),
            str(row.get("responseId", "")),
            1 if bool(row.get("distributionsziel", False)) else 0,
            1 if bool(row.get("qualitaetsziel", False)) else 0,
            "",
            str(row.get("weekKey", "")),
            str(row.get("weekLabel", "")),
            str(row.get("dateLabel", "")) or str(row.get("dateKey", "")),
            str(row.get("originalDateLabel", "")) or str(row.get("originalDateKey", "")),
            1 if bool(row.get("dateWasCompressed", False)) else 0,
        ]
        if historical_analysis:
            raw_values.append(canonical_question_label(row))

        raw_sheet.write_row(
            idx,
            0,
            raw_values,
        )
        excel_row = idx + 1
        raw_sheet.write_formula(
            idx,
            16,
            (
                f'=IF(Chart!$B$6="Alle",1,'
                f'IF(Chart!$B$6="Distributionsziel",O{excel_row},'
                f'IF(Chart!$B$6="Qualitätsziel",P{excel_row},0)))'
            ),
        )

    if raw_rows:
        raw_sheet.add_table(
            0,
            0,
            len(raw_rows),
            len(raw_headers) - 1,
            {
                "name": "RawTable",
                "style": "Table Style Medium 2",
                "columns": [{"header": header} for header in raw_headers],
            },
        )
    else:
        raw_sheet.write(1, 0, "Keine Daten fuer die ausgewaehlte Kombination gefunden.", fmt_note)

    raw_sheet.freeze_panes(1, 0)
    raw_sheet.set_column(0, 0, 12)
    raw_sheet.set_column(1, 1, 11)
    raw_sheet.set_column(2, 2, 12)
    raw_sheet.set_column(3, 3, 11)
    raw_sheet.set_column(4, 4, 28)
    raw_sheet.set_column(5, 5, 36)
    raw_sheet.set_column(6, 6, 45)
    raw_sheet.set_column(7, 8, 10)
    raw_sheet.set_column(9, 9, 28)
    raw_sheet.set_column(10, 10, 18)
    raw_sheet.set_column(11, 11, 20)
    raw_sheet.set_column(12, 12, 24)
    raw_sheet.set_column(13, 13, 40)
    raw_sheet.set_column(14, 18, 18)
    raw_sheet.set_column(19, 21, 16)
    if historical_analysis:
        raw_sheet.set_column(22, 22, 45)

    months = unique_months(raw_rows)
    quarters = unique_quarters(raw_rows)
    weeks = unique_weeks(raw_rows)
    month_key_to_label = {key: label for key, label in months}
    period_label_header = "Datum" if quarter_compression_enabled else "Monat"
    period_key_field = "dateKey" if quarter_compression_enabled else "monthKey"
    period_label_field = "dateLabel" if quarter_compression_enabled else "monthLabel"
    periods: List[Tuple[str, str]] = []
    period_label_by_key: Dict[str, str] = {}

    for row in raw_rows:
        period_key = str(row.get(period_key_field, "")).strip()
        if not period_key:
            period_key = str(row.get("monthKey", "")).strip()
        if not period_key:
            continue
        period_label = str(row.get(period_label_field, "")).strip()
        if not period_label:
            period_label = month_key_to_label.get(period_key, period_key)
        if period_key not in period_label_by_key:
            period_label_by_key[period_key] = period_label
            periods.append((period_key, period_label))

    item_month_agg: Dict[Tuple[str, str], Dict[str, int]] = defaultdict(lambda: {"yes": 0, "total": 0})
    customer_agg: Dict[Tuple[str, str, str, str], Dict[str, int]] = defaultdict(lambda: {"yes": 0, "total": 0})
    ad_agg: Dict[Tuple[str, str], Dict[str, int]] = defaultdict(lambda: {"yes": 0, "total": 0})

    for row in raw_rows:
        month_key = str(row.get(period_key_field, "")).strip() or str(row.get("monthKey", ""))
        qid, _ = question_analysis_parts(row, historical_analysis)
        chain = str(row.get("chain", ""))
        market_name = str(row.get("marketName", ""))
        market_internal_id = str(row.get("marketInternalId", ""))
        gl_name = str(row.get("glName", ""))
        yes_flag = 1 if bool(row.get("answerBoolean", False)) else 0

        item_key = (month_key, qid)
        item_month_agg[item_key]["total"] += 1
        item_month_agg[item_key]["yes"] += yes_flag

        customer_key = (month_key, chain, market_internal_id, market_name)
        customer_agg[customer_key]["total"] += 1
        customer_agg[customer_key]["yes"] += yes_flag

        ad_key = (month_key, gl_name)
        ad_agg[ad_key]["total"] += 1
        ad_agg[ad_key]["yes"] += yes_flag

    item_sheet = workbook.add_worksheet("ItemDistribution_Monthly")
    item_headers = [period_label_header] + [question_label_by_id.get(qid, qid) for qid in question_order] + ["Alle Items"]
    item_sheet.write_row(0, 0, item_headers, fmt_header)

    for row_index, (period_key, period_label) in enumerate(periods, start=1):
        values: List[Any] = [period_label]
        total_yes = 0
        total_count = 0
        for qid in question_order:
            agg = item_month_agg.get((period_key, qid), {"yes": 0, "total": 0})
            yes = agg["yes"]
            total = agg["total"]
            total_yes += yes
            total_count += total
            values.append((yes / total) if total > 0 else 0)
        values.append((total_yes / total_count) if total_count > 0 else 0)
        item_sheet.write_row(row_index, 0, values)

    item_sheet.set_column(0, 0, 12)
    item_sheet.set_column(1, max(1, len(item_headers) - 1), 24, fmt_percent)

    customer_sheet = workbook.add_worksheet("CustomerDistribution_Monthly")
    customer_sheet.write_row(0, 0, [period_label_header, "Handelskette", "Interne Markt ID", "Kunde", "Ja", "Gesamt", "Distribution"], fmt_header)
    for row_index, (key, agg) in enumerate(sorted(customer_agg.items()), start=1):
        period_key, chain, market_internal_id, market_name = key
        total = agg["total"]
        yes = agg["yes"]
        customer_sheet.write_row(
            row_index,
            0,
            [period_label_by_key.get(period_key, period_key), chain, market_internal_id, market_name, yes, total, (yes / total) if total > 0 else 0],
        )
    customer_sheet.set_column(0, 1, 22)
    customer_sheet.set_column(2, 2, 18)
    customer_sheet.set_column(3, 3, 28)
    customer_sheet.set_column(4, 5, 10)
    customer_sheet.set_column(6, 6, 14, fmt_percent)

    ad_sheet = workbook.add_worksheet("ADDistribution_Monthly")
    ad_sheet.write_row(0, 0, [period_label_header, "AD-Mitarbeiter", "Ja", "Gesamt", "Distribution"], fmt_header)
    for row_index, (key, agg) in enumerate(sorted(ad_agg.items()), start=1):
        period_key, gl_name = key
        total = agg["total"]
        yes = agg["yes"]
        ad_sheet.write_row(
            row_index,
            0,
            [period_label_by_key.get(period_key, period_key), gl_name, yes, total, (yes / total) if total > 0 else 0],
        )
    ad_sheet.set_column(0, 1, 22)
    ad_sheet.set_column(2, 3, 10)
    ad_sheet.set_column(4, 4, 14, fmt_percent)

    # Quarterly scores: Distribution and quality separately, per GL, per chain and per item.
    def write_score_table(sheet: Any, table_name: str, headers: List[str], percent_columns: List[int], values: List[List[Any]]) -> None:
        if not values:
            sheet.write_row(0, 0, headers, fmt_header)
            sheet.write(1, 0, "Keine Distributions- oder Qualitätsziel-Fragen in dieser Auswahl.", fmt_note)
            return
        sheet.add_table(
            0,
            0,
            len(values),
            len(headers) - 1,
            {
                "name": table_name,
                "style": "Table Style Medium 2",
                "columns": [
                    {"header": header, **({"format": fmt_percent} if index in percent_columns else {})}
                    for index, header in enumerate(headers)
                ],
            },
        )
        for row_index, row_values in enumerate(values, start=1):
            for column_index, value in enumerate(row_values):
                if value is not None:
                    sheet.write(row_index, column_index, value, fmt_percent if column_index in percent_columns else None)
        sheet.freeze_panes(1, 0)

    target_headers = ["Distri Ja", "Distri Gesamt", "Distri-Score", "Qualität Ja", "Qualität Gesamt", "Qualitäts-Score"]
    for sheet_name, table_name, group_header, group_field in (
        ("Scores_GL_Quartal", "ScoresGL", "GL", "glName"),
        ("Scores_Kette_Quartal", "ScoresKette", "Handelskette", "chain"),
    ):
        sheet = workbook.add_worksheet(sheet_name)
        write_score_table(
            sheet,
            table_name,
            ["Quartal", group_header] + target_headers,
            [4, 7],
            [
                [score["quarterLabel"], score["group"]] + score_cells(score["distribution"]) + score_cells(score["quality"])
                for score in quarter_target_scores(raw_rows, group_field)
            ],
        )
        sheet.set_column(0, 0, 12)
        sheet.set_column(1, 1, 26)
        sheet.set_column(2, 3, 13)
        sheet.set_column(4, 4, 14)
        sheet.set_column(5, 6, 15)
        sheet.set_column(7, 7, 16)

    item_score_sheet = workbook.add_worksheet("Scores_Item_Quartal")
    write_score_table(
        item_score_sheet,
        "ScoresItem",
        ["Quartal", "Item", "Ziel", "Ja", "Gesamt", "Score"],
        [5],
        [
            [score["quarterLabel"], score["item"], score["target"]] + score_cells(score)
            for score in quarter_item_scores(
                raw_rows,
                lambda row: (question_analysis_parts(row, historical_analysis)[0], canonical_question_label(row)),
                question_order,
            )
        ],
    )
    item_score_sheet.set_column(0, 0, 12)
    item_score_sheet.set_column(1, 1, 60)
    item_score_sheet.set_column(2, 2, 24)
    item_score_sheet.set_column(3, 4, 10)
    item_score_sheet.set_column(5, 5, 12)

    chains_from_rows = sorted({str(r.get("chain", "")).strip() for r in raw_rows if str(r.get("chain", "")).strip()})
    questions_from_rows = [question_label_by_id.get(qid, qid) for qid in question_order]
    gl_from_rows = sorted({str(r.get("glName", "")).strip() for r in raw_rows if str(r.get("glName", "")).strip()})

    list_sheet = workbook.add_worksheet("Lists")
    list_sheet.hide()
    chain_options = ["Alle"] + chains_from_rows
    question_options = ["Alle"] + questions_from_rows
    gl_options = ["Alle"] + gl_from_rows
    timeframe_options = ["Quartal", "Monat", "KW"]
    target_options = ["Alle", "Distributionsziel", "Qualitätsziel"]
    for idx, value in enumerate(chain_options):
        list_sheet.write(idx, 0, value)
    for idx, value in enumerate(question_options):
        list_sheet.write(idx, 1, value)
    for idx, value in enumerate(gl_options):
        list_sheet.write(idx, 2, value)
    for idx, value in enumerate(timeframe_options):
        list_sheet.write(idx, 3, value)
    for idx, value in enumerate(target_options):
        list_sheet.write(idx, 4, value)

    date_range = payload.get("dateRange") or {}
    has_date_filter = bool(date_range.get("startDate") or date_range.get("endDate"))
    default_timeframe = (
        "KW" if has_date_filter and len(quarters) == 1 and weeks
        and not quarter_compression_enabled else "Quartal"
    )
    dashboard = workbook.add_worksheet("Chart")
    dashboard.set_column(0, 0, 24)
    dashboard.set_column(1, 1, 32)
    dashboard.write("A1", "Fragebogen Distribution (Ja/Nein)", fmt_title)
    dashboard.write("A2", "Frageboegen: " + ", ".join([str(fb.get("name", "")) for fb in fragebogen_list if fb.get("name")]))
    dashboard.write("A3", "Handelskette Filter:", fmt_label)
    dashboard.write("A4", "Frage Filter:", fmt_label)
    dashboard.write("A5", "GL Filter:", fmt_label)
    dashboard.write("A6", "Ziel Filter:", fmt_label)
    dashboard.write("A7", "Zeitraum:", fmt_label)
    dashboard.write("B3", "Alle")
    dashboard.write("B4", "Alle")
    dashboard.write("B5", "Alle")
    dashboard.write("B6", selected_target_filter)
    dashboard.write("B7", default_timeframe)
    dashboard.data_validation("B3", {"validate": "list", "source": f"=Lists!$A$1:$A${len(chain_options)}"})
    dashboard.data_validation("B4", {"validate": "list", "source": f"=Lists!$B$1:$B${len(question_options)}"})
    dashboard.data_validation("B5", {"validate": "list", "source": f"=Lists!$C$1:$C${len(gl_options)}"})
    dashboard.data_validation("B6", {"validate": "list", "source": f"=Lists!$E$1:$E${len(target_options)}"})
    dashboard.data_validation("B7", {"validate": "list", "source": f"=Lists!$D$1:$D${len(timeframe_options)}"})
    dashboard.write("A8", "Tipp: Die Filter in B3/B4/B5/B6 und Zeitraum in B7 steuern die Linie.", fmt_note)
    dashboard.write("A9", "RawData enthaelt zusaetzlich native Tabellenfilter pro Spalte.", fmt_note)
    if selected_chains:
        dashboard.write("A10", "Vorfilter Chains aus App: " + ", ".join(selected_chains), fmt_note)
    def date_label(value: Any) -> str:
        parts = str(value or "").split("-")
        return ".".join(reversed(parts)) if len(parts) == 3 else ""
    if date_range.get("startDate") or date_range.get("endDate"):
        start_label = date_label(date_range.get("startDate")) or "Beginn"
        end_label = date_label(date_range.get("endDate")) or "Ende"
        dashboard.write("A11", f"Antwortdatum: {start_label} bis {end_label} (inklusive, Europe/Vienna)", fmt_note)
    if payload.get("quarterBasis") == "questionnaire" and not quarter_compression_enabled:
        dashboard.write("A12", "Quartale: Perfect-Store-Fragebogen. Monat/KW: tatsächliches Antwortdatum.", fmt_note)
    dashboard.write(
        "A13",
        "Distri- und Qualitäts-Score pro Quartal: Blätter Scores_GL_Quartal, Scores_Kette_Quartal, Scores_Item_Quartal.",
        fmt_note,
    )

    chart_data = workbook.add_worksheet("ChartData")
    chart_data.write_row(0, 0, ["QuarterKey", "Quartal", "Ja", "Gesamt", "Distribution"], fmt_header)
    chart_data.write_row(0, 6, ["WeekKey", "KW", "Ja", "Gesamt", "Distribution"], fmt_header)
    chart_data.write_row(0, 12, ["Zeitraum", "Distribution"], fmt_header)
    chart_data.write_row(0, 15, ["MonthKey", "Monat", "Ja", "Gesamt", "Distribution"], fmt_header)

    question_filter_column = "$W:$W" if historical_analysis else "$G:$G"
    for row_index, (quarter_key, quarter_label) in enumerate(quarters, start=1):
        excel_row = row_index + 1
        chart_data.write(row_index, 0, quarter_key)
        chart_data.write(row_index, 1, quarter_label)
        chart_data.write_formula(
            row_index,
            2,
            (
                f'=SUMIFS(RawData!$H:$H,RawData!$C:$C,$A{excel_row},'
                f'RawData!$L:$L,IF(Chart!$B$3="Alle","*",Chart!$B$3),'
                f'RawData!{question_filter_column},IF(Chart!$B$4="Alle","*",Chart!$B$4),'
                f'RawData!$M:$M,IF(Chart!$B$5="Alle","*",Chart!$B$5),'
                f'RawData!$Q:$Q,1)'
            ),
        )
        chart_data.write_formula(
            row_index,
            3,
            (
                f'=COUNTIFS(RawData!$C:$C,$A{excel_row},'
                f'RawData!$L:$L,IF(Chart!$B$3="Alle","*",Chart!$B$3),'
                f'RawData!{question_filter_column},IF(Chart!$B$4="Alle","*",Chart!$B$4),'
                f'RawData!$M:$M,IF(Chart!$B$5="Alle","*",Chart!$B$5),'
                f'RawData!$Q:$Q,1)'
            ),
        )
        chart_data.write_formula(row_index, 4, f'=IF(D{excel_row}=0,0,C{excel_row}/D{excel_row})', fmt_percent)

    for row_index, (week_key, week_label) in enumerate(weeks, start=1):
        excel_row = row_index + 1
        chart_data.write(row_index, 6, week_key)
        chart_data.write(row_index, 7, week_label)
        chart_data.write_formula(
            row_index,
            8,
            (
                f'=SUMIFS(RawData!$H:$H,RawData!$R:$R,$G{excel_row},'
                f'RawData!$L:$L,IF(Chart!$B$3="Alle","*",Chart!$B$3),'
                f'RawData!{question_filter_column},IF(Chart!$B$4="Alle","*",Chart!$B$4),'
                f'RawData!$M:$M,IF(Chart!$B$5="Alle","*",Chart!$B$5),'
                f'RawData!$Q:$Q,1)'
            ),
        )
        chart_data.write_formula(
            row_index,
            9,
            (
                f'=COUNTIFS(RawData!$R:$R,$G{excel_row},'
                f'RawData!$L:$L,IF(Chart!$B$3="Alle","*",Chart!$B$3),'
                f'RawData!{question_filter_column},IF(Chart!$B$4="Alle","*",Chart!$B$4),'
                f'RawData!$M:$M,IF(Chart!$B$5="Alle","*",Chart!$B$5),'
                f'RawData!$Q:$Q,1)'
            ),
        )
        chart_data.write_formula(row_index, 10, f'=IF(J{excel_row}=0,0,I{excel_row}/J{excel_row})', fmt_percent)

    for row_index, (month_key, month_label) in enumerate(months, start=1):
        excel_row = row_index + 1
        chart_data.write(row_index, 15, month_key)
        chart_data.write(row_index, 16, month_label)
        chart_data.write_formula(
            row_index,
            17,
            (
                f'=SUMIFS(RawData!$H:$H,RawData!$A:$A,$P{excel_row},'
                f'RawData!$L:$L,IF(Chart!$B$3="Alle","*",Chart!$B$3),'
                f'RawData!{question_filter_column},IF(Chart!$B$4="Alle","*",Chart!$B$4),'
                f'RawData!$M:$M,IF(Chart!$B$5="Alle","*",Chart!$B$5),'
                f'RawData!$Q:$Q,1)'
            ),
        )
        chart_data.write_formula(
            row_index,
            18,
            (
                f'=COUNTIFS(RawData!$A:$A,$P{excel_row},'
                f'RawData!$L:$L,IF(Chart!$B$3="Alle","*",Chart!$B$3),'
                f'RawData!{question_filter_column},IF(Chart!$B$4="Alle","*",Chart!$B$4),'
                f'RawData!$M:$M,IF(Chart!$B$5="Alle","*",Chart!$B$5),'
                f'RawData!$Q:$Q,1)'
            ),
        )
        chart_data.write_formula(row_index, 19, f'=IF(S{excel_row}=0,0,R{excel_row}/S{excel_row})', fmt_percent)

    quarter_last_row = max(len(quarters) + 1, 2)
    week_last_row = max(len(weeks) + 1, 2)
    month_last_row = max(len(months) + 1, 2)
    max_periods = max(len(quarters), len(weeks), len(months))

    for row_index in range(1, max_periods + 1):
        excel_row = row_index + 1
        category_formula = (
            f'=IF(Chart!$B$7="KW",'
            f'IF(ROW()-1<=COUNTA($G$2:$G${week_last_row}),INDEX($H$2:$H${week_last_row},ROW()-1),""),'
            f'IF(Chart!$B$7="Monat",'
            f'IF(ROW()-1<=COUNTA($P$2:$P${month_last_row}),INDEX($Q$2:$Q${month_last_row},ROW()-1),""),'
            f'IF(ROW()-1<=COUNTA($A$2:$A${quarter_last_row}),INDEX($B$2:$B${quarter_last_row},ROW()-1),"")))'
        )
        value_formula = (
            f'=IF(Chart!$B$7="KW",'
            f'IF(ROW()-1<=COUNTA($G$2:$G${week_last_row}),INDEX($K$2:$K${week_last_row},ROW()-1),NA()),'
            f'IF(Chart!$B$7="Monat",'
            f'IF(ROW()-1<=COUNTA($P$2:$P${month_last_row}),INDEX($T$2:$T${month_last_row},ROW()-1),NA()),'
            f'IF(ROW()-1<=COUNTA($A$2:$A${quarter_last_row}),INDEX($E$2:$E${quarter_last_row},ROW()-1),NA())))'
        )

        chart_data.write_formula(
            row_index,
            12,
            category_formula,
        )
        chart_data.write_formula(
            row_index,
            13,
            value_formula,
            fmt_percent,
        )

    chart_data.set_column(0, 1, 12)
    chart_data.set_column(2, 3, 10)
    chart_data.set_column(4, 4, 14, fmt_percent)
    chart_data.set_column(6, 7, 12)
    chart_data.set_column(8, 9, 10)
    chart_data.set_column(10, 10, 14, fmt_percent)
    chart_data.set_column(12, 12, 14)
    chart_data.set_column(13, 13, 14, fmt_percent)
    chart_data.set_column(15, 16, 12)
    chart_data.set_column(17, 18, 10)
    chart_data.set_column(19, 19, 14, fmt_percent)

    if max_periods > 0:
        line_chart = workbook.add_chart({"type": "line"})
        line_chart.add_series(
            {
                "name": "Distribution",
                "categories": f"=ChartData!$M$2:$M${max_periods + 1}",
                "values": f"=ChartData!$N$2:$N${max_periods + 1}",
                "line": {"color": "#2563EB", "width": 2.0},
                "marker": {"type": "circle", "size": 6},
            }
        )
        line_chart.set_title({"name": "Distribution pro Zeitraum"})
        line_chart.set_x_axis({"name": "Zeitraum"})
        line_chart.set_y_axis({
            "name": "Distribution", "num_format": "0.0%",
            "min": 0, "max": 1, "major_unit": 0.1,
        })
        line_chart.set_legend({"none": True})
        dashboard.insert_chart("A14", line_chart, {"x_scale": 1.5, "y_scale": 1.4})

    workbook.close()
    output.seek(0)
    return output.getvalue()


@app.get("/")
def root() -> Dict[str, str]:
    return {"status": "ok", "service": "Perfectstore export backend"}


@app.get("/health")
def health() -> Dict[str, str]:
    return {"status": "ok"}


@app.post("/distribution-export.xlsx")
def create_distribution_export(payload: ExportPayload) -> Response:
    try:
        logger.info(
            "distribution export requested rows=%s fragebogen=%s questions=%s chains=%s",
            len(payload.rows),
            len(payload.fragebogen),
            len(payload.selectedQuestions),
            len(payload.selectedChains),
        )
        workbook_bytes = build_workbook_bytes(payload.model_dump())
        logger.info("distribution export generated bytes=%s", len(workbook_bytes))
        return Response(
            content=workbook_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": "attachment; filename=fragebogen_distribution.xlsx"},
        )
    except Exception as exc:
        raise HTTPException(status_code=500, detail=f"Failed to generate distribution export: {exc}") from exc
