from __future__ import annotations

import json
from pathlib import Path

from openpyxl import Workbook, load_workbook


ROOT = Path(__file__).resolve().parent.parent
EXCEL_PATH = ROOT / "content.xlsx"
DATA_PATH = ROOT / "data" / "content.js"
LANGS = ("zh", "en", "de")

PROFILE_ROWS = [
    ("name", "徐天蓝", "Tina", "Tina"),
    ("headline", "你好，很高兴认识你", "Hello, nice to meet you", "Hallo, schoen dich kennenzulernen"),
    (
        "summary",
        "这里可以写你的个人简介，比如研究方向、职业目标、擅长领域和个人特点。",
        "Write a short bio here, such as your focus areas, goals, strengths, and personality.",
        "Hier kannst du dich kurz vorstellen, zum Beispiel mit deinen Schwerpunkten, Zielen und Staerken.",
    ),
    ("location", "中国，上海", "Shanghai, China", "Shanghai, China"),
    ("email", "hello@example.com", "hello@example.com", "hello@example.com"),
    ("photo", "assets/profile-placeholder.svg", "assets/profile-placeholder.svg", "assets/profile-placeholder.svg"),
]

UI_TEXT_ROWS = [
    ("siteTitle", "自我介绍", "Personal Profile", "Persoenliches Profil"),
    ("langZh", "中文", "Chinese", "Chinesisch"),
    ("langEn", "English", "English", "Englisch"),
    ("langDe", "Deutsch", "German", "Deutsch"),
    ("emailLabel", "邮箱", "Email", "E-Mail"),
    ("locationLabel", "所在地", "Location", "Ort"),
    ("educationTitle", "教育经历", "Education", "Ausbildung"),
    ("hobbiesTitle", "爱好", "Hobbies", "Hobbys"),
    ("aboutTitle", "关于我", "About Me", "Ueber mich"),
    (
        "statusBanner",
        "当前是备用预览数据。若你在 VSCode 中看到内容异常，建议用浏览器直接打开 index.html，或在项目目录运行 python3 -m http.server 8000 后访问 http://127.0.0.1:8000。",
        "You are viewing fallback preview data. If VSCode preview does not load correctly, open index.html in a browser or run python3 -m http.server 8000 and visit http://127.0.0.1:8000.",
        "Du siehst gerade Ersatzdaten. Wenn die VSCode-Vorschau nicht korrekt laedt, oeffne index.html direkt im Browser oder starte python3 -m http.server 8000 und rufe http://127.0.0.1:8000 auf.",
    ),
]

EDUCATION_ROWS = [
    (
        1,
        "2020 - 2024",
        "2020 - 2024",
        "2020 - 2024",
        "某某大学",
        "Example University",
        "Beispieluniversitaet",
        "计算机科学与技术 本科",
        "B.Sc. in Computer Science",
        "Bachelor in Informatik",
        "主修前端开发、数据结构与人工智能基础。",
        "Focused on front-end development, data structures, and AI fundamentals.",
        "Schwerpunkte waren Frontend-Entwicklung, Datenstrukturen und Grundlagen der KI.",
    ),
    (
        2,
        "2024 - 2026",
        "2024 - 2026",
        "2024 - 2026",
        "某某大学",
        "Example University",
        "Beispieluniversitaet",
        "软件工程 硕士",
        "M.Sc. in Software Engineering",
        "Master in Software Engineering",
        "研究方向包括人机交互、产品设计和智能应用开发。",
        "Focused on HCI, product design, and intelligent application development.",
        "Schwerpunkte sind Mensch-Computer-Interaktion, Produktdesign und intelligente Anwendungen.",
    ),
]

HOBBY_ROWS = [
    (1, "摄影", "Photography", "Fotografie"),
    (2, "旅行", "Travel", "Reisen"),
    (3, "音乐", "Music", "Musik"),
]

ABOUT_ROWS = [
    (
        1,
        "个人特点",
        "Strengths",
        "Staerken",
        "做事细致，重视体验，喜欢把内容组织得清晰易读。",
        "Detail-oriented, user-focused, and strong at organizing information clearly.",
        "Ich arbeite strukturiert, achte auf Nutzererlebnisse und bereite Inhalte klar auf.",
    ),
    (
        2,
        "兴趣方向",
        "Interests",
        "Interessen",
        "关注网页设计、交互体验、效率工具和内容表达。",
        "Interested in web design, interaction, productivity tools, and storytelling.",
        "Ich interessiere mich fuer Webdesign, Interaktion, Produktivitaetstools und Storytelling.",
    ),
    (
        3,
        "未来目标",
        "Future Goal",
        "Zukunftsziel",
        "希望持续提升设计与开发的结合能力，做出更有温度的数字产品。",
        "Aiming to combine design and engineering to build thoughtful digital products.",
        "Ich moechte Design und Entwicklung weiter verbinden und digitale Produkte mit mehr Menschlichkeit gestalten.",
    ),
]


def get_or_create_sheet(workbook, title: str):
    if title in workbook.sheetnames:
        return workbook[title]
    return workbook.create_sheet(title)


def ensure_columns(sheet, header: list[str]) -> None:
    for col_index, value in enumerate(header, start=1):
        sheet.cell(row=1, column=col_index, value=value)


def upsert_key_value_sheet(sheet, header: list[str], rows: list[tuple]) -> None:
    existing = {}
    if sheet.max_row >= 2:
        for row_index, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
            key = row[0]
            if key:
                existing[key] = row_index

    ensure_columns(sheet, header)
    next_row = max(sheet.max_row + 1, 2)
    for values in rows:
        key = values[0]
        row_index = existing.get(key, next_row)
        for col_index, value in enumerate(values, start=1):
            current_value = sheet.cell(row=row_index, column=col_index).value
            if row_index in existing.values():
                if col_index == 1:
                    sheet.cell(row=row_index, column=col_index, value=value)
                elif current_value in (None, ""):
                    sheet.cell(row=row_index, column=col_index, value=value)
            else:
                sheet.cell(row=row_index, column=col_index, value=value)
        if key not in existing:
            existing[key] = row_index
            next_row += 1


def ensure_table_sheet(sheet, header: list[str], rows: list[tuple]) -> None:
    ensure_columns(sheet, header)
    if sheet.max_row >= 2:
        return
    for row_index, row in enumerate(rows, start=2):
        for col_index, value in enumerate(row, start=1):
            sheet.cell(row=row_index, column=col_index, value=value)


def migrate_highlights_to_hobbies(workbook, hobbies_sheet) -> None:
    if "highlights" not in workbook.sheetnames or hobbies_sheet.max_row >= 2:
        return
    source = workbook["highlights"]
    ensure_columns(hobbies_sheet, ["sort", "text_zh", "text_en", "text_de"])
    for row_index, row in enumerate(source.iter_rows(min_row=2, values_only=True), start=2):
        if not any(cell not in (None, "") for cell in row):
            continue
        hobbies_sheet.cell(row=row_index, column=1, value=row[0])
        hobbies_sheet.cell(row=row_index, column=2, value=row[1])
        hobbies_sheet.cell(row=row_index, column=3, value=row[2] if len(row) > 2 else "")
        hobbies_sheet.cell(row=row_index, column=4, value="")


def migrate_legacy_education_sheet(sheet) -> None:
    sample = [sheet.cell(row=2, column=index).value for index in range(1, 14)]
    # Legacy 2-language rows are still sitting in the old 9-column order
    # under the new 13-column header.
    if sample[3] in (None, "") or sample[4] in (None, "") or sample[7] not in (None, ""):
        return
    rows = [list(row) for row in sheet.iter_rows(min_row=2, values_only=True)]
    for row_index, row in enumerate(rows, start=2):
        legacy = row + [None] * max(0, 13 - len(row))
        converted = [
            legacy[0],
            legacy[1], legacy[2], "",
            legacy[3], legacy[4], "",
            legacy[5], legacy[6], "",
            legacy[7], legacy[8], "",
        ]
        for col_index, value in enumerate(converted, start=1):
            sheet.cell(row=row_index, column=col_index, value=value)


def migrate_legacy_about_sheet(sheet) -> None:
    sample = [sheet.cell(row=2, column=index).value for index in range(1, 8)]
    if sample[3] in (None, "") or sample[4] in (None, "") or sample[5] not in (None, ""):
        return
    rows = [list(row) for row in sheet.iter_rows(min_row=2, values_only=True)]
    for row_index, row in enumerate(rows, start=2):
        legacy = row + [None] * max(0, 7 - len(row))
        converted = [
            legacy[0],
            legacy[1], legacy[2], "",
            legacy[3], legacy[4], "",
        ]
        for col_index, value in enumerate(converted, start=1):
            sheet.cell(row=row_index, column=col_index, value=value)


def ensure_workbook() -> None:
    if EXCEL_PATH.exists():
        workbook = load_workbook(EXCEL_PATH)
    else:
        workbook = Workbook()

    if workbook.active and workbook.active.title == "Sheet" and len(workbook.sheetnames) == 1:
        workbook.remove(workbook.active)

    profile = get_or_create_sheet(workbook, "profile")
    ui_text = get_or_create_sheet(workbook, "ui_text")
    education = get_or_create_sheet(workbook, "education")
    hobbies = get_or_create_sheet(workbook, "hobbies")
    about = get_or_create_sheet(workbook, "about")

    upsert_key_value_sheet(profile, ["field", "zh", "en", "de"], PROFILE_ROWS)
    upsert_key_value_sheet(ui_text, ["field", "zh", "en", "de"], UI_TEXT_ROWS)
    migrate_legacy_education_sheet(education)
    ensure_table_sheet(
        education,
        [
            "sort",
            "period_zh", "period_en", "period_de",
            "school_zh", "school_en", "school_de",
            "degree_zh", "degree_en", "degree_de",
            "description_zh", "description_en", "description_de",
        ],
        EDUCATION_ROWS,
    )
    migrate_highlights_to_hobbies(workbook, hobbies)
    ensure_table_sheet(hobbies, ["sort", "text_zh", "text_en", "text_de"], HOBBY_ROWS)
    migrate_legacy_about_sheet(about)
    ensure_table_sheet(
        about,
        ["sort", "title_zh", "title_en", "title_de", "content_zh", "content_en", "content_de"],
        ABOUT_ROWS,
    )

    workbook.save(EXCEL_PATH)


def read_key_value_sheet(
    sheet,
    single_value_fields: set[str] | None = None,
    allowed_fields: set[str] | None = None,
) -> dict:
    data = {}
    single_value_fields = single_value_fields or set()
    for row in sheet.iter_rows(min_row=2, values_only=True):
        field = row[0]
        if not field:
            continue
        if allowed_fields and field not in allowed_fields:
            continue
        lang_values = {
            "zh": row[1] or "",
            "en": row[2] or "",
            "de": row[3] or "",
        }
        if field in single_value_fields:
            data[field] = lang_values["zh"] or lang_values["en"] or lang_values["de"] or ""
        else:
            data[field] = lang_values
    return data


def rows_to_items(sheet, mapping: dict[str, tuple[int, int, int]]) -> list[dict]:
    items = []
    rows = list(sheet.iter_rows(min_row=2, values_only=True))
    rows = [row for row in rows if any(cell not in (None, "") for cell in row)]
    rows.sort(key=lambda row: row[0] if row and row[0] is not None else 9999)
    for row in rows:
        item = {}
        for key, (zh_index, en_index, de_index) in mapping.items():
            item[key] = {
                "zh": row[zh_index] or "",
                "en": row[en_index] or "",
                "de": row[de_index] or "",
            }
        items.append(item)
    return items


def read_education_items(sheet) -> list[dict]:
    items = []
    rows = list(sheet.iter_rows(min_row=2, values_only=True))
    rows = [row for row in rows if any(cell not in (None, "") for cell in row)]
    rows.sort(key=lambda row: row[0] if row and row[0] is not None else 9999)
    header = [sheet.cell(row=1, column=index).value for index in range(1, 14)]
    is_three_lang = header == [
        "sort",
        "period_zh", "period_en", "period_de",
        "school_zh", "school_en", "school_de",
        "degree_zh", "degree_en", "degree_de",
        "description_zh", "description_en", "description_de",
    ]
    for row in rows:
        row = list(row) + [None] * max(0, 13 - len(row))
        if not is_three_lang:
            item = {
                "period": {"zh": row[1] or "", "en": row[2] or "", "de": ""},
                "school": {"zh": row[3] or "", "en": row[4] or "", "de": ""},
                "degree": {"zh": row[5] or "", "en": row[6] or "", "de": ""},
                "description": {"zh": row[7] or "", "en": row[8] or "", "de": ""},
            }
        else:
            item = {
                "period": {"zh": row[1] or "", "en": row[2] or "", "de": row[3] or ""},
                "school": {"zh": row[4] or "", "en": row[5] or "", "de": row[6] or ""},
                "degree": {"zh": row[7] or "", "en": row[8] or "", "de": row[9] or ""},
                "description": {"zh": row[10] or "", "en": row[11] or "", "de": row[12] or ""},
            }
        items.append(item)
    return items


def read_about_items(sheet) -> list[dict]:
    items = []
    rows = list(sheet.iter_rows(min_row=2, values_only=True))
    rows = [row for row in rows if any(cell not in (None, "") for cell in row)]
    rows.sort(key=lambda row: row[0] if row and row[0] is not None else 9999)
    header = [sheet.cell(row=1, column=index).value for index in range(1, 8)]
    is_three_lang = header == ["sort", "title_zh", "title_en", "title_de", "content_zh", "content_en", "content_de"]
    for row in rows:
        row = list(row) + [None] * max(0, 7 - len(row))
        if not is_three_lang:
            item = {
                "title": {"zh": row[1] or "", "en": row[2] or "", "de": ""},
                "content": {"zh": row[3] or "", "en": row[4] or "", "de": ""},
            }
        else:
            item = {
                "title": {"zh": row[1] or "", "en": row[2] or "", "de": row[3] or ""},
                "content": {"zh": row[4] or "", "en": row[5] or "", "de": row[6] or ""},
            }
        items.append(item)
    return items


def build_data() -> dict:
    workbook = load_workbook(EXCEL_PATH)
    profile = read_key_value_sheet(
        workbook["profile"],
        {"email", "photo"},
        {"name", "headline", "summary", "location", "email", "photo"},
    )
    ui_text = read_key_value_sheet(
        workbook["ui_text"],
        allowed_fields={
            "siteTitle",
            "langZh",
            "langEn",
            "langDe",
            "emailLabel",
            "locationLabel",
            "educationTitle",
            "hobbiesTitle",
            "aboutTitle",
            "statusBanner",
        },
    )
    education = read_education_items(workbook["education"])
    hobbies = rows_to_items(workbook["hobbies"], {"text": (1, 2, 3)})
    about = read_about_items(workbook["about"])
    return {
        "profile": profile,
        "uiText": ui_text,
        "education": education,
        "hobbies": hobbies,
        "about": about,
    }


def write_data_file(data: dict) -> None:
    DATA_PATH.parent.mkdir(parents=True, exist_ok=True)
    payload = json.dumps(data, ensure_ascii=False, indent=2)
    DATA_PATH.write_text(f"window.PORTFOLIO_DATA = {payload};\n", encoding="utf-8")


def main() -> None:
    ensure_workbook()
    data = build_data()
    write_data_file(data)
    print(f"Synced {EXCEL_PATH.name} -> {DATA_PATH.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
