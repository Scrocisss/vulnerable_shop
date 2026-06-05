from __future__ import annotations

import json
import math
import os
import random
import textwrap
import zipfile
from datetime import datetime, timedelta
from io import BytesIO
from pathlib import Path
from xml.etree import ElementTree as ET

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.shared import Inches, Pt
from PIL import Image, ImageDraw, ImageFont
from pypdf import PdfReader, PdfWriter
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches as PptInches
from pptx.util import Pt as PptPt
from reportlab.lib.colors import HexColor
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas


BASE_DIR = Path(__file__).resolve().parent.parent
CONTENT_PATH = BASE_DIR / "app" / "data" / "site_content.json"
OUTPUT_DIR = BASE_DIR / "storage" / "documents"

CUSTOM_PROPS_NS = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
PACKAGE_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CUSTOM_PROPS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"
CUSTOM_PROPS_FMTID = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"

PALETTES = {
    "copper": ("#D28A49", "#F3BF7E", "#0C1722"),
    "ice": ("#9FD7DA", "#DFF6F7", "#0A1620"),
    "sand": ("#E6CDA5", "#F5E7CC", "#15181B"),
    "teal": ("#4AB4A7", "#A7ECE2", "#08181A"),
    "ember": ("#F07D5D", "#FFC2AF", "#1C1110"),
    "wave": ("#7CA4FF", "#D0DEFF", "#08111D"),
    "steel": ("#B1BAC7", "#E3E7EE", "#0F141A"),
}

DOCUMENT_STORIES = {
    "capability-overview": {
        "subtitle": "Коммерческий обзор сервисной модели для инфраструктурных контрактов.",
        "sections": [
            (
                "Где подключается Northwind",
                [
                    "Northwind Atelier привлекают тогда, когда оператору нужен жёсткий запуск и дисциплина коммуникаций без разворачивания нового внутреннего проектного офиса.",
                    "Команда связывает мобилизационное планирование площадки с коммерчески пригодными материалами, чтобы аккаунт-группа продавала и запускала сервис, опираясь на одну и ту же картину.",
                ],
            ),
            (
                "Как устроена работа",
                [
                    "Спринты охватывают последовательность подрядчиков, проверку готовности объекта, ритм отчётности и подготовку управленческих брифингов.",
                    "Ретейнеры расширяют этот контур до квартального контроля, реакции на аудит и сопровождения изменений без потери прозрачности.",
                ],
            ),
            (
                "Почему команду оставляют в шорт-листе",
                [
                    "Клиент получает презентационные материалы, рабочие тетради и непрерывный нарратив от коммерческой фазы до операционного закрытия.",
                    "Архив Northwind остаётся близким к полевой реальности, поэтому внутреннее согласование идёт быстрее, а передача ответственности не распадается на фрагменты.",
                ],
            ),
        ],
    },
    "mobilisation-grid": {
        "subtitle": "Построчная сервисная матрица для спринтов полевого развёртывания.",
        "sections": [
            "Контур старта, состав участников и живые зависимости по площадке.",
            "Планирование готовности объекта, схема доступа и последовательность подрядчиков.",
            "Координация дня запуска, обработка исключений и ритм оперативной отчётности.",
            "Стабилизация после старта, передача клиенту и закрытие рабочего архива.",
        ],
    },
    "site-readiness-checklist": {
        "subtitle": "Предстартовые операционные контроли для активации площадки.",
        "sections": [
            (
                "Контрольные точки до приезда",
                [
                    "Подтвердить доступы, вводные пакеты и локальные контакты эскалации для каждого внешнего партнёра, который выходит на площадку.",
                    "Проверить, что расходники, печатные материалы и полевые комплекты действительно размещены по плану запуска, а не просто находятся в заказе.",
                ],
            ),
            (
                "Проверка в первый день",
                [
                    "Проверить расположение навигации, распределение помещений, питание и сетевое покрытие ещё до первого клиентского или подрядного прохода.",
                    "Провести двухчасовую тренировку по инцидентам: задержка доступа, срыв поставки и нехватка сменного персонала.",
                ],
            ),
        ],
    },
    "launch-governance-brief": {
        "subtitle": "Презентационный брифинг по запуску сервиса, контрольным точкам и управленческому контуру.",
        "sections": [
            "Схема запуска, контрольные вехи и состав ответственных по первому операционному циклу.",
            "Ритм управленческих синхронизаций, формат эскалации и ожидаемый след по решениям.",
            "Связка между коммерческими обещаниями, реальной готовностью площадки и режимом отчётности.",
            "Пакет для руководства, который позволяет удерживать сервисный запуск в одном окне контроля.",
        ],
    },
    "vendor-assurance-matrix": {
        "subtitle": "Рабочая тетрадь по квалификации подрядчиков и корректирующим действиям.",
        "sections": [
            "Актуальность документов, страховое покрытие и подтверждённые контактные лица.",
            "Региональная ёмкость, резервные бригады и устойчивость к пиковым нагрузкам.",
            "Корректирующие действия, след аудита и пороги для эскалации.",
            "Коммерческая надёжность на основе недавней активности и отзывов клиентов.",
        ],
    },
    "escalation-playbook": {
        "subtitle": "Управленческая презентация по триггерам непрерывности сервиса и ответным действиям.",
        "sections": [
            "Архитектура триггеров и оценка серьёзности операционных отклонений.",
            "Цепочки коммуникации между клиентом, подрядчиком и региональным руководством.",
            "Паттерны сдерживания для дефицита персонала, доступа и документного дрейфа.",
            "Нарратив для руководства и заказчика при затяжном инциденте.",
        ],
    },
    "client-transition-timeline": {
        "subtitle": "Последовательность передачи аккаунта в первые девяносто дней.",
        "sections": [
            (
                "Ритм передачи",
                [
                    "Первая неделя уходит на консолидацию документов, карту ролей и фиксацию открытых рисков от исходящей команды.",
                    "Со второй по четвёртую неделю включаются теневые операции, ввод ключевых стейкхолдеров и стабильная публикация текущего статуса.",
                ],
            ),
            (
                "Горизонт стабилизации",
                [
                    "Период с 30 по 90 день посвящён калибровке сервиса, расчистке унаследованного хвоста задач и росту доверия со стороны руководства.",
                    "Отдельный переходный нарратив не даёт распасться сообщениям между продажами, доставкой сервиса и контуром контроля.",
                ],
            ),
        ],
    },
    "regional-briefing": {
        "subtitle": "Брифинг по рыночной и полевой готовности перед региональным расширением.",
        "sections": [
            "Глубина подрядного пула по коридорам и доступность резервных команд.",
            "Операционные узкие места, которые могут повлиять на дату запуска.",
            "Коммерческий потенциал там, где сложность мобилизации остаётся управляемой.",
            "Краткий нарратив для региональных спонсоров и клиентских лидов.",
        ],
    },
    "service-level-briefing": {
        "subtitle": "Клиентский брифинг по уровням сервиса, окнам результата и ритму контроля.",
        "sections": [
            "Дизайн сервисных уровней и критерии их запуска.",
            "Ритм отчётности и окна для вмешательства по исключениям.",
            "Связка стоимости и уровня контроля для закупочного комитета.",
            "Слайды решения для финального выбора поставщика и модели сопровождения.",
        ],
    },
    "audit-recovery-workbook": {
        "subtitle": "Структурированная рабочая тетрадь для восстановления после аудита.",
        "sections": [
            "Категоризация серьёзности замечаний и назначение владельцев.",
            "Сбор подтверждений, сроки закрытия и комментарии по завершению.",
            "Видимость остаточного риска после первых корректирующих действий.",
            "Управленческая сводка для еженедельных контрольных встреч.",
        ],
    },
    "partner-onboarding-dossier": {
        "subtitle": "Публичное досье для подключения сервисных партнёров и клиентских контактных команд.",
        "sections": [
            "Порядок входа партнёра в сервисный контур, роли, ожидания и обязательные вводные материалы.",
            "Правила обмена файлами, срок подтверждения статусов и точки, где подключается клиентская команда.",
            "Контроль корректности документов, сверка контактных данных и рабочая дисциплина по версиям.",
            "Набор пояснений, который обычно получают новые партнёры до первого операционного созвона.",
        ],
    },
}


def load_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = [
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/dejavu/DejaVuSans.ttf",
    ]
    for candidate in candidates:
        path = Path(candidate)
        if path.exists():
            return ImageFont.truetype(str(path), size=size)
    return ImageFont.load_default()


def register_pdf_fonts() -> None:
    if "DejaVuSans" in pdfmetrics.getRegisteredFontNames():
        return

    normal = None
    bold = None
    candidates = [
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
        Path("/usr/share/fonts/dejavu/DejaVuSans.ttf"),
    ]
    candidates_bold = [
        Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
        Path("/usr/share/fonts/dejavu/DejaVuSans-Bold.ttf"),
    ]
    for candidate in candidates:
        if candidate.exists():
            normal = candidate
            break
    for candidate in candidates_bold:
        if candidate.exists():
            bold = candidate
            break
    if normal is None or bold is None:
        raise FileNotFoundError("DejaVuSans fonts were not found for PDF generation")

    pdfmetrics.registerFont(TTFont("DejaVuSans", str(normal)))
    pdfmetrics.registerFont(TTFont("DejaVuSans-Bold", str(bold)))


def hex_to_rgb(value: str) -> tuple[int, int, int]:
    value = value.lstrip("#")
    return tuple(int(value[index : index + 2], 16) for index in (0, 2, 4))


def format_size(num_bytes: int) -> str:
    if num_bytes >= 1024 * 1024:
        return f"{num_bytes / (1024 * 1024):.1f} MB"
    return f"{round(num_bytes / 1024)} kB"


def wrap_draw(draw: ImageDraw.ImageDraw, text: str, font, width: int) -> str:
    words = text.split()
    lines: list[str] = []
    current = ""
    for word in words:
        attempt = f"{current} {word}".strip()
        if draw.textlength(attempt, font=font) <= width:
            current = attempt
        else:
            if current:
                lines.append(current)
            current = word
    if current:
        lines.append(current)
    return "\n".join(lines)


def build_visual(title: str, accent: str, subtitle: str, variant: int) -> BytesIO:
    primary, secondary, base = PALETTES[accent]
    image = Image.new("RGB", (1600, 900), hex_to_rgb(base))
    draw = ImageDraw.Draw(image)
    title_font = load_font(70, bold=True)
    body_font = load_font(28)
    small_font = load_font(22)
    primary_rgb = hex_to_rgb(primary)
    secondary_rgb = hex_to_rgb(secondary)

    for index in range(14):
        factor = index / 13
        x0 = int(80 + factor * 1240)
        y0 = int(120 + math.sin((index + variant) / 2.2) * 70)
        x1 = x0 + 260 + index * 18
        y1 = y0 + 160 + int(math.cos((index + variant) / 2.7) * 60)
        color = (
            int(primary_rgb[0] * (0.72 + factor * 0.22)),
            int(primary_rgb[1] * (0.72 + factor * 0.22)),
            int(primary_rgb[2] * (0.72 + factor * 0.22)),
        )
        draw.rounded_rectangle((x0, y0, x1, y1), radius=30, outline=color, width=3)

    for band in range(5):
        top = 560 + band * 48
        color = tuple(min(255, channel + band * 10) for channel in secondary_rgb)
        draw.rectangle((0, top, 1600, top + 24), fill=color)

    title_block = wrap_draw(draw, title.upper(), title_font, 720)
    subtitle_block = wrap_draw(draw, subtitle, body_font, 680)
    draw.text((120, 120), title_block, fill=(244, 241, 234), font=title_font, spacing=8)
    draw.text((124, 330), subtitle_block, fill=secondary_rgb, font=body_font, spacing=10)
    draw.text(
        (124, 780),
        "Northwind Atelier  |  Архив сервисных материалов  |  Клиентская публикация",
        fill=(214, 205, 187),
        font=small_font,
    )

    stream = BytesIO()
    image.save(stream, format="PNG", optimize=False)
    stream.seek(0)
    return stream


def build_secondary_visual(title: str, accent: str, seed: int) -> BytesIO:
    primary, secondary, base = PALETTES[accent]
    image = Image.new("RGB", (1400, 800), hex_to_rgb(base))
    draw = ImageDraw.Draw(image)
    title_font = load_font(46, bold=True)
    small_font = load_font(24)
    rng = random.Random(seed)

    for column in range(9):
        x = 120 + column * 130
        height = rng.randint(180, 520)
        draw.rounded_rectangle(
            (x, 650 - height, x + 82, 650),
            radius=18,
            fill=hex_to_rgb(primary if column % 2 == 0 else secondary),
        )

    for row in range(6):
        draw.line((110, 170 + row * 80, 1270, 170 + row * 80), fill=(255, 255, 255, 28), width=2)

    draw.text((120, 92), title, fill=(245, 243, 236), font=title_font)
    draw.text((120, 710), "Подготовлено для операционного и управленческого обзора", fill=(214, 205, 187), font=small_font)

    stream = BytesIO()
    image.save(stream, format="PNG", optimize=False)
    stream.seek(0)
    return stream


def format_pdf_date(dt: datetime) -> str:
    return dt.strftime("D:%Y%m%d%H%M%S+00'00'")


def apply_pdf_metadata(path: Path, document_data: dict, subtitle: str) -> None:
    reader = PdfReader(str(path))
    writer = PdfWriter()
    for page in reader.pages:
        writer.add_page(page)

    writer.add_metadata(
        {
            "/Author": document_data["author"],
            "/Creator": document_data["author"],
            "/Title": document_data["title"],
            "/Subject": subtitle,
            "/Keywords": f"{document_data['author_email']}; {document_data['modified_by_email']}",
            "/AuthorEmail": document_data["author_email"],
            "/ModifierEmail": document_data["modified_by_email"],
            "/LastModifiedBy": document_data["modified_by"],
            "/CreationDate": format_pdf_date(datetime(2026, 6, 3, 10, 15, 0)),
            "/ModDate": format_pdf_date(datetime(2026, 6, 4, 12, 30, 0)),
        }
    )

    with path.open("wb") as handle:
        writer.write(handle)


def ensure_ooxml_custom_properties(path: Path, properties: dict[str, str]) -> None:
    ET.register_namespace("", CUSTOM_PROPS_NS)
    ET.register_namespace("vt", VT_NS)

    with zipfile.ZipFile(path, "r") as archive:
        files = {name: archive.read(name) for name in archive.namelist()}

    root = ET.Element(f"{{{CUSTOM_PROPS_NS}}}Properties")
    for pid, (name, value) in enumerate(properties.items(), start=2):
        prop = ET.SubElement(
            root,
            f"{{{CUSTOM_PROPS_NS}}}property",
            {"fmtid": CUSTOM_PROPS_FMTID, "pid": str(pid), "name": name},
        )
        child = ET.SubElement(prop, f"{{{VT_NS}}}lpwstr")
        child.text = value
    files["docProps/custom.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)

    content_root = ET.fromstring(files["[Content_Types].xml"])
    part_name = "/docProps/custom.xml"
    has_override = any(
        element.attrib.get("PartName") == part_name
        for element in content_root.findall(f"{{{CONTENT_TYPES_NS}}}Override")
    )
    if not has_override:
        ET.SubElement(
            content_root,
            f"{{{CONTENT_TYPES_NS}}}Override",
            {
                "PartName": part_name,
                "ContentType": "application/vnd.openxmlformats-officedocument.custom-properties+xml",
            },
        )
    files["[Content_Types].xml"] = ET.tostring(content_root, encoding="utf-8", xml_declaration=True)

    rels_root = ET.fromstring(files["_rels/.rels"])
    rel_type = CUSTOM_PROPS_REL
    has_rel = any(
        element.attrib.get("Type") == rel_type and element.attrib.get("Target") == "docProps/custom.xml"
        for element in rels_root.findall(f"{{{PACKAGE_REL_NS}}}Relationship")
    )
    if not has_rel:
        existing_ids = [
            int(rel.attrib["Id"][3:])
            for rel in rels_root.findall(f"{{{PACKAGE_REL_NS}}}Relationship")
            if rel.attrib.get("Id", "").startswith("rId") and rel.attrib["Id"][3:].isdigit()
        ]
        next_id = max(existing_ids, default=0) + 1
        ET.SubElement(
            rels_root,
            f"{{{PACKAGE_REL_NS}}}Relationship",
            {"Id": f"rId{next_id}", "Type": rel_type, "Target": "docProps/custom.xml"},
        )
    files["_rels/.rels"] = ET.tostring(rels_root, encoding="utf-8", xml_declaration=True)

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, payload in files.items():
            archive.writestr(name, payload)


def pdf_page(
    pdf: canvas.Canvas,
    title: str,
    sections: list[tuple[str, list[str]]],
    accent: str,
    visual: BytesIO,
    page_number: int,
) -> None:
    width, height = A4
    primary, secondary, _ = PALETTES[accent]
    pdf.setFillColor(HexColor("#08111D"))
    pdf.rect(0, 0, width, height, fill=1, stroke=0)

    image = ImageReader(visual)
    pdf.drawImage(image, 34, height - 260, width=width - 68, height=210, mask="auto")

    pdf.setFillColor(HexColor(secondary))
    pdf.setFont("DejaVuSans-Bold", 14)
    pdf.drawString(40, height - 290, "Northwind Atelier | Архивный лист")

    pdf.setFillColor(HexColor("#F4F1EA"))
    pdf.setFont("DejaVuSans-Bold", 24)
    pdf.drawString(40, height - 322, title)

    y = height - 368
    for heading, paragraphs in sections:
        pdf.setFillColor(HexColor(primary))
        pdf.setFont("DejaVuSans-Bold", 13)
        pdf.drawString(40, y, heading)
        y -= 22
        pdf.setFillColor(HexColor("#DAD5CB"))
        pdf.setFont("DejaVuSans", 11)
        for paragraph in paragraphs:
            for line in textwrap.wrap(paragraph, width=88):
                pdf.drawString(40, y, line)
                y -= 16
            y -= 8
        y -= 10
        if y < 120:
            break

    pdf.setStrokeColor(HexColor(primary))
    pdf.setLineWidth(2)
    pdf.line(40, 80, width - 40, 80)
    pdf.setFillColor(HexColor("#A9B4C1"))
    pdf.setFont("DejaVuSans", 10)
    pdf.drawString(40, 60, f"Клиентская публикация сервисного архива | Страница {page_number}")


def build_pdf(document_data: dict) -> None:
    register_pdf_fonts()
    story = DOCUMENT_STORIES[document_data["id"]]
    path = OUTPUT_DIR / document_data["filename"]
    pdf = canvas.Canvas(str(path), pagesize=A4)
    pdf.setAuthor(document_data["author"])
    pdf.setCreator(document_data["author"])
    pdf.setTitle(document_data["title"])
    pdf.setSubject(story["subtitle"])
    pdf.setKeywords(f"{document_data['author_email']}; {document_data['modified_by_email']}")

    primary_visual = build_visual(document_data["title"], document_data["accent"], story["subtitle"], 1)
    secondary_visual = build_secondary_visual(document_data["title"], document_data["accent"], 7)
    pages = 3 if document_data["id"] != "capability-overview" else 4

    section_packets = []
    for heading, paragraphs in story["sections"]:
        section_packets.append((heading, paragraphs))
        section_packets.append(
            (
                f"{heading} | действия",
                [
                    "Назначения владельцев фиксируются в архиве поставки вместе с датированными комментариями и следом по эскалации.",
                    "Коммерческие и полевые обновления выравниваются до публикации, чтобы клиент не получал конфликтующие трактовки статуса.",
                ],
            )
        )

    for page_number in range(1, pages + 1):
        chunk = section_packets[(page_number - 1) * 2 : (page_number - 1) * 2 + 2]
        visual = primary_visual if page_number % 2 else secondary_visual
        visual.seek(0)
        pdf_page(pdf, document_data["title"], chunk, document_data["accent"], visual, page_number)
        pdf.showPage()

    pdf.save()
    apply_pdf_metadata(path, document_data, story["subtitle"])


def add_docx_heading(document: Document, text: str) -> None:
    paragraph = document.add_paragraph()
    paragraph.style = document.styles["Heading 2"]
    paragraph.add_run(text)


def build_docx(document_data: dict) -> None:
    story = DOCUMENT_STORIES[document_data["id"]]
    path = OUTPUT_DIR / document_data["filename"]
    document = Document()
    document.core_properties.author = document_data["author"]
    document.core_properties.last_modified_by = document_data["modified_by"]
    document.core_properties.title = document_data["title"]
    document.core_properties.subject = story["subtitle"]
    document.core_properties.comments = (
        f"Опубликовано через библиотеку документов Northwind Atelier. "
        f"Author email: {document_data['author_email']}. Modifier email: {document_data['modified_by_email']}."
    )
    document.core_properties.created = datetime(2026, 6, 3, 10, 15, 0)
    document.core_properties.modified = datetime(2026, 6, 4, 12, 30, 0)

    section = document.sections[0]
    section.top_margin = Inches(0.7)
    section.bottom_margin = Inches(0.7)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)

    title = document.add_paragraph()
    title.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT
    run = title.add_run(document_data["title"])
    run.bold = True
    run.font.size = Pt(24)

    subtitle = document.add_paragraph(story["subtitle"])
    subtitle.runs[0].italic = True

    meta = document.add_paragraph()
    meta_run = meta.add_run(
        f"Ответственный: {document_data['author_display']}  |  Служебная почта: {document_data['author_email']}  |  Аудитория: {document_data['audience']}"
    )
    meta_run.bold = True

    visual = build_visual(document_data["title"], document_data["accent"], story["subtitle"], 3)
    document.add_picture(visual, width=Inches(6.5))

    intro = document.add_paragraph(
        "Эта рабочая тетрадь используется в живых клиентских проектах и собрана так, чтобы ускорять проверку, переназначение задач и коммерческую передачу."
    )
    intro.paragraph_format.space_after = Pt(12)

    table = document.add_table(rows=1, cols=4)
    table.style = "Light List Accent 1"
    headers = ["Контур", "Основной результат", "Владелец", "Ритм обзора"]
    for cell, header in zip(table.rows[0].cells, headers):
        cell.text = header

    for index, bullet in enumerate(story["sections"], start=1):
        row = table.add_row().cells
        row[0].text = f"Поток {index}"
        row[1].text = bullet
        row[2].text = document_data["author_display"].split()[0]
        row[3].text = "Еженедельно"

    add_docx_heading(document, "Исполнительские заметки")
    for bullet in story["sections"]:
        paragraph = document.add_paragraph(style="List Bullet")
        paragraph.add_run(bullet)

    add_docx_heading(document, "Рабочие принципы")
    for paragraph_text in (
        "Если владелец меняется по ходу проекта, архив обновляется до внешней публикации, чтобы клиент не видел расхождение по ответственности.",
        "Подтверждения, остаточные риски и замечания по исправлениям хранятся рядом с теми же материалами, которые используются на контрольных встречах.",
        "Формат исходного офисного файла сохраняется, потому что клиентские команды часто вносят пометки прямо в нативный документ во время обзоров.",
    ):
        document.add_paragraph(paragraph_text)

    document.add_section(WD_SECTION.NEW_PAGE)
    secondary_visual = build_secondary_visual(document_data["title"], document_data["accent"], 11)
    document.add_picture(secondary_visual, width=Inches(6.3))
    add_docx_heading(document, "Приложение к обзору")
    for number in range(1, 6):
        document.add_paragraph(
            f"Примечание {number}: архивные наблюдения сохраняются для передачи клиента, последующего коммерческого цикла и трассировки аудита."
        )

    document.save(path)
    ensure_ooxml_custom_properties(
        path,
        {
            "AuthorEmail": document_data["author_email"],
            "ModifierEmail": document_data["modified_by_email"],
        },
    )


def add_textbox(slide, left, top, width, height, text, font_size, color, bold=False):
    textbox = slide.shapes.add_textbox(left, top, width, height)
    frame = textbox.text_frame
    frame.clear()
    paragraph = frame.paragraphs[0]
    paragraph.text = text
    paragraph.font.size = PptPt(font_size)
    paragraph.font.color.rgb = RGBColor(*color)
    paragraph.font.bold = bold
    paragraph.alignment = PP_ALIGN.LEFT
    return textbox


def build_pptx(document_data: dict) -> None:
    story = DOCUMENT_STORIES[document_data["id"]]
    path = OUTPUT_DIR / document_data["filename"]
    prs = Presentation()
    prs.slide_width = PptInches(13.333)
    prs.slide_height = PptInches(7.5)
    props = prs.core_properties
    props.author = document_data["author"]
    props.last_modified_by = document_data["modified_by"]
    props.title = document_data["title"]
    props.subject = story["subtitle"]
    props.comments = (
        f"Клиентская архивная презентация Northwind Atelier. "
        f"Author email: {document_data['author_email']}. Modifier email: {document_data['modified_by_email']}."
    )
    props.created = datetime(2026, 6, 2, 9, 0, 0)
    props.modified = datetime(2026, 6, 4, 16, 20, 0)

    primary = hex_to_rgb(PALETTES[document_data["accent"]][0])
    secondary = hex_to_rgb(PALETTES[document_data["accent"]][1])

    cover = build_visual(document_data["title"], document_data["accent"], story["subtitle"], 5)
    chart = build_secondary_visual(document_data["title"], document_data["accent"], 17)

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(8, 17, 29)
    slide.shapes.add_picture(cover, 0, 0, width=prs.slide_width, height=prs.slide_height)
    add_textbox(slide, PptInches(0.65), PptInches(0.45), PptInches(11), PptInches(0.5), "Northwind Atelier", 16, (244, 241, 234))

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(8, 17, 29)
    panel = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, PptInches(0.6), PptInches(0.8), PptInches(12.1), PptInches(5.8))
    panel.fill.solid()
    panel.fill.fore_color.rgb = RGBColor(15, 24, 38)
    panel.line.color.rgb = RGBColor(*primary)
    add_textbox(slide, PptInches(1.0), PptInches(1.1), PptInches(8.8), PptInches(0.7), document_data["title"], 26, (244, 241, 234), bold=True)
    add_textbox(slide, PptInches(1.0), PptInches(1.75), PptInches(9.8), PptInches(0.7), story["subtitle"], 16, secondary)
    add_textbox(
        slide,
        PptInches(1.0),
        PptInches(2.3),
        PptInches(9.8),
        PptInches(0.45),
        f"Ответственный: {document_data['author_display']}  |  {document_data['author_email']}",
        14,
        (215, 211, 203),
    )
    for index, bullet in enumerate(story["sections"]):
        add_textbox(
            slide,
            PptInches(1.0),
            PptInches(2.85 + index * 0.62),
            PptInches(9.6),
            PptInches(0.45),
            f"{index + 1:02d}  {bullet}",
            17,
            (220, 217, 207),
        )

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(8, 17, 29)
    slide.shapes.add_picture(chart, PptInches(0.55), PptInches(0.7), width=PptInches(7.0), height=PptInches(4.0))
    add_textbox(slide, PptInches(8.0), PptInches(0.95), PptInches(4.5), PptInches(0.5), "Операционные сигналы", 24, secondary, bold=True)
    signal_lines = [
        "Наиболее устойчивые подрядные контуры там, где срок подхвата не превышает десяти рабочих дней.",
        "Коммерческая уверенность заметно растёт, когда документный контроль и полевая готовность смотрятся в одном окне.",
        "Управленческий обзор начинает буксовать, если у команды нет единого сюжета для эскалации и статуса.",
    ]
    for index, line in enumerate(signal_lines):
        add_textbox(slide, PptInches(8.0), PptInches(1.75 + index * 1.15), PptInches(4.1), PptInches(0.8), line, 17, (230, 227, 219))

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(11, 20, 32)
    for index in range(4):
        card = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE, PptInches(0.85 + index * 3.0), PptInches(1.9), PptInches(2.5), PptInches(2.35))
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(*(primary if index % 2 == 0 else secondary))
        card.line.color.rgb = RGBColor(11, 20, 32)
        add_textbox(slide, PptInches(1.05 + index * 3.0), PptInches(2.2), PptInches(1.9), PptInches(0.4), f"Фаза {index + 1}", 18, (8, 17, 29), bold=True)
        add_textbox(
            slide,
            PptInches(1.05 + index * 3.0),
            PptInches(2.7),
            PptInches(1.95),
            PptInches(1.1),
            ["Формирование", "Мобилизация", "Стабилизация", "Обзор"][index],
            20,
            (8, 17, 29),
            bold=True,
        )
        add_textbox(
            slide,
            PptInches(1.05 + index * 3.0),
            PptInches(3.65),
            PptInches(1.95),
            PptInches(0.45),
            ["рамка", "ресурс", "передача", "доказательства"][index],
            15,
            (8, 17, 29),
        )
    add_textbox(slide, PptInches(0.85), PptInches(0.72), PptInches(7.5), PptInches(0.5), "Форма поставки сервиса", 25, secondary, bold=True)

    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = RGBColor(8, 17, 29)
    add_textbox(slide, PptInches(0.9), PptInches(0.9), PptInches(8.8), PptInches(0.6), "Архивные заметки для клиента", 26, (244, 241, 234), bold=True)
    notes = [
        "Нативные офисные файлы остаются в обороте, потому что коммерческая и операционная команды совместно правят материалы в живом цикле сделки.",
        "Непрерывность метаданных сохраняется от версии к версии, чтобы не ломать внутренний трекинг и след опубликованных брифингов.",
        "Презентации распространяются вместе с рабочими тетрадями и PDF-сводками для закупок, операционного блока и контуров контроля.",
    ]
    for index, note in enumerate(notes):
        marker = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.OVAL, PptInches(0.95), PptInches(1.95 + index * 1.25), PptInches(0.28), PptInches(0.28))
        marker.fill.solid()
        marker.fill.fore_color.rgb = RGBColor(*primary)
        marker.line.color.rgb = RGBColor(*primary)
        add_textbox(slide, PptInches(1.4), PptInches(1.82 + index * 1.25), PptInches(10.6), PptInches(0.72), note, 19, (223, 220, 212))

    prs.save(path)
    ensure_ooxml_custom_properties(
        path,
        {
            "AuthorEmail": document_data["author_email"],
            "ModifierEmail": document_data["modified_by_email"],
        },
    )


def stamp_mtime(path: Path, index: int) -> None:
    base_time = datetime(2026, 6, 4, 4, 11, 6)
    point = base_time + timedelta(minutes=index * 11)
    timestamp = point.timestamp()
    os.utime(path, (timestamp, timestamp))


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    with CONTENT_PATH.open("r", encoding="utf-8") as handle:
        content = json.load(handle)

    for index, document_data in enumerate(content["documents"]):
        filename = document_data["filename"].lower()
        if filename.endswith(".pdf"):
            build_pdf(document_data)
        elif filename.endswith(".docx"):
            build_docx(document_data)
        elif filename.endswith(".pptx"):
            build_pptx(document_data)
        else:
            raise ValueError(f"Unsupported document type for {filename}")

        path = OUTPUT_DIR / document_data["filename"]
        stamp_mtime(path, index)
        document_data["size_label"] = format_size(path.stat().st_size)

    with CONTENT_PATH.open("w", encoding="utf-8") as handle:
        json.dump(content, handle, indent=2, ensure_ascii=False)
        handle.write("\n")


if __name__ == "__main__":
    main()
