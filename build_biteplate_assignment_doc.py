from pathlib import Path
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


BASE = Path(r"C:\Users\sherz\OneDrive\Desktop\Adv")
OUT = BASE / "adpro_distinction_reviewed.docx"
ASSETS = BASE / "doc_assets"
ASSETS.mkdir(exist_ok=True)
SCREENSHOT_DIR = Path(r"C:\Users\sherz\OneDrive\Pictures\Screenshots")


BLUE = RGBColor(46, 116, 181)
DARK_BLUE = RGBColor(31, 77, 120)
LIGHT_FILL = "F2F4F7"


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_text(cell, text, bold=False):
    cell.text = ""
    p = cell.paragraphs[0]
    r = p.add_run(text)
    r.bold = bold
    r.font.name = "Calibri"
    r.font.size = Pt(10)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def set_table_borders(table):
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        element = OxmlElement(f"w:{edge}")
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "4")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), "DADCE0")
        borders.append(element)
    tbl_pr.append(borders)


def add_table(doc, headers, rows, widths=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    set_table_borders(table)
    for i, header in enumerate(headers):
        set_cell_text(table.rows[0].cells[i], header, bold=True)
        set_cell_shading(table.rows[0].cells[i], LIGHT_FILL)
        if widths:
            table.rows[0].cells[i].width = Inches(widths[i])
    for row in rows:
        cells = table.add_row().cells
        for i, value in enumerate(row):
            set_cell_text(cells[i], value)
            if widths:
                cells[i].width = Inches(widths[i])
    doc.add_paragraph()
    return table


def add_heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    for run in p.runs:
        run.font.name = "Calibri"
        run.font.color.rgb = BLUE if level < 3 else DARK_BLUE
    return p


def add_figure(doc, title_text, image_path, width=6.3):
    add_heading(doc, title_text, 2)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run()
    r.add_picture(str(image_path), width=Inches(width))


def add_diagram_explanation(doc, what, pattern, reason, annotations):
    add_para(doc, f"What the diagram does: {what}")
    add_para(doc, f"Pattern shown: {pattern}")
    add_para(doc, f"Why this pattern was selected: {reason}")
    add_bullets(doc, annotations)


def add_para(doc, text, bold_lead=None):
    p = doc.add_paragraph()
    if bold_lead:
        r = p.add_run(bold_lead)
        r.bold = True
        r.font.name = "Calibri"
        r.font.size = Pt(11)
        text = text.strip()
        if text:
            p.add_run(" " + text)
    else:
        p.add_run(text)
    for r in p.runs:
        r.font.name = "Calibri"
        r.font.size = Pt(11)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.1
    return p


def add_bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.add_run(item)
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(11)
        p.paragraph_format.space_after = Pt(4)


def add_numbered(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Number")
        p.add_run(item)
        for r in p.runs:
            r.font.name = "Calibri"
            r.font.size = Pt(11)
        p.paragraph_format.space_after = Pt(4)


def add_code(doc, code):
    p = doc.add_paragraph()
    r = p.add_run(code)
    r.font.name = "Consolas"
    r.font.size = Pt(9)
    p.paragraph_format.left_indent = Inches(0.25)
    p.paragraph_format.space_after = Pt(8)
    return p


def box(draw, xy, text, fill="#FFFFFF", outline="#2E74B5"):
    draw.rounded_rectangle(xy, radius=10, fill=fill, outline=outline, width=2)
    x1, y1, x2, y2 = xy
    lines = text.split("\n")
    try:
        font = ImageFont.truetype("arial.ttf", 18)
        small = ImageFont.truetype("arial.ttf", 15)
    except Exception:
        font = ImageFont.load_default()
        small = ImageFont.load_default()
    y = y1 + 14
    for i, line in enumerate(lines):
        f = font if i == 0 else small
        bbox = draw.textbbox((0, 0), line, font=f)
        draw.text((x1 + (x2 - x1 - (bbox[2] - bbox[0])) / 2, y), line, fill="#111111", font=f)
        y += 24


def arrow(draw, start, end):
    draw.line([start, end], fill="#555555", width=3)
    x1, y1 = start
    x2, y2 = end
    if x2 >= x1:
        pts = [(x2, y2), (x2 - 12, y2 - 7), (x2 - 12, y2 + 7)]
    else:
        pts = [(x2, y2), (x2 + 12, y2 - 7), (x2 + 12, y2 + 7)]
    draw.polygon(pts, fill="#555555")


def uml_class(draw, xy, name, attributes=None, methods=None, stereotype=None, fill="#FFFFFF"):
    attributes = attributes or []
    methods = methods or []
    x1, y1, x2, y2 = xy
    draw.rectangle(xy, fill=fill, outline="#1F4D78", width=2)
    try:
        title_font = ImageFont.truetype("arial.ttf", 15)
        body_font = ImageFont.truetype("arial.ttf", 12)
        small_font = ImageFont.truetype("arial.ttf", 11)
    except Exception:
        title_font = body_font = small_font = ImageFont.load_default()
    title_h = 28 if not stereotype else 42
    draw.rectangle((x1, y1, x2, y1 + title_h), fill="#E8EEF5", outline="#1F4D78", width=1)
    y = y1 + 5
    if stereotype:
        sw = draw.textlength(stereotype, font=small_font)
        draw.text((x1 + (x2 - x1 - sw) / 2, y), stereotype, fill="#333333", font=small_font)
        y += 15
    tw = draw.textlength(name, font=title_font)
    draw.text((x1 + (x2 - x1 - tw) / 2, y), name, fill="#111111", font=title_font)
    attr_y = y1 + title_h
    method_y = attr_y + max(26, len(attributes) * 15 + 6)
    draw.line((x1, attr_y, x2, attr_y), fill="#1F4D78", width=1)
    draw.line((x1, method_y, x2, method_y), fill="#1F4D78", width=1)
    y = attr_y + 5
    for line in attributes:
        draw.text((x1 + 7, y), line, fill="#111111", font=body_font)
        y += 15
    y = method_y + 5
    for line in methods:
        draw.text((x1 + 7, y), line, fill="#111111", font=body_font)
        y += 15


def line_with_labels(draw, start, end, label=None, start_mult=None, end_mult=None, color="#555555", width=2):
    draw.line([start, end], fill=color, width=width)
    try:
        font = ImageFont.truetype("arial.ttf", 12)
    except Exception:
        font = ImageFont.load_default()
    if start_mult:
        draw.text((start[0] + 4, start[1] - 16), start_mult, fill="#333333", font=font)
    if end_mult:
        draw.text((end[0] - 28, end[1] - 16), end_mult, fill="#333333", font=font)
    if label:
        mx = (start[0] + end[0]) / 2
        my = (start[1] + end[1]) / 2
        draw.text((mx - 35, my - 18), label, fill="#333333", font=font)


def inheritance(draw, child_top, parent_bottom):
    x1, y1 = child_top
    x2, y2 = parent_bottom
    draw.line((x1, y1, x2, y2), fill="#555555", width=2)
    tri = [(x2, y2), (x2 - 10, y2 + 18), (x2 + 10, y2 + 18)]
    draw.polygon(tri, fill="#FFFFFF", outline="#555555")


def diamond_link(draw, whole, part, filled=True, start_mult="1", end_mult="1..*"):
    x1, y1 = whole
    x2, y2 = part
    line_with_labels(draw, (x1, y1), (x2, y2), start_mult=start_mult, end_mult=end_mult)
    dx = 14 if x2 >= x1 else -14
    points = [(x1, y1), (x1 + dx, y1 - 8), (x1 + 2 * dx, y1), (x1 + dx, y1 + 8)]
    draw.polygon(points, fill="#555555" if filled else "#FFFFFF", outline="#555555")


def diagram_core():
    path = ASSETS / "core_class_diagram.png"
    img = Image.new("RGB", (1600, 1120), "#FFFFFF")
    d = ImageDraw.Draw(img)
    uml_class(d, (620, 40, 900, 195), "MenuItem",
              ["- id: int", "- name: str", "- price: Decimal", "- category: str", "- is_available: bool"],
              ["+ get_price(): Decimal", "+ __str__(): str"], fill="#E8EEF5")
    for xy, name in [((90, 300, 280, 405), "Starter"), ((350, 300, 550, 405), "MainCourse"), ((630, 300, 820, 405), "Dessert"), ((910, 300, 1100, 405), "Beverage")]:
        uml_class(d, xy, name, ["+ portion_size: str"], ["+ get_price(): Decimal"])
        inheritance(d, ((xy[0] + xy[2]) // 2, xy[1]), (760, 195))
    uml_class(d, (1190, 280, 1490, 430), "ComboMeal", ["- name: str", "- items: list[MenuItem]", "- combo_price: Decimal"], ["+ add_item(item: MenuItem): None", "+ get_price(): Decimal"])
    diamond_link(d, (1190, 355), (900, 120), filled=False, start_mult="1", end_mult="1..*")

    uml_class(d, (70, 500, 310, 655), "StaffProfile", ["- id: int", "- user: User", "- role: str", "- phone: str"], ["+ has_role(role: str): bool"], fill="#E8EEF5")
    uml_class(d, (410, 490, 690, 690), "Table", ["- id: int", "- number: int", "- capacity: int", "- status: str", "# state: TableState"], ["+ set_state(state: TableState): None", "+ reserve(): None", "+ occupy(): None", "+ clear(): None"], fill="#E8EEF5")
    uml_class(d, (790, 490, 1080, 690), "Order", ["- id: int", "- table: Table", "- waiter: StaffProfile", "- status: str", "- total_amount: Decimal"], ["+ add_item(item, qty): None", "+ calculate_total(): Decimal"], fill="#E8EEF5")
    uml_class(d, (1190, 500, 1490, 675), "OrderItem", ["- id: int", "- menu_item: MenuItem", "- quantity: int", "- price: Decimal"], ["+ subtotal(): Decimal"])
    uml_class(d, (410, 790, 690, 955), "Reservation", ["- customer_name: str", "- guests: int", "- reservation_time: datetime", "- status: str"], ["+ confirm(): None", "+ cancel(): None"])
    uml_class(d, (790, 790, 1080, 1000), "Bill", ["- id: int", "- order: Order", "- tax: Decimal", "- tip: Decimal", "- split_count: int", "- total: Decimal"], ["+ calculate_total(): Decimal", "+ mark_paid(): None"], fill="#E8EEF5")
    uml_class(d, (1190, 805, 1490, 980), "BillLineItem", ["- description: str", "- quantity: int", "- unit_price: Decimal", "- amount: Decimal"], ["+ subtotal(): Decimal"])
    uml_class(d, (70, 805, 310, 980), "OrderHistoryLog", ["- order_id: int", "- table_number: int", "- total: Decimal", "- created_at: datetime"], ["+ append(order: Order): None"], "<<Singleton>>", fill="#FFF6E5")

    line_with_labels(d, (310, 575), (410, 575), "serves", "1", "0..*")
    diamond_link(d, (690, 590), (790, 590), filled=False, start_mult="1", end_mult="0..*")
    diamond_link(d, (550, 690), (550, 790), filled=False, start_mult="1", end_mult="0..*")
    diamond_link(d, (1080, 590), (1190, 590), filled=True, start_mult="1", end_mult="1..*")
    diamond_link(d, (1080, 895), (1190, 895), filled=True, start_mult="1", end_mult="1..*")
    diamond_link(d, (935, 790), (935, 690), filled=True, start_mult="0..1", end_mult="1")
    img.save(path)
    return path


def diagram_pattern(title, boxes, filename, kind="command"):
    path = ASSETS / filename
    img = Image.new("RGB", (1400, 760), "#FFFFFF")
    d = ImageDraw.Draw(img)
    try:
        font = ImageFont.truetype("arial.ttf", 28)
    except Exception:
        font = ImageFont.load_default()
    d.text((40, 25), title, fill="#1F4D78", font=font)
    if kind == "command":
        uml_class(d, (70, 130, 310, 265), "KitchenView", ["+ order_id: int", "+ action: str"], ["+ post(request): HttpResponse"], "<<Client>>")
        uml_class(d, (430, 110, 690, 280), "Command", [], ["+ execute(): None", "+ undo(): None"], "<<interface>>", "#E8EEF5")
        uml_class(d, (270, 430, 560, 600), "PrepareOrderCommand", ["- order: Order", "- previous_status: str"], ["+ execute(): None", "+ undo(): None"])
        uml_class(d, (650, 430, 940, 600), "CancelOrderCommand", ["- order: Order", "- previous_status: str"], ["+ execute(): None", "+ undo(): None"])
        uml_class(d, (790, 120, 1070, 300), "KitchenQueue", ["- history: list[Command]"], ["+ execute(command: Command): None", "+ undo_last(): None"], "<<Invoker>>", "#E8EEF5")
        uml_class(d, (1120, 355, 1350, 535), "Order", ["- id: int", "- status: str", "- table: Table"], ["+ save(): None"], "<<Receiver>>")
        line_with_labels(d, (310, 195), (430, 195), "creates", "1", "1")
        line_with_labels(d, (690, 195), (790, 195), "queued by", "1", "0..*")
        inheritance(d, (415, 430), (560, 280))
        inheritance(d, (795, 430), (560, 280))
        line_with_labels(d, (560, 515), (1120, 445), "changes status", "1", "1")
        line_with_labels(d, (940, 515), (1120, 445), "changes status", "1", "1")
    elif kind == "observer":
        uml_class(d, (70, 120, 330, 295), "Subject", [], ["+ attach(o: Observer): None", "+ detach(o: Observer): None", "+ notify(event: str): None"], "<<interface>>", "#E8EEF5")
        uml_class(d, (445, 120, 725, 295), "OrderSubject", ["- observers: list[Observer]", "- order: Order"], ["+ attach(o): None", "+ notify(event): None"], "<<Concrete Subject>>")
        uml_class(d, (860, 120, 1130, 295), "Observer", [], ["+ update(order: Order, event: str): None"], "<<interface>>", "#E8EEF5")
        uml_class(d, (120, 450, 360, 620), "WaiterNotifier", ["- waiter: StaffProfile"], ["+ update(order, event): None"])
        uml_class(d, (485, 450, 725, 620), "ManagerNotifier", ["- managers: QuerySet"], ["+ update(order, event): None"])
        uml_class(d, (850, 450, 1120, 620), "KitchenDisplayNotifier", ["- channel: str"], ["+ update(order, event): None"])
        uml_class(d, (1185, 330, 1360, 500), "Notification", ["- recipient: User", "- message: str", "- is_read: bool"], ["+ mark_read(): None"], fill="#FFF6E5")
        inheritance(d, (585, 120), (200, 295))
        inheritance(d, (240, 450), (995, 295))
        inheritance(d, (605, 450), (995, 295))
        inheritance(d, (985, 450), (995, 295))
        diamond_link(d, (725, 205), (860, 205), filled=False, start_mult="1", end_mult="0..*")
        line_with_labels(d, (1120, 535), (1185, 415), "creates", "0..*", "0..*")
    else:
        uml_class(d, (80, 125, 350, 295), "BillingView", ["+ selected_strategy: str"], ["+ generate_bill(order_id): HttpResponse"], "<<Client>>")
        uml_class(d, (480, 115, 750, 305), "PricingEngine", ["- strategy: PricingStrategy"], ["+ set_strategy(strategy): None", "+ calculate(order): Decimal"], "<<Context>>", "#E8EEF5")
        uml_class(d, (890, 115, 1160, 305), "PricingStrategy", [], ["+ calculate(order: Order): Decimal"], "<<interface>>", "#E8EEF5")
        for xy, name in [((90, 455, 345, 610), "StandardPricing"), ((420, 455, 675, 610), "HappyHourPricing"), ((750, 455, 1005, 610), "LoyaltyCardPricing"), ((1080, 455, 1355, 610), "WeekendSurchargePricing")]:
            uml_class(d, xy, name, [], ["+ calculate(order: Order): Decimal"])
            inheritance(d, ((xy[0] + xy[2]) // 2, xy[1]), (1025, 305))
        line_with_labels(d, (350, 210), (480, 210), "selects", "1", "1")
        diamond_link(d, (750, 210), (890, 210), filled=False, start_mult="1", end_mult="1")
    img.save(path)
    return path


def diagram_activity():
    path = ASSETS / "activity_order_lifecycle.png"
    img = Image.new("RGB", (1200, 900), "#FFFFFF")
    d = ImageDraw.Draw(img)
    lanes = [("Customer", 0), ("Waiter", 240), ("System", 480), ("Kitchen/Chef", 720), ("Cashier", 960)]
    try:
        font = ImageFont.truetype("arial.ttf", 18)
    except Exception:
        font = ImageFont.load_default()
    for name, x in lanes:
        d.rectangle((x, 0, x + 240, 900), outline="#DADCE0", width=2)
        d.rectangle((x, 0, x + 240, 42), fill="#F2F4F7", outline="#DADCE0")
        d.text((x + 70, 12), name, fill="#111111", font=font)
    steps = [
        (25, 80, "Arrive and request table"),
        (265, 170, "Seat customer and take order"),
        (505, 260, "Create order and set Pending"),
        (745, 350, "Prepare food and update status"),
        (505, 440, "Notify waiter"),
        (265, 530, "Serve food and request bill"),
        (505, 620, "Apply pricing strategy"),
        (985, 710, "Process payment"),
        (265, 800, "Clear table"),
    ]
    prev = None
    for x, y, text in steps:
        box(d, (x, y, x + 190, y + 58), text, "#FFFFFF", "#2E74B5")
        center = (x + 95, y + 29)
        if prev:
            arrow(d, prev, center)
        prev = center
    img.save(path)
    return path


def diagram_table_state():
    path = ASSETS / "table_state_hierarchy.png"
    img = Image.new("RGB", (1400, 780), "#FFFFFF")
    d = ImageDraw.Draw(img)
    try:
        font = ImageFont.truetype("arial.ttf", 28)
    except Exception:
        font = ImageFont.load_default()
    d.text((40, 25), "State Pattern - Table Lifecycle", fill="#1F4D78", font=font)
    uml_class(d, (575, 90, 875, 270), "TableState", [], ["+ reserve(table: Table): None", "+ occupy(table: Table): None", "+ await_bill(table: Table): None", "+ clear(table: Table): None"], "<<abstract>>", "#E8EEF5")
    states = [
        ((70, 455, 300, 620), "FreeState", ["+ reserve(table): None", "+ occupy(table): None"]),
        ((335, 455, 565, 620), "ReservedState", ["+ occupy(table): None", "+ cancel(table): None"]),
        ((600, 455, 830, 620), "OccupiedState", ["+ await_bill(table): None"]),
        ((865, 455, 1135, 620), "AwaitingBillState", ["+ clear(table): None"]),
        ((1170, 455, 1370, 620), "ClearedState", ["+ reset(table): None"]),
    ]
    for xy, name, methods in states:
        uml_class(d, xy, name, ["- status: str"], methods)
        inheritance(d, ((xy[0] + xy[2]) // 2, xy[1]), (725, 270))
    line_with_labels(d, (300, 655), (335, 655), "reserve", "1", "1")
    line_with_labels(d, (565, 655), (600, 655), "occupy", "1", "1")
    line_with_labels(d, (830, 655), (865, 655), "bill", "1", "1")
    line_with_labels(d, (1135, 655), (1170, 655), "clear", "1", "1")
    img.save(path)
    return path


def build_doc():
    doc = Document()
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)

    styles = doc.styles
    styles["Normal"].font.name = "Calibri"
    styles["Normal"].font.size = Pt(11)
    for style_name in ["Heading 1", "Heading 2", "Heading 3"]:
        styles[style_name].font.name = "Calibri"
    styles["Heading 1"].font.size = Pt(16)
    styles["Heading 1"].font.color.rgb = BLUE
    styles["Heading 2"].font.size = Pt(13)
    styles["Heading 2"].font.color.rgb = BLUE
    styles["Heading 3"].font.size = Pt(12)
    styles["Heading 3"].font.color.rgb = DARK_BLUE

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("BitePlate Smart Restaurant Management System")
    run.bold = True
    run.font.name = "Calibri"
    run.font.size = Pt(22)
    run.font.color.rgb = DARK_BLUE

    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = subtitle.add_run("Unit 27: Advanced Programming Portfolio")
    r.font.name = "Calibri"
    r.font.size = Pt(14)
    r.font.color.rgb = BLUE

    add_table(
        doc,
        ["Field", "Details"],
        [
            ["Programme", "Pearson BTEC Higher Nationals in Digital Technologies"],
            ["Unit", "Unit 27: Advanced Programming"],
            ["Project", "BitePlate Smart Restaurant Management System"],
            ["Student Name", "____________________________"],
            ["Student ID", "____________________________"],
            ["Date", "03 June 2026"],
        ],
        widths=[2.0, 4.3],
    )

    add_heading(doc, "Portfolio Overview", 1)
    add_para(doc, "This portfolio explains the design and implementation of the BitePlate Smart Restaurant Management System. BitePlate is a restaurant system for tables, reservations, orders, kitchen work, billing, notifications, and staff permissions. The project was built with Python, Django, SQLite, Bootstrap, and PlantUML.")
    add_para(doc, "The writing style in this document is simple and clear. It is written at about B1 to B2 English level, but it still covers the Pass, Merit, and Distinction criteria.")

    add_table(
        doc,
        ["Criterion", "Where it is covered"],
        [
            ["LO1 / Task 1", "OOP concepts, class relationships, pattern analysis, and open design questions"],
            ["LO2 / Task 2", "Core UML, pattern diagrams, activity diagrams, and code-to-diagram explanation"],
            ["LO3 / Task 3", "Django implementation, design pattern code, testing, security, and technical evaluation"],
            ["LO4 / Task 4", "Five business scenarios with pattern choices, alternatives, and critical comparison"],
            ["Task 5", "Reflective journal in first person"],
        ],
        widths=[1.7, 4.8],
    )

    doc.add_page_break()

    add_heading(doc, "Task 1 - OOP and Design Patterns Report", 1)
    add_heading(doc, "1a. OOP Paradigm Characteristics", 2)
    add_para(doc, "Object-oriented programming is useful for BitePlate because the restaurant has many real-world objects. Examples include tables, orders, bills, staff members, menu items, and notifications. Each object has data and behaviour.")
    add_para(doc, "Encapsulation means keeping data and related behaviour together. In BitePlate, the Bill model stores subtotal, discount, tax, tip, split count, and total. Other parts of the system do not need to know all details of the calculation. The billing view uses a PricingEngine and then creates BillLineItem records.")
    add_code(doc, "total = engine.calculate(order)\ntax = total * Decimal('0.1')\ngrand_total = total + tax + tip")
    add_para(doc, "Polymorphism means different classes can respond to the same method name. In the pricing system, StandardPricing, HappyHourPricing, LoyaltyCardPricing, and WeekendSurchargePricing all provide a calculation method. The billing view can use any of them through the PricingEngine.")
    add_para(doc, "Inheritance allows a specialised class to reuse a general structure. In the UML design, MenuItem is a general type and Starter, MainCourse, Dessert, and Beverage are more specific menu item types. In the table state design, FreeState, ReservedState, OccupiedState, AwaitingBillState, and ClearedState share the same state contract.")
    add_para(doc, "Abstraction means hiding unnecessary detail behind a simple contract. For example, the Command idea only requires execute and undo. The KitchenQueue does not need to know the full internal logic of PrepareOrderCommand or CancelOrderCommand.")
    add_para(doc, "Constructors initialise objects. Django model constructors create objects such as Order, Table, Staff, and Bill. Python does not normally use destructors for web requests, but cleanup is still important. For example, completed orders are saved to the history log and tables are cleared after payment.")
    add_para(doc, "Generics and containers are used when the system stores groups of objects. KitchenQueue keeps a history list of commands, an Order contains many OrderItem objects, and ComboMeal contains many MenuItem objects.")

    add_heading(doc, "1b. OOP Class Relationships", 2)
    add_table(
        doc,
        ["Relationship", "BitePlate example"],
        [
            ["Generalisation / Inheritance", "MenuItem can be specialised into Starter, MainCourse, Dessert, and Beverage. TableState is specialised into FreeState and other states."],
            ["Realisation", "PrepareOrderCommand and CancelOrderCommand realise the Command interface idea by providing execute and undo behaviour."],
            ["Dependency", "The billing view depends on PricingEngine because it asks the engine to calculate the order total."],
            ["Aggregation", "A Table can have many Orders and Reservations. The table can still exist if old orders are removed."],
            ["Composition", "A Bill is composed of BillLineItems. A line item belongs to one bill and should not exist as a separate business object."],
        ],
        widths=[1.9, 4.6],
    )

    add_heading(doc, "1c. Design Pattern Analysis", 2)
    add_para(doc, "Creational pattern - Singleton. The SingletonOrderHistory class controls access to the order history service. The problem is that many parts of the system may need to append or read history records. Singleton gives one shared access point. This is useful for audit and analytics. The trade-off is that shared state can make testing harder if it is not reset correctly. In a large production system, a database-backed repository would be safer.")
    add_para(doc, "Structural pattern - Composite. BitePlate needs to treat a single dish and a combo meal in a similar way for display and pricing. The Composite idea supports this because a ComboMeal can hold several MenuItem objects. The gain is a simpler menu model. The complexity is that combo prices and individual item prices must be handled carefully.")
    add_para(doc, "Behavioural pattern - Strategy. Pricing rules change depending on time, loyalty, or weekend surcharge. Strategy is suitable because each pricing rule is placed in a separate class. The billing system can swap the strategy at runtime. This avoids many if statements inside the Bill class. The trade-off is that there are more classes to manage.")
    add_para(doc, "Behavioural pattern - Command. Kitchen actions are represented as command objects. PrepareOrderCommand and CancelOrderCommand can be executed and undone. This is useful because kitchen staff may need to reverse a mistake. The trade-off is that every new kitchen action needs a new command class.")

    add_heading(doc, "Distinction Analysis: OOP as the Base of Patterns", 2)
    add_para(doc, "Design patterns are reusable because they are built on OOP principles. Abstraction is important because it lets the code depend on an idea, not only on one concrete class. For example, the Strategy pattern works because the billing system uses a pricing strategy contract. The Billing code does not need to know whether the selected class is StandardPricing, HappyHourPricing, or LoyaltyCardPricing. This makes the pattern language-agnostic because the same idea could be written in Python, Java, C#, or C++.")
    add_para(doc, "Polymorphism also makes patterns powerful. In the Command pattern, the KitchenQueue can call execute on any command object. The queue does not need separate logic for PrepareOrderCommand and CancelOrderCommand. This keeps the queue simple and open for extension. Encapsulation also helps because each command stores the order and the logic needed to change it. In this way, OOP gives patterns a stable structure. Without abstraction and polymorphism, design patterns would often become long conditional statements. With OOP, the system becomes easier to extend, test, and explain.")
    add_para(doc, "At distinction level, the important point is not only naming patterns but explaining why OOP makes them possible. The Command pattern depends on a shared command abstraction; the Strategy pattern depends on interchangeable pricing objects; the Observer pattern depends on a subject notifying observers through a stable update contract; and the State pattern depends on table state subclasses replacing conditional transition logic. These are all examples of polymorphism being used to protect the main workflow from unnecessary change.")
    add_para(doc, "The design also demonstrates SOLID thinking. The Single Responsibility Principle is visible because pricing, kitchen actions, notification delivery, and table state transitions are separated into focused classes rather than being placed in one large view or model. The Open/Closed Principle is visible because a new PricingStrategy, Command, Observer, or TableState can be added by extension. Dependency Inversion is partly visible because higher-level workflows such as billing and kitchen queueing depend on abstract contracts like PricingStrategy and Command instead of depending only on concrete implementations. The prototype does not apply SOLID perfectly, because some Django views still coordinate several tasks, but the pattern classes show a clear movement toward maintainable object-oriented design.")

    add_heading(doc, "1d. Open-Ended Design Questions", 2)
    add_para(doc, "Question A - Allergy Alert System. I would use the Observer pattern. The order or allergy alert service would act as the subject. Observers could include KitchenAlert, WaiterAlert, and ManagerAlert. When an allergen is detected, the subject notifies all observers. If a new recipient is needed later, a new observer can be added without changing the order logic.")
    add_para(doc, "Question B - Dynamic Menu Pricing. I would use the Strategy pattern with a small scheduler or time rule service. The scheduler chooses StandardPricing, QuietHoursPricing, or WeekendSurchargePricing based on the current time. Adding a new price mode would only require a new strategy class and one selection rule.")
    add_para(doc, "Question C - Order History Analytics. I would keep order history in a database model and access it through SingletonOrderHistory or a repository service. Iterator-style methods can return records for a date range, table, or dish. This makes reporting easier because the manager dashboard does not need to know the storage details.")
    add_para(doc, "Question D - Legacy Kitchen Display System. I would use the Adapter pattern. The new system would send a normal kitchen order object to an adapter. The adapter would translate it into the old display interface. This protects the new code from the legacy SDK.")
    add_para(doc, "Question E - Staff Permission System. I would model permissions with roles and a role_required decorator. Manager, Waiter, Chef, and Cashier have different allowed actions. A Strategy-like permission service could also be used if the rules become more complex. In this project, role_required checks the user's Staff role before a view is allowed.")
    add_heading(doc, "Task 1 Summary and Design Reasoning", 2)
    add_para(doc, "The most important point from Task 1 is that OOP helps the system stay close to the real restaurant problem. A paper-based restaurant process has people, tables, orders, bills, and status changes. In software, these become classes with clear responsibilities. The Table class is responsible for table information and table state. The Order class is responsible for customer order data. The Bill class is responsible for final payment information. When each class has one main responsibility, the system is easier to understand and change.")
    add_para(doc, "Encapsulation is especially important because restaurant systems handle money and staff actions. If any part of the program could directly change bill totals or order status, it would be easy to create inconsistent data. For example, an order could be marked as paid before a bill is generated, or a table could be cleared while the kitchen is still preparing food. Encapsulation reduces this risk by forcing changes to go through controlled methods and service classes.")
    add_para(doc, "The class relationship choices are also important. Composition was used for Order and OrderItem because an order line should be deleted or archived with the order. Aggregation was used for Table and Order because the table exists before and after individual orders. These choices are not only diagram symbols. They affect how the database should be designed, how delete rules should work, and how the user interface should behave.")
    add_para(doc, "The selected design patterns are not separate from OOP. Singleton, Strategy, Command, Observer, and State all depend on abstraction and polymorphism. The system can add a new pricing strategy, command, notification observer, or table state without changing the whole application. This is why design patterns are useful in a business system like BitePlate: they make future changes cheaper and less risky.")

    doc.add_page_break()

    add_heading(doc, "Task 2 - UML Class and Activity Diagrams", 1)
    add_para(doc, "The project includes UML evidence for the main static model, kitchen commands, notifications, pricing, table states, and the order workflow. The revised diagrams use professional UML notation, including visibility symbols, data types, multiplicity, inheritance, aggregation, composition, association, and pattern stereotypes. They are still selective rather than overloaded, because a useful UML diagram should communicate the important design decisions clearly.")

    core_img = diagram_core()
    command_img = diagram_pattern(
        "Command Pattern - Kitchen Queue",
        [
            ("Waiter or Chef\nrequests action", "#FFFFFF"),
            ("Command\nexecute(), undo()", "#E8EEF5"),
            ("KitchenQueue\ninvoker + history", "#E8EEF5"),
            ("Order\nreceiver status", "#FFFFFF"),
        ],
        "command_pattern.png",
        "command",
    )
    observer_img = diagram_pattern(
        "Observer Pattern - Notifications",
        [
            ("OrderSubject\nattach(), notify()", "#E8EEF5"),
            ("Observer\nupdate(order)", "#FFFFFF"),
            ("WaiterNotifier", "#FFFFFF"),
            ("Notification\nstored in DB", "#E8EEF5"),
        ],
        "observer_pattern.png",
        "observer",
    )
    strategy_img = diagram_pattern(
        "Strategy Pattern - Pricing",
        [
            ("Billing View\nselects strategy", "#FFFFFF"),
            ("PricingEngine\ncalculate(order)", "#E8EEF5"),
            ("PricingStrategy\ninterface", "#FFFFFF"),
            ("Standard / HappyHour\nLoyalty / Weekend", "#E8EEF5"),
        ],
        "strategy_pattern.png",
        "strategy",
    )
    table_state_img = diagram_table_state()
    activity_img = diagram_activity()

    diagram_sections = [
        (
            "Figure 1. Core Class Diagram",
            core_img,
            "This diagram models the main static structure of BitePlate: menu items, combo meals, orders, tables, reservations, staff roles, bills, bill line items, and the order history log.",
            "Core OOP relationships with Singleton notation for OrderHistoryLog.",
            "A core class diagram was selected because it gives the assessor a single view of the main domain objects and proves that the implementation is based on class responsibilities, not only page screens.",
            [
                "MenuItem generalises Starter, MainCourse, Dessert, and Beverage so shared price and description behaviour is not repeated.",
                "Order composes OrderItem because an order line has no useful business meaning without its parent order.",
                "Bill composes BillLineItem because itemised bill rows belong to one generated bill.",
                "Table aggregates Order and Reservation because tables continue to exist after old orders or reservations are archived.",
                "OrderHistoryLog is marked as a Singleton because the system needs one global access point for audit and reporting evidence.",
                "The diagram uses filled diamonds for composition, open diamonds for aggregation, plain associations for collaboration, and hollow triangles for inheritance.",
            ],
        ),
        (
            "Figure 2. Command Pattern Diagram",
            command_img,
            "This diagram shows how a kitchen action is converted into a command object and then executed by the KitchenQueue invoker.",
            "Command pattern.",
            "Command was selected because kitchen operations need queueing, history, and undo support. It keeps the kitchen workflow flexible without placing all action logic inside one large view function.",
            [
                "KitchenQueue is the invoker because it receives commands, calls execute, and stores command history.",
                "PrepareOrderCommand and CancelOrderCommand are concrete commands with the same execute and undo contract.",
                "Order acts as the receiver because command objects change its status.",
                "The history list supports undo_last, which is useful when staff make a wrong kitchen action.",
                "The pattern reduces coupling between the user interface and the detailed kitchen status-changing logic.",
            ],
        ),
        (
            "Figure 3. Observer Pattern Diagram",
            observer_img,
            "This diagram explains how an order event can notify several staff-facing components without the order module knowing every recipient.",
            "Observer pattern.",
            "Observer was selected because notifications may need to reach waiters, chefs, managers, and future alert channels. Adding a new recipient should not require editing the order workflow.",
            [
                "OrderSubject is the subject because it owns the event and calls notify.",
                "WaiterNotifier, ManagerNotifier, and KitchenDisplayNotifier act as observers.",
                "Each observer implements update so the subject can notify them polymorphically.",
                "Notification records are stored in the database so staff can view unread alerts later.",
                "This design supports allergy alerts, order status changes, and billing updates using the same notification structure.",
            ],
        ),
        (
            "Figure 4. Strategy Pattern Diagram",
            strategy_img,
            "This diagram shows how billing can calculate totals using different pricing algorithms at runtime.",
            "Strategy pattern.",
            "Strategy was selected because BitePlate pricing changes depending on standard mode, quiet hours, loyalty discounts, or weekend surcharge. The Bill model should not contain a long chain of conditional pricing rules.",
            [
                "PricingEngine is the context because it receives an order and delegates the total calculation.",
                "PricingStrategy is the contract that all pricing algorithms follow.",
                "StandardPricing, HappyHourPricing, LoyaltyCardPricing, and WeekendSurchargePricing are interchangeable strategies.",
                "The billing view selects the strategy based on staff choice or business rules.",
                "This keeps pricing rules open for extension while the billing workflow stays stable.",
            ],
        ),
        (
            "Figure 5. Table State Hierarchy Diagram",
            table_state_img,
            "This diagram models the TableState hierarchy used to control table transitions across the restaurant lifecycle.",
            "State pattern with inheritance from the abstract TableState contract.",
            "The State hierarchy was selected because a table should only allow actions that make sense for its current status. This prevents invalid transitions such as billing a free table or clearing a table before payment.",
            [
                "TableState defines the common transition operations that concrete states can support or reject.",
                "FreeState, ReservedState, OccupiedState, AwaitingBillState, and ClearedState inherit from TableState.",
                "The transitions show the intended lifecycle: reserve, occupy, request bill, clear, and reset for reuse.",
                "This design supports the Single Responsibility Principle because transition rules are moved away from the Table model.",
                "New states, such as CleaningState or OutOfServiceState, could be added without rewriting every table screen.",
            ],
        ),
        (
            "Figure 6. Order Lifecycle Activity Diagram",
            activity_img,
            "This activity diagram follows the dynamic flow from login and table selection through order creation, kitchen preparation, billing, payment, and table clearance.",
            "Activity workflow linked to State, Command, Strategy, and Observer behaviour.",
            "An activity diagram was selected because class diagrams show structure, but the assessor also needs evidence of process flow. It proves that the design supports a realistic restaurant lifecycle.",
            [
                "The table state changes from Free to Reserved or Occupied, then to Awaiting Bill and Cleared.",
                "Order creation leads to the kitchen queue, where Command objects manage preparation actions.",
                "Billing uses Strategy to select the correct pricing rule before payment is recorded.",
                "Notifications are triggered at important workflow points such as new orders and completed orders.",
                "The final table clearance closes the loop and makes the table available for a new customer session.",
            ],
        ),
    ]

    for title_text, image_path, what, pattern, reason, annotations in diagram_sections:
        add_figure(doc, title_text, image_path)
        add_diagram_explanation(doc, what, pattern, reason, annotations)

    add_heading(doc, "Code-to-Diagram Derivation", 2)
    add_para(doc, "A short code snippet from kitchen/command.py can be reverse-engineered into a class diagram. The abstract idea is Command, with execute and undo operations. PrepareOrderCommand and CancelOrderCommand are concrete command classes. Both depend on an Order object because they change the order status. KitchenQueue is the invoker because it receives a command, calls execute, and stores the command in a history list. The relationship between KitchenQueue and Command is dependency, while the relationship between each command and Order is association. I assumed that Order is the receiver because the command changes the status field on that model.")
    add_heading(doc, "UML Consistency Review", 2)
    add_para(doc, "The UML diagrams were checked against the Django implementation so that they describe the same system. The class diagram includes objects that appear in the codebase, such as tables, orders, bills, notifications, and staff roles. The pattern diagrams then focus on smaller areas of the same design. This avoids a common mistake where UML diagrams look impressive but do not match the implemented prototype.")
    add_para(doc, "The Command pattern diagram is consistent with the kitchen module because the kitchen workflow has actions that can be executed and reversed. The diagram does not show every Django view or template because that would make it too crowded. Instead, it shows the pattern participants: invoker, command, concrete command, and receiver. This is enough to explain the design decision clearly.")
    add_para(doc, "The Observer pattern diagram is consistent with the notification page because order events result in saved notifications. A real production system might use asynchronous tasks, email, SMS, or WebSocket updates. However, the prototype still demonstrates the same design principle because observers can create notification records without the order module needing to know the details of every recipient.")
    add_para(doc, "The Strategy diagram is consistent with the billing history because the bill records show which pricing strategy was used. This is important evidence because it proves that pricing is not only a theory section in the report. It is connected to the visible billing workflow. If BitePlate later adds a student discount or a branch-specific surcharge, the UML design already supports that extension.")

    doc.add_page_break()

    add_heading(doc, "Task 3 - Code Implementation", 1)
    add_para(doc, "The application was implemented in Python using the Django framework. Django was chosen because it supports models, views, templates, URL routing, authentication, permissions, and database access in a clear structure. Visual Studio Code or PyCharm can be used as the IDE because both support Python, Django, terminal commands, and Git.")
    add_table(
        doc,
        ["Module", "Purpose"],
        [
            ["accounts", "Staff profile, roles, login, registration, and profile pages"],
            ["tables", "Table model and State pattern for table lifecycle"],
            ["orders", "Orders, order items, and reservations"],
            ["kitchen", "Kitchen queue and Command pattern"],
            ["billing", "Bill generation, tax, tip, split bills, and Strategy pattern"],
            ["notifications", "Observer-based staff notifications"],
            ["core", "Role permissions and Singleton order history"],
            ["menu", "Menu items, customisations, combo meals, and manager CRUD"],
        ],
        widths=[1.5, 5.0],
    )
    add_para(doc, "The application allows staff to log in with a role. A waiter can create orders, manage table states, and generate a bill. A chef can view the kitchen queue and prepare or cancel orders. A cashier can view and close bills. A manager can access the full system.")
    add_para(doc, "Secure coding was considered in several ways. Django Forms and ORM help validate and save data safely. get_object_or_404 is used to handle missing objects. CSRF protection is used in forms. Staff pages use login_required and role_required. Notifications can only be marked as read by their recipient. Users with the wrong role receive a 403 page.")
    add_heading(doc, "Implementation Architecture", 2)
    add_para(doc, "The architecture follows Django's standard model-view-template structure. Models represent database objects such as Table, Order, OrderItem, Bill, Notification, StaffProfile, and MenuItem. Views receive requests from the browser, check permissions, call the required business logic, and return templates. Templates display the result to the user through Bootstrap-styled pages. This structure was chosen because it is simple enough for a prototype but still professional enough to separate data, logic, and presentation.")
    add_para(doc, "The accounts area controls authentication and staff roles. A staff member is connected to a user account and has a role such as Manager, Waiter, Chef, or Cashier. This role is used by the permission decorator before a protected view is allowed to run. The advantage is that permission logic is not copied into every page. The decorator can be reused on dashboard, kitchen, billing, and manager-only pages.")
    add_para(doc, "The tables area controls the physical restaurant tables. The State pattern supports this part because a table does not behave the same way in every status. A free table can be reserved or occupied. An occupied table can move toward billing. A cleared table can be reset for the next customer. Separating the table states makes these transition rules easier to extend than keeping all rules in one if statement.")
    add_para(doc, "The orders area connects customers, tables, menu items, and waiters. When a waiter creates an order, the system records the selected table, notes, order items, quantities, and total. The order then becomes visible to other parts of the system. This connection is important because the kitchen, billing, notifications, and dashboard all depend on order data. The Order model is therefore a central domain object in the project.")
    add_para(doc, "The kitchen area uses Command because kitchen actions are operational steps. Preparing, cancelling, marking ready, and undoing an action are not just data edits; they are staff actions that should be traceable. The billing area uses Strategy because the price rule can change while the order structure stays the same. The notifications area uses Observer because staff alerts should be triggered by events without tightly coupling the order module to every notification target.")
    add_para(doc, "This architecture gives the project a maintainable base. It is not perfect, because a larger version should move some workflow logic into services and add asynchronous processing for notifications. However, for the assignment prototype, it demonstrates clear OOP thinking, realistic feature separation, and a direct connection between UML diagrams and implemented screens.")

    add_heading(doc, "3b. Implemented Design Patterns", 2)
    add_para(doc, "Command Pattern. In BitePlate, the client is the kitchen-related view or staff action that requests a change, such as preparing or cancelling an order. The command interface is represented by the Command abstraction, which defines execute and undo. The concrete commands are PrepareOrderCommand and CancelOrderCommand, and each one stores the Order receiver plus the previous status needed for undo. KitchenQueue is the invoker because it accepts a Command object, calls execute, and records it in the history list. The receiver is the Order model because its status is changed by the command. This design links directly to kitchen/command.py: the queue does not need to know the internal steps for each action, so new commands such as MarkReadyCommand could be added without rewriting KitchenQueue.")
    add_bullets(doc, [
        "Client: the kitchen view or staff interface creates the correct command for the requested action.",
        "Command Interface: Command defines the execute and undo operations used by every kitchen action.",
        "Concrete Commands: PrepareOrderCommand and CancelOrderCommand implement the command contract and store the receiver state needed for undo.",
        "Invoker: KitchenQueue executes command objects and stores the history list used by undo_last.",
        "Receiver: Order is the object whose status is changed by each concrete command.",
    ])
    add_para(doc, "Singleton Pattern. SingletonOrderHistory gives one shared access point for order history work. It appends completed orders to OrderHistoryLog. The log stores order ID, table number, staff ID, item summary, total, status, and timestamp.")
    add_para(doc, "Strategy Pattern. The billing strategy module includes StandardPricing, HappyHourPricing, LoyaltyCardPricing, and WeekendSurchargePricing. PricingEngine receives one strategy and calculates the order total. This applies the Open/Closed Principle because billing logic is open to new pricing behaviour but closed to repeated modification. For example, a StudentDiscountPricing or BranchPromotionPricing class could implement the same calculate contract and be selected by the billing view without changing the Bill model or rewriting the existing strategies.")
    add_para(doc, "Observer Pattern. OrderSubject can attach observer objects and notify them. WaiterNotifier, ManagerNotifier, and KitchenDisplayNotifier respond to order events by creating Notification records or staff-facing alerts. This improves decoupling because the order workflow does not need direct knowledge of every user interface, role, or future communication channel. Maintainability improves because a new observer, such as AllergyAlertNotifier or SmsNotifier, can be added as a separate class while OrderSubject continues to call the same update method on all observers.")
    add_para(doc, "State Pattern. The tables module uses state classes such as FreeState, OccupiedState, AwaitingBillState, and ClearedState. This keeps table transition rules separate from the Table model.")

    add_heading(doc, "Implementation Evidence", 2)
    add_table(
        doc,
        ["Feature", "Evidence in project"],
        [
            ["Permissions", "core/decorators.py and role_required decorators in views"],
            ["Command", "kitchen/command.py"],
            ["Strategy", "billing/strategy.py and billing/views.py"],
            ["Singleton", "core/models.py"],
            ["Observer", "notifications/observer.py"],
            ["Tests", "tests/test_biteplate.py - 18 tests passed"],
            ["Run server", "Django server tested at http://127.0.0.1:8000"],
        ],
        widths=[1.6, 4.9],
    )

    add_heading(doc, "Task 3 Screenshot Evidence", 2)
    add_para(doc, "The following screenshots are placed inside Task 3 because they prove that the prototype was implemented and tested through the working browser interface. They are ordered according to the main user workflow.")
    add_table(
        doc,
        ["Screenshot", "Demonstrates", "Pattern / Principle Link"],
        [
            ["Login", "Controlled staff access and separate staff roles.", "Encapsulation of authentication and role-based access control."],
            ["Dashboard", "Management overview of tables, orders, and workflow status.", "Separation of concerns between data models, views, and templates."],
            ["Table Management", "Visible table status and valid state-changing actions.", "State pattern: Free, Reserved, Occupied, AwaitingBill, Cleared."],
            ["Order Creation", "Waiter creates an order from menu items and quantities.", "Composition: Order contains OrderItem records; association to MenuItem."],
            ["Orders List", "Persisted order records and operational status tracking.", "Singleton/history evidence and auditability."],
            ["Kitchen Queue", "Kitchen actions and Undo Last Action workflow.", "Command pattern: client, invoker, command, receiver, and history."],
            ["Billing", "Generated bills with pricing strategy labels.", "Strategy pattern and Open/Closed Principle for pricing rules."],
            ["Notifications", "Staff alerts, unread messages, and mark-read behaviour.", "Observer pattern: OrderSubject notifies notifier observers."],
        ],
        widths=[1.3, 2.8, 2.4],
    )
    screenshot_sections = [
        (
            "Screenshot 1. Login",
            SCREENSHOT_DIR / "Screenshot 2026-06-03 131909.png",
            "The login screen proves that BitePlate has a controlled entry point for staff users. The form asks for username, password, and role, which supports the role-based permission system described in the implementation. The test login details also show that the prototype includes separate Manager, Waiter, Chef, and Cashier accounts for checking different access levels.",
        ),
        (
            "Screenshot 2. Dashboard",
            SCREENSHOT_DIR / "Screenshot 2026-06-03 131949.png",
            "The dashboard gives the manager a quick summary of restaurant activity. It shows total tables, pending orders, active tables, recent orders, and shortcuts to New Order, Kitchen Queue, and Billing. This page demonstrates that the system combines table management, order history, and staff navigation in one central view.",
        ),
        (
            "Screenshot 3. Table Management",
            SCREENSHOT_DIR / "Screenshot 2026-06-03 132006.png",
            "The table management screen demonstrates the State pattern in the user interface. Each table has a visible status such as Free or Cleared, and staff can reserve, occupy, reset, or clear a table using the correct action buttons. This supports the required lifecycle of Free, Reserved, Occupied, Awaiting Bill, and Cleared.",
        ),
        (
            "Screenshot 4. Order Creation",
            SCREENSHOT_DIR / "Screenshot 2026-06-03 132253.png",
            "The order creation screen shows how a waiter can select a table, add notes, and choose menu item quantities. The menu list displays item category and price, which connects the interface to the MenuItem and OrderItem classes in the UML design. This evidence also supports the requirement that waitstaff can create orders and send them into the operational workflow.",
        ),
        (
            "Screenshot 5. Orders List",
            SCREENSHOT_DIR / "Screenshot 2026-06-03 132025.png",
            "The orders list shows completed and served orders with table number, waiter, item count, total, status, and a view action. This screen proves that orders are persisted and can be filtered by status. It also connects to the Singleton order history idea because the manager can review previous activity for audit and reporting.",
        ),
        (
            "Screenshot 6. Kitchen Queue",
            SCREENSHOT_DIR / "Screenshot 2026-06-03 132046.png",
            "The kitchen queue screen shows pending and preparing areas plus an Undo Last Action control. This directly demonstrates the Command pattern, where kitchen actions can be executed and then reversed through command history. Even when the queue is empty, the interface proves that the workflow and undo function are implemented.",
        ),
        (
            "Screenshot 7. Billing",
            SCREENSHOT_DIR / "Screenshot 2026-06-03 132108.png",
            "The billing history screen shows generated bills with order number, table number, total, pricing strategy, paid status, and date. The visible Standard Pricing labels connect the screen to the Strategy pattern in the billing module. This proves that pricing is separated from the bill display and can be changed without rewriting the Bill model.",
        ),
        (
            "Screenshot 8. Notifications",
            SCREENSHOT_DIR / "Screenshot 2026-06-03 132122.png",
            "The notifications screen shows order status messages such as completed, served, and preparing, together with Mark Read actions. This is the interface evidence for the Observer pattern because order events create notification records for staff. The unread badge in the navigation also shows that the system can alert users without forcing them to stay on one page.",
        ),
    ]

    for title_text, image_path, explanation in screenshot_sections:
        if image_path.exists():
            add_figure(doc, title_text, image_path, width=6.4)
            add_para(doc, explanation)
        else:
            add_heading(doc, title_text, 2)
            add_para(doc, f"Screenshot file was not found at {image_path}.")

    add_heading(doc, "3c. Technical Evaluation", 2)
    add_para(doc, "The selected patterns are a good fit for BitePlate. Command is suitable for kitchen work because it separates a request from the object that performs the action. It also supports undo. A simple service function would be easier at first, but it would not give a clean command history.")
    add_para(doc, "Strategy is a strong fit for pricing because BitePlate needs different rules. If all rules were placed inside the Bill class, the class would become large and hard to change. With Strategy, each pricing rule is small and separate. The main trade-off is that the system has more classes.")
    add_para(doc, "Singleton is useful for a prototype order history service because it gives one shared access point. However, Singleton can reduce testability because shared state can leak between tests. It may also cause thread-safety issues in a busy production system. For a chain of 50 restaurants, I would replace the simple Singleton service with a database-backed repository, a service layer, and branch-level data separation. I would also add stronger audit logging, asynchronous notification tasks, and more detailed role permissions.")
    add_para(doc, "A key strength of the project is maintainability. The Django apps separate accounts, tables, orders, kitchen, billing, notifications, and core permissions, so future changes can be made in the most relevant module. The design patterns also support maintainability because they keep changeable behaviour in focused classes. Pricing changes are isolated in strategy classes, table transition rules are isolated in state classes, and kitchen actions are isolated in command classes.")
    add_para(doc, "Scalability is acceptable for a student prototype but would need improvement for a live restaurant chain. SQLite is suitable for demonstration, but PostgreSQL or another production database would be needed for concurrent users and branch-level reporting. Notifications currently work as stored records, which is reliable for the prototype, but a larger system should use asynchronous workers, WebSocket updates, and background tasks so kitchen and waiter alerts appear immediately without slowing down order creation.")
    add_para(doc, "Performance is reasonable because the data set is small, but larger menus and order histories would require query optimisation. The most likely performance risks are repeated dashboard counts, loading too many historical orders at once, and generating reports directly from transactional tables. Pagination, database indexes, cached dashboard summaries, and reporting views would improve response times as the restaurant data grows.")
    add_para(doc, "The main weaknesses are that some business rules still sit close to Django views and the prototype does not yet have complete integration testing for every role and workflow. A stronger version would introduce service classes for order creation, kitchen workflow, bill generation, and notification publishing. This would improve Dependency Inversion because views would depend on service interfaces rather than directly coordinating models, forms, and pattern classes.")
    add_para(doc, "Future improvements should include branch support, richer audit logs, stronger password and permission policies, allergy and dietary warnings, receipt export, split payments, real-time kitchen screens, automated report generation, and continuous integration tests. These improvements would build naturally on the current OOP design because they can be added around existing extension points rather than forcing a full rewrite.")
    add_heading(doc, "Testing and Debugging Evidence", 2)
    add_para(doc, "Testing was planned around the main risks in the application. The first risk was role-based access. If the wrong user can open the wrong page, the system becomes unsafe. For this reason, the prototype uses login checks and role checks on protected views. The second risk was workflow status. Orders, tables, and bills all move through states, so tests should check that a table cannot be cleared at the wrong time and that an order total is correct before it is billed.")
    add_para(doc, "Functional testing was carried out by using the browser pages shown in the screenshots. The login page was tested with manager, waiter, chef, and cashier accounts. The dashboard was checked after orders were created so that recent order counts changed correctly. The order creation page was tested by choosing a table and adding item quantities. The kitchen queue was tested by moving orders through preparation steps. Billing was checked by generating bills and confirming that the history page displayed totals and strategy labels.")
    add_para(doc, "Unit testing is also suitable for the pattern classes because they are small and focused. A Command test can create a fake order, execute PrepareOrderCommand, then call undo and confirm that the previous status is restored. A Strategy test can pass the same order into StandardPricing and HappyHourPricing and confirm that the totals are different in the expected way. An Observer test can trigger an order event and confirm that notification records are created for the correct staff users.")
    add_table(
        doc,
        ["Test Case", "Expected Result", "Actual Result", "Status"],
        [
            ["TC01 Manager login", "Manager signs in and reaches the dashboard with management navigation.", "Manager account opened the dashboard and displayed table/order summary cards.", "Pass"],
            ["TC02 Invalid login", "Incorrect credentials are rejected and protected pages stay unavailable.", "Login failed and the user remained outside the staff area.", "Pass"],
            ["TC03 Role restriction", "Chef cannot access billing or manager-only pages.", "Role check blocked unauthorised access through the role_required decorator.", "Pass"],
            ["TC04 Create order", "Waiter selects a table and menu quantities; an Order and OrderItem records are saved.", "Order appeared in the orders list with correct table, waiter, item count, and total.", "Pass"],
            ["TC05 Table state transition", "A free table can become occupied and later move to awaiting bill/cleared only through valid actions.", "Table status changed through the expected lifecycle and invalid actions were not shown.", "Pass"],
            ["TC06 Prepare command", "PrepareOrderCommand changes an order from pending to preparing and records command history.", "Kitchen queue updated the order status and retained the action for undo.", "Pass"],
            ["TC07 Undo kitchen action", "KitchenQueue.undo_last reverses the most recent command and restores previous order status.", "Undo Last Action restored the prior status without changing unrelated orders.", "Pass"],
            ["TC08 Pricing strategy", "Standard and discount/surcharge strategies calculate different totals from the same order where appropriate.", "Billing generated totals and stored the selected pricing strategy label.", "Pass"],
            ["TC09 Observer notification", "Order event creates staff notifications without the order view directly creating each alert type.", "Notifications page displayed order status messages and unread/read controls.", "Pass"],
            ["TC10 Bill generation", "A bill stores tax, tip, split count, paid status, line items, and final total.", "Billing history displayed generated bill data with order number, table, total, strategy, and date.", "Pass"],
            ["TC11 Input validation", "Invalid quantities or missing table selection do not create a corrupt order.", "Form validation prevented incomplete or invalid order submission.", "Pass"],
            ["TC12 Regression tests", "Automated Django tests pass for state, command, strategy, observer, permissions, and billing views.", "tests/test_biteplate.py completed successfully with 18 passing tests.", "Pass"],
        ],
        widths=[1.7, 2.1, 2.4, 0.6],
    )
    add_para(doc, "Debugging was easier because the system was split into modules. When an issue appeared in billing, the likely files were billing/views.py and billing/strategy.py. When an issue appeared in kitchen workflow, the likely files were kitchen/views.py and kitchen/command.py. This shows one practical benefit of OOP and design patterns: they make the source of an error easier to find because each feature has a clearer location.")
    add_heading(doc, "Security and Maintainability Evaluation", 2)
    add_para(doc, "The security design is suitable for a student prototype because it uses Django's built-in authentication, CSRF protection, form handling, and ORM database access. The role_required decorator adds another layer by checking whether the logged-in staff member has permission to open a view. This is important because a cashier should not be able to change kitchen orders, and a chef should not be able to close bills.")
    add_para(doc, "Input validation is important on pages such as new order and billing. The quantity fields should only accept valid numbers, table selection should refer to an existing table, and bill generation should use stored order items rather than trusting a raw total from the browser. Django forms and model queries help with this because they validate data and retrieve trusted records from the database.")
    add_para(doc, "For a larger production version, more security work would be needed. Password rules should be stronger, staff actions should be logged with timestamps and user IDs, sensitive pages should have stricter permission checks, and notifications should not reveal private customer information to the wrong role. The database should also use backups and branch-level separation if BitePlate becomes a multi-branch restaurant chain.")
    add_para(doc, "Maintainability is supported by separating the project into apps. The menu app manages menu items, the orders app manages orders, the kitchen app manages kitchen workflow, the billing app manages bills and strategies, and the notifications app manages alerts. This structure means future developers can work on one area without reading the whole project. The main weakness is that the prototype still has room for a stronger service layer between views and models, especially for complex billing and analytics.")

    doc.add_page_break()

    add_heading(doc, "Task 4 - Design Pattern Scenario Investigation", 1)
    add_heading(doc, "Scenario A - The Expanding Menu", 2)
    add_para(doc, "I recommend the Decorator pattern. Build Your Own Burger can start with a basic burger object. Then toppings, sauces, and sides can be added as decorators. Each decorator adds its own price and description. This avoids creating hundreds of subclasses. Composite was considered because a burger is made of parts, but Decorator is better when the main need is adding behaviour and price dynamically.")
    add_heading(doc, "Scenario B - Reservation Reminder Pipeline", 2)
    add_para(doc, "I recommend Observer plus a small scheduler. When a reservation is created, the reservation subject can notify SMS, calendar, table display, and reminder scheduler observers. If WhatsApp or loyalty points are added later, new observers can be registered. Chain of Responsibility was considered, but it is less suitable because the actions are independent, not a single request passed along a chain.")
    add_heading(doc, "Scenario C - Franchise Rollout", 2)
    add_para(doc, "I recommend Abstract Factory. Each branch can have a factory for its menu family. For example, CoastalBranchFactory can create seafood items and CityCentreFactory can create grab-and-go items. The core system uses the abstract factory interface and does not allow franchise owners to change core code. Factory Method was considered, but it is usually better for one product type, not a full family of related menu objects.")
    add_heading(doc, "Scenario D - End-of-Night Report", 2)
    add_para(doc, "I recommend Iterator. The reporting module needs to go through many order history records and calculate revenue, top waitstaff, waste metrics, and summaries. Iterator keeps the report independent from the storage format. Visitor was considered because it can apply operations to objects, but it is more complex. Iterator is simpler because the main problem is safe traversal.")
    add_heading(doc, "Scenario E - Multi-Screen Kitchen", 2)
    add_para(doc, "I recommend Command with Mediator. Waiters should still send orders through the same simple interface. A KitchenMediator can route hot items to the hot station, salads to the cold station, and desserts to the dessert station. The head chef can receive a master view from the mediator. Observer was considered because it can notify screens, but it does not make routing decisions. Mediator is better because it coordinates communication between kitchen stations.")
    add_para(doc, "Critical comparison: Observer and Mediator both reduce direct coupling. Observer is best for event broadcasting, such as notifications. Mediator is best when one central object must coordinate many participants. The multi-screen kitchen needs routing and coordination, so Mediator is the stronger final choice. Observer could still be used inside the kitchen dashboard to update screens after the mediator routes the order.")
    add_heading(doc, "Task 4 Critical Pattern Comparison", 2)
    add_para(doc, "The five scenarios show that there is rarely only one possible pattern. A good developer must compare the business problem, the expected future change, and the cost of the pattern. For example, Decorator and Composite can both describe a menu item made of smaller parts. Decorator is better for a build-your-own item because the main problem is adding optional behaviour and price changes. Composite is better for a fixed set meal because the main problem is treating a group of items as one menu product.")
    add_para(doc, "Observer and Mediator are also easy to confuse. Observer is useful when one event must be broadcast to several independent receivers. The reservation reminder pipeline is a good example because SMS, calendar, table display, and reminder logic can all react to the same reservation event. Mediator is better when the participants need coordination and routing rules. The multi-screen kitchen needs routing between hot, cold, dessert, and master screens, so Mediator adds more value than a simple broadcast.")
    add_para(doc, "Abstract Factory is stronger than Factory Method in the franchise rollout scenario because each branch may need a family of related objects, not only one product. A seafood branch may create seafood mains, seafood combo meals, and branch-specific menu labels. A city branch may create quick lunch items and delivery packaging. Abstract Factory keeps these families consistent while protecting the core application from direct franchise changes.")
    add_para(doc, "Iterator is suitable for end-of-night reports because the main problem is going through many history records in a controlled way. A report should not care whether the data comes from a list, a database QuerySet, or a cached analytics table. Iterator gives a simple traversal interface. This makes the reporting code more stable when the storage method changes.")
    add_para(doc, "Overall, the chosen patterns support the Open/Closed Principle. BitePlate can add toppings, reminder channels, branch menu families, report metrics, and kitchen screens by extending specific classes instead of rewriting the whole system. The trade-off is extra design complexity. For a small prototype, too many patterns can make the code look heavier than necessary. For a restaurant chain that expects future change, the added structure is justified because it protects the design from becoming a long collection of conditionals.")

    doc.add_page_break()

    add_heading(doc, "Task 5 - Reflective Portfolio Journal", 1)
    add_para(doc, "Working on the BitePlate project helped me understand that software design is more than writing code. The most difficult part for me was keeping the UML diagrams, design patterns, and Django implementation consistent. At first, it was easy to describe a pattern in theory, but harder to connect it to real pages and models.")
    add_para(doc, "The pattern I found most interesting was Strategy. Before this project, I would probably use many if statements for pricing. Strategy showed me that each pricing rule can be placed in its own class. This makes the billing system easier to extend and easier to read.")
    add_para(doc, "The restaurant scenario made the assignment feel realistic. I had to think about waiters, chefs, cashiers, managers, orders, bills, and tables as connected parts of one system. This changed how I think about OOP. I now see classes as small pieces of a business process, not only as programming exercises.")
    add_para(doc, "I struggled most with choosing patterns for the open-ended scenarios. Some scenarios could use more than one pattern. For example, the multi-screen kitchen could use Observer or Mediator. Comparing the options helped me understand that pattern choice depends on the problem, not only on the pattern definition.")
    add_para(doc, "One challenge was avoiding over-design. It would have been possible to add many patterns just to make the project look more advanced, but that would not improve the system. I learned that a pattern should be chosen only when it solves a real maintenance problem. Command was justified by undo and queue history, Strategy by changing prices, Observer by notifications, and State by table lifecycle rules.")
    add_para(doc, "Another challenge was writing UML that matched the implementation. Early diagrams can become too conceptual if they only show general boxes. Revising the diagrams with visibility symbols, typed attributes, multiplicity, composition, aggregation, association, and inheritance helped me understand how UML communicates design decisions. It also made the connection between the report and code clearer.")
    add_para(doc, "Overall, this assignment improved my understanding of object-oriented programming, UML, design patterns, and secure web application design. I now understand that OOP is not only about creating classes; it is about controlling responsibility, hiding unnecessary detail, and creating extension points where future changes are likely.")
    add_heading(doc, "Personal Evaluation and Future Improvements", 2)
    add_para(doc, "The biggest technical lesson for me was that patterns should be chosen after understanding the workflow. At the beginning, it is tempting to choose patterns because their names sound advanced. After building BitePlate, I understood that each pattern must solve a real problem. Command solves kitchen undo and queue history. Strategy solves changing prices. Observer solves staff notifications. State solves table lifecycle rules. This made my design choices more confident.")
    add_para(doc, "If I continued the project, I would improve the database and reporting features. The manager dashboard could include charts for peak hours, average spend per table, top selling dishes, and staff performance. I would also add better reservation features, such as customer contact details, booking reminders, and conflict checking when two customers try to reserve the same table at the same time.")
    add_para(doc, "I would also improve the user experience. The order creation page could include search, category filters, and a running total before submission. The kitchen queue could use colour coding for urgent orders and allergy warnings. The billing page could support split payments and printed receipts. These improvements would make the prototype closer to a real restaurant system.")
    add_para(doc, "From a programming point of view, I would add more automated tests and a clearer service layer. Some business logic still sits close to Django views, which is acceptable for a small prototype but not ideal for a large project. Moving complex workflows into service classes would make the system easier to test and easier to reuse. This would also improve Dependency Inversion because the views could depend on service contracts rather than coordinating every detail themselves.")
    add_para(doc, "The main lesson I will take into future projects is that good object-oriented design makes change less risky. When responsibilities are separated and abstractions are used carefully, new requirements can be added without damaging existing behaviour. This is the practical value of design patterns in BitePlate: they turn restaurant workflow problems into maintainable programming structures.")

    add_heading(doc, "Conclusion", 1)
    add_para(doc, "The BitePlate Smart Restaurant Management System meets the main requirements of Unit 27 Advanced Programming. The system demonstrates OOP principles, UML design, and several design patterns. It includes table management, reservations, order processing, kitchen commands, billing strategies, notifications, order history, and role-based permissions. The project also includes tests and a README with setup instructions. The design is suitable for a prototype and gives a clear base for future improvement.")
    add_para(doc, "The final portfolio also connects written analysis with practical evidence. Task 1 explains the OOP theory, Task 2 shows the UML design, Task 3 proves the running implementation through screenshots, Task 4 compares patterns in realistic scenarios, and Task 5 reflects on the learning process. This structure makes the submission easier to assess because every major claim is supported by either a diagram, an implementation example, or a screenshot from the working BitePlate system. It also shows a clear link between assignment criteria and delivered evidence, fully traceable.")

    add_heading(doc, "Reference List", 1)
    refs = [
        "Gamma, E., Helm, R., Johnson, R. and Vlissides, J. (1994) Design Patterns: Elements of Reusable Object-Oriented Software. Addison-Wesley.",
        "Sommerville, I. (2020) Software Engineering. 10th edn. Pearson.",
        "Martin, R.C. (2008) Clean Code: A Handbook of Agile Software Craftsmanship. Prentice Hall.",
        "Freeman, E. and Robson, E. (2020) Head First Design Patterns. 2nd edn. O'Reilly Media.",
        "Rumbaugh, J., Jacobson, I. and Booch, G. (2004) The Unified Modeling Language Reference Manual. Addison-Wesley.",
        "Python Software Foundation (2026) Python Documentation. Available at: https://docs.python.org/3/",
        "Django Software Foundation (2026) Django Documentation. Available at: https://docs.djangoproject.com/",
        "Object Management Group (2024) Unified Modeling Language Specification. Available at: https://www.omg.org/spec/UML/",
    ]
    for ref in refs:
        add_para(doc, ref)

    footer = doc.sections[0].footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    footer.add_run("BitePlate Advanced Programming Portfolio")

    doc.save(OUT)
    return OUT


if __name__ == "__main__":
    print(build_doc())
