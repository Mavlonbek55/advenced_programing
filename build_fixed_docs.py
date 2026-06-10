from pathlib import Path
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont


OUT = Path(__file__).parent


def font(size=28, bold=False):
    candidates = [
        "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/calibrib.ttf" if bold else "C:/Windows/Fonts/calibri.ttf",
    ]
    for c in candidates:
        if Path(c).exists():
            return ImageFont.truetype(c, size)
    return ImageFont.load_default()


def wrap_text(draw, text, fnt, max_width):
    words = text.split()
    lines, cur = [], ""
    for word in words:
        test = word if not cur else f"{cur} {word}"
        if draw.textbbox((0, 0), test, font=fnt)[2] <= max_width:
            cur = test
        else:
            if cur:
                lines.append(cur)
            cur = word
    if cur:
        lines.append(cur)
    return lines


def draw_box(draw, xy, text, fill, outline="#334155"):
    x1, y1, x2, y2 = xy
    draw.rounded_rectangle(xy, radius=18, fill=fill, outline=outline, width=3)
    title_font = font(28, True)
    lines = wrap_text(draw, text, title_font, x2 - x1 - 34)
    total_h = len(lines) * 34
    y = y1 + ((y2 - y1) - total_h) / 2
    for line in lines:
        w = draw.textbbox((0, 0), line, font=title_font)[2]
        draw.text((x1 + (x2 - x1 - w) / 2, y), line, font=title_font, fill="#111827")
        y += 34


def make_diagram(path, center, rings, footer):
    img = Image.new("RGB", (1200, 1600), "white")
    d = ImageDraw.Draw(img)
    title_font = font(46, True)
    small_font = font(24, False)
    d.text((70, 55), center, font=title_font, fill="#111827")
    d.text((70, 112), footer, font=small_font, fill="#475569")
    cx1, cy1, cx2, cy2 = 385, 670, 815, 820
    draw_box(d, (cx1, cy1, cx2, cy2), center, "#dbeafe", "#1d4ed8")
    positions = [
        (80, 280, 430, 410),
        (770, 280, 1120, 410),
        (80, 520, 430, 650),
        (770, 520, 1120, 650),
        (80, 900, 430, 1030),
        (770, 900, 1120, 1030),
        (220, 1180, 560, 1310),
        (660, 1180, 1040, 1310),
    ]
    colors = ["#ecfccb", "#fef3c7", "#e0f2fe", "#fce7f3", "#ede9fe", "#dcfce7", "#fee2e2", "#f1f5f9"]
    for i, item in enumerate(rings):
        box = positions[i]
        x1, y1, x2, y2 = box
        d.line(((cx1 + cx2) / 2, (cy1 + cy2) / 2, (x1 + x2) / 2, (y1 + y2) / 2), fill="#334155", width=4)
        draw_box(d, box, item, colors[i % len(colors)])
    img.save(path)


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), fill)
    tc_pr.append(shd)


def set_cell_text(cell, text, bold=False):
    cell.text = ""
    p = cell.paragraphs[0]
    run = p.add_run(text)
    run.bold = bold
    run.font.name = "Arial"
    run.font.size = Pt(9.5)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER


def style_doc(doc):
    sec = doc.sections[0]
    sec.top_margin = Inches(0.8)
    sec.bottom_margin = Inches(0.75)
    sec.left_margin = Inches(0.85)
    sec.right_margin = Inches(0.85)
    normal = doc.styles["Normal"]
    normal.font.name = "Arial"
    normal.font.size = Pt(10.5)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.12
    for name, size, color in [
        ("Heading 1", 16, "1f4e79"),
        ("Heading 2", 13, "334155"),
        ("Heading 3", 11.5, "475569"),
    ]:
        st = doc.styles[name]
        st.font.name = "Arial"
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = RGBColor.from_string(color)
        st.paragraph_format.space_before = Pt(12)
        st.paragraph_format.space_after = Pt(6)


def add_para(doc, text, style=None):
    p = doc.add_paragraph(style=style)
    p.add_run(text)
    return p


def add_bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        p.add_run(item)


def add_title_page(doc, title, student, student_id, assessor, programme, date):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run("Emerging Technologies")
    r.font.name = "Arial"
    r.font.size = Pt(24)
    r.bold = True
    r.font.color.rgb = RGBColor(31, 78, 121)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(title)
    r.font.name = "Arial"
    r.font.size = Pt(16)
    r.bold = True
    r.font.color.rgb = RGBColor(51, 65, 85)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(student)
    r.font.name = "Arial"
    r.font.size = Pt(13)
    r.bold = True
    doc.add_paragraph()
    table = doc.add_table(rows=6, cols=2)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.style = "Table Grid"
    rows = [
        ("Learner (Student) ID", student_id),
        ("Assessor name", assessor),
        ("BTEC Programme Title", programme),
        ("Unit or Component Number and Title", "Unit 21: Emerging Technologies"),
        ("Assignment Title", "Internal Assignment"),
        ("Date Assignment Submitted", date),
    ]
    for i, (a, b) in enumerate(rows):
        set_cell_text(table.cell(i, 0), a, True)
        set_cell_text(table.cell(i, 1), b)
        set_cell_shading(table.cell(i, 0), "EAF2F8")
    doc.add_paragraph()
    p = doc.add_paragraph()
    r = p.add_run("Learner declaration: ")
    r.bold = True
    p.add_run("I certify that the work submitted for this assignment is my own. I have clearly referenced all sources used in the work.")
    doc.add_page_break()


def add_contents(doc, sections):
    doc.add_heading("Contents", level=1)
    for s in sections:
        add_para(doc, s)
    doc.add_page_break()


def add_table(doc, headers, rows, widths=None):
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, h in enumerate(headers):
        set_cell_text(table.cell(0, i), h, True)
        set_cell_shading(table.cell(0, i), "D9EAF7")
    for row in rows:
        cells = table.add_row().cells
        for i, val in enumerate(row):
            set_cell_text(cells[i], str(val))
    doc.add_paragraph()
    return table


def add_refs(doc, refs):
    doc.add_heading("Reference List", level=1)
    for ref in refs:
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(4)
        p.add_run(ref)


def exoskeleton_doc():
    img1 = OUT / "exoskeleton_connections.png"
    img2 = OUT / "exoskeleton_pest.png"
    make_diagram(
        img1,
        "Powered Exoskeletons",
        [
            "Sensors and motion tracking",
            "AI movement control",
            "Electric motors and batteries",
            "Medical rehabilitation",
            "Industrial lifting support",
            "Uzbekistan: BSMI clinic",
            "Robotics education: IIHub",
            "Workplace safety and mobility",
        ],
        "Technology connections and Uzbekistan-specific use cases",
    )
    make_diagram(
        img2,
        "Uzbekistan Impact",
        [
            "Healthcare modernization",
            "Personal data protection",
            "Imported device cost",
            "Specialist training need",
            "Disability rehabilitation",
            "Industrial injury reduction",
            "AI and robotics skills",
            "Unequal regional access risk",
        ],
        "Political, economic, social and technological factors",
    )
    doc = Document()
    style_doc(doc)
    sections = [
        "Introduction",
        "Technology Overview",
        "Economic Factors in Uzbekistan",
        "Technology Connections Diagram",
        "Political and Social Factors in Uzbekistan",
        "PEST Analysis",
        "Future Impact and Conclusion",
        "Reference List",
    ]
    add_title_page(
        doc,
        "Powered Exoskeletons in the Uzbekistan Context",
        "Abdullaev Abu Bakr",
        "230777",
        "Drygin Konstantin",
        "Pearson BTEC Higher Nationals in Information Technologies",
        "05.06.2026",
    )
    add_contents(doc, sections)
    doc.add_heading("Introduction", level=1)
    add_para(doc, "Emerging technologies are new or rapidly developing technologies that can change industries, public services and everyday life. Powered exoskeletons are a strong example because they combine robotics, sensors, artificial intelligence, biomedical engineering and wearable design to support human movement.")
    add_para(doc, "This report analyses powered exoskeletons with a clear focus on Uzbekistan. The technology is relevant locally because Uzbekistan is modernising healthcare and digital services, while rehabilitation, disability support and workplace safety remain important practical needs. A concrete local example already exists: Bukhara State Medical Institute reported that a robotic exoskeleton rehabilitation device was installed in the neurology department of its clinic (Bukhara State Medical Institute, no date).")
    add_para(doc, "The aim of the report is to explain how powered exoskeletons work, where they are used, what economic model supports them, and what political and social factors affect adoption in Uzbekistan.")
    doc.add_heading("Uzbekistan context evidence", level=2)
    add_table(doc, ["Local evidence", "Why it matters", "Proof link"], [
        ("Bukhara State Medical Institute", "A real robotic exoskeleton rehabilitation device is reported in a local clinic.", "https://bsmi.uz/en/bukhsmi-press-service/a-robotic-exoskeleton-rehabilitation-device-has-been-installed-at-the-department-of-neurology-located-in-the-clinic-of-bukhara-state-medical-institute/"),
        ("International Inclusive Hub", "Robotics and mechatronics education can support future exoskeleton specialists.", "https://iihub.uz/en/"),
        ("Digital Uzbekistan policy context", "Digital transformation policy supports advanced technology adoption in public sectors.", "https://hukumat.uz/en/activity_page/digital_technology"),
        ("Personal data rules", "Wearable rehabilitation devices must protect patient and movement data.", "https://legalact.uz/en/news/registration-of-personal-data-in-uzbekistan"),
    ])
    doc.add_heading("Technology Overview", level=1)
    doc.add_heading("How powered exoskeletons work", level=2)
    add_para(doc, "Powered exoskeletons are wearable robotic systems attached to the user's body. They use sensors to detect movement, pressure, balance and sometimes muscle activity. A control unit processes this data and activates motors or actuators that provide additional force to help a person walk, stand, lift or repeat a movement safely.")
    add_para(doc, "The most common technical components are motion sensors, force sensors, gyroscopes, accelerometers, batteries, electric motors, mechanical frames and software. More advanced systems use AI to adapt support to the user's walking pattern or rehabilitation progress.")
    doc.add_heading("Current examples", level=2)
    add_para(doc, "Global companies such as Ekso Bionics, ReWalk Robotics, German Bionic and CYBERDYNE show the main directions of the market: medical rehabilitation, personal mobility and industrial injury prevention. Ekso Bionics develops medical and industrial exoskeleton products, while German Bionic focuses on connected exoskeletons for industrial workers (Ekso Bionics, 2025; German Bionic, no date).")
    add_para(doc, "In Uzbekistan, the best current proof is the Bukhara State Medical Institute clinic, where a robotic exoskeleton rehabilitation device has been installed for patients with neurological movement problems (Bukhara State Medical Institute, no date). This is important because it is not a general statement about technology; it is a specific local project in the healthcare system.")
    add_para(doc, "A second Uzbekistan link is skills development. The International Inclusive Hub offers robotics and mechatronics education, which can help prepare local specialists for wearable robotics, repair, calibration and rehabilitation technology support (International Inclusive Hub, no date).")
    doc.add_heading("Advantages and disadvantages", level=2)
    add_bullets(doc, [
        "Advantages: better rehabilitation outcomes, mobility support for people with disabilities, reduced strain for industrial workers, and the possibility of safer repetitive work.",
        "Disadvantages: high purchase price, maintenance costs, limited battery life, need for trained specialists, and data privacy risks because the systems collect movement and health-related information.",
        "Uzbekistan-specific limitation: imported medical-grade systems can be affordable only for large clinics or donor-funded projects unless local training, service support and public funding are developed.",
    ])
    doc.add_heading("Economic Factors in Uzbekistan", level=1)
    add_para(doc, "The exoskeleton market is built around hardware sales, leasing, service contracts, training and software support. Grand View Research estimated the global exoskeleton market at USD 590.02 million in 2025 and projected it to reach USD 1.79 billion by 2033, which shows strong growth but also a specialised market rather than a mass consumer market (Grand View Research, 2026).")
    add_para(doc, "For Uzbekistan, the most realistic first customers are rehabilitation hospitals, private clinics, universities, industrial companies and public health projects. Because the country is still developing advanced rehabilitation robotics capacity, adoption will probably start through imported systems, donor support, university clinics and pilot programmes.")
    add_para(doc, "The local economic case is strongest when exoskeletons reduce rehabilitation time, improve patient outcomes or reduce workplace injuries. However, the cost of purchase, staff training and maintenance must be compared with the number of patients or workers who will use the device each year.")
    add_table(doc, ["Economic factor", "Uzbekistan impact", "Evidence / implication"], [
        ("Market demand", "Early but real demand in neurology and rehabilitation", "BSMI clinic example shows local use."),
        ("Cost", "High import and maintenance cost", "Limits adoption to large or funded institutions."),
        ("Skills", "Need for robotics, biomedical and therapy training", "IIHub robotics education supports future talent."),
        ("Business model", "B2B sales, leasing and service contracts", "Hospitals and industrial firms are likely customers."),
        ("Scalability", "Medium", "Growth depends on training, funding and technical service capacity."),
    ])
    doc.add_heading("Technology Connections Diagram", level=1)
    add_para(doc, "Figure 1 shows the main technologies and Uzbekistan-specific use cases connected to powered exoskeletons. The diagram uses a white background, dark text and light blocks so it remains readable in portrait format.")
    doc.add_picture(str(img1), width=Inches(6.2))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_para(doc, "Figure 1: Powered exoskeleton technology connections and Uzbekistan examples.")
    doc.add_heading("Political and Social Factors in Uzbekistan", level=1)
    add_para(doc, "Politically, powered exoskeletons fit with Uzbekistan's wider healthcare and digital modernisation goals. The Uzbekistan 2030 Strategy emphasises human development, healthcare and a stronger economy, while Digital Uzbekistan 2030 supports digital transformation across sectors including healthcare and agriculture (Government of Uzbekistan, 2026; Government Portal, 2026).")
    add_para(doc, "A key legal factor is personal data protection. Exoskeletons can record movement, therapy performance and patient-related information, so clinics must treat the data carefully under Uzbekistan's personal data framework (LegalAct, no date).")
    add_para(doc, "Socially, the strongest benefit is improved access to rehabilitation for people with spinal injuries, neurological disorders or mobility limitations. The main social risks are unequal access between Tashkent/large cities and regional hospitals, and a shortage of trained therapists and technicians.")
    doc.add_picture(str(img2), width=Inches(6.2))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_para(doc, "Figure 2: Political and social impact factors for powered exoskeletons in Uzbekistan.")
    doc.add_heading("PEST Analysis", level=1)
    add_table(doc, ["Category", "Factor", "Score", "Comment"], [
        ("Political", "Healthcare modernisation policy", "+0.80", "Supports adoption in rehabilitation centres."),
        ("Political", "Personal data protection", "-0.30", "Requires secure patient data handling."),
        ("Economic", "High import cost", "-0.60", "Main barrier for hospitals."),
        ("Economic", "Growing robotics and AI skills", "+0.45", "Can support local service capacity."),
        ("Social", "Rehabilitation for patients", "+1.00", "Strongest direct benefit."),
        ("Social", "Unequal access", "-0.35", "Regional hospitals may be left behind."),
        ("Technological", "AI sensors and wearable robotics", "+0.40", "Improves performance over time."),
        ("Technological", "Maintenance and calibration", "-0.25", "Needs specialist support."),
    ])
    add_para(doc, "The factors that need constant monitoring are cost, specialist training and data protection. The opportunity that can be used now is pilot adoption in rehabilitation clinics, especially where one device can serve many patients.")
    doc.add_heading("Future Impact and Conclusion", level=1)
    add_para(doc, "Powered exoskeletons are likely to grow in importance because they address real problems: rehabilitation, disability support and workplace safety. In Uzbekistan, the technology should not be presented only as a future dream because a local medical example already exists at Bukhara State Medical Institute.")
    add_para(doc, "In my opinion, the technology has strong potential if Uzbekistan focuses on realistic pilot projects, training programmes and secure data management. The biggest risk is not the technology itself, but the lack of funding and local maintenance capacity. If these barriers are managed, powered exoskeletons can become a useful part of modern rehabilitation and industrial safety systems in Uzbekistan.")
    add_refs(doc, [
        "Bukhara State Medical Institute (no date) A robotic exoskeleton rehabilitation device has been installed at the Department of Neurology located in the clinic of Bukhara State Medical Institute. Available at: https://bsmi.uz/en/bukhsmi-press-service/a-robotic-exoskeleton-rehabilitation-device-has-been-installed-at-the-department-of-neurology-located-in-the-clinic-of-bukhara-state-medical-institute/ (Accessed: 3 June 2026).",
        "Ekso Bionics (2025) Financial results and product information. Available at: https://ir.eksobionics.com/financials-filings/financial-results (Accessed: 3 June 2026).",
        "German Bionic (no date) German Bionic official website. Available at: https://www.germanbionic.com/ (Accessed: 3 June 2026).",
        "Government of Uzbekistan (2026) Uzbekistan - 2030 Strategy. Available at: https://government.uz/en/pages/2030_strategy (Accessed: 3 June 2026).",
        "Government Portal (2026) Digital technologies and transport: Digital Uzbekistan - 2030 Strategy. Available at: https://hukumat.uz/en/activity_page/digital_technology (Accessed: 3 June 2026).",
        "Grand View Research (2026) Exoskeleton Market Size and Share Industry Report, 2033. Available at: https://www.grandviewresearch.com/industry-analysis/exoskeleton-market (Accessed: 3 June 2026).",
        "International Inclusive Hub (no date) Robotics and Mechatronics. Available at: https://iihub.uz/en/ (Accessed: 3 June 2026).",
        "LegalAct (no date) Registration of personal data in Uzbekistan. Available at: https://legalact.uz/en/news/registration-of-personal-data-in-uzbekistan (Accessed: 3 June 2026).",
    ])
    path = OUT / "Abu_Bakr_Emerging_Technologies_FIXED.docx"
    doc.save(path)
    return path


def drone_doc():
    img1 = OUT / "drone_connections.png"
    img2 = OUT / "drone_pest.png"
    make_diagram(
        img1,
        "Drone Technology (UAV)",
        [
            "GPS navigation",
            "AI image analysis",
            "Cameras and sensors",
            "Cloud mapping software",
            "Precision agriculture",
            "Infrastructure inspection",
            "Uzbekistan: Agro Portal",
            "Civil aviation permits",
        ],
        "Technology ecosystem and Uzbekistan-specific examples",
    )
    make_diagram(
        img2,
        "Uzbekistan Drone Adoption",
        [
            "Civil Aviation Agency rules",
            "Digital Uzbekistan 2030",
            "Agricultural drone services",
            "Commercial drone market growth",
            "Privacy and surveillance concerns",
            "Remote healthcare delivery potential",
            "Lower field inspection cost",
            "Weather and battery limitations",
        ],
        "Political, social, economic and environmental factors",
    )
    doc = Document()
    style_doc(doc)
    sections = [
        "Introduction",
        "Technology Overview",
        "Economic Factors in Uzbekistan",
        "Technology Connections Diagram",
        "Political and Social Factors in Uzbekistan",
        "PEST Analysis",
        "Future Impact and Conclusion",
        "Reference List",
    ]
    add_title_page(
        doc,
        "Drone Technology (UAV) in the Uzbekistan Context",
        "Fazlidinov Mavlonbek Vasilidin O'G'li",
        "230496",
        "Konstantin Drygin",
        "Pearson BTEC Higher Nationals in Digital Technologies",
        "02.06.2026",
    )
    add_contents(doc, sections)
    doc.add_heading("Introduction", level=1)
    add_para(doc, "Drone technology, also called unmanned aerial vehicle (UAV) technology, is an emerging technology because it combines robotics, sensors, navigation, artificial intelligence and cloud platforms to perform tasks without a human pilot on board.")
    add_para(doc, "This report focuses on drones in the Uzbekistan context. The technology is especially relevant because Uzbekistan has large agricultural areas, growing infrastructure needs and an active digital transformation agenda. A local example is the expansion of drone services in agriculture, where applications and payments for drone services are planned through the Agro Portal (Yuz.uz, 2025).")
    add_para(doc, "The report explains how drones work, where they are used, how their business model operates, and what political and social factors affect adoption in Uzbekistan.")
    doc.add_heading("Uzbekistan context evidence", level=2)
    add_table(doc, ["Local evidence", "Why it matters", "Proof link"], [
        ("Agricultural drone services", "Drone services are expanding through the Agro Portal for contracts and payments.", "https://yuz.uz/index.php/en/news/v-agrosektore-uzbekistana-rasshiryayutsya-uslugi-s-primeneniem-dronov?strict=1"),
        ("Civil Aviation Agency rules", "Commercial users must understand permission and airspace requirements.", "https://gov.uz/en/uzcaa/pages/dronlar-uua"),
        ("Digital Uzbekistan policy context", "National digital transformation supports technology adoption in agriculture and public services.", "https://hukumat.uz/en/activity_page/digital_technology"),
        ("Agricultural drone technology", "Modern agricultural drone workflows show the technical model Uzbekistan can adapt.", "https://www.dji.com/t20p"),
    ])
    doc.add_heading("Technology Overview", level=1)
    add_para(doc, "A drone is an aircraft that can be remotely controlled or partly autonomous. It uses a flight controller, GPS, inertial sensors, cameras, batteries, motors, communication links and software to fly, collect data or deliver payloads.")
    add_para(doc, "Modern commercial drones are connected to AI and cloud platforms. For example, DroneDeploy provides software for mapping agriculture, construction, energy and infrastructure sites, while DJI agricultural drones support crop monitoring and variable spraying workflows (DroneDeploy, no date; DJI, no date).")
    doc.add_heading("Current examples", level=2)
    add_para(doc, "Globally, drones are used in agriculture, construction, delivery, emergency response, mining, filmmaking and security. Zipline is a strong example of medical drone delivery: in April 2024 the company announced one million commercial autonomous drone deliveries (Zipline, 2024).")
    add_para(doc, "In Uzbekistan, agriculture is the clearest near-term use case. A 2025 Yuz.uz report states that services using drones are expanding in the agricultural sector and that the Agro Portal can be used for applications, contracts and payments for drone services (Yuz.uz, 2025).")
    add_para(doc, "Another local factor is regulation. The Civil Aviation Agency of Uzbekistan explains that UAV import, storage and use are restricted and require permission in allowed cases, which means commercial drone adoption depends heavily on legal approval and safe airspace management (Civil Aviation Agency of Uzbekistan, no date).")
    doc.add_heading("Advantages and disadvantages", level=2)
    add_bullets(doc, [
        "Advantages: faster field monitoring, lower inspection costs, safer access to dangerous areas, high-resolution data collection and possible delivery to remote areas.",
        "Disadvantages: battery limits, weather sensitivity, privacy risks, cybersecurity concerns and strict regulation.",
        "Uzbekistan-specific issue: drones can help agriculture, but commercial users must work within aviation and import permission rules.",
    ])
    doc.add_heading("Economic Factors in Uzbekistan", level=1)
    add_para(doc, "The commercial drone market is growing globally. Grand View Research estimated the global commercial drone market at USD 30.02 billion in 2024 and projected it to reach USD 54.64 billion by 2030 (Grand View Research, 2025). This growth is driven by agriculture, surveying, inspection, delivery, mapping software and enterprise data services.")
    add_para(doc, "The main business models are hardware sales, Drone-as-a-Service, software subscriptions, data analytics, delivery fees and government contracts. In Uzbekistan, the most realistic early model is service-based: farmers or companies may pay a licensed operator for crop monitoring, spraying, mapping or inspection instead of buying drones directly.")
    add_para(doc, "Agriculture is the strongest local economic opportunity because drones can reduce manual field inspection time and support precision spraying. Infrastructure, mining and emergency management are also promising, but they require stronger regulation, trained operators and data processing skills.")
    add_table(doc, ["Economic factor", "Uzbekistan impact", "Evidence / implication"], [
        ("Agriculture", "High local relevance", "Drone services are expanding through Agro Portal."),
        ("Regulation", "Controls market access", "Civil Aviation Agency permits are critical."),
        ("Business model", "Service model is realistic", "Farmers can pay per mission instead of buying hardware."),
        ("Skills", "Need for pilots and data analysts", "Creates jobs in GIS, AI and maintenance."),
        ("Cost", "Imported equipment can be expensive", "Shared service model reduces adoption barrier."),
    ])
    doc.add_heading("Technology Connections Diagram", level=1)
    add_para(doc, "Figure 1 shows the main technologies connected to drone operations and the practical uses most relevant to Uzbekistan.")
    doc.add_picture(str(img1), width=Inches(6.2))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_para(doc, "Figure 1: Drone technology connections and Uzbekistan-specific examples.")
    doc.add_heading("Political and Social Factors in Uzbekistan", level=1)
    add_para(doc, "Politically, drones depend on regulation more than many other emerging technologies because they operate in airspace. Uzbekistan's Civil Aviation Agency rules and permission system are therefore central to adoption (Civil Aviation Agency of Uzbekistan, no date).")
    add_para(doc, "Drone technology also supports national digital development goals. Government sources describe Digital Uzbekistan 2030 as a strategy for introducing modern information and communication technologies across sectors including public administration, education, healthcare and agriculture (Government Portal, 2026).")
    add_para(doc, "Socially, drones can improve access to services in remote regions, support emergency response and reduce dangerous manual work. However, drones can also create privacy concerns because cameras and sensors collect visual data. Public trust will depend on clear rules, visible permissions and responsible data handling.")
    doc.add_picture(str(img2), width=Inches(6.2))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_para(doc, "Figure 2: Political and social impact factors for drone adoption in Uzbekistan.")
    doc.add_heading("PEST Analysis", level=1)
    add_table(doc, ["Category", "Factor", "Score", "Comment"], [
        ("Political", "Civil aviation permission rules", "-0.50", "Can slow adoption but improves safety."),
        ("Political", "Digital Uzbekistan 2030", "+0.55", "Supports digital transformation."),
        ("Economic", "Precision agriculture demand", "+0.90", "Strongest current local use case."),
        ("Economic", "Imported hardware cost", "-0.35", "Can be reduced by service model."),
        ("Social", "Remote service access", "+0.45", "Potential for medicine and emergency delivery."),
        ("Social", "Privacy concerns", "-0.40", "Needs clear data protection practices."),
        ("Technological", "AI mapping and sensors", "+0.65", "Improves data quality and automation."),
        ("Technological", "Battery and weather limits", "-0.30", "Important in hot and windy conditions."),
    ])
    add_para(doc, "The factors requiring constant monitoring are aviation regulation, privacy and service cost. The opportunity that can be used now is agricultural drone service through licensed operators and digital platforms.")
    doc.add_heading("Future Impact and Conclusion", level=1)
    add_para(doc, "In my opinion, drone technology has strong future potential in Uzbekistan because it solves practical problems in agriculture, infrastructure inspection, mapping and emergency response. The strongest local evidence is that agricultural drone services are already expanding, rather than being only a theoretical idea.")
    add_para(doc, "The technology will not succeed automatically. Uzbekistan must balance innovation with airspace safety, privacy protection and operator training. If those issues are managed, drones can reduce costs, improve field data, support digital agriculture and create new technology jobs.")
    add_refs(doc, [
        "Civil Aviation Agency of Uzbekistan (no date) Drones - UAV. Available at: https://gov.uz/en/uzcaa/pages/dronlar-uua (Accessed: 3 June 2026).",
        "DJI (no date) AGRAS T20P agricultural drone. Available at: https://www.dji.com/t20p (Accessed: 3 June 2026).",
        "DroneDeploy (no date) Agriculture drone mapping software. Available at: https://www.dronedeploy.com/solutions/agriculture (Accessed: 3 June 2026).",
        "Government Portal (2026) Digital technologies and transport: Digital Uzbekistan - 2030 Strategy. Available at: https://hukumat.uz/en/activity_page/digital_technology (Accessed: 3 June 2026).",
        "Grand View Research (2025) Commercial Drone Market Size, Share and Industry Report, 2030. Available at: https://www.grandviewresearch.com/industry-analysis/global-commercial-drones-market (Accessed: 3 June 2026).",
        "Yuz.uz (2025) Services using drones are expanding in the agricultural sector of Uzbekistan. Available at: https://yuz.uz/index.php/en/news/v-agrosektore-uzbekistana-rasshiryayutsya-uslugi-s-primeneniem-dronov?strict=1 (Accessed: 3 June 2026).",
        "Zipline (2024) Zipline makes 1,000,000 commercial autonomous drone deliveries. Available at: https://www.zipline.com/newsroom/zipline-makes-one-millionth-commercial-autonomous-drone-delivery-and-expands-u-s-deliveries-to-include-panera-bread-memorial-hermann-health-system-and-jet-s-pizza (Accessed: 3 June 2026).",
    ])
    path = OUT / "Mavlonbek_Emerging_Technologies_FIXED.docx"
    doc.save(path)
    return path


if __name__ == "__main__":
    print(exoskeleton_doc())
    print(drone_doc())
