import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

# ─── COLOUR PALETTE ────────────────────────────────────────────────────────
DARK_NAVY   = RGBColor(0x14, 0x2B, 0x4A)
STEEL_BLUE  = RGBColor(0x1F, 0x5C, 0x8B)
BODY_BLACK  = RGBColor(0x1A, 0x1A, 0x1A)
GREY        = RGBColor(0x55, 0x55, 0x55)


def rf(run, name="Calibri", size=10.5, bold=False, color=None, italic=False):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold      = bold
    run.italic    = italic
    if color:
        run.font.color.rgb = color


def border_bottom(paragraph, color="1F5C8B", sz="10"):
    pPr   = paragraph._p.get_or_add_pPr()
    pBdr  = OxmlElement("w:pBdr")
    bot   = OxmlElement("w:bottom")
    bot.set(qn("w:val"),   "single")
    bot.set(qn("w:sz"),    sz)
    bot.set(qn("w:space"), "3")
    bot.set(qn("w:color"), color)
    pBdr.append(bot); pPr.append(pBdr)


def hyperlink(paragraph, url, text, color="0055AA"):
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hl   = OxmlElement("w:hyperlink"); hl.set(qn("r:id"), r_id)
    run  = OxmlElement("w:r")
    rPr  = OxmlElement("w:rPr")
    c = OxmlElement("w:color"); c.set(qn("w:val"), color); rPr.append(c)
    u = OxmlElement("w:u");     u.set(qn("w:val"), "single"); rPr.append(u)
    run.append(rPr)
    t = OxmlElement("w:t"); t.text = text; run.append(t)
    hl.append(run); paragraph._p.append(hl)


def section(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before   = Pt(11)
    p.paragraph_format.space_after    = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text.upper())
    rf(r, size=10.5, bold=True, color=DARK_NAVY)
    border_bottom(p)
    return p


def company(doc, name, link=None, tag=None, sb=9):
    p = doc.add_paragraph()
    p.paragraph_format.space_before   = Pt(sb)
    p.paragraph_format.space_after    = Pt(1)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(name); rf(r, size=11.5, bold=True, color=DARK_NAVY)
    if link:
        p.add_run("   "); hyperlink(p, link, link.replace("https://","").rstrip("/"))
    if tag:
        t = p.add_run(f"   —   {tag}"); rf(t, size=9.5, color=GREY, italic=True)
    return p


def role(doc, title, dates, sb=2):
    p = doc.add_paragraph()
    p.paragraph_format.space_before   = Pt(sb)
    p.paragraph_format.space_after    = Pt(3)
    p.paragraph_format.keep_with_next = True
    r1 = p.add_run(title); rf(r1, size=10.5, bold=True, color=STEEL_BLUE)
    r2 = p.add_run(f"   |   {dates}"); rf(r2, size=9.5, color=GREY)
    return p


def subrole(doc, title, dates):
    p = doc.add_paragraph()
    p.paragraph_format.space_before   = Pt(5)
    p.paragraph_format.space_after    = Pt(2)
    p.paragraph_format.keep_with_next = True
    r1 = p.add_run(f"▸  {title}"); rf(r1, size=10, bold=True, color=STEEL_BLUE)
    r2 = p.add_run(f"   |   {dates}"); rf(r2, size=9.5, color=GREY)
    return p


def bullet(doc, text, bold_pre=None):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after  = Pt(2.5)
    p.paragraph_format.line_spacing = 1.10
    if bold_pre:
        r = p.add_run(f"{bold_pre}: "); rf(r, bold=True, size=10.5)
    r2 = p.add_run(text); rf(r2, size=10.5, color=BODY_BLACK)
    return p


def skill_row(doc, cat, items):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after  = Pt(2.5)
    p.paragraph_format.line_spacing = 1.08
    r1 = p.add_run(f"{cat}:  "); rf(r1, bold=True, size=10.5)
    r2 = p.add_run(items); rf(r2, size=10.5, color=BODY_BLACK)


# ═══════════════════════════════════════════════════════════════════════════
def build():
    doc = Document()

    # ── PAGE SETUP (tight margins to maximize content per page) ─────────────
    for sec in doc.sections:
        sec.top_margin    = Inches(0.75)
        sec.bottom_margin = Inches(0.75)
        sec.left_margin   = Inches(0.90)
        sec.right_margin  = Inches(0.90)

    # Default style
    n = doc.styles["Normal"]
    n.font.name = "Calibri"; n.font.size = Pt(10.5); n.font.color.rgb = BODY_BLACK

    # ────────────────────────────────────────────────────────────────────────
    #  NAME & CONTACT
    # ────────────────────────────────────────────────────────────────────────
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after  = Pt(1)
    r = p.add_run("AKHIL JOSEPH"); rf(r, size=24, bold=True, color=DARK_NAVY)

    p2 = doc.add_paragraph()
    p2.paragraph_format.space_after = Pt(2)
    rt = p2.add_run(
        "Senior Embedded Systems & Product Development Engineer   ·   Technical Lead   ·   Hardware Design"
    ); rf(rt, size=10.5, color=STEEL_BLUE, italic=True)

    pc = doc.add_paragraph()
    pc.paragraph_format.space_after = Pt(9)
    pc.add_run("+91-999 541 6483   |   ")
    hyperlink(pc, "mailto:akhiltj9@gmail.com", "akhiltj9@gmail.com")
    pc.add_run("   |   ")
    hyperlink(pc, "https://akhiljoseph.in", "akhiljoseph.in")
    pc.add_run("   |   ")
    hyperlink(pc, "https://www.linkedin.com/in/coolakhil/", "linkedin.com/in/coolakhil")
    pc.add_run("   |   Kochi, Kerala, India")

    # ────────────────────────────────────────────────────────────────────────
    #  PROFESSIONAL SUMMARY  (5 tight lines)
    # ────────────────────────────────────────────────────────────────────────
    section(doc, "Professional Summary")
    ps = doc.add_paragraph(
        "Hands-on Senior Embedded Systems & Hardware Product Engineer with 10+ years of end-to-end product ownership "
        "spanning medical devices, industrial automation, IoT, and smart infrastructure. Expert in Embedded C/C++, "
        "ARM Cortex-M (STM32, ESP32), FreeRTOS, multilayer PCB design (DFM/DFA, EMI/EMC), and hardware debugging. "
        "Proven track record delivering safety-critical systems for government and medical clients, architecting "
        "automated test equipment, leading engineering teams, and coordinating with contract manufacturers to bring "
        "products from concept to production. Equally effective as an individual contributor and engineering leader."
    )
    ps.paragraph_format.space_after  = Pt(4)
    ps.paragraph_format.line_spacing = 1.13
    for run in ps.runs: rf(run, size=10.5, color=BODY_BLACK)

    # ────────────────────────────────────────────────────────────────────────
    #  SKILLS MATRIX  (compressed to 6 rows)
    # ────────────────────────────────────────────────────────────────────────
    section(doc, "Technical Skills")

    skill_row(doc, "Microcontrollers & Platforms",
              "STM32 (ARM Cortex-M), ESP32, PIC16F, MSP430, XMEGA, Raspberry Pi, Arduino")
    skill_row(doc, "Embedded Software & OS",
              "Embedded C, Embedded C++, Python, FreeRTOS, Nucleus RTOS, Linux (Debian/RPi OS), Bare-Metal Firmware")
    skill_row(doc, "Hardware & PCB Design",
              "Schematic Capture, Multilayer PCB Layout, DFM/DFA, EMI/EMC, Component Selection, BOM Optimization, "
              "Proteus, FAB3000, Autodesk Inventor")
    skill_row(doc, "Protocols & Connectivity",
              "Modbus RTU/TCP, RS232, RS485, CAN, MQTT, I²C, SPI, UART, BLE, GPS, GSM/GPRS, TCP/IP")
    skill_row(doc, "Industrial & Medical Systems",
              "PLC/HMI/VFD (Delta), Relay Logic, Automated Test Equipment (ATE), Medical Device Validation, "
              "Radiation Monitoring, Safety-Critical Systems")
    skill_row(doc, "Leadership & Tools",
              "Technical Leadership, Product Ownership, Design Reviews, Vendor Coordination, Git, Jenkins CI/CD, "
              "JIRA, Agile/Scrum, AWS EC2, Firebase, Django REST API, PostgreSQL")

    # ────────────────────────────────────────────────────────────────────────
    #  PROFESSIONAL EXPERIENCE
    # ────────────────────────────────────────────────────────────────────────
    section(doc, "Professional Experience")

    # ── SINNOV8 ─────────────────────────────────────────────────────────────
    company(doc, "Sinnov8", "https://sinnov8.com",
            "Medical Device Test Automation & Embedded Systems", sb=6)
    role(doc, "Technical Consultant — Embedded Systems & Hardware", "Feb 2025 – Present")
    for b in [
        "Architected and delivered a full Automated Test System for an Electrosurgical Unit (ESU): designed an STM32-based relay switching matrix automating channel routing across cut, coag, bipolar, and monopolar surgical modes; integrated Python OCR/OpenCV pipelines reading Rigel power measurements via RS232+camera, reducing manual test effort by 60%.",
        "Engineered a pin-level Automated Test System for Phacoemulsification (Phaco) surgical boards — testing ADC, DAC, GPIO, CAN, and RS232 interfaces across LVDT, motor-drive, and diathermy sub-systems; delivered a .NET application generating automated board-level certification reports.",
        "Designed an STM32-based Distributed Temperature Sensor (DTS) Controller communicating with a Linux IPC over RS232 to trigger zone-specific relay outputs (fiber break, over-temperature, rate-of-rise alarms) with a .NET multi-zone operator dashboard.",
        "Provided technical leadership across all projects: defined embedded architectures, conducted firmware code reviews, enforced DFM on PCB designs, and coordinated with contract manufacturers for production readiness.",
    ]: bullet(doc, b)

    # ── ACEX / BARC ──────────────────────────────────────────────────────────
    company(doc, "Acex Industries Pvt. Ltd.",
            tag="Government Contract — Bhabha Atomic Research Centre (BARC), Mumbai")
    role(doc, "Lead Engineer — Radiation Monitoring & Industrial Automation", "Aug 2024")
    for b in [
        "Spearheaded end-to-end design and firmware development of a Gamma Radiation Monitoring System achieving 96% detection accuracy through analog front-end optimization, sensor calibration, and embedded signal processing.",
        "Engineered a PLC-controlled industrial furnace for crystal development, reducing production cycle time by 20% via automated temperature profiling and closed-loop PID control.",
        "Designed and commissioned an industrial control panel for a 500 kg drum-lifter machine (Hyderabad Nuclear Fuel Complex, DoAE) with relay logic, overload protection, and safety interlocking for incident-free operations.",
        "Mentored a junior engineer to independently deliver a PyQt real-time data visualization GUI, improving field-operator accessibility by 30% and eliminating manual data logging.",
    ]: bullet(doc, b)

    # ── TRIAXIA INFOTECH ─────────────────────────────────────────────────────
    company(doc, "Triaxia Infotech Pvt Ltd", "https://www.triaxia.in",
            "IoT Products, Home Automation & Digital Platforms")
    subrole(doc, "Head of Engineering", "2022 – 2024")
    for b in [
        "Directed cross-functional firmware, hardware, and software engineering teams; owned technical roadmap, architecture decisions, design reviews, and product delivery milestones across multiple concurrent embedded products.",
        "Established Jenkins CI/CD automation for firmware builds, reducing release cycle time by 50%; implemented automated server monitoring maintaining 99.9% uptime for cloud-connected IoT device fleets.",
        "Spearheaded Kerala's first Kochi Metro Musical Staircase — a Raspberry Pi-based distributed sensor and audio system — delivering a 40% increase in station public engagement.",
        "Directed hardware bring-up, PCB design reviews, DFM coordination, and contract manufacturer qualification for new product introductions.",
    ]: bullet(doc, b)

    subrole(doc, "Project Associate  →  Technical Consultant", "2020 – 2022")
    for b in [
        "Owned hardware and backend development for 5+ IoT home automation products, managing full lifecycle from schematic design through field deployment.",
        "Evaluated and selected microcontrollers, RF modules, and power management ICs for smart home platforms, reducing BOM cost by 20%; architected scalable APIs supporting 1,000+ concurrent IoT device sessions.",
    ]: bullet(doc, b)

    # ── TECHNORIP INNOVATIONS ─────────────────────────────────────────────────
    company(doc, "Technorip Innovations Pvt Ltd", "https://technorip.com",
            "Embedded Products — Asset Tracking, Biometrics & Telematics")
    subrole(doc, "Lead Embedded Engineer", "2018 – 2019")
    for b in [
        "Architected a low-power GSM/GPRS asset tracking solution on Quectel OpenCPU (Nucleus RTOS), engineering aggressive power management to achieve 30-day battery life; passed full pilot validation for commercial deployment.",
        "Designed multilayer PCBs for commercial tracking devices and fingerprint-based HR terminals adhering to DFM/DFA principles; developed low-level I²C/UART drivers for OLED displays and biometric sensors.",
    ]: bullet(doc, b)

    subrole(doc, "Embedded Engineer  →  Intern (Part-Time)", "2014 – 2017")
    for b in [
        "Developed production-grade firmware for Quectel M66 GSM/GPRS modules used in telematics products; performed schematic design, PCB layout, prototype bring-up, and laboratory validation across multiple hardware platforms.",
        "Joined as a second-year B.Tech part-time intern; transitioned to full-time embedded engineer upon graduation — progressing to Lead Engineer within 2 years.",
    ]: bullet(doc, b)

    # ── INSPIREIN TECHNOLOGIES ────────────────────────────────────────────────
    company(doc, "INSPIREIN Technologies",
            tag="Vehicle Telematics & AIS140 GPS Tracking")
    role(doc, "Embedded Systems Engineer (Part-Time, Concurrent)", "2016 – 2018")
    bullet(doc,
           "Developed AIS140-compliant GPS-GPRS vehicle tracker firmware on PIC16F with M95 GSM modem and Quectel L86 GPS; "
           "implemented ignition detection, real-time location reporting, and SOS emergency alerting.")

    # ────────────────────────────────────────────────────────────────────────
    #  FLAGSHIP PROJECT PORTFOLIO  (6 projects)
    # ────────────────────────────────────────────────────────────────────────
    section(doc, "Flagship Project Portfolio")

    projects = [
        ("ESU & Phaco Machine Automated Test Equipment",
         "STM32, Python OCR, RS232, Relay Matrix, CAN, .NET — Class IIb medical device hardware validation system; "
         "eliminated 100% of manual measurement errors; generated automated certification reports per board."),
        ("Distributed Temperature Sensor Controller (DTS)",
         "STM32 + Linux IPC + RS232 + .NET HMI — zone-based optical-fiber temperature monitoring with multi-mode "
         "alarms (fiber break, over-temperature, rate-of-rise) for industrial fire detection applications."),
        ("Gamma Radiation Monitoring System — BARC Mumbai",
         "Custom sensor front-end + embedded firmware — 96% gamma detection accuracy for nuclear facility safety; "
         "delivered under Government of India contract for Bhabha Atomic Research Centre."),
        ("Kochi Metro Musical Staircase",
         "Raspberry Pi, capacitive sensing, distributed audio — Kerala's first public smart infrastructure installation; "
         "increased station engagement by 40%; featured as flagship IoT product deployment."),
        ("GSM/GPRS Asset Tracker (30-Day Battery Life)",
         "Quectel OpenCPU, Nucleus RTOS, DFM multilayer PCB — commercial-grade cellular asset tracker for high-value "
         "cargo; achieved 30-day battery backup through embedded power optimization and low-power architecture."),
        ("Industrial Automation Portfolio",
         "Delta PLC/HMI/VFD — delivered 3 industrial control systems: CNC Pipe Bending Machine (arbitrary-angle bending), "
         "Home Lift Safety Controller (obstacle detection, interlocking), and PLC Furnace Controller (PID, 20% cycle reduction)."),
    ]
    for title, desc in projects:
        bullet(doc, desc, bold_pre=title)

    # ────────────────────────────────────────────────────────────────────────
    #  LEADERSHIP & COMMUNITY
    # ────────────────────────────────────────────────────────────────────────
    section(doc, "Technical Leadership & Community")

    for b in [
        "Mentored engineers and student teams at 6+ national hackathons (2019–2024) spanning TinyML/IoT, Agri-Tech, and Women-in-Tech domains — events hosted by Thinkerspace Kochi, Christ College Bengaluru, CPCRI (ICAR), and CISCO Thinqbator × Amrita University.",
        "Delivered technical keynote talks at Pi Jam (Raspberry Pi Foundation), Arduino Day (FISAT College), and CISCO Thinqbator on Cellular IoT Architecture, GSM/GPRS Firmware Development, and MQTT Protocol Design.",
        "Presented Entrepreneurial Innovation Talk and launched Student Tech Dashboard at SNMIT (2023).",
    ]: bullet(doc, b)

    # ────────────────────────────────────────────────────────────────────────
    #  EDUCATION & CERTIFICATION
    # ────────────────────────────────────────────────────────────────────────
    section(doc, "Education & Certification")

    p_e = doc.add_paragraph()
    p_e.paragraph_format.space_before   = Pt(3)
    p_e.paragraph_format.space_after    = Pt(1)
    p_e.paragraph_format.keep_with_next = True
    r = p_e.add_run("Diploma in Digital Fabrication — Fab Academy (MIT-Affiliated)")
    rf(r, bold=True, size=10.5, color=DARK_NAVY)
    p_e.add_run("   ·   FABLAB, Kochi   ·   Dec 2019")

    bullet(doc,
           "Completed MIT's 'How To Make (Almost) Anything' curriculum: CAD/CAM, CNC machining, electronics production, "
           "3D printing, and embedded programming. Capstone: Automated Flute Playing Machine.")

    p_e2 = doc.add_paragraph()
    p_e2.paragraph_format.space_before   = Pt(5)
    p_e2.paragraph_format.space_after    = Pt(1)
    p_e2.paragraph_format.keep_with_next = True
    r2 = p_e2.add_run("B.Tech — Electronics & Communication Engineering")
    rf(r2, bold=True, size=10.5, color=DARK_NAVY)
    p_e2.add_run("   ·   [University Name]   ·   2016   ·   Main Project: Industrial-Grade 3D Printer")

    doc.save("Akhil_Joseph_Resume.docx")
    print("✓  3-page executive resume compiled → Akhil_Joseph_Resume.docx")

    # Convert to PDF
    import subprocess
    import os

    docx_filename = "Akhil_Joseph_Resume.docx"
    pdf_filename = "Akhil_Joseph_Resume.pdf"
    docx_path = os.path.abspath(docx_filename)
    pdf_path = os.path.abspath(pdf_filename)

    print("Converting DOCX to PDF...")
    try:
        ps_code = f"""
        $word = New-Object -ComObject Word.Application
        $word.Visible = $false
        $doc = $word.Documents.Open('{docx_path}')
        $doc.SaveAs('{pdf_path}', 17)
        $doc.Close()
        $word.Quit()
        """
        subprocess.run(["powershell", "-Command", ps_code], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        print(f"✓  3-page executive resume converted to PDF → {pdf_filename}")
    except Exception as e:
        print(f"⚠️  Could not convert to PDF: {e}")


if __name__ == "__main__":
    build()
