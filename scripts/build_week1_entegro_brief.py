from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


OUTPUT = "Week 1 Briefing - Entegro Health.docx"


BLUE = RGBColor(46, 116, 181)
DARK_BLUE = RGBColor(31, 77, 120)
MUTED = RGBColor(90, 90, 90)
LIGHT_FILL = "F2F4F7"
CALIBRI = "Calibri"


def set_run_font(run, name=CALIBRI, size=11, color=None, bold=None, italic=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:ascii"), name)
    run._element.rPr.rFonts.set(qn("w:hAnsi"), name)
    run.font.size = Pt(size)
    if color is not None:
        run.font.color.rgb = color
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic


def set_cell_shading(cell, fill):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=80, start=120, bottom=80, end=120):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def set_table_geometry(table, widths):
    table.autofit = False
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(sum(widths)))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_ind = tbl_pr.find(qn("w:tblInd"))
    if tbl_ind is None:
        tbl_ind = OxmlElement("w:tblInd")
        tbl_pr.append(tbl_ind)
    tbl_ind.set(qn("w:w"), "120")
    tbl_ind.set(qn("w:type"), "dxa")
    grid = tbl.tblGrid
    for child in list(grid):
        grid.remove(child)
    for width in widths:
        col = OxmlElement("w:gridCol")
        col.set(qn("w:w"), str(width))
        grid.append(col)
    for row in table.rows:
        for idx, cell in enumerate(row.cells):
            cell.width = Inches(widths[idx] / 1440)
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(widths[idx]))
            tc_w.set(qn("w:type"), "dxa")
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell)


def mark_header_row(row):
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = tr_pr.find(qn("w:tblHeader"))
    if tbl_header is None:
        tbl_header = OxmlElement("w:tblHeader")
        tr_pr.append(tbl_header)
    tbl_header.set(qn("w:val"), "true")


def add_para(doc, text="", style=None, bold_prefix=None):
    p = doc.add_paragraph(style=style)
    if bold_prefix and text.startswith(bold_prefix):
        r1 = p.add_run(bold_prefix)
        set_run_font(r1, bold=True)
        r2 = p.add_run(text[len(bold_prefix):])
        set_run_font(r2)
    else:
        r = p.add_run(text)
        set_run_font(r)
    return p


def add_bullets(doc, items):
    for item in items:
        p = doc.add_paragraph(style="List Bullet")
        r = p.add_run(item)
        set_run_font(r)


def add_heading(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    for run in p.runs:
        if level == 1:
            set_run_font(run, size=16, color=BLUE, bold=True)
        elif level == 2:
            set_run_font(run, size=13, color=BLUE, bold=True)
        else:
            set_run_font(run, size=12, color=DARK_BLUE, bold=True)
    return p


def add_key_value_table(doc, rows):
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    widths = [2050, 7310]
    set_table_geometry(table, widths)
    mark_header_row(table.rows[0])
    first = True
    for label, value in rows:
        if first:
            cells = table.rows[0].cells
            first = False
        else:
            cells = table.add_row().cells
        cells[0].text = ""
        cells[1].text = ""
        set_cell_shading(cells[0], LIGHT_FILL)
        r0 = cells[0].paragraphs[0].add_run(label)
        set_run_font(r0, bold=True)
        r1 = cells[1].paragraphs[0].add_run(value)
        set_run_font(r1)
    return table


def add_product_table(doc):
    rows = [
        ("Flourish Original", "$34.95", "Core living liquid probiotic; organic, non-GMO, vegan/keto-friendly, allergen-free positioning; glass/plastic bottle variants shown."),
        ("Flourish Junior", "$34.95", "Child/family-oriented version with naturally sweet apple-cider-like taste from sorghum base; same living liquid probiotic positioning."),
        ("Flourish TO GO", "$29.95", "Four-pack bundle for portable/trial use; same living liquid probiotic base positioning."),
        ("Accessories / gift cards", "Varies", "Supportive ecommerce items rather than core probiotic SKUs."),
    ]
    table = doc.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    widths = [2400, 1300, 5660]
    set_table_geometry(table, widths)
    mark_header_row(table.rows[0])
    headers = ["Product", "Listed price", "Working read"]
    for idx, h in enumerate(headers):
        cell = table.rows[0].cells[idx]
        set_cell_shading(cell, LIGHT_FILL)
        cell.text = ""
        run = cell.paragraphs[0].add_run(h)
        set_run_font(run, bold=True)
    for product, price, read in rows:
        cells = table.add_row().cells
        for idx, val in enumerate((product, price, read)):
            cells[idx].text = ""
            run = cells[idx].paragraphs[0].add_run(val)
            set_run_font(run)
    return table


def add_sources(doc):
    sources = [
        "Entegro Health, Flourish Original product page, accessed July 2, 2026: https://entegrohealth.myshopify.com/products/flourish-original-new-year-new-you",
        "Entegro Health, Flourish Junior product page, accessed July 2, 2026: https://entegrohealth.myshopify.com/products/flourish-junior",
        "Entegro Health, Flourish TO GO product page, accessed July 2, 2026: https://entegrohealth.myshopify.com/products/flourish-to-go-4-pack-bundle-1",
        "Entegro Health, What's Inside, accessed July 2, 2026: https://entegrohealth.com/whats-inside/",
        "Entegro Health, Consultant Partnership, accessed July 2, 2026: https://entegrohealth.com/join-as-entegro-consultant/",
        "Entegro Health, Business Partnership, accessed July 2, 2026: https://entegrohealth.com/join-with-business-account/",
        "Time to First Bite, homepage, accessed July 2, 2026: https://timetofirstbite.com/",
        "U.S. Bureau of Labor Statistics, Consumer Price Index Summary, May 2026: https://www.bls.gov/news.release/cpi.nr0.htm",
        "U.S. Bureau of Economic Analysis, Personal Income and Outlays, May 2026: https://www.bea.gov/news/2026/personal-income-and-outlays-may-2026",
        "NIH Office of Dietary Supplements, Probiotics Fact Sheet for Health Professionals: https://ods.od.nih.gov/factsheets/Probiotics-HealthProfessional/",
        "NCCIH, Probiotics: Usefulness and Safety: https://www.nccih.nih.gov/health/probiotics-usefulness-and-safety",
        "Council for Responsible Nutrition, 2024 Consumer Survey and Economic Impact materials: https://www.crnusa.org/resources/type/consumer-data and https://www.crnusa.org/newsroom/crn-report-dietary-supplement-companies-pump-more-158-billion-us-economy-23-2016",
    ]
    for s in sources:
        p = doc.add_paragraph(style="List Bullet")
        r = p.add_run(s)
        set_run_font(r, size=9, color=MUTED)


def main():
    doc = Document()
    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    section.header_distance = Inches(0.492)
    section.footer_distance = Inches(0.492)

    styles = doc.styles
    styles["Normal"].font.name = CALIBRI
    styles["Normal"].font.size = Pt(11)
    styles["Normal"].paragraph_format.space_after = Pt(6)
    styles["Normal"].paragraph_format.line_spacing = 1.10
    for style_name in ["List Bullet", "List Number"]:
        styles[style_name].font.name = CALIBRI
        styles[style_name].font.size = Pt(11)
        styles[style_name].paragraph_format.space_after = Pt(8)
        styles[style_name].paragraph_format.line_spacing = 1.167

    header = section.header.paragraphs[0]
    header.text = "Week 1 Briefing | Entegro Health"
    header.runs[0].font.size = Pt(9)
    header.runs[0].font.color.rgb = MUTED
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    footer.text = "Prepared for TeaMWork Summer 2026"
    footer.runs[0].font.size = Pt(9)
    footer.runs[0].font.color.rgb = MUTED

    title = doc.add_paragraph()
    title.paragraph_format.space_before = Pt(10)
    title.paragraph_format.space_after = Pt(4)
    run = title.add_run("Week 1 Briefing: Entegro Health")
    set_run_font(run, size=23, color=RGBColor(0, 0, 0), bold=True)
    subtitle = doc.add_paragraph()
    subtitle.paragraph_format.space_after = Pt(14)
    r = subtitle.add_run("Understanding the product, company, go-to-market approach, and US wellness landscape")
    set_run_font(r, size=12, color=MUTED)

    add_key_value_table(
        doc,
        [
            ("Project", "Growth Strategy in a Recessionary Climate: Tactics for an Emerging Health & Wellness Brand"),
            ("Organisation", "Time to First Bite & Entegro Health"),
            ("Mentor", "Nikhil Kalanjee"),
            ("Prepared", "July 2, 2026"),
        ],
    )

    add_heading(doc, "Executive Summary", 1)
    add_para(
        doc,
        "Entegro Health sells Flourish, a living liquid probiotic positioned around natural fermentation, gut health, broad-strain diversity, and product quality. The current public-facing product range is narrow but clear: Flourish Original, Flourish Junior, Flourish TO GO, plus accessories/gift cards. This suggests a focused brand with room to grow through clearer customer segmentation, stronger evidence-led messaging, and channel prioritisation.",
    )
    add_para(
        doc,
        "The company appears to use a mixed go-to-market model: direct ecommerce through Shopify, subscriptions/autoship, consultant and affiliate pathways, business partnerships with health practitioners/wellness centres/specialty stores, and education-led content. Time to First Bite's role is relevant because the consultancy specialises in growth plans, marketing strategy, execution, Amazon growth, and CPG/wellness work.",
    )
    add_para(
        doc,
        "The US market context is attractive but pressured. Wellness and supplements remain mainstream, but consumers are dealing with higher prices and may scrutinise premium products more carefully. For Week 1, the key question is not just whether probiotics are popular; it is which consumer segment will still pay for a premium liquid probiotic, through which channel, and with what proof of value.",
    )

    add_heading(doc, "Product Range and Positioning", 1)
    add_product_table(doc)
    add_para(
        doc,
        "Entegro's strongest differentiators are format and formulation. Flourish is sold as a living liquid probiotic rather than a freeze-dried capsule or powder. The brand emphasises organic and non-GMO ingredients, major-allergen-free formulation, vegan/keto friendliness, small-batch production, third-party testing, and a probiotic ecosystem with 11 strains across 5 families/genera. The stated benefit platform is gut health, with secondary credibility built through natural fermentation, quality control, and survivability through stomach acid.",
    )
    add_para(
        doc,
        "Positioning read: Flourish is closer to a premium natural wellness product than a mass supplement commodity. Its liquid, fermented format can make the brand more distinctive, but it also creates adoption barriers: taste, storage/use routine, habit formation, and need for education compared with capsules or gummies.",
    )

    add_heading(doc, "Current Go-To-Market Approach", 1)
    add_bullets(
        doc,
        [
            "Direct-to-consumer ecommerce: Products are sold through a Shopify storefront with add-to-cart, account login, major digital payment options, reviews, and a visible 30-day challenge/new-customer discount.",
            "Subscription/autoship: Product pages include recurring purchase language; partnership pages reference free shipping with 2+ autoship subscription.",
            "Consultant channel: Entegro offers a consultant pathway with monthly commission, personal-purchase discount, cobranded websites, partner portal, education resources, and no required inventory.",
            "Business partner channel: The brand targets health practitioners, wellness centres, and specialty health stores with wholesale pricing, direct ordering, drop-ship options, and account management.",
            "Education-led acquisition: The site has content around gut health, why probiotics, what's inside, FAQ, testimonials, and reviews, which supports a trust-building sales cycle.",
            "Social and referral surfaces: Public links to Instagram, Facebook, YouTube/LinkedIn/Pinterest and affiliate/partner pages indicate a relationship-led growth model rather than pure paid media only.",
        ],
    )
    add_para(
        doc,
        "Working interpretation: Entegro's current GTM is broad for a small brand. The immediate strategy opportunity is likely to pick the highest-conviction channel and customer segment, then make the offer sharper. The mentor should confirm which channel currently drives revenue and where the company has capacity to grow quickly.",
    )

    add_heading(doc, "US Health and Wellness Market Landscape", 1)
    add_bullets(
        doc,
        [
            "Demand remains structurally strong: wellness, supplements, gut health, immune health, and longevity continue to be mainstream consumer themes in the US.",
            "The supplement industry is economically significant. CRN reported a $158.6B total US economic impact for the dietary supplement industry in 2023.",
            "The market is credibility-sensitive. NIH/ODS notes that not all probiotic-labelled products have proven health benefits, effects can be strain-specific, and high CFU counts are not automatically better.",
            "Regulatory language matters. NCCIH notes many probiotics are sold as dietary supplements and do not require FDA approval before marketing; brands cannot make disease-risk health claims without FDA consent.",
            "Consumer pressure is real. BLS reported May 2026 CPI up 4.2% year-on-year, with food up 3.1% and energy up 23.5%. BEA reported May 2026 PCE spending up 0.7%, but PCE prices up 4.1% year-on-year.",
            "Implication: premium wellness products still have demand, but value messaging, proof, bundles, subscriptions, and clear use cases become more important when consumers are managing cost-of-living pressure.",
        ],
    )

    add_heading(doc, "Initial Strategic Implications", 1)
    add_bullets(
        doc,
        [
            "Clarify the core buyer: Possible targets include gut-health sufferers, wellness optimisers, parents buying Junior, health-practitioner clients, or subscription wellness consumers. Each needs a different message and channel.",
            "Make evidence and quality visible: Third-party testing, strain diversity, shelf-life/CFU clarity, and storage guidance should be easy to find because probiotic consumers face confusing claims.",
            "Reduce trial friction: The TO GO pack, first-order discount, bundles, and 30-day challenge can help convert cautious buyers who are unsure about taste or effectiveness.",
            "Use recession-proof value framing: Focus on cost per serving, subscription convenience, family use cases, practitioner trust, and habit-building rather than only premium wellness language.",
            "Prioritise channels: Business partners and consultants may support trust and education, while DTC/subscription supports margin and repeat purchase. The final strategy should not try to grow every channel equally.",
        ],
    )

    add_heading(doc, "Open Questions for the Mentor", 1)
    add_bullets(
        doc,
        [
            "What is the minimum viable output that would be genuinely useful by the end of four weeks?",
            "Which current channel drives the most revenue: DTC, autoship, consultants, business partners, Amazon/retail, or another route?",
            "Who is the highest-priority customer segment today?",
            "What internal data can be shared: sales by SKU/channel, repeat purchase rate, subscription retention, customer feedback, traffic, reviews, or CAC?",
            "Which constraint matters most right now: budget, inventory, production capacity, messaging compliance, taste adoption, or awareness?",
            "Are there specific competitors or brands the team should benchmark?",
        ],
    )

    add_heading(doc, "Sources Reviewed", 1)
    add_sources(doc)

    doc.save(OUTPUT)


if __name__ == "__main__":
    main()
