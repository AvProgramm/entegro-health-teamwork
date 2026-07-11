const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
  Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType,
  LevelFormat, convertInchesToTwip,
} = require("docx");
const fs = require("fs");

const ACCENT = "1F6F54"; // deep green — gut health / natural brand feel
const GREY = "666666";

const bullet = (text, opts = {}) =>
  new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { after: 60 },
    children: [
      ...(opts.lead ? [new TextRun({ text: opts.lead + " ", bold: true })] : []),
      new TextRun({ text }),
    ],
  });

const body = (text, opts = {}) =>
  new Paragraph({
    spacing: { after: 120 },
    children: [new TextRun({ text, ...opts })],
  });

const h1 = (text) =>
  new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 240, after: 120 },
    children: [new TextRun({ text })],
  });

const cellBorders = {
  top: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" },
  bottom: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" },
  left: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" },
  right: { style: BorderStyle.SINGLE, size: 4, color: "CCCCCC" },
};

function cell(text, { width, bold = false, shade = null, size = 20 } = {}) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    borders: cellBorders,
    shading: shade ? { type: ShadingType.CLEAR, fill: shade } : undefined,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: [
      new Paragraph({
        spacing: { after: 0 },
        children: [new TextRun({ text, bold, size })],
      }),
    ],
  });
}

// ---------- header meta table ----------
const metaW = [1800, 8560];
const metaRow = (k, v) =>
  new TableRow({
    children: [
      cell(k, { width: metaW[0], bold: true, shade: "EEF5F1" }),
      cell(v, { width: metaW[1] }),
    ],
  });

const metaTable = new Table({
  columnWidths: metaW,
  width: { size: 10360, type: WidthType.DXA },
  rows: [
    metaRow("Project", "Growth Strategy in a Recessionary Climate: Tactics for an Emerging Health & Wellness Brand"),
    metaRow("Organisation", "Time to First Bite (TTFB) & Entegro Health"),
    metaRow("Mentor", "Nikhil Kalanjee"),
    metaRow("Programme", "University of Warwick TeaMWork Summer Programme 2026, with Monash University (Australia, Malaysia, Indonesia)"),
    metaRow("Date", "2 July 2026 — Week 1 deliverable"),
  ],
});

// ---------- product table ----------
const prodW = [2200, 1500, 6660];
const prodRow = (a, b, c, head = false) =>
  new TableRow({
    children: [
      cell(a, { width: prodW[0], bold: head, shade: head ? ACCENT : null, size: 20 }),
      cell(b, { width: prodW[1], bold: head, shade: head ? ACCENT : null, size: 20 }),
      cell(c, { width: prodW[2], bold: head, shade: head ? ACCENT : null, size: 20 }),
    ],
  });

// white header text
function headRow() {
  const mk = (t, w) =>
    new TableCell({
      width: { size: w, type: WidthType.DXA },
      borders: cellBorders,
      shading: { type: ShadingType.CLEAR, fill: ACCENT },
      margins: { top: 60, bottom: 60, left: 100, right: 100 },
      children: [new Paragraph({ spacing: { after: 0 }, children: [new TextRun({ text: t, bold: true, color: "FFFFFF", size: 20 })] })],
    });
  return new TableRow({ children: [mk("Product", prodW[0]), mk("Listed price", prodW[1]), mk("Positioning read", prodW[2])] });
}

const productTable = new Table({
  columnWidths: prodW,
  width: { size: 10360, type: WidthType.DXA },
  rows: [
    headRow(),
    prodRow("Flourish Original", "US$34.95", "Core living liquid probiotic; organic, non-GMO, free of major allergens, vegan & keto friendly; glass and plastic bottle variants; subscription (autoship) available."),
    prodRow("Flourish Junior", "US$34.95", "Child/family version with a naturally sweet, apple-cider-like taste from a sorghum base; same living-probiotic platform."),
    prodRow("Flourish TO GO", "US$29.95", "Four-pack portable format; lowers the barrier for trial, travel, and gifting."),
    prodRow("Accessories & gift cards", "Varies", "Supporting ecommerce items rather than core SKUs."),
  ],
});

// ---------- sources ----------
const src = (t) =>
  new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { after: 30 },
    children: [new TextRun({ text: t, size: 16, color: GREY })],
  });

const doc = new Document({
  styles: {
    default: {
      document: { run: { font: "Calibri", size: 21 }, paragraph: { spacing: { line: 264 } } },
      heading1: { run: { font: "Calibri", size: 26, bold: true, color: ACCENT } },
    },
  },
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [
          {
            level: 0,
            format: LevelFormat.BULLET,
            text: "•",
            alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: convertInchesToTwip(0.25), hanging: convertInchesToTwip(0.15) } } },
          },
        ],
      },
    ],
  },
  sections: [
    {
      properties: {
        page: {
          size: { width: 12240, height: 15840 }, // US Letter
          margin: { top: 1000, bottom: 1000, left: 1000, right: 1000 },
        },
      },
      children: [
        new Paragraph({
          spacing: { after: 40 },
          children: [new TextRun({ text: "Week 1 Briefing: Entegro Health", bold: true, size: 40, color: ACCENT })],
        }),
        new Paragraph({
          spacing: { after: 160 },
          children: [new TextRun({ text: "Understanding the product, the company, the go-to-market approach, and the US wellness market landscape", italics: true, size: 22, color: GREY })],
        }),
        metaTable,
        new Paragraph({ spacing: { after: 120 }, children: [] }),

        h1("1. Executive Summary"),
        body("Entegro Health manufactures Flourish, a living liquid probiotic positioned on natural fermentation, strain diversity, and product quality. The public range is deliberately narrow — Flourish Original, Flourish Junior, and Flourish TO GO — which signals a focused brand with headroom to grow through sharper customer segmentation, stronger evidence-led messaging, and channel prioritisation."),
        body("The company runs a mixed go-to-market model: direct-to-consumer ecommerce on Shopify, subscription/autoship, a commissioned consultant channel, affiliate links, wholesale business partnerships with health practitioners and specialty stores, and education-led content. Its partner consultancy, Time to First Bite, specialises in fast, test-driven growth marketing for CPG and wellness brands, including Amazon DTC optimisation and retail (Walmart) listing work for probiotics companies."),
        body("The US context is attractive but pressured. Probiotics remain a structurally growing category (roughly US$10.5bn in 2026, growing at ~9.5% a year), yet consumers face 4.2% headline inflation and are changing how they buy — trading down in discretionary categories, buying in bulk, and switching to private label. The Week 1 question is therefore not whether probiotics are popular, but which consumer segment will keep paying for a premium liquid probiotic, through which channel, and with what proof of value."),

        h1("2. Product Range and Positioning"),
        productTable,
        new Paragraph({ spacing: { after: 60 }, children: [] }),
        body("Differentiators. Flourish is a living liquid rather than a freeze-dried capsule or powder: 11 probiotic strains from 5 families, 8 billion+ CFUs per dose, naturally acid-stable (survives stomach acid), small-batch fermented, third-party verified each batch, and made from organic, non-GMO, allergen-free ingredients. Customer proof is strong for the brand's size — a 4.94-star average across 191 verified store reviews."),
        body("Positioning read. Flourish sits closer to a premium natural wellness product than a mass supplement commodity. The liquid, fermented format is genuinely distinctive — and rides a cultural tailwind (gut health is mainstream; see Netflix's 'Hack Your Health: The Secrets of Your Gut') — but it also creates adoption barriers: taste, refrigeration/routine, habit formation, and the education needed versus capsules or gummies. At ~US$1.17 per daily serving, cost-per-day framing is a credible value story in a tight economy."),

        h1("3. Current Go-To-Market Approach"),
        bullet("Products sell through a Shopify storefront with reviews, first-order discounts, and a 30-day challenge offer.", { lead: "DTC ecommerce." }),
        bullet("Recurring purchase options with free-shipping incentives on 2+ bottle autoship — the margin and retention engine.", { lead: "Subscription/autoship." }),
        bullet("Monthly commission, personal-purchase discounts, cobranded sites, a partner portal, and no inventory requirement.", { lead: "Consultant channel." }),
        bullet("Wholesale pricing, direct ordering, and drop-ship for health practitioners, wellness centres, and specialty stores.", { lead: "Business partners." }),
        bullet("Gut-health education content, FAQs, and testimonials support a trust-building sales cycle typical of premium supplements.", { lead: "Education-led acquisition." }),
        bullet("Instagram, Facebook, YouTube, Pinterest, and affiliate pages indicate relationship-led growth rather than pure paid media.", { lead: "Social & referral." }),
        body("Working interpretation: this go-to-market footprint is broad for a small brand. The immediate opportunity is to identify the highest-conviction channel-segment pairing and sharpen the offer there. Notably, the Flourish Original product page showed as 'sold out' during our research — inventory and supply capacity is worth clarifying with the mentor."),

        h1("4. US Health & Wellness Market Landscape"),
        bullet("The US probiotics market is estimated at ~US$10.5bn in 2026 and forecast to grow at ~9.4–9.5% CAGR to 2031+; over 40% of US households now buy a probiotic-containing product each year.", { lead: "Structural demand is strong." }),
        bullet("Headline CPI rose 4.2% in the year to May 2026, with food up 3.1% and energy up 23.5% (BLS); PCE prices rose 4.1% (BEA). Consumers feel squeezed even where spending holds up.", { lead: "But wallets are pressured." }),
        bullet("Surveys show ~half of supplement users are buying the same amount and 23% more, with only ~4% stopping altogether — yet 57% have adjusted how they buy: private label, bulk formats, and cheaper alternatives.", { lead: "Supplements are resilient, not immune." }),
        bullet("The widely-shared 'Costco trade-down' narrative is more nuanced than the brief suggests: premium proteins are actually outgrowing cheaper cuts (partly GLP-1 driven), while trade-down concentrates in discretionary categories. Health spending is being protected.", { lead: "Trade-down is selective." }),
        bullet("NIH/ODS cautions that probiotic benefits are strain-specific and higher CFU counts are not automatically better; NCCIH notes probiotics sold as supplements need no FDA pre-approval but cannot make disease claims. Evidence discipline is a competitive weapon for a third-party-tested brand.", { lead: "Credibility is the battleground." }),

        h1("5. Initial Strategic Implications (Weeks 2–4)"),
        bullet("Possible segments — gut-health sufferers, wellness optimisers, parents (Junior), practitioner-referred clients — each need a different message and channel. Pick, don't average.", { lead: "Clarify the core buyer." }),
        bullet("Third-party testing, strain diversity, and survivability should be impossible to miss on every surface, because probiotic buyers face confusing claims.", { lead: "Make evidence visible." }),
        bullet("TO GO packs, first-order discounts, and the 30-day challenge convert cautious buyers unsure about taste or effect.", { lead: "Reduce trial friction." }),
        bullet("Lead with cost-per-serving, subscription savings, family use cases, and practitioner trust rather than premium wellness language alone.", { lead: "Recession-proof the value story." }),
        bullet("Business partners and consultants build trust and education; DTC subscription drives margin and repeat purchase. The final strategy should not grow every channel equally.", { lead: "Prioritise channels." }),

        h1("6. Questions for the Mentor"),
        bullet("Which channel currently drives most revenue, and where is there capacity to grow fastest?"),
        bullet("What are subscription retention/churn rates, and what does customer acquisition currently cost?"),
        bullet("What is the status of Amazon and retail (e.g. Walmart) expansion for Flourish?"),
        bullet("Is the 'sold out' status on Flourish Original a supply constraint we should factor into growth tactics?"),
        bullet("How would you like findings reported each week (format, level of detail, live vs. written)?"),

        h1("Sources"),
        src("Entegro Health — storefront, product pages (Flourish Original/Junior/TO GO), What's Inside, partnership pages: entegrohealth.com / entegrohealth.myshopify.com (accessed 2 July 2026)"),
        src("Time to First Bite — services and case studies: timetofirstbite.com (accessed 2 July 2026)"),
        src("U.S. Bureau of Labor Statistics — Consumer Price Index Summary, May 2026: bls.gov/news.release/cpi.nr0.htm"),
        src("U.S. Bureau of Economic Analysis — Personal Income and Outlays, May 2026: bea.gov"),
        src("MarketsandMarkets — Probiotic Supplement Market Report 2026–2031; Fortune Business Insights — Probiotics Market Report"),
        src("NIQ — 'From Inflation to Intention: How U.S. Consumers Are Redefining Value in 2026'; New Hope Network & WholeFoods Magazine — supplement consumer behaviour under inflation"),
        src("NIH Office of Dietary Supplements — Probiotics Fact Sheet; NCCIH — Probiotics: Usefulness and Safety"),
        src("Grocery Dive — Costco Q3 FY2026 earnings coverage (protein sales, pricing actions)"),
        src("Council for Responsible Nutrition — 2024 Consumer Survey & economic impact (US$158.6bn, 2023)"),
        src("Netflix — 'Hack Your Health: The Secrets of Your Gut' (title 81436688)"),
      ],
    },
  ],
});

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync("Week 1 Briefing - Entegro Health - FINAL.docx", buf);
  console.log("written", buf.length, "bytes");
});
