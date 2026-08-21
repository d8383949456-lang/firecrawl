#!/usr/bin/env python3
"""Generate US vs India enterprise AI trends research report as .docx."""

from datetime import date

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Inches, Pt, RGBColor, Cm, Emu


NAVY = RGBColor(0x0F, 0x2C, 0x59)
ACCENT = RGBColor(0x1B, 0x4F, 0x72)
MUTED = RGBColor(0x4A, 0x4A, 0x4A)
TABLE_HEADER_BG = "0F2C59"
TABLE_ALT_BG = "F4F7FB"


def set_run_font(run, name="Calibri", size=11, bold=False, italic=False, color=None):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color


def shade_cell(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), hex_color)
    shd.set(qn("w:val"), "clear")
    tcPr.append(shd)


def set_cell_text(cell, text, *, bold=False, color=None, size=10, align="left"):
    cell.text = ""
    p = cell.paragraphs[0]
    if align == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold, color=color)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.space_before = Pt(2)


def add_heading_styled(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = NAVY
        run.font.name = "Calibri"
    return h


def add_para(doc, text, *, size=11, bold=False, italic=False, space_after=8, first_line=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    if first_line:
        p.paragraph_format.first_line_indent = Inches(0.2)
    run = p.add_run(text)
    set_run_font(run, size=size, bold=bold, italic=italic, color=MUTED if italic and not bold else None)
    return p


def add_bullet(doc, text, *, level=0):
    p = doc.add_paragraph(style="List Bullet")
    p.clear()
    p.paragraph_format.left_indent = Inches(0.35 + 0.25 * level)
    p.paragraph_format.space_after = Pt(4)
    run = p.add_run(text)
    set_run_font(run, size=11)
    return p


def add_caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(12)
    run = p.add_run(text)
    set_run_font(run, size=9, italic=True, color=MUTED)


def add_table(doc, headers, rows, col_widths=None):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    table.autofit = True
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        shade_cell(cell, TABLE_HEADER_BG)
        set_cell_text(cell, h, bold=True, color=RGBColor(255, 255, 255), size=10)
    for r_idx, row in enumerate(rows):
        for c_idx, val in enumerate(row):
            cell = table.rows[r_idx + 1].cells[c_idx]
            if r_idx % 2 == 1:
                shade_cell(cell, TABLE_ALT_BG)
            set_cell_text(cell, val, size=10)
    if col_widths:
        for row in table.rows:
            for i, w in enumerate(col_widths):
                row.cells[i].width = Inches(w)
    doc.add_paragraph()
    return table


def set_narrow_margins(section):
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)


def add_footer(section):
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("Enterprise AI Deployment Trends — United States vs India  |  Confidential research briefing  |  Page ")
    set_run_font(run, size=8, color=MUTED)
    # PAGE field
    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "end")
    run2 = p.add_run()
    run2._r.append(fldChar1)
    run2._r.append(instr)
    run2._r.append(fldChar2)
    set_run_font(run2, size=8, color=MUTED)


def build():
    doc = Document()
    section = doc.sections[0]
    set_narrow_margins(section)
    add_footer(section)

    # Cover
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(36)
    run = p.add_run("RESEARCH BRIEFING")
    set_run_font(run, size=12, bold=True, color=ACCENT)

    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(6)
    run = p.add_run("Latest Trends in Artificial Intelligence\nand What Is Shaping Enterprise Deployment")
    set_run_font(run, size=26, bold=True, color=NAVY)

    p = doc.add_paragraph()
    run = p.add_run("United States large-enterprise practices versus India-specific adoption — a comparative market report")
    set_run_font(run, size=14, italic=True, color=ACCENT)

    add_para(
        doc,
        "Prepared: 21 August 2026  ·  Coverage window: 2025–mid-2026  ·  Geography: United States (large enterprises) and India (domestic enterprises, IT services, and GCCs)",
        size=10,
        italic=True,
        space_after=6,
    )
    add_para(
        doc,
        "Sources include Stanford HAI AI Index 2026, McKinsey State of AI 2025, IBM Institute for Business Value CEO Study 2026, Deloitte State of AI in the Enterprise (India insights, 2026), NASSCOM / KPMG / Salesforce (October 2025), NASSCOM–Avasant Digital Enterprise 2025, NASSCOM–Zinnov GCC research, MeitY / PIB IndiaAI Mission updates, Microsoft / GitHub India announcements, RBI FREE-AI (August 2025), and DPDP Act / Rules analysis. Figures are as published by the cited organisations; survey samples are not always nationally representative.",
        size=10,
        italic=True,
        space_after=18,
    )

    add_heading_styled(doc, "1. Executive summary", 1)
    add_para(
        doc,
        "Enterprise AI in 2025–2026 is no longer a question of whether organisations use models. It is a question of whether they can industrialise them: redesign work, govern agents, prove earnings impact, and control data. McKinsey’s global survey (fielded June–July 2025; 1,993 respondents in 105 countries) found 88 percent of organisations regularly using AI in at least one function, up from 78 percent a year earlier — yet roughly two-thirds had still not begun scaling AI across the enterprise, and only about 6 percent qualified as “high performers” with material EBIT impact. Stanford HAI’s 2026 AI Index independently reports the same 88 percent organisational-adoption figure for 2025, with generative AI in at least one function at about 70–79 percent depending on the precise cut, and AI-agent use still in the single digits in most functions.",
    )
    add_para(
        doc,
        "What is shaping deployment in large U.S. enterprises is therefore not model access — frontier capability is accelerating (SWE-bench Verified rose from about 60 percent to near 100 percent of a human baseline in a year) — but five industrial factors: (1) C-suite ownership, including a surge in Chief AI Officers (76 percent of organisations in IBM’s 2026 CEO study, up from 26 percent in 2025); (2) workflow redesign rather than tool overlay; (3) agentic systems that act across steps, still early but now on the CIO agenda; (4) data-centre and energy-scale infrastructure (the United States hosted 5,427 data centres in the 2026 AI Index, more than ten times any other country); and (5) investment concentration (U.S. private AI investment of $285.9 billion in 2025, more than 23 times China’s reported private figure of $12.4 billion, with the caveat that Chinese public spending is understated).",
    )
    add_para(
        doc,
        "India’s picture is dual. On usage velocity, Indian enterprises often outpace global averages. Deloitte’s 2026 State of AI in the Enterprise India insights (200 Indian leaders inside a 3,235-leader global survey, August–September 2025) ranked India first of 15 countries/regions on at-scale adoption; 40 percent of Indian respondents reported significant or full AI use versus about 28 percent globally. An EY–CII November 2025 finding, cited by Microsoft, put 47 percent of Indian enterprises with multiple generative-AI use cases in production. India’s IT majors have also executed some of Microsoft’s largest Copilot rollouts (Infosys, TCS and Wipro each above 100,000 Microsoft 365 Copilot seats by June 2026). NASSCOM–Zinnov report more than 1,200 India GCCs with embedded AI/ML and about 250,000 AI professionals, delivering AI work for global (often U.S.) parents.",
    )
    add_para(
        doc,
        "The gap is therefore not “India does not use AI.” It is that several practices that now distinguish scaled U.S. large-enterprise programmes have not yet found comparable adoption in India’s domestic, non-IT core economy: industrial-grade data platforms and retrieval-augmented generation (RAG) over trusted enterprise knowledge; MLOps/LLMOps and model-risk management as production disciplines; end-to-end workflow redesign (not copilots sitting on top of unchanged processes); autonomous multi-step agents in regulated operations; proprietary or domain models treated as IP; on-shore GPU/data-centre depth; and privacy-by-design pipelines that survive the Digital Personal Data Protection (DPDP) Act, 2023 and the DPDP Rules, 2025. Depth of specialist expertise remains thin (Deloitte: 0–4 percent of Indian organisations reporting very high AI expertise versus 2–8 percent globally). Data readiness is the binding constraint: Dun & Bradstreet’s India AI Momentum work found only 4 percent of organisations judging their data fully ready for AI at scale; a 100-CIO India study (late 2025–early 2026) found 61 percent citing internal data readiness as the primary barrier.",
    )

    add_heading_styled(doc, "2. How this briefing was built", 1)
    add_para(
        doc,
        "Primary web sources were opened in a browser where accessible (Stanford HAI 2026 AI Index, IBM CEO Study 2026 landing page, Deloitte India press room). McKinsey’s State of AI 2025 page was geo/bot-restricted in the browser session; statistics below are taken from the published McKinsey article text retrieved independently. India-specific figures were taken from NASSCOM publications, KPMG–NASSCOM–Salesforce (October 2025), MeitY/PIB, RBI, Microsoft/GitHub, Deloitte, and sector surveys. Conflicting survey headlines (India “leads at-scale adoption” versus “maturity stuck near 2.45/4”) are treated as a feature of the market, not a data error: IT services and GCCs are scaling tools for global clients faster than many domestic manufacturers, banks, and mid-market firms can industrialise data and governance.",
    )

    add_heading_styled(doc, "3. Latest AI trends that matter for enterprises (2025–2026)", 1)

    add_heading_styled(doc, "3.1 Capability is still accelerating, and it is jagged", 2)
    add_para(
        doc,
        "Stanford HAI’s 2026 AI Index is the cleanest independent scoreboard. Industry produced over 90 percent of notable frontier models in 2025. Several models now meet or exceed human baselines on PhD-level science questions, multimodal reasoning, and competition mathematics. SWE-bench Verified coding performance rose from about 60 percent to near 100 percent of the human baseline in a single year. Agents improved from 12 percent to about 66 percent task success on OSWorld (real computer tasks), while still failing roughly one in three structured attempts. The same report notes the “jagged frontier”: a model can win an International Mathematical Olympiad gold medal and still read analog clocks correctly only about half the time. For CIOs, that pattern argues for human-in-the-loop controls, evaluation harnesses, and narrow workflows — not unbounded autonomy.",
    )

    add_heading_styled(doc, "3.2 Agentic AI is the 2026 deployment headline, not chat", 2)
    add_para(
        doc,
        "McKinsey’s 2025 survey put 23 percent of organisations scaling an agentic system in at least one function and 39 percent experimenting (62 percent combined). In any given function, no more than 10 percent were scaling agents. IT and knowledge management lead (service-desk automation; deep research). Stanford’s economy chapter finds agent deployment still in the single digits across nearly all functions. The commercial implication: 2024 was copilots; 2025–2026 is agents that plan and execute multi-step work — still early, already a board topic, and already colliding with privacy, audit, and identity systems.",
    )

    add_heading_styled(doc, "3.3 From pilots to earnings: the high-performer playbook", 2)
    add_para(
        doc,
        "McKinsey’s high performers (about 6 percent of respondents) share a pattern: they intend transformative — not incremental — change; they redesign workflows end-to-end (nearly 3× more likely); they scale agents 3–5× more often; they put more than 20 percent of digital budget into AI in more than a third of cases; and senior leaders own the programme (3× more likely to strongly agree). Only 39 percent of all respondents attributed any EBIT impact to AI, and most of those said it was under 5 percent of EBIT. Qualitative gains are more common: 64 percent reported improved innovation; about 45 percent improved customer satisfaction and competitive differentiation. The U.S. large-enterprise conversation has therefore shifted from “do we have a chatbot?” to “which processes did we actually rewire, and what is the P&L line?”",
    )

    add_heading_styled(doc, "3.4 C-suite redesign and the CAIO", 2)
    add_para(
        doc,
        "IBM Institute for Business Value’s 2026 CEO study (about 2,000 CEOs across 33 geographies and 21 industries, February–April 2026) found 76 percent of surveyed organisations now have a Chief AI Officer, versus 26 percent in 2025. Organisations with an AI-first C-suite design had scaled about 10 percent more AI initiatives enterprise-wide. IBM also reports a roughly 5 percent higher return on AI investment where a CAIO exists. Yet only 25 percent of the workforce is using AI regularly, even though 86 percent of CEOs believe employees have the skills — a utilisation gap, not only a talent-supply gap. Sixty-four percent of CEOs are comfortable using AI to inform major strategic decisions; 83 percent say AI sovereignty is essential to business strategy. These are global CEO figures, heavily weighted to large organisations of the type that dominate U.S. enterprise buying.",
    )

    add_heading_styled(doc, "3.5 Infrastructure, sovereignty, and concentration", 2)
    add_para(
        doc,
        "The United States remains the gravity well of compute: 5,427 data centres, more than ten times any other country, and the highest national energy draw for AI. TSMC still fabricates almost every leading AI chip, with a U.S. expansion beginning operations in 2025. National AI strategies and “sovereign AI” spending are spreading, including in India and the EU, but model production remains concentrated in the U.S. and China. Open-source contributions from the rest of the world are rising and, on GitHub, now outpace Europe and approach the United States — a relevant fact for India’s developer-heavy path.",
    )

    add_heading_styled(doc, "3.6 Risk is lagging capability", 2)
    add_para(
        doc,
        "Stanford records 362 documented AI incidents in the latest year, up from 233 in 2024. Capability benchmarks are nearly universal among frontier labs; responsible-AI benchmarks are not. McKinsey finds 51 percent of AI-using organisations have already seen at least one negative consequence, with inaccuracy the most common (nearly one-third). High performers, who ship more use cases, also report more IP and regulatory incidents — they mitigate more risks because they hit more of them. That is the mature U.S. pattern: production plus controls, not production instead of controls.",
    )

    add_heading_styled(doc, "4. What is shaping AI deployment in large U.S. enterprises", 1)
    add_para(
        doc,
        "Large U.S. enterprises (Fortune 500 and $5 billion-plus revenue organisations, which McKinsey shows are far more likely to be in the “scaling” third) are being pulled by the following forces.",
    )
    add_bullet(
        doc,
        "Platform lock-in and multi-model routing. Azure OpenAI, Amazon Bedrock, Google Vertex, and Anthropic enterprise contracts are now standard procurement objects. IBM’s study emphasises a “customise the AI mix, not just the model” posture: routing, fine-tuning, retrieval, and agents on top of several foundation models.",
    )
    add_bullet(
        doc,
        "Copilots as the on-ramp, agents as the roadmap. Microsoft reported 20 million paid Microsoft 365 Copilot seats globally and a four-fold rise in customers with 50,000-plus deployments. GitHub Copilot sits at about 26 million users worldwide. U.S. firms treat these as identity-integrated, tenant-grounded deployments (Entra ID, Purview, DLP) rather than consumer ChatGPT.",
    )
    add_bullet(
        doc,
        "Knowledge systems (RAG, graph RAG, enterprise search). Scaled U.S. programmes put governed document stores, permissions, and evaluation of grounded answers at the centre. This is how regulated industries (healthcare, banking, legal) reduce hallucination without waiting for a perfect private LLM.",
    )
    add_bullet(
        doc,
        "LLMOps / MLOps. Continuous evaluation, prompt and model versioning, human-validation gates (a top McKinsey high-performer differentiator), cost/latency observability, and red-teaming are becoming table stakes in U.S. banks and hyperscaler-native software firms.",
    )
    add_bullet(
        doc,
        "Workforce and change. IBM: 53 percent of employees expected to need upskilling in current roles by 2028; 29 percent reskilling into different roles. McKinsey: 32 percent of respondents expect enterprise-wide workforce reductions of 3 percent or more in the next year due to AI; large firms hire data and ML engineers even while they expect net reductions elsewhere.",
    )
    add_bullet(
        doc,
        "Governance architecture. CAIO plus legal, CISO, and (increasingly) CHRO. Shadow-AI programmes issue approved tools because 51 percent have already seen harm. U.S. public trust in government to regulate AI is among the lowest in Stanford’s cross-country set (31 percent), so enterprises are building private control planes rather than waiting for a federal AI statute.",
    )
    add_bullet(
        doc,
        "Capital intensity. $285.9 billion of U.S. private AI investment in 2025 funds internal GPU clusters, long-term cloud commitments, and custom model programmes that most Indian domestic groups cannot match on-balance-sheet. That capital is what makes “production RAG + agents + eval harness” a default architecture in U.S. large tech, finance, and healthcare systems.",
    )

    add_heading_styled(doc, "5. India-specific data", 1)
    add_para(
        doc,
        "This section isolates numbers that are explicitly India (or India-weighted) rather than global averages applied to India.",
    )

    add_heading_styled(doc, "5.1 Market size, talent, and public mission", 2)
    add_table(
        doc,
        ["Metric", "India figure", "Source / date"],
        [
            [
                "India AI market",
                "About USD 8 billion in 2025; ~26% CAGR to nearly USD 32 billion by 2031",
                "KPMG–NASSCOM–Salesforce, Oct 2025 (citing market estimates)",
            ],
            [
                "AI economic impact (IDC)",
                "Projected > USD 115 billion in India by end-2027",
                "IDC, cited in KPMG–NASSCOM–Salesforce, Oct 2025",
            ],
            [
                "GDP upside",
                "NITI Aayog: USD 500–600 billion by 2035; PIB also cites USD 1.7 trillion by 2035 in a later note — treat as scenario ranges, not a single forecast",
                "KPMG citing NITI Aayog; PIB “Transforming India with AI”, 12 Oct 2025",
            ],
            [
                "IndiaAI Mission outlay",
                "₹10,371.92 crore over five years (Cabinet, March 2024)",
                "MeitY / PIB",
            ],
            [
                "Public GPU pool",
                "About 38,000 GPUs onboarded; subsidised access cited at ₹65/hour; 93.18 lakh GPU-hours sanctioned across 237 projects (Lok Sabha, Aug 2026 reporting)",
                "PIB Oct 2025; MeitY parliamentary answers 2026",
            ],
            [
                "AIKosha",
                "3,000+ datasets and 243 AI models across 20 sectors (by July 2025)",
                "PIB Oct 2025",
            ],
            [
                "Tech industry revenue",
                "USD 282.6 billion in FY2025E (incl. hardware); path toward ~USD 300 billion / USD 315 billion in subsequent NASSCOM outlooks",
                "NASSCOM Strategic Review 2025 and 2026 coverage",
            ],
            [
                "IT services AI revenue",
                "Upwards of USD 10–12 billion in FY2026",
                "NASSCOM Annual Strategic Review 2026 (Hindu Business Line)",
            ],
            [
                "Developer base",
                "GitHub: India largest community, >27 million developers (2026); ~22 million cited earlier in 2026 Financial Express interview — definitions differ by date/cut",
                "Microsoft Source Asia, May 2026; Financial Express / GitHub",
            ],
            [
                "AI talent concentration growth",
                "Highest growth in AI talent concentration in 2024 among compared countries; +252% since 2016 (Stanford 2025 Index, cited by KPMG)",
                "Stanford 2025 AI Index via KPMG–NASSCOM",
            ],
        ],
    )
    add_caption(doc, "Table 1. India market, mission, and talent indicators (as published).")

    add_heading_styled(doc, "5.2 Enterprise adoption inside India", 2)
    add_table(
        doc,
        ["Finding", "Detail", "Source"],
        [
            [
                "NASSCOM AI Adoption Index",
                "Score 2.45 / 4; PIB states 87% of enterprises actively using AI solutions. Index 2.0 reporting also cited a move from 2.45 to 2.47 and 40% beyond PoC into production (2024 vintage).",
                "PIB Oct 2025; NASSCOM AI Enterprise Adoption Index coverage",
            ],
            [
                "BCG (via PIB)",
                "About 26% of Indian companies have achieved AI maturity at scale",
                "PIB Oct 2025",
            ],
            [
                "Deloitte 2026 India insights",
                "40% significant or full AI use vs ~28% global; rank 1/15 on at-scale adoption and on AI in strategic decisions. Function-level at-scale: product development 62%, strategy & operations 56%, marketing & sales 55%, supply chain 48%. High AI expertise 0–4% vs 2–8% globally.",
                "Deloitte State of AI in the Enterprise, India, 2026 (N=200 India)",
            ],
            [
                "EY–CII (Nov 2025)",
                "47% of Indian enterprises with multiple GenAI use cases in production; 23% in pilot",
                "Cited by Microsoft Source Asia, 26 May 2026",
            ],
            [
                "NASSCOM–Avasant Digital Enterprise 2025",
                "27% of companies report AI agents in production or at scale; 31% at PoC. Highest jump in digital budget share going to AI in CY2025. 55% of CY2024 digital-services deals were AI PoCs or production, often <6 or 6–24 months.",
                "NASSCOM–Avasant, CY2025 outlook",
            ],
            [
                "NASSCOM AI-first global survey",
                "Of 505 global enterprises, 90% still experimenting or on isolated use cases; only ~10% “AI-first.” 2-in-3 of the AI-first cohort raising AI spend growth in CY26 vs CY25.",
                "NASSCOM Insights (global sample, relevant to India delivery)",
            ],
            [
                "CXO spend intent",
                "90% of CXOs increasing AI’s share of digital budgets in CY26 (NASSCOM SR 2026 coverage)",
                "NASSCOM Annual Strategic Review 2026",
            ],
            [
                "KPMG–NASSCOM–Salesforce survey",
                "200+ decision makers, 10 cities, June–Sept 2025; majority large enterprises (>₹1,000 crore revenue). Sectors: BFSI, healthcare, real estate, manufacturing, consumer goods.",
                "Enterprise Transformation with AI, Oct 2025",
            ],
            [
                "AWS survey (cited)",
                "83% of surveyed companies appointed a CAIO — sample is AWS-linked and should not be read as all-India large-enterprise prevalence",
                "KPMG–NASSCOM–Salesforce, Oct 2025",
            ],
        ],
    )
    add_caption(doc, "Table 2. India enterprise adoption surveys. Note sample bias toward digitally mature and large firms.")

    add_heading_styled(doc, "5.3 GCCs and IT services: India as the U.S. enterprise’s AI factory", 2)
    add_para(
        doc,
        "A large share of “U.S. enterprise AI” is already executed in India. NASSCOM–Zinnov (FY2026): 2,117 GCCs, 3,728 units, about 2.36 million professionals, $98.4 billion revenue; 506 of the Forbes Global 2000 run India operations. More than 1,200 GCCs have embedded AI/ML; 250+ dedicated CoEs; about 250,000 AI professionals. Nearly half of GCCs set up since FY2021 were AI-core from inception. Microsoft (3 June 2026): Infosys, TCS and Wipro each scaled Microsoft 365 Copilot above 100,000 employees (collective 300,000+ seats in under six months from the December 2025 50,000-seat commitments). GitHub called India its fastest-growing Copilot geography, driven by IT majors. This is adoption — but it is often adoption of U.S. platforms to serve U.S. and European clients, not necessarily the same stack inside a Pune manufacturer’s plants or a regional bank’s core.",
    )

    add_heading_styled(doc, "5.4 Policy and regulation that uniquely shape Indian deployment", 2)
    add_bullet(
        doc,
        "IndiaAI Mission (MeitY): compute, applications, datasets (AIKosha), startup financing, future skills, safe/trusted AI, and indigenous foundation models (Sarvam, BharatGen and others among shortlisted teams). Public compute is real but, per parliamentary detail, actual subsidised users remain concentrated in academia, startups, MSMEs and government entities — not a substitute for hyperscaler contracts at Reliance-, Tata-, or HDFC-scale.",
    )
    add_bullet(
        doc,
        "DPDP Act, 2023 and DPDP Rules notified 13 November 2025: consent is purpose-specific; training is a distinct purpose; there is no GDPR-style “legitimate interests” escape hatch for model improvement. Withdrawal, erasure, and fiduciary accountability collide with agentic systems that chain tools and reuse data. Substantive provisions phase in (consent managers at 12 months; most substantive rules at 18 months). Penalties can reach ₹250 crore per violation. This is the single largest legal difference versus U.S. federal practice, where there is still no comprehensive federal privacy statute equivalent to DPDP.",
    )
    add_bullet(
        doc,
        "RBI FREE-AI committee report (13 August 2025): seven “Sutras,” 26 recommendations, six pillars (infrastructure, policy, capacity, governance, protection, assurance). Advisory today; expected to feed master directions for banks and NBFCs (board-approved AI policy, inventory, lifecycle validation, incident reporting, DPDP-aligned data practices, third-party contractual controls). This slows unsupervised agent rollout in BFSI relative to U.S. banks that already run model-risk-management (SR 11-7 style) programmes and are grafting gen-AI onto them.",
    )
    add_bullet(
        doc,
        "National AI governance framework (September 2025) and the absence of a dedicated AI Act: India is principle-and-sector led (MeitY, RBI, SEBI emerging), not EU AI Act-style horizontal risk classes. KPMG notes India has not formally adopted a comprehensive AI law.",
    )
    add_bullet(
        doc,
        "Digital Public Infrastructure (UPI at >20 billion transactions/month; Aadhaar; DBT savings cited at ₹3.48 lakh crore) is a uniquely Indian substrate for population-scale AI in public services and fintech — an area where India is ahead of the United States, not behind.",
    )

    add_heading_styled(doc, "5.5 Barriers that Indian surveys actually measure", 2)
    add_bullet(
        doc,
        "Data: Dun & Bradstreet — only 4% say enterprise data is fully ready for AI at scale. NEO Market Intelligence (100 CIOs, Nov 2025–Feb 2026) — 61% name internal data readiness as the primary barrier (cost 17%, vendor immaturity 12%). Manufacturing: Rockwell 2026 State of Smart Manufacturing — 60% of Indian manufacturers say inability to capture/use existing data is the top internal obstacle, versus 37% globally (the “1.6× problem”).",
    )
    add_bullet(
        doc,
        "Responsible AI: NASSCOM State of Responsible AI in India 2025 — ~43% cite lack of high-quality data as the biggest RAI barrier; ~20% regulatory uncertainty; ~15% skilled personnel. RAI “mature” practices: ~31% TMT, ~35% BFSI, ~18% healthcare.",
    )
    add_bullet(
        doc,
        "KPMG–NASSCOM core barriers: legacy integration and data fragmentation; uneven function adoption (sales/marketing experiments vs finance/HR caution); foreign-cloud sovereignty concern; MLOps/AI-engineering shortage; unclear ROI and trust. Finance and HR lag because of legacy cores and fairness/explainability demands.",
    )
    add_bullet(
        doc,
        "SMEs: affordability and specialist talent; NASSCOM Index commentary that most MSMEs see the opportunity but cannot fund or staff it.",
    )

    add_heading_styled(doc, "6. What is working in the United States but is still under-adopted in the Indian market", 1)
    add_para(
        doc,
        "The comparison below is deliberately not “India is behind on chatbots.” On several usage surveys India is ahead. The gaps are industrial practices that convert usage into durable advantage inside domestic enterprises (and that U.S. large enterprises now treat as standard, even if they too struggle with EBIT).",
    )

    add_table(
        doc,
        ["Practice that works in large U.S. enterprises", "Evidence it is working (US / global large-firm)", "Why it is still thin in India (especially domestic core economy)"],
        [
            [
                "Enterprise-wide workflow redesign, not tool overlay",
                "McKinsey high performers ~3× more likely to redesign workflows; ~6% achieve >5% EBIT from AI. Nearly half of >$5bn-revenue firms are in the scaling phase vs 29% of <$100m firms.",
                "KPMG: siloed, short-term use cases; missing shared operating model. Copilot seat counts at TCS/Infosys/Wipro are world-class, but many domestic firms still layer gen-AI on unchanged ERP/core-banking processes.",
            ],
            [
                "Production RAG / permissioned enterprise knowledge",
                "Knowledge management is now a top AI function globally (McKinsey). Grounded retrieval is how U.S. regulated firms ship assistants without a private LLM.",
                "Only 4% of Indian organisations call data fully AI-ready (Dun & Bradstreet). Departmental ERP/CRM ownership and OT/IT splits (manufacturing 60% vs 37% global) block a single retrieval layer. Vanilla LLM APIs remain common where RAG would be the U.S. default.",
            ],
            [
                "LLMOps, eval harnesses, human-validation gates",
                "Top McKinsey differentiator: defined processes for when model output needs human validation. U.S. banks extend SR 11-7-like model risk management to gen-AI.",
                "KPMG lists MLOps/AI-engineering shortage and costly outsourcing. Deloitte: very high expertise 0–4% in India vs 2–8% globally. NASSCOM RAI: only ~18% of healthcare at mature RAI.",
            ],
            [
                "Autonomous multi-step agents in core operations",
                "23% scaling agents in ≥1 function (McKinsey 2025); IBM CEOs redesigning C-suites around an “AI-agent flywheel.” OSWorld agent success ~66%.",
                "NASSCOM–Avasant: 27% agents in production/at scale is non-trivial, but Stanford still finds single-digit function-level agent use globally. In India, DPDP purpose limitation + RBI FREE-AI (inventory, audit, incident reporting) make unsupervised agents in BFSI high-friction. Agents thrive in ITSM/legal CoEs inside GCCs more than in domestic credit underwriting.",
            ],
            [
                "CAIO with P&L authority and C-suite rewrite",
                "IBM 2026: 76% have a CAIO (from 26%); ~5% higher AI ROI; 10% more initiatives scaled when C-suite is AI-first. 77% say talent and technology leadership are converging.",
                "NASSCOM notes CAIO hiring intent, and an AWS survey claimed 83% — but that is not a census of India Inc. Many Indian groups still park AI under CIO/CTO/innovation labs without business-unit P&L. IBM’s 25% employee utilisation problem is worse where change management is weaker.",
            ],
            [
                "Custom / domain models treated as IP",
                "U.S. leaders fine-tune and distill on proprietary data; IBM emphasises custom AI mix and sovereignty (83% of CEOs). Frontier production remains U.S./China concentrated (Stanford).",
                "India’s sovereign models (Sarvam, BharatGen, Krutrim, AI4Bharat) are real but still early for enterprise production SLAs. Most Indian enterprises consume U.S. frontier APIs. Semiconductor build-out (projects across Gujarat, Assam, UP) is nascent versus TSMC-class supply. KPMG: R&D intensity and patent volumes lag the U.S. and China.",
            ],
            [
                "On-shore GPU and energy-scale data centres as a product strategy",
                "U.S.: 5,427 data centres; private AI investment $285.9bn in 2025. Hyperscaler regions and dedicated clusters are a buying criterion for Fortune 500.",
                "PIB: developing economies host <10% of global data-centre capacity despite >50% of internet users. IndiaAI’s 38,000 GPUs and ₹65/hour rate help startups and labs; large banks still depend on foreign clouds — a sovereignty concern KPMG flags — while DPDP and sectoral localisation complicate training pipelines.",
            ],
            [
                "Shadow-AI control planes (approved tools, DLP, audit)",
                "McKinsey: 51% already experienced negative AI consequences. U.S. firms issue Copilot/ChatGPT Enterprise with logging because consumer tools leaked.",
                "Rapid GitHub/Copilot growth among 27 million Indian developers plus consumer ChatGPT use creates a large informal layer. Formal DLP-to-LLM controls are uneven outside IT services and GCCs.",
            ],
            [
                "Regulated-industry model risk + incident reporting already operationalised",
                "U.S. banks, insurers, and health systems bolted gen-AI onto existing model-risk, HIPAA, and SOX control environments — slow, but shippable.",
                "FREE-AI is still a committee report (Aug 2025), not fully baked master directions. DPDP Rules are in a 12–18 month glide path. Until both are operational, many Indian CFOs pause high-risk agents rather than invent a private control framework.",
            ],
            [
                "Capital to buy transformation, not just licences",
                "High performers spend ~5× more of digital budget on AI (McKinsey commentary). U.S. private investment dwarfs peers.",
                "SME affordability; manufacturing AI projects often >$1m upfront. India IT AI revenue of $10–12bn in FY26 is large as an export engine, small relative to U.S. domestic capex. 90% of CXOs will raise AI’s budget share — from a smaller digital base.",
            ],
        ],
    )
    add_caption(doc, "Table 3. U.S. practices with weaker or uneven adoption in India’s domestic enterprise market.")

    add_heading_styled(doc, "6.1 Where India is not behind — avoid a false deficit", 2)
    add_para(
        doc,
        "A responsible comparison must name India’s leads. Deloitte ranks Indian respondents first on at-scale functional adoption and on using AI in strategic decisions. Microsoft and GitHub show India as a volume and velocity leader for Copilot. DPI (UPI, Aadhaar, account aggregators) is a deployment surface the United States does not have. Multilingual assistants and India-specific applications (MeitY-approved application pillar; AI4Bharat language work) are ahead of typical U.S. English-only rollouts. GCC-delivered AI for Global 2000 parents means Indian engineers are often implementing the very U.S. practices this report describes — just not always productising them for the Indian domestic P&L. The adoption problem is therefore segmented: IT services and digital natives versus MSMEs and OT-heavy industry; copilots versus agents; usage versus expertise; export delivery versus sovereign production.",
    )

    add_heading_styled(doc, "7. Implications for leaders selling or deploying in both markets", 1)
    add_bullet(
        doc,
        "Do not import a U.S. “agent-first” pitch into Indian BFSI or healthcare without a DPDP consent graph, purpose tags, and an audit trail of which agent acted on whose behalf. That packaging is the product.",
    )
    add_bullet(
        doc,
        "Lead with data-readiness diagnostics in India (especially manufacturing OT/IT and retail omnichannel identity), because 61% of CIOs already believe that is the blocker. In the U.S. large-enterprise segment, lead with workflow redesign and EBIT instrumentation — they already have clouds.",
    )
    add_bullet(
        doc,
        "Treat GCCs as the transfer mechanism: U.S. parents that have production RAG and LLMOps can mandate the same patterns for India-captured processes; domestic Indian groups without a U.S. parent must buy or build that operating system explicitly.",
    )
    add_bullet(
        doc,
        "Copilot seat count is a lagging indicator of competitiveness. McKinsey’s 6 percent high-performer club wins on redesigned work, not licences. India’s 300,000 Copilot seats at three IT majors are necessary and not sufficient for India Inc.",
    )
    add_bullet(
        doc,
        "Sovereign compute (IndiaAI GPUs, indigenous models) will matter more as DPDP and FREE-AI bite; they are not yet a drop-in replacement for frontier U.S. models on hard reasoning and coding tasks (Stanford’s U.S.–China frontier race, Anthropic leading by ~2.7% as of March 2026).",
    )

    add_heading_styled(doc, "8. Source list", 1)
    sources = [
        "Stanford HAI, The 2026 AI Index Report, https://hai.stanford.edu/ai-index/2026-ai-index-report (Economy chapter: https://hai.stanford.edu/ai-index/2026-ai-index-report/economy).",
        "McKinsey QuantumBlack, The state of AI in 2025: Agents, innovation, and transformation (survey 25 June–29 July 2025; n=1,993; 105 countries), https://www.mckinsey.com/capabilities/quantumblack/our-insights/the-state-of-ai.",
        "IBM Institute for Business Value, 2026 CEO Study: Rewiring the C-suite / news release 4 May 2026, https://newsroom.ibm.com/2026-05-04-ibm-study-ceos-are-reshaping-c-suite-roles-for-the-ai-era and https://www.ibm.com/thought-leadership/institute-business-value/en-us/report/ceo.",
        "Deloitte, State of AI in the Enterprise — India insights (survey Aug–Sep 2025; global n=3,235; India n=200), press release 24 March 2026, https://www.deloitte.com/in/en/about/press-room/indian-enterprises-lead-global-peers-in-at-scale-ai-adoption-across-most-functions.html.",
        "KPMG India, NASSCOM AI, Salesforce, Enterprise Transformation with AI: Functional Deep Dives on AI Adoption, October 2025, https://www.nasscom.in/ai/pdf/Enterprise_Transformation_with_AI_Functional_Deep_Dives_on_AI_Adoption.pdf.",
        "NASSCOM–Avasant, Digital Enterprise 2025: Advancing to an AI-First Enterprise, https://nasscom.in/knowledge-center/publications/digital-enterprise-2025-advancing-ai-first-enterprise.",
        "NASSCOM, Generative AI Tracker: Tech Industry Activity in H2FY2025, https://nasscom.in/knowledge-center/publications/generative-ai-tracker-tech-industry-activity-h2fy2025.",
        "NASSCOM–Zinnov GCC findings FY2026 (2,117 GCCs; $98.4bn; 250,000 AI professionals), PR Newswire / BW Businessworld coverage.",
        "NASSCOM Strategic Review 2025 and 2026 (tech industry revenue; IT services AI revenue $10–12bn FY26).",
        "Government of India / PIB, Transforming India with AI, 12 October 2025, https://static.pib.gov.in/WriteReadData/specificdocs/documents/2025/oct/doc20251015666901.pdf.",
        "MeitY parliamentary answers on IndiaAI compute (38,000+ GPUs; compute portal https://compute.indiaai.gov.in; GPU-hours sanctioned).",
        "Reserve Bank of India, FREE-AI Committee Report, 13 August 2025, https://www.rbi.org.in/Scripts/BS_PressReleaseDisplay.aspx?prid=61018.",
        "Digital Personal Data Protection Act, 2023 and DPDP Rules, 2025 (notified 13 November 2025).",
        "Microsoft Source Asia, India and AI’s inflection point, 26 May 2026; Infosys/TCS/Wipro Copilot scale, 3 June 2026.",
        "Financial Express, GitHub: Copilot adoption in India outpaces other markets (Sharryn Napier interview).",
        "Dun & Bradstreet AI Momentum Survey (India data-readiness; 4% fully ready) via Express Computer.",
        "NEO Market Intelligence, India Enterprise AI Adoption 2026 (100 CIOs).",
        "Rockwell Automation, 2026 State of Smart Manufacturing (India vs global data-use barrier).",
        "NASSCOM, The State of Responsible AI in India 2025, https://nasscom.in/ai/pdf/rai_survey_report_2026_compressed.pdf.",
    ]
    for s in sources:
        add_bullet(doc, s)

    add_heading_styled(doc, "9. Limitations", 1)
    add_para(
        doc,
        "McKinsey’s interactive exhibits were not browser-accessible in this research session; figures rely on the published article prose. Several vendor and consultancy surveys over-sample large, digitally mature firms and should not be interpolated to all MSMEs. IBM CAIO prevalence is global large-organisation weighted, not an India census. Forecasts of India’s AI GDP contribution differ across NITI Aayog and PIB notes and are scenarios. This briefing does not constitute legal advice on DPDP or RBI expectations.",
    )
    add_para(
        doc,
        "End of report.",
        italic=True,
        space_after=0,
    )

    out = "/workspace/reports/US_India_Enterprise_AI_Deployment_Trends_2026.docx"
    doc.save(out)
    print(out)


if __name__ == "__main__":
    build()
