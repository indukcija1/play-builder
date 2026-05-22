from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt
import copy

# ── Brand colors ──────────────────────────────────────────────────────────────
DARK_BLUE   = RGBColor(0x00, 0x2D, 0x62)   # deep pharma blue
MID_BLUE    = RGBColor(0x00, 0x5B, 0x99)
ACCENT      = RGBColor(0x00, 0xA8, 0xE0)   # bright teal-blue
LIGHT_BG    = RGBColor(0xF0, 0xF6, 0xFF)
WHITE       = RGBColor(0xFF, 0xFF, 0xFF)
DARK_GRAY   = RGBColor(0x33, 0x33, 0x33)
MID_GRAY    = RGBColor(0x66, 0x66, 0x66)
LEVEL_COLORS = [
    RGBColor(0x4B, 0xC8, 0xA0),  # L1 green
    RGBColor(0x00, 0xA8, 0xE0),  # L2 teal
    RGBColor(0xF5, 0xA6, 0x23),  # L3 amber
    RGBColor(0xE8, 0x5D, 0x50),  # L4 coral
    RGBColor(0x7B, 0x5E, 0xCC),  # L5 purple
]

prs = Presentation()
prs.slide_width  = Inches(13.33)
prs.slide_height = Inches(7.5)

BLANK = prs.slide_layouts[6]  # completely blank


# ── Helper utilities ──────────────────────────────────────────────────────────

def add_rect(slide, left, top, width, height, fill_rgb=None, line_rgb=None, line_width=Pt(0)):
    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE_TYPE.RECTANGLE
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    fill = shape.fill
    if fill_rgb:
        fill.solid()
        fill.fore_color.rgb = fill_rgb
    else:
        fill.background()
    line = shape.line
    if line_rgb:
        line.color.rgb = line_rgb
        line.width = line_width
    else:
        line.fill.background()
    return shape


def add_textbox(slide, left, top, width, height, text, font_size=Pt(14),
                bold=False, color=WHITE, align=PP_ALIGN.LEFT, italic=False, wrap=True):
    txBox = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tf = txBox.text_frame
    tf.word_wrap = wrap
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = text
    run.font.size = font_size
    run.font.bold = bold
    run.font.color.rgb = color
    run.font.italic = italic
    return txBox


def header_bar(slide, title, subtitle=None, level_color=None):
    """Full-width dark-blue header bar with optional accent stripe."""
    add_rect(slide, 0, 0, 13.33, 1.4, fill_rgb=DARK_BLUE)
    if level_color:
        add_rect(slide, 0, 1.35, 13.33, 0.08, fill_rgb=level_color)
    add_textbox(slide, 0.4, 0.1, 12.5, 0.7, title,
                font_size=Pt(28), bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    if subtitle:
        add_textbox(slide, 0.4, 0.78, 12.5, 0.5, subtitle,
                    font_size=Pt(14), bold=False, color=ACCENT, align=PP_ALIGN.LEFT)


def footer(slide, text="AI Agents in Biopharma  |  Internal Learning Series"):
    add_rect(slide, 0, 7.2, 13.33, 0.3, fill_rgb=DARK_BLUE)
    add_textbox(slide, 0.3, 7.21, 12.7, 0.28, text,
                font_size=Pt(9), color=RGBColor(0xAA, 0xCC, 0xFF), align=PP_ALIGN.LEFT)


def bullet_frame(slide, left, top, width, height, items, font_size=Pt(13),
                 color=DARK_GRAY, bullet_color=ACCENT):
    txBox = slide.shapes.add_textbox(
        Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    first = True
    for item in items:
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        p.space_before = Pt(4)
        run = p.add_run()
        run.text = f"▸  {item}"
        run.font.size = font_size
        run.font.color.rgb = color


def code_box(slide, left, top, width, height, code_text):
    bg = add_rect(slide, left, top, width, height, fill_rgb=RGBColor(0x1E, 0x1E, 0x2E))
    txBox = slide.shapes.add_textbox(
        Inches(left + 0.15), Inches(top + 0.1),
        Inches(width - 0.3), Inches(height - 0.2)
    )
    tf = txBox.text_frame
    tf.word_wrap = True
    first = True
    for line in code_text.split("\n"):
        if first:
            p = tf.paragraphs[0]
            first = False
        else:
            p = tf.add_paragraph()
        run = p.add_run()
        run.text = line
        run.font.size = Pt(9.5)
        run.font.color.rgb = RGBColor(0xA8, 0xFF, 0xC2)
        run.font.name = "Courier New"


def label_pill(slide, left, top, width, height, text, bg_color, text_color=WHITE):
    add_rect(slide, left, top, width, height, fill_rgb=bg_color)
    add_textbox(slide, left, top + 0.03, width, height - 0.06, text,
                font_size=Pt(11), bold=True, color=text_color, align=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 1 — Title
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)

add_rect(slide, 0, 0, 13.33, 7.5, fill_rgb=DARK_BLUE)
add_rect(slide, 0, 0, 0.3, 7.5, fill_rgb=ACCENT)          # left stripe

add_textbox(slide, 1.0, 1.6, 11.0, 1.0,
            "From Simple to Smart:",
            font_size=Pt(36), bold=False, color=ACCENT, align=PP_ALIGN.LEFT)
add_textbox(slide, 1.0, 2.5, 11.0, 1.2,
            "Understanding AI Agents in Biopharma",
            font_size=Pt(42), bold=True, color=WHITE, align=PP_ALIGN.LEFT)
add_textbox(slide, 1.0, 3.85, 11.0, 0.5,
            "A non-technical guide for all departments",
            font_size=Pt(18), bold=False, color=RGBColor(0xAA, 0xCC, 0xFF), align=PP_ALIGN.LEFT)

# level indicator dots
x = 1.0
for i, c in enumerate(LEVEL_COLORS):
    add_rect(slide, x, 5.0, 1.8, 0.55, fill_rgb=c)
    add_textbox(slide, x, 5.0, 1.8, 0.55,
                f"Level {i+1}", font_size=Pt(11), bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    x += 2.0

add_textbox(slide, 1.0, 5.7, 11.0, 0.4,
            "Simple  ──────────────────────────────────────────────────  Complex",
            font_size=Pt(10), color=RGBColor(0x88, 0xAA, 0xDD), align=PP_ALIGN.LEFT)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 2 — What is an AI Agent?
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
add_rect(slide, 0, 0, 13.33, 7.5, fill_rgb=LIGHT_BG)
header_bar(slide, "What Is an AI Agent?",
           subtitle="The building block behind AI assistants, copilots, and automation")
footer(slide)

# Central analogy box
add_rect(slide, 0.4, 1.6, 12.5, 1.35, fill_rgb=MID_BLUE)
add_textbox(slide, 0.55, 1.68, 12.2, 1.1,
            '🧑‍💼  Think of an AI agent like a smart new employee:\n'
            '     Give them instructions → they read, reason, and respond — or take action.',
            font_size=Pt(15), bold=False, color=WHITE)

# Three concept boxes
boxes = [
    ("Perceive",  "Takes in text, data,\ndocuments, or queries",      LEVEL_COLORS[0]),
    ("Reason",    "Understands context and\ndecides what to do next",  LEVEL_COLORS[2]),
    ("Act",       "Responds, searches,\ncalculates, or delegates",     LEVEL_COLORS[4]),
]
bx = 0.5
for title, body, col in boxes:
    add_rect(slide, bx, 3.2, 3.8, 2.2, fill_rgb=col)
    add_textbox(slide, bx + 0.15, 3.28, 3.5, 0.55,
                title, font_size=Pt(20), bold=True, color=WHITE)
    add_textbox(slide, bx + 0.15, 3.85, 3.5, 1.3,
                body, font_size=Pt(13), color=WHITE)
    bx += 4.1

add_textbox(slide, 0.4, 5.65, 12.5, 0.7,
            "Agents range from a single question-and-answer exchange all the way to "
            "networks of specialised agents collaborating to complete complex tasks. "
            "This presentation walks you through that journey, step by step.",
            font_size=Pt(12), color=DARK_GRAY)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 3 — Roadmap
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
add_rect(slide, 0, 0, 13.33, 7.5, fill_rgb=LIGHT_BG)
header_bar(slide, "The Five Levels of Agents",
           subtitle="We'll build from the simplest interaction to a full AI team")
footer(slide)

levels = [
    (LEVEL_COLORS[0], "Level 1", "Basic LLM",          "Ask → Answer. One question, one response."),
    (LEVEL_COLORS[1], "Level 2", "Prompted Agent",      "A model given a role, persona, and rules."),
    (LEVEL_COLORS[2], "Level 3", "Chain Agent",         "Multiple AI steps working in sequence."),
    (LEVEL_COLORS[3], "Level 4", "Tool-Using Agent",    "Agent that searches, queries, or calculates."),
    (LEVEL_COLORS[4], "Level 5", "Multi-Agent System",  "A coordinated team of specialist agents."),
]
ty = 1.65
for col, lvl, name, desc in levels:
    add_rect(slide, 0.4, ty, 0.18, 0.72, fill_rgb=col)          # color stripe
    add_rect(slide, 0.62, ty, 12.3, 0.72, fill_rgb=WHITE)
    add_textbox(slide, 0.75, ty + 0.05, 1.5, 0.35,
                lvl, font_size=Pt(11), bold=True, color=col)
    add_textbox(slide, 0.75, ty + 0.34, 2.8, 0.35,
                name, font_size=Pt(14), bold=True, color=DARK_BLUE)
    add_textbox(slide, 3.6, ty + 0.16, 9.2, 0.42,
                desc, font_size=Pt(13), color=DARK_GRAY)
    ty += 0.88


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 4 — Level 1: Basic LLM
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
add_rect(slide, 0, 0, 13.33, 7.5, fill_rgb=LIGHT_BG)
header_bar(slide, "Level 1 — Basic LLM", subtitle="The simplest agent: one question, one answer", level_color=LEVEL_COLORS[0])
footer(slide)

label_pill(slide, 0.4, 1.6, 2.2, 0.45, "What it is", LEVEL_COLORS[0])
bullet_frame(slide, 0.4, 2.15, 5.8, 1.8, [
    "You type a question; the model responds.",
    "No memory between conversations.",
    "No tools, no steps — just text in, text out.",
    "Models: GPT-4o, Claude Sonnet, Gemini 1.5 Pro",
], font_size=Pt(12))

label_pill(slide, 0.4, 4.05, 2.2, 0.45, "Biopharma example", LEVEL_COLORS[0])
add_rect(slide, 0.4, 4.6, 5.8, 1.85, fill_rgb=WHITE)
add_textbox(slide, 0.55, 4.65, 5.5, 0.35,
            "Regulatory Affairs", font_size=Pt(11), bold=True, color=LEVEL_COLORS[0])
add_textbox(slide, 0.55, 4.98, 5.5, 1.35,
            "A writer pastes a clinical study abstract into ChatGPT and asks:\n"
            '"Summarise this in plain language for a lay audience under 100 words."\n\n'
            "The model returns a plain-English summary instantly.",
            font_size=Pt(11), color=DARK_GRAY)

# Prompt example on right
code_box(slide, 6.7, 1.6, 6.25, 4.85,
         '# Example interaction\n\n'
         'USER:\n'
         '"Summarise the following abstract in plain\n'
         ' language suitable for patients. Keep it\n'
         ' under 100 words and avoid jargon.\n\n'
         ' [Abstract text pasted here...]"\n\n'
         'MODEL RESPONSE:\n'
         '"The study tested Drug X in 320 adults\n'
         ' with [condition]. After 12 weeks, patients\n'
         ' taking Drug X showed a 42% improvement\n'
         ' compared with 18% for placebo. Side effects\n'
         ' were mild and temporary. Researchers\n'
         ' concluded Drug X is both effective and\n'
         ' well-tolerated at the tested dose."')


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 5 — Level 2: Prompted Agent
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
add_rect(slide, 0, 0, 13.33, 7.5, fill_rgb=LIGHT_BG)
header_bar(slide, "Level 2 — Prompted Agent", subtitle="Give the model a role, rules, and a persona — and it stays in character", level_color=LEVEL_COLORS[1])
footer(slide)

label_pill(slide, 0.4, 1.6, 2.2, 0.45, "What it is", LEVEL_COLORS[1])
bullet_frame(slide, 0.4, 2.15, 5.8, 1.8, [
    "A hidden 'system prompt' defines who the model is.",
    "Sets tone, scope, language, and guardrails.",
    "The model behaves consistently across all conversations.",
    "Technology: System prompts in Claude, GPT-4, Gemini",
], font_size=Pt(12))

label_pill(slide, 0.4, 4.05, 2.2, 0.45, "Biopharma example", LEVEL_COLORS[1])
add_rect(slide, 0.4, 4.6, 5.8, 1.85, fill_rgb=WHITE)
add_textbox(slide, 0.55, 4.65, 5.5, 0.35,
            "Medical Affairs", font_size=Pt(11), bold=True, color=LEVEL_COLORS[1])
add_textbox(slide, 0.55, 4.98, 5.5, 1.35,
            "A Medical Information chatbot is deployed on the company intranet.\n"
            "It only answers questions about approved indications, always cites\n"
            "the prescribing information, and refers off-label queries to a\n"
            "Medical Science Liaison — all defined in its system prompt.",
            font_size=Pt(11), color=DARK_GRAY)

code_box(slide, 6.7, 1.6, 6.25, 4.85,
         '# System prompt (set once, invisible to users)\n\n'
         'SYSTEM:\n'
         '"You are MedInfo Assistant for Acme Pharma.\n'
         ' Your role:\n'
         ' - Answer HCP questions about approved\n'
         '   indications of AcmeDrug only.\n'
         ' - Always cite the current Prescribing\n'
         '   Information as your source.\n'
         ' - If a question is off-label, respond:\n'
         '   \'For off-label enquiries please contact\n'
         '    your Medical Science Liaison.\'\n'
         ' - Never speculate or extrapolate\n'
         '   beyond the label."\n\n'
         'USER: "Can AcmeDrug be used in paediatrics?"\n\n'
         'AGENT: "AcmeDrug is currently approved for\n'
         'adults 18+. For paediatric enquiries please\n'
         'contact your Medical Science Liaison."')


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 6 — Level 3: Chain Agent
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
add_rect(slide, 0, 0, 13.33, 7.5, fill_rgb=LIGHT_BG)
header_bar(slide, "Level 3 — Chain Agent", subtitle="Multiple AI steps in sequence — each output feeds the next", level_color=LEVEL_COLORS[2])
footer(slide)

label_pill(slide, 0.4, 1.6, 2.2, 0.45, "What it is", LEVEL_COLORS[2])
bullet_frame(slide, 0.4, 2.15, 5.8, 2.0, [
    "A series of prompts, each building on the previous result.",
    "Breaks complex tasks into manageable, auditable steps.",
    "Technology: LangChain, Azure OpenAI pipelines,\n     AWS Bedrock orchestration, n8n, Make",
    "Used when one model call isn't enough.",
], font_size=Pt(12))

label_pill(slide, 0.4, 4.25, 2.2, 0.45, "Biopharma example", LEVEL_COLORS[2])
add_rect(slide, 0.4, 4.8, 5.8, 1.7, fill_rgb=WHITE)
add_textbox(slide, 0.55, 4.85, 5.5, 0.35,
            "R&D / Drug Discovery", font_size=Pt(11), bold=True, color=LEVEL_COLORS[2])
add_textbox(slide, 0.55, 5.18, 5.5, 1.2,
            "A literature review pipeline: Step 1 searches PubMed for abstracts,\n"
            "Step 2 summarises each abstract, Step 3 compares findings across papers,\n"
            "Step 4 formats a structured evidence summary report.",
            font_size=Pt(11), color=DARK_GRAY)

# Chain flow diagram on right
bx = 6.7
steps = ["Search\nPubMed", "Summarise\neach paper", "Compare\nfindings", "Draft\nreport"]
for i, s in enumerate(steps):
    col = LEVEL_COLORS[2] if i % 2 == 0 else MID_BLUE
    add_rect(slide, bx, 1.7, 1.35, 0.9, fill_rgb=col)
    add_textbox(slide, bx, 1.7, 1.35, 0.9, s, font_size=Pt(10), bold=True,
                color=WHITE, align=PP_ALIGN.CENTER)
    if i < 3:
        add_textbox(slide, bx + 1.35, 1.95, 0.4, 0.4, "→",
                    font_size=Pt(18), bold=True, color=LEVEL_COLORS[2], align=PP_ALIGN.CENTER)
    bx += 1.75

code_box(slide, 6.7, 2.9, 6.25, 3.7,
         '# LangChain-style chain (pseudocode)\n\n'
         'step1 = PromptTemplate(\n'
         '  "Search PubMed for recent RCTs\n'
         '   on {drug} in {indication}."\n'
         ')\n'
         'step2 = PromptTemplate(\n'
         '  "Summarise each abstract below\n'
         '   in 3 bullet points: {abstracts}"\n'
         ')\n'
         'step3 = PromptTemplate(\n'
         '  "Compare these summaries. What\n'
         '   are the consistent findings\n'
         '   and key gaps? {summaries}"\n'
         ')\n'
         'chain = step1 | step2 | step3\n'
         'result = chain.invoke(inputs)')


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 7 — Level 4: Tool-Using Agent
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
add_rect(slide, 0, 0, 13.33, 7.5, fill_rgb=LIGHT_BG)
header_bar(slide, "Level 4 — Tool-Using Agent", subtitle="The agent reaches out to the world: databases, calculators, documents", level_color=LEVEL_COLORS[3])
footer(slide)

label_pill(slide, 0.4, 1.6, 2.2, 0.45, "What it is", LEVEL_COLORS[3])
bullet_frame(slide, 0.4, 2.15, 5.8, 2.1, [
    "Agent decides when to call an external tool.",
    "Tools: databases, APIs, document search, code execution.",
    "Retrieval-Augmented Generation (RAG) is a common pattern —\n     agent searches a knowledge base before answering.",
    "Technology: OpenAI function calling, Anthropic tool use,\n     Pinecone / Azure AI Search (vector DBs), SharePoint RAG",
], font_size=Pt(12))

label_pill(slide, 0.4, 4.35, 2.2, 0.45, "Biopharma example", LEVEL_COLORS[3])
add_rect(slide, 0.4, 4.9, 5.8, 1.7, fill_rgb=WHITE)
add_textbox(slide, 0.55, 4.95, 5.5, 0.35,
            "Manufacturing & Quality", font_size=Pt(11), bold=True, color=LEVEL_COLORS[3])
add_textbox(slide, 0.55, 5.28, 5.5, 1.2,
            "A quality agent retrieves batch records from the MES, queries the LIMS\n"
            "for out-of-spec results, runs a trend calculation, and drafts a CAPA\n"
            "summary — all from a single plain-English request.",
            font_size=Pt(11), color=DARK_GRAY)

# Tool diagram
tool_items = [
    (LEVEL_COLORS[3], "MES / LIMS\ndatabase"),
    (LEVEL_COLORS[3], "Statistical\ncalculation"),
    (LEVEL_COLORS[3], "SOPs via\nRAG search"),
]
add_rect(slide, 9.3, 2.0, 1.6, 1.0, fill_rgb=MID_BLUE)
add_textbox(slide, 9.3, 2.0, 1.6, 1.0, "Agent\n(LLM)", font_size=Pt(12), bold=True,
            color=WHITE, align=PP_ALIGN.CENTER)
ty2 = 1.65
for col, label in tool_items:
    add_rect(slide, 11.4, ty2, 1.7, 0.62, fill_rgb=col)
    add_textbox(slide, 11.4, ty2, 1.7, 0.62, label, font_size=Pt(9), bold=True,
                color=WHITE, align=PP_ALIGN.CENTER)
    add_textbox(slide, 10.9, ty2 + 0.18, 0.5, 0.25, "⟷", font_size=Pt(12),
                color=MID_BLUE, align=PP_ALIGN.CENTER)
    ty2 += 0.82

code_box(slide, 6.7, 3.0, 6.25, 3.6,
         '# Tool definition (Anthropic tool use)\n\n'
         'tools = [\n'
         '  {\n'
         '    "name": "query_batch_records",\n'
         '    "description": "Fetch batch records\n'
         '      for a given lot number from MES",\n'
         '    "input_schema": {\n'
         '      "lot_number": "string",\n'
         '      "date_range": "string"\n'
         '    }\n'
         '  },\n'
         '  {\n'
         '    "name": "search_sop_library",\n'
         '    "description": "Search SOPs using\n'
         '      semantic vector search (RAG)"\n'
         '  }\n'
         ']\n'
         '# Agent decides when/whether to call each tool')


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 8 — Level 5: Multi-Agent System
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
add_rect(slide, 0, 0, 13.33, 7.5, fill_rgb=LIGHT_BG)
header_bar(slide, "Level 5 — Multi-Agent System", subtitle="A coordinated team of specialist agents, managed by an orchestrator", level_color=LEVEL_COLORS[4])
footer(slide)

label_pill(slide, 0.4, 1.6, 2.2, 0.45, "What it is", LEVEL_COLORS[4])
bullet_frame(slide, 0.4, 2.15, 5.8, 2.1, [
    "An orchestrator agent breaks down a complex task.",
    "It delegates to specialist sub-agents in parallel or in sequence.",
    "Each sub-agent has its own tools, knowledge, and instructions.",
    "Technology: Microsoft AutoGen, CrewAI, LangGraph,\n     AWS Bedrock Agents, Azure AI Agent Service,\n     Salesforce Agentforce, ServiceNow AI Agents",
], font_size=Pt(12))

label_pill(slide, 0.4, 4.35, 2.2, 0.45, "Biopharma example", LEVEL_COLORS[4])
add_rect(slide, 0.4, 4.9, 5.8, 1.7, fill_rgb=WHITE)
add_textbox(slide, 0.55, 4.95, 5.5, 0.35,
            "Clinical / Regulatory Submissions", font_size=Pt(11), bold=True, color=LEVEL_COLORS[4])
add_textbox(slide, 0.55, 5.28, 5.5, 1.25,
            "An orchestrator receives 'Prepare Module 2.7.4'. It delegates:\n"
            "Agent A reviews clinical study reports, Agent B checks eCTD guidelines,\n"
            "Agent C drafts the narrative. Orchestrator assembles the final module.",
            font_size=Pt(11), color=DARK_GRAY)

# Multi-agent diagram
add_rect(slide, 7.0, 1.65, 2.0, 0.85, fill_rgb=LEVEL_COLORS[4])
add_textbox(slide, 7.0, 1.65, 2.0, 0.85,
            "Orchestrator\nAgent", font_size=Pt(11), bold=True, color=WHITE, align=PP_ALIGN.CENTER)

sub_agents = ["Clinical\nReview Agent", "Regulatory\nGuidelines Agent", "Document\nDraft Agent"]
sa_y = [1.45, 2.45, 3.45]
for label, sy in zip(sub_agents, sa_y):
    add_rect(slide, 10.2, sy, 2.1, 0.75, fill_rgb=MID_BLUE)
    add_textbox(slide, 10.2, sy, 2.1, 0.75,
                label, font_size=Pt(10), bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    add_textbox(slide, 9.0, sy + 0.22, 1.2, 0.3, "──────→",
                font_size=Pt(10), color=LEVEL_COLORS[4], align=PP_ALIGN.CENTER)

add_rect(slide, 7.0, 4.45, 5.3, 0.7, fill_rgb=LEVEL_COLORS[2])
add_textbox(slide, 7.0, 4.45, 5.3, 0.7,
            "Assembled Output: eCTD Module 2.7.4",
            font_size=Pt(11), bold=True, color=WHITE, align=PP_ALIGN.CENTER)
add_textbox(slide, 8.6, 2.45, 0.8, 1.95, "↓",
            font_size=Pt(28), color=LEVEL_COLORS[4], align=PP_ALIGN.CENTER)


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 9 — Comparison Table
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
add_rect(slide, 0, 0, 13.33, 7.5, fill_rgb=LIGHT_BG)
header_bar(slide, "At a Glance — All Five Levels", subtitle="Use this table to match your use case to the right type of agent")
footer(slide)

headers = ["Level", "Name", "Key Capability", "Example Technology", "When to use it"]
col_w   = [0.85, 2.0, 2.7, 3.2, 3.55]
col_x   = [0.15]
for w in col_w[:-1]:
    col_x.append(col_x[-1] + w + 0.02)

# header row
hy = 1.6
for i, (h, cx, cw) in enumerate(zip(headers, col_x, col_w)):
    add_rect(slide, cx, hy, cw, 0.45, fill_rgb=DARK_BLUE)
    add_textbox(slide, cx + 0.05, hy + 0.05, cw - 0.1, 0.38,
                h, font_size=Pt(10), bold=True, color=WHITE, align=PP_ALIGN.LEFT)

rows = [
    (LEVEL_COLORS[0], "1", "Basic LLM",         "One-shot Q&A",              "ChatGPT, Claude.ai, Gemini",     "Quick lookups, summaries, drafting"),
    (LEVEL_COLORS[1], "2", "Prompted Agent",     "Persistent role & rules",   "System prompts (any LLM)",       "Chatbots, branded assistants"),
    (LEVEL_COLORS[2], "3", "Chain Agent",        "Sequential steps",          "LangChain, Azure OpenAI",        "Literature review, report pipelines"),
    (LEVEL_COLORS[3], "4", "Tool-Using Agent",   "Searches & retrieves data", "RAG, Pinecone, function calling","CAPA drafting, data analysis"),
    (LEVEL_COLORS[4], "5", "Multi-Agent System", "Parallel specialist agents","AutoGen, CrewAI, Bedrock Agents","Regulatory submissions, discovery"),
]
ry = 2.1
for col, lvl, name, cap, tech, when in rows:
    add_rect(slide, col_x[0], ry, col_w[0], 0.82, fill_rgb=col)
    add_textbox(slide, col_x[0], ry + 0.2, col_w[0], 0.42,
                lvl, font_size=Pt(14), bold=True, color=WHITE, align=PP_ALIGN.CENTER)
    cells = [name, cap, tech, when]
    bg = WHITE if rows.index((col, lvl, name, cap, tech, when)) % 2 == 0 else RGBColor(0xE8, 0xF0, 0xFA)
    for ci, (cx, cw, txt) in enumerate(zip(col_x[1:], col_w[1:], cells)):
        add_rect(slide, cx, ry, cw, 0.82, fill_rgb=bg)
        add_textbox(slide, cx + 0.05, ry + 0.08, cw - 0.1, 0.68,
                    txt, font_size=Pt(10), color=DARK_BLUE if ci == 0 else DARK_GRAY,
                    bold=(ci == 0))
    ry += 0.86


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 10 — Key Takeaways
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
add_rect(slide, 0, 0, 13.33, 7.5, fill_rgb=DARK_BLUE)
footer(slide)

add_textbox(slide, 0.5, 0.3, 12.0, 0.7,
            "Key Takeaways", font_size=Pt(30), bold=True, color=WHITE)
add_textbox(slide, 0.5, 0.95, 12.0, 0.4,
            "What to remember from today's session",
            font_size=Pt(14), color=ACCENT)

takeaways = [
    (LEVEL_COLORS[0], "Start simple",
     "A well-crafted prompt is often all you need. Don't over-engineer."),
    (LEVEL_COLORS[1], "Prompts are the foundation",
     "Every agent — no matter how complex — is built on carefully designed instructions."),
    (LEVEL_COLORS[2], "Complexity should match the problem",
     "Add steps, tools, or agents only when simpler approaches fall short."),
    (LEVEL_COLORS[3], "Data access is a superpower",
     "Connecting an agent to your company's data transforms it from generic to invaluable."),
    (LEVEL_COLORS[4], "Multi-agent = AI workforce",
     "The most powerful systems delegate, specialise, and collaborate — just like people."),
]
ty = 1.55
for col, title, body in takeaways:
    add_rect(slide, 0.4, ty, 0.12, 0.78, fill_rgb=col)
    add_textbox(slide, 0.6, ty + 0.03, 11.5, 0.35,
                title, font_size=Pt(14), bold=True, color=WHITE)
    add_textbox(slide, 0.6, ty + 0.38, 11.5, 0.38,
                body, font_size=Pt(12), color=RGBColor(0xCC, 0xDD, 0xFF))
    ty += 0.95


# ══════════════════════════════════════════════════════════════════════════════
# SLIDE 11 — Questions & Next Steps
# ══════════════════════════════════════════════════════════════════════════════
slide = prs.slides.add_slide(BLANK)
add_rect(slide, 0, 0, 13.33, 7.5, fill_rgb=LIGHT_BG)
header_bar(slide, "Questions & Next Steps", subtitle="What could you apply in your department?")
footer(slide)

add_rect(slide, 0.4, 1.65, 5.9, 4.5, fill_rgb=MID_BLUE)
add_textbox(slide, 0.6, 1.75, 5.5, 0.5,
            "Reflect on this", font_size=Pt(16), bold=True, color=WHITE)
ref_items = [
    "Which level of agent matches a problem\nyou face today?",
    "Do you have a repetitive task that involves\nreading, summarising, or comparing text?",
    "Is there a data source that an agent could\nquery on your behalf?",
    "Would your team benefit from a shared\nAI assistant with a defined role?",
]
ry = 2.35
for item in ref_items:
    add_rect(slide, 0.55, ry, 0.08, 0.52, fill_rgb=ACCENT)
    add_textbox(slide, 0.72, ry + 0.04, 5.4, 0.52,
                item, font_size=Pt(11), color=WHITE)
    ry += 0.75

add_rect(slide, 6.8, 1.65, 6.15, 4.5, fill_rgb=WHITE)
add_textbox(slide, 7.0, 1.75, 5.7, 0.5,
            "Suggested next steps", font_size=Pt(16), bold=True, color=DARK_BLUE)
next_items = [
    "Explore your company's approved AI tools\n(Microsoft Copilot, internal chatbots)",
    "Identify one repetitive task to pilot\nwith a Basic LLM or Prompted Agent",
    "Talk to your IT / Digital team about\nexisting agent infrastructure",
    "Look into internal AI governance and\ndata handling policies before connecting data",
    "Share this framework with your team —\nuse a common vocabulary for AI discussions",
]
ny = 2.35
for item in next_items:
    add_textbox(slide, 7.0, ny, 5.7, 0.52,
                f"▸  {item}", font_size=Pt(11), color=DARK_GRAY)
    ny += 0.72


# ── Save ──────────────────────────────────────────────────────────────────────
output_path = "/home/user/play-builder/AI_Agents_Biopharma.pptx"
prs.save(output_path)
print(f"Saved: {output_path}")
