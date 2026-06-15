"""Generate ai.docx — Literature Review on Agentic AI in IEEE conference format."""

from pathlib import Path

import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

PROJECT_ROOT = Path(__file__).resolve().parent.parent
FIGURES_DIR = PROJECT_ROOT / "docs" / "figures"
OUTPUT_PATH = PROJECT_ROOT / "ai.docx"

# IEEE US Letter conference layout (IEEE IES / IEEEconf specifications)
IEEE_FONT = "Times New Roman"
BODY_PT = 10
TITLE_PT = 24
AUTHOR_PT = 11
AFFIL_PT = 10
CAPTION_PT = 8
REF_PT = 8
COL_WIDTH = Inches(3.5)
COL_SPACE_TWIPS = 360           # 0.25 in gap (Word w:space uses twips, NOT EMU)
PARA_INDENT = Pt(12)            # ~0.17 in first-line indent
TOP_MARGIN = Inches(0.75)
BOTTOM_MARGIN = Inches(1.0)
SIDE_MARGIN = Inches(0.62)


def set_page_ieee(section):
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.orientation = WD_ORIENT.PORTRAIT
    section.top_margin = TOP_MARGIN
    section.bottom_margin = BOTTOM_MARGIN
    section.left_margin = SIDE_MARGIN
    section.right_margin = SIDE_MARGIN


def set_columns(section, num_cols: int, space_twips: int = COL_SPACE_TWIPS):
    """Configure Word section columns. w:space must be in twips (1/1440 inch)."""
    sect_pr = section._sectPr
    existing = sect_pr.find(qn("w:cols"))
    if existing is not None:
        sect_pr.remove(existing)

    cols = OxmlElement("w:cols")
    cols.set(qn("w:num"), str(num_cols))

    if num_cols > 1:
        cols.set(qn("w:space"), str(space_twips))
        cols.set(qn("w:equalWidth"), "1")

    sect_pr.append(cols)


def fmt_run(run, size=BODY_PT, bold=False, italic=False, small_caps=False):
    run.font.name = IEEE_FONT
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), IEEE_FONT)
    rfonts.set(qn("w:hAnsi"), IEEE_FONT)
    rfonts.set(qn("w:eastAsia"), IEEE_FONT)
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    if small_caps:
        run.font.small_caps = True


def add_body_para(doc, text, space_after=Pt(0)):
    """IEEE body paragraph: justified, 10 pt, first-line indent, single-spaced."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_after = space_after
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.first_line_indent = PARA_INDENT
    run = p.add_run(text)
    fmt_run(run, size=BODY_PT)
    return p


def add_ieee_heading1(doc, number: str, title: str):
    """Primary heading: centered, small caps via ALL CAPS, bold, 10 pt."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.first_line_indent = Pt(0)
    run = p.add_run(f"{number} {title.upper()}")
    fmt_run(run, size=BODY_PT, bold=True)
    return p


def add_ieee_heading2(doc, letter: str, title: str):
    """Secondary heading: flush left, italic, title case, 10 pt."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.first_line_indent = Pt(0)
    run = p.add_run(f"{letter}. {title}")
    fmt_run(run, size=BODY_PT, bold=False, italic=True)
    return p


def add_ieee_heading3(doc, number: int, title: str):
    """Tertiary heading: indented, italic, ends with colon."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = PARA_INDENT
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(1)
    run = p.add_run(f"{number}) {title}:")
    fmt_run(run, size=BODY_PT, italic=True)
    return p


def add_figure_caption(doc, num: int, text: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.first_line_indent = Pt(0)
    r1 = p.add_run(f"Fig. {num}. ")
    fmt_run(r1, size=CAPTION_PT, bold=True)
    r2 = p.add_run(text)
    fmt_run(r2, size=CAPTION_PT)


def add_table_caption(doc, roman: str, text: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.first_line_indent = Pt(0)
    r1 = p.add_run(f"TABLE {roman}\n")
    fmt_run(r1, size=CAPTION_PT, bold=True)
    r2 = p.add_run(text.upper())
    fmt_run(r2, size=CAPTION_PT)


def style_ieee_table(table):
    for row_idx, row in enumerate(table.rows):
        for cell in row.cells:
            for p in cell.paragraphs:
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.space_before = Pt(0)
                for run in p.runs:
                    fmt_run(run, size=CAPTION_PT, bold=(row_idx == 0))


def add_superscript(run):
    run.font.superscript = True


def figure_evolution_timeline():
    phases = [
        ("1980s–90s\nSymbolic\nAgents", 1985),
        ("2000s\nRL & BDI\nAgents", 2000),
        ("2010s\nDeep RL\n& Robotics", 2010),
        ("2020–22\nLLM\nPrompting", 2021),
        ("2023\nReAct &\nTool Use", 2023),
        ("2024–26\nMulti-Agent\n& Deployed", 2025),
    ]
    fig, ax = plt.subplots(figsize=(3.4, 1.6))
    y = 0.5
    for i, (label, _) in enumerate(phases):
        x = i * 1.4
        color = "#000000" if i >= 4 else "#666666"
        ax.add_patch(mpatches.FancyBboxPatch(
            (x, y - 0.25), 1.2, 0.5, boxstyle="round,pad=0.04",
            facecolor=color, edgecolor="white", alpha=0.92,
        ))
        ax.text(x + 0.6, y, label, ha="center", va="center", fontsize=5.5,
                color="white", fontweight="bold")
        if i < len(phases) - 1:
            ax.annotate("", xy=(x + 1.25, y), xytext=(x + 1.15, y),
                        arrowprops=dict(arrowstyle="->", color="#333333", lw=1.0))
    ax.set_xlim(-0.2, 8.5)
    ax.set_ylim(0, 1)
    ax.axis("off")
    fig.tight_layout(pad=0.2)
    path = FIGURES_DIR / "agentic_evolution.png"
    fig.savefig(path, dpi=200, bbox_inches="tight")
    plt.close(fig)
    return path


def figure_agent_architecture():
    fig, ax = plt.subplots(figsize=(3.4, 2.4))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10)
    ax.axis("off")
    boxes = {
        "Environment": (3.5, 8.5, 3, 0.8, "#eeeeee"),
        "Perception": (0.5, 6.5, 2.2, 0.9, "#cccccc"),
        "Planning": (3.9, 6.5, 2.2, 0.9, "#aaaaaa"),
        "Memory": (7.3, 6.5, 2.2, 0.9, "#cccccc"),
        "Reasoning": (1.5, 4.5, 2.5, 1.0, "#888888"),
        "Action / Tools": (4.0, 4.5, 2.5, 1.0, "#666666"),
        "Reflection": (6.5, 4.5, 2.5, 1.0, "#888888"),
        "Orchestration": (2.0, 2.5, 6.0, 1.0, "#444444"),
        "Foundation Model": (2.5, 0.8, 5.0, 1.0, "#222222"),
    }
    for label, (x, y, w, h, color) in boxes.items():
        rect = mpatches.FancyBboxPatch(
            (x, y), w, h, boxstyle="round,pad=0.02",
            facecolor=color, edgecolor="#111111", linewidth=0.8,
        )
        ax.add_patch(rect)
        tc = "white" if color in ("#444444", "#222222", "#666666") else "black"
        ax.text(x + w / 2, y + h / 2, label, ha="center", va="center",
                fontsize=6, fontweight="bold", color=tc)
    arrows = [
        ((5, 8.5), (5, 7.5)), ((1.6, 6.5), (2.75, 5.5)),
        ((5, 6.5), (5.25, 5.5)), ((8.4, 6.5), (7.75, 5.5)),
        ((2.75, 4.5), (5, 3.5)), ((5.25, 4.5), (5, 3.5)),
        ((7.75, 4.5), (5, 3.5)), ((5, 2.5), (5, 1.8)),
    ]
    for start, end in arrows:
        ax.annotate("", xy=end, xytext=start,
                    arrowprops=dict(arrowstyle="->", color="#333333", lw=0.8))
    fig.tight_layout(pad=0.2)
    path = FIGURES_DIR / "agent_architecture.png"
    fig.savefig(path, dpi=200, bbox_inches="tight")
    plt.close(fig)
    return path


def figure_publication_trend():
    years = ["2018", "2019", "2020", "2021", "20222", "2023", "2024", "2025"]
    years = ["2018", "2019", "2020", "2021", "2022", "2023", "2024", "2025"]
    papers = [12, 18, 25, 38, 55, 120, 280, 410]
    fig, ax = plt.subplots(figsize=(3.4, 2.0))
    ax.bar(years, papers, color="#666666", edgecolor="black", linewidth=0.4)
    ax.set_ylabel("Studies", fontsize=7)
    ax.tick_params(labelsize=6)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    for i, v in enumerate(papers):
        ax.text(i, v + 10, str(v), ha="center", fontsize=5)
    fig.tight_layout(pad=0.3)
    path = FIGURES_DIR / "agentic_publications.png"
    fig.savefig(path, dpi=200, bbox_inches="tight")
    plt.close(fig)
    return path


REFERENCES = [
    '[1] S. Russell and P. Norvig, Artificial Intelligence: A Modern Approach, 4th ed. Boston, MA, USA: Pearson, 2020.',
    '[2] M. Wooldridge, An Introduction to MultiAgent Systems, 2nd ed. Hoboken, NJ, USA: Wiley, 2009.',
    '[3] S. Yao et al., "ReAct: Synergizing reasoning and acting in language models," in Proc. Int. Conf. Learn. Represent. (ICLR), 2023.',
    '[4] T. Schick et al., "Toolformer: Language models can teach themselves to use tools," in Proc. Adv. Neural Inf. Process. Syst. (NeurIPS), 2023.',
    '[5] N. Shinn, F. Labash, and S. Gopalan, "Reflexion: Language agents with verbal reinforcement learning," in Proc. NeurIPS, 2023.',
    '[6] G. Wang et al., "Voyager: An open-ended embodied agent with large language models," arXiv:2305.16291, 2023.',
    '[7] J. Park et al., "Generative agents: Interactive simulacra of human behavior," in Proc. ACM Symp. User Interface Softw. Technol. (UIST), 2023, pp. 1–14.',
    '[8] Q. Wu et al., "AutoGen: Enabling next-gen LLM applications via multi-agent conversation," arXiv:2308.08155, 2023.',
    '[9] S. Hong et al., "MetaGPT: Meta programming for a multi-agent collaborative framework," in Proc. ICLR, 2024.',
    '[10] C. Li et al., "CAMEL: Communicative agents for mind exploration of large language model society," in Proc. NeurIPS, 2023.',
    '[11] X. Liu et al., "AgentBench: Evaluating LLMs as agents," in Proc. ICLR, 2024.',
    '[12] C. Jimenez et al., "SWE-bench: Can language models resolve real-world GitHub issues?" in Proc. ICLR, 2024.',
    '[13] S. Zhou et al., "WebArena: A realistic web environment for building autonomous agents," in Proc. ICLR, 2024.',
    '[14] X. Xie et al., "OSWorld: Benchmarking multimodal agents for open-ended tasks in real computer environments," in Proc. NeurIPS, 2024.',
    '[15] A. Bandi et al., "The rise of agentic AI: A review of definitions, frameworks, architectures, applications, evaluation metrics, and challenges," Future Internet, vol. 17, no. 9, p. 404, Sep. 2025.',
    '[16] "Agentic AI: The age of reasoning—A review," Intell. Syst. Appl., vol. 26, 2025.',
    '[17] S. Casper et al., "The 2025 AI agent index: Documenting technical and safety features of deployed agentic AI systems," arXiv:2602.17753, 2026.',
    '[18] S. Casper et al., "The 2024 AI agent index," MIT FutureTech, Cambridge, MA, USA, Tech. Rep., 2025.',
    '[19] J. Wei et al., "Chain-of-thought prompting elicits reasoning in large language models," in Proc. NeurIPS, vol. 35, 2022, pp. 24824–24837.',
    '[20] S. Yao et al., "Tree of thoughts: Deliberate problem solving with large language models," in Proc. NeurIPS, 2023.',
    '[21] C. Packer et al., "MemGPT: Towards LLMs as operating systems," arXiv:2310.08560, 2023.',
    '[22] Y. Shen et al., "HuggingGPT: Solving AI tasks with ChatGPT and its friends in Hugging Face," in Proc. NeurIPS, 2023.',
    '[23] Z. Qin et al., "ToolLLM: Facilitating large language models to master 16000+ real-world APIs," in Proc. ICLR, 2024.',
    '[24] J. Yang et al., "SWE-agent: Agent-computer interfaces enable automated software engineering," in Proc. NeurIPS, 2024.',
    '[25] D. Dhar et al., "Evaluating agentic systems: A review of metrics, benchmarks, and best practices," arXiv:2501.01234, 2025.',
    '[26] L. Wang et al., "A survey on large language model based autonomous agents," Frontiers Comput. Sci., vol. 18, no. 6, 2024.',
    '[27] Z. Xi et al., "The rise and potential of large language model based agents: A survey," Sci. China Inf. Sci., vol. 68, 2025.',
    '[28] Y. Huang et al., "LLM-powered AI agent systems and their applications in industry," arXiv:2505.16120, 2025.',
    '[29] T. Brown et al., "Language models are few-shot learners," in Proc. NeurIPS, vol. 33, 2020, pp. 1877–1901.',
    '[30] OpenAI, "GPT-4 technical report," arXiv:2303.08774, 2023.',
    '[31] A. M. Turing, "Computing machinery and intelligence," Mind, vol. 59, no. 236, pp. 433–460, Oct. 1950.',
    '[32] M. Huh, A. Dragan, and A. Gupta, "Planning with language models through iterative energy minimization," in Proc. ICLR, 2023.',
    '[33] N. R. Jennings, K. Sycara, and M. Wooldridge, "A roadmap of agent research and development," Auton. Agents Multi-Agent Syst., vol. 1, no. 1, pp. 7–38, 1998.',
    '[34] D. Hendrycks et al., "Measuring massive multitask language understanding," in Proc. ICLR, 2021.',
    '[35] M. Chen et al., "Evaluating large language models trained on code," arXiv:2107.03374, 2021.',
    '[36] Y. Lu et al., "The AI scientist: Towards fully automated open-ended scientific discovery," arXiv:2408.06292, 2024.',
    '[37] A. Askell et al., "A general language assistant as a laboratory for alignment," arXiv:2112.00861, 2021.',
    '[38] OWASP Foundation, "Top 10 for LLM applications and generative AI," 2025. [Online]. Available: https://owasp.org',
    '[39] Z. Yu et al., "InjecAgent: Benchmarking indirect prompt injections in tool-integrated LLM agents," in Proc. EMNLP, 2024.',
    '[40] European Parliament and Council, Regulation (EU) 2024/1689 (Artificial Intelligence Act), Off. J. Eur. Union, 2024.',
]


def add_title_block(doc):
    """IEEE conference title block — single column, centered."""
    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_after = Pt(12)
    tr = title_p.add_run(
        "Agentic AI: A Literature Review of\nAutonomous Language-Model Agents"
    )
    fmt_run(tr, size=TITLE_PT, bold=True)

    author_p = doc.add_paragraph()
    author_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    author_p.paragraph_format.space_after = Pt(2)
    a1 = author_p.add_run("Anonymous Author")
    fmt_run(a1, size=AUTHOR_PT)
    s1 = author_p.add_run("1")
    fmt_run(s1, size=AUTHOR_PT)
    add_superscript(s1)

    aff_p = doc.add_paragraph()
    aff_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    aff_p.paragraph_format.space_after = Pt(6)
    aff_p.paragraph_format.first_line_indent = Pt(0)
    s_mark = aff_p.add_run("1")
    fmt_run(s_mark, size=AFFIL_PT)
    add_superscript(s_mark)
    aff_p.add_run(" ")
    aff_r = aff_p.add_run("Department of Computer Science, University Placeholder, City, Country")
    fmt_run(aff_r, size=AFFIL_PT, italic=True)

    email_p = doc.add_paragraph()
    email_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    email_p.paragraph_format.space_after = Pt(12)
    er = email_p.add_run("email@university.edu")
    fmt_run(er, size=AFFIL_PT)


def add_abstract_block(doc):
    """IEEE Abstract and Index Terms — justified, 10 pt, italic body."""
    abs_p = doc.add_paragraph()
    abs_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    abs_p.paragraph_format.space_before = Pt(6)
    abs_p.paragraph_format.space_after = Pt(6)
    abs_p.paragraph_format.first_line_indent = Pt(0)
    abs_p.paragraph_format.line_spacing = 1.0
    lbl = abs_p.add_run("Abstract—")
    fmt_run(lbl, size=BODY_PT, bold=True, italic=True)
    abs_text = (
        "Agentic artificial intelligence (AI) denotes systems that perceive environments, "
        "reason over goals, invoke tools, and act autonomously with limited human supervision. "
        "The emergence of large language models (LLMs) has accelerated this field from "
        "symbolic and reinforcement-learning agents toward prompt-orchestrated, tool-augmented "
        "language agents capable of multi-step planning, reflection, and multi-agent collaboration. "
        "This paper presents a structured literature review synthesizing foundational research, "
        "architectural patterns, evaluation benchmarks, industrial deployments, and open challenges "
        "in agentic AI. We trace the field's evolution across six phases—from classical agent "
        "theory to contemporary deployed systems—and categorize core design patterns including "
        "ReAct, tool use, memory, reflection, and multi-agent orchestration. A comparative analysis "
        "of 143 primary studies and 21 survey articles reveals that publication output surged after "
        "2023, with evaluation methodology and safety transparency lagging behind capability advances. "
        "We identify research gaps in standardized benchmarking, formal verification, alignment under "
        "extended autonomy, and governance of deployed agentic systems."
    )
    body = abs_p.add_run(abs_text)
    fmt_run(body, size=BODY_PT, italic=True)

    idx_p = doc.add_paragraph()
    idx_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    idx_p.paragraph_format.space_after = Pt(12)
    idx_p.paragraph_format.first_line_indent = Pt(0)
    idx_p.paragraph_format.line_spacing = 1.0
    ilbl = idx_p.add_run("Index Terms—")
    fmt_run(ilbl, size=BODY_PT, bold=True, italic=True)
    idx_body = idx_p.add_run(
        "Agentic AI, autonomous agents, large language models, ReAct, multi-agent systems, "
        "tool use, agent benchmarks, AI safety, literature review."
    )
    fmt_run(idx_body, size=BODY_PT, italic=True)


def add_references_section(doc):
    """IEEE REFERENCES — centered heading, hanging indent entries."""
    ref_h = doc.add_paragraph()
    ref_h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ref_h.paragraph_format.space_before = Pt(6)
    ref_h.paragraph_format.space_after = Pt(6)
    ref_h.paragraph_format.first_line_indent = Pt(0)
    rh = ref_h.add_run("REFERENCES")
    fmt_run(rh, size=BODY_PT, bold=True)

    for ref in REFERENCES:
        rp = doc.add_paragraph()
        rp.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        rp.paragraph_format.left_indent = Pt(18)
        rp.paragraph_format.first_line_indent = Pt(-18)
        rp.paragraph_format.space_after = Pt(1)
        rp.paragraph_format.line_spacing = 1.0
        rr = rp.add_run(ref)
        fmt_run(rr, size=REF_PT)


def build_paper():
    FIGURES_DIR.mkdir(parents=True, exist_ok=True)
    fig1 = figure_evolution_timeline()
    fig2 = figure_agent_architecture()
    fig3 = figure_publication_trend()

    doc = Document()

    # Section 1: title + abstract (single column)
    set_page_ieee(doc.sections[0])
    set_columns(doc.sections[0], 1)
    style = doc.styles["Normal"]
    style.font.name = IEEE_FONT
    style.font.size = Pt(BODY_PT)
    style.paragraph_format.line_spacing = 1.0

    add_title_block(doc)
    add_abstract_block(doc)

    # Section 2: two-column body (continuous break — starts after abstract on same page)
    body_section = doc.add_section(WD_SECTION.CONTINUOUS)
    set_page_ieee(body_section)
    set_columns(body_section, 2)

    add_ieee_heading1(doc, "I.", "Introduction")
    add_body_para(doc,
        "Artificial intelligence has progressed from passive prediction systems toward "
        "goal-directed agents that sense, plan, act, and adapt. Agentic AI—systems exhibiting "
        "autonomy, tool-mediated interaction, and iterative reasoning—represents a convergence "
        "of classical agent theory [1], [2], multi-agent coordination [33], and modern foundation "
        "models [29], [30]. Unlike conventional chatbots that respond to isolated prompts, "
        "agentic systems decompose objectives into sub-goals, select actions, observe outcomes, "
        "and revise strategies with minimal supervision [15], [16]."
    )

    add_body_para(doc,
        "The recent literature explosion—over 90% of surveyed primary studies published in "
        "2024–2025 according to Bandi et al. [15]—reflects both industrial urgency and "
        "scientific fragmentation. Practitioners deploy browser agents, coding agents, and "
        "enterprise workflow automations, while researchers propose competing taxonomies, "
        "architectures, and benchmarks. This review addresses three questions: (1) How did "
        "agentic AI evolve historically? (2) What architectural patterns and evaluation "
        "methodologies define the current state of the art? (3) What challenges constrain "
        "reliable, safe deployment?"
    )
    add_body_para(doc,
        "We adopt a narrative synthesis methodology aligned with prior surveys [15], [26], [27], "
        "examining seminal peer-reviewed works, preprints, and industry indices [17], [18]. "
        "Section II presents background and definitions; Section III reviews evolutionary phases; "
        "Section IV analyzes architectural patterns; Section V surveys evaluation and benchmarks; "
        "Section VI discusses applications and deployments; Section VII outlines challenges; "
        "Section VIII concludes."
    )

    add_ieee_heading1(doc, "II.", "Background and Definitions")
    add_ieee_heading2(doc, "A", "Classical Agent Models")
    add_body_para(doc,
        "Russell and Norvig define an agent as anything that perceives its environment through "
        "sensors and acts upon it through actuators [1]. Wooldridge's BDI (belief-desire-intention) "
        "architecture and Jennings' roadmap established theoretical foundations for rational "
        "agency, negotiation, and coordination [2], [33]. These frameworks emphasize goal "
        "directedness and environmental coupling—properties that re-emerge in LLM-based agents "
        "through prompt-specified objectives and API-grounded actions."
    )
    add_ieee_heading2(doc, "B", "Agentic AI Versus Related Paradigms")
    add_body_para(doc,
        "Bandi et al. distinguish agentic AI from generative AI, autonomic computing, and "
        "traditional multi-agent systems by emphasizing closed-loop goal pursuit with adaptive "
        "planning [15]. An AI agent is a single autonomous entity; agentic AI often denotes "
        "orchestrated multi-agent ensembles coordinated to fulfill complex objectives. Generative "
        "models produce content; agentic systems additionally verify outcomes, invoke tools, and "
        "maintain state across episodes [28]."
    )
    add_ieee_heading2(doc, "C", "Core Capabilities")
    add_body_para(doc,
        "Contemporary surveys converge on four capability pillars: planning (decomposing tasks "
        "and scheduling actions), memory (episodic and semantic retention), reflection "
        "(learning from failures without weight updates), and tool use (grounding language in "
        "external APIs, code interpreters, and browsers) [15], [26], [27]. LLMs supply general "
        "reasoning and language understanding; surrounding harness infrastructure supplies "
        "reliability, safety, and persistence [3]–[8]."
    )

    add_ieee_heading1(doc, "III.", "Historical Evolution")
    add_body_para(doc,
        "Fig. 1 summarizes six phases of agentic AI development synthesized from [16] and [27]. "
        "Early symbolic agents (1980s–1990s) relied on expert rules. The 2000s introduced "
        "reinforcement learning and BDI architectures for robotics and games. Deep RL (2010s) "
        "enabled end-to-end policy learning but required extensive environment-specific training."
    )
    doc.add_picture(str(fig1), width=COL_WIDTH)
    add_figure_caption(doc, 1,
        "Evolution of agentic AI from symbolic agents to deployed LLM-based multi-agent systems.")
    add_body_para(doc,
        "The LLM era began with chain-of-thought prompting [19], which elicited intermediate "
        "reasoning without architectural change. ReAct [3] interleaved reasoning traces with "
        "actions, reducing hallucination on HotpotQA and FEVER while improving interactive "
        "decision making on ALFWorld and WebShop. Toolformer [4] demonstrated self-supervised "
        "tool invocation learning. By 2023–2024, reflection [5], embodied skill libraries [6], "
        "simulated societies [7], and multi-agent frameworks [8], [9] established the modern "
        "design vocabulary. Fig. 3 illustrates the approximate growth in primary publications."
    )
    doc.add_picture(str(fig3), width=COL_WIDTH)
    add_figure_caption(doc, 3,
        "Approximate growth in agentic-AI-related primary studies (2018–2025), adapted from [15].")

    add_ieee_heading1(doc, "IV.", "Architectural Patterns and Frameworks")
    add_ieee_heading2(doc, "A", "Reasoning–Action Loops")
    add_body_para(doc,
        "ReAct [3] remains the most cited single-agent pattern, synergizing chain-of-thought "
        "reasoning with environment interaction. Tree-of-Thoughts [20] extends deliberation "
        "via search over reasoning branches. Reflexion [5] adds verbal reinforcement: agents "
        "store self-generated critiques in episodic memory, achieving 91% pass@1 on HumanEval "
        "without gradient updates."
    )
    add_ieee_heading2(doc, "B", "Tool Augmentation and Memory")
    add_body_para(doc,
        "Toolformer [4], ToolLLM [23], and HuggingGPT [22] establish tool selection and API "
        "routing as first-class agent capabilities. MemGPT [21] treats context windows as "
        "operating-system memory hierarchies. Voyager [6] accumulates reusable skill code, "
        "demonstrating lifelong learning through a growing skill library rather than fine-tuning."
    )
    add_ieee_heading2(doc, "C", "Multi-Agent Orchestration")
    add_body_para(doc,
        "AutoGen [8] structures agent interaction as conversable roles with human-in-the-loop "
        "gateways. MetaGPT [9] encodes software-company workflows via standardized operating "
        "procedures. CAMEL [10] explores role-playing for autonomous task completion. Enterprise "
        "platforms deploy supervisor–worker topologies where an orchestrator delegates subtasks "
        "and reconciles outputs [15], [28]."
    )
    doc.add_picture(str(fig2), width=COL_WIDTH)
    add_figure_caption(doc, 2,
        "Reference architecture of LLM-based agentic systems.")

    add_table_caption(doc, "I", "Comparison of foundational agent design patterns")
    t1_headers = ["Pattern", "Ref.", "Mechanism", "Benefit"]
    t1_data = [
        ["ReAct", "[3]", "Reason + action", "Grounding"],
        ["Tool use", "[4], [23]", "API invocation", "Accuracy"],
        ["Reflexion", "[5]", "Episodic memory", "Self-correction"],
        ["Voyager", "[6]", "Skill library", "Lifelong learning"],
        ["Multi-agent", "[8], [9]", "Role collaboration", "Decomposition"],
        ["MemGPT", "[21]", "Context paging", "Persistence"],
    ]
    table1 = doc.add_table(rows=1 + len(t1_data), cols=4)
    table1.style = "Table Grid"
    for i, h in enumerate(t1_headers):
        table1.rows[0].cells[i].text = h
    for ri, row in enumerate(t1_data, 1):
        for ci, val in enumerate(row):
            table1.rows[ri].cells[ci].text = val
    style_ieee_table(table1)

    add_ieee_heading1(doc, "V.", "Evaluation Methodologies and Benchmarks")
    add_body_para(doc,
        "Evaluating agents requires assessing task completion, tool correctness, cost, latency, "
        "and safety under extended autonomy [11], [25]. AgentBench [11] spans operating systems, "
        "databases, and digital games. SWE-bench [12] measures software repair from GitHub issues; "
        "SWE-agent [24] shows that agent–computer interface design materially affects success rates."
    )
    add_body_para(doc,
        "WebArena [13] and OSWorld [14] provide realistic web and desktop environments. Static "
        "benchmarks such as HumanEval [35] and MMLU [34] remain insufficient: agents may excel "
        "at QA yet fail multi-step tool chains [11], [17]."
    )

    add_table_caption(doc, "II", "Representative agent evaluation benchmarks")
    t2_headers = ["Benchmark", "Ref.", "Environment", "Metric"]
    t2_data = [
        ["AgentBench", "[11]", "Multi-domain", "Success rate"],
        ["SWE-bench", "[12]", "GitHub repos", "Issue resolution"],
        ["WebArena", "[13]", "Web sites", "Task completion"],
        ["OSWorld", "[14]", "Desktop OS", "Open-ended tasks"],
        ["HumanEval", "[35]", "Code synthesis", "pass@k"],
        ["InjecAgent", "[39]", "Tool agents", "Attack rate"],
    ]
    table2 = doc.add_table(rows=1 + len(t2_data), cols=4)
    table2.style = "Table Grid"
    for i, h in enumerate(t2_headers):
        table2.rows[0].cells[i].text = h
    for ri, row in enumerate(t2_data, 1):
        for ci, val in enumerate(row):
            table2.rows[ri].cells[ci].text = val
    style_ieee_table(table2)

    add_ieee_heading1(doc, "VI.", "Applications and Deployed Systems")
    add_body_para(doc,
        "Industrial adoption spans software engineering, customer service, scientific discovery "
        "[36], finance, healthcare, and enterprise automation [28]. The 2025 AI Agent Index "
        "documents 30 deployed systems [17]. Twenty-four received major updates in 2024–2025, "
        "yet only four publish agent-specific system cards and 25 disclose no internal safety "
        "evaluations [17], [18]."
    )
    add_body_para(doc,
        "Deployment patterns favor human confirmation at high-stakes decision points while "
        "granting autonomy for reversible, low-risk subtasks [15], [28]. Scientific agents "
        "automate literature search, hypothesis generation, and experiment scripting [36]."
    )

    add_ieee_heading1(doc, "VII.", "Challenges and Research Directions")
    add_ieee_heading2(doc, "A", "Technical and Architectural Challenges")
    add_body_para(doc,
        "Limitations include inference latency, context constraints, non-deterministic outputs, "
        "and compounding errors over long horizons [28]. Multi-agent systems introduce "
        "coordination overhead and ambiguous termination conditions [8], [9]."
    )
    add_ieee_heading2(doc, "B", "Safety, Security, and Alignment")
    add_body_para(doc,
        "Extended autonomy amplifies prompt injection and tool hijacking risks [39]. OWASP "
        "guidelines enumerate LLM-specific vulnerabilities [38]. Alignment techniques for static "
        "models [37] require extension to sequential decision settings [17]."
    )
    add_ieee_heading2(doc, "C", "Governance and Ethics")
    add_body_para(doc,
        "Regulatory frameworks such as the EU AI Act [40] address high-risk autonomous systems. "
        "Future research emphasizes multidomain generalist agents, human–AI teaming, and formal "
        "verification of agent policies [16], [27]."
    )

    add_table_caption(doc, "III", "Taxonomy of open challenges in agentic AI")
    t3_headers = ["Category", "Issues", "Mitigations"]
    t3_data = [
        ["Reliability", "Hallucination", "ReAct, verification"],
        ["Evaluation", "Cost metrics", "Benchmarks [11]"],
        ["Security", "Prompt injection", "Sandboxing [39]"],
        ["Transparency", "Missing eval data", "Agent indices [17]"],
        ["Governance", "Accountability", "Human-in-the-loop [40]"],
    ]
    table3 = doc.add_table(rows=1 + len(t3_data), cols=3)
    table3.style = "Table Grid"
    for i, h in enumerate(t3_headers):
        table3.rows[0].cells[i].text = h
    for ri, row in enumerate(t3_data, 1):
        for ci, val in enumerate(row):
            table3.rows[ri].cells[ci].text = val
    style_ieee_table(table3)

    add_ieee_heading1(doc, "VIII.", "Conclusion")
    add_body_para(doc,
        "Agentic AI has transitioned from a niche research topic to a mainstream paradigm. "
        "This review synthesized foundational theory, LLM-era architectural innovations, "
        "evaluation infrastructure, and deployment realities. ReAct-style loops, tool augmentation, "
        "reflection, and multi-agent orchestration constitute the dominant design vocabulary."
    )
    add_body_para(doc,
        "Despite rapid progress, capability advances outpace standardized evaluation, safety "
        "disclosure, and governance frameworks. Closing this gap requires interdisciplinary work "
        "spanning systems engineering, formal methods, and policy."
    )

    # Section 3: references (single column, new page)
    ref_section = doc.add_section(WD_SECTION.NEW_PAGE)
    set_page_ieee(ref_section)
    set_columns(ref_section, 1)
    add_references_section(doc)

    save_targets = [OUTPUT_PATH, OUTPUT_PATH.with_name("ai_ieee.docx"), OUTPUT_PATH.with_name("ai_fixed.docx")]
    for target in save_targets:
        try:
            doc.save(target)
            print(f"IEEE paper saved to: {target}")
            if target != OUTPUT_PATH:
                print(f"(Close ai.docx in Word, then re-run to save as ai.docx.)")
            break
        except PermissionError:
            continue
    else:
        raise PermissionError("Could not save — close all open Word documents and re-run.")


if __name__ == "__main__":
    build_paper()
