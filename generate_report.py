#!/usr/bin/env python3
"""
Build the PROSPECTS MEL Session Outcome Document for a specific country.
Usage:  python build_mel_report.py <COUNTRY>
"""
from __future__ import annotations

import json
import logging
import shutil
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from bs4 import BeautifulSoup
import markdown


try:
    from docx import Document
    from docx.shared import Pt, Inches
    from docx.shared import RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_PARAGRAPH_ALIGNMENT
    from docx.enum.section import WD_SECTION
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    from docx.oxml.shared import qn
    from rich.console import Console
    from rich.logging import RichHandler
    from rich.progress import Progress, SpinnerColumn, TextColumn
except ModuleNotFoundError as e:
    sys.exit(f"Missing dependency: {e}.  Install with:\n  pip install python-docx rich")

###############################################################################
# Constants
############################################################################### Microsoft
# MODEL = "phi3:latest"
# MODEL = "phi3:mini-128k"

# Meta
MODEL = "llama3.1:latest"

# Google
# MODEL = "gemma3:4b"

# Mistral
# MODEL = "mistral"

# Deepseek
# MODEL = "deepseek-r1:8b"

# Context limits for better grounding
MAX_CONTEXT_LENGTH = 50000  # Increased for better context
MAX_FRAMEWORK_SNIPPET = 3000  # Increased framework context
CONTEXT_OVERLAP = 800  # Overlap between context chunks
TIMEOUT = 1500 # time out for ollama call

WORD_LIMITS = {
    "250-word": 250,
    "250-300 words": 300,
    "200-250 words": 250,
    "150-200 words": 200,
    "100-150 words": 150,
    "50-150 words": 150,
    "350-400 words": 400,
    "default": 200,
}


# Set later from CLI
INPUT_DIR:   Path
OUTPUT_FILE: Path
COUNTRY:     str
LOG_DIR:     Path

SYSTEM_PROMPT = """PROSPECTS is an innovative humanitarian-development partnership that seeks to address the growing challenges of forced displacement, which have reached historically high levels. By transforming the ways that governments and other stakeholders respond to refugees and the communities that host them, the partnership emphasizes longer-term strategies and programs to strengthen economic and social inclusion.

PROSPECTS supports governments that shelter large numbers of forcibly displaced people in improving access to national systems and services, while promoting collaboration with host communities. The partnership prioritizes activities that help refugees contribute to these communities while providing for their family needs, including job training and educational opportunities. At its core, PROSPECTS tackles the growing challenge of long-term displacement by supporting:
    • Self-reliance: Empowering displaced people and host communities with livelihoods and opportunities to reduce dependence on aid
    • Inclusion: Integrating refugees and displaced persons into national systems: education, protection, social services, and labor markets
    • Resilience: Strengthening the capacity of both displaced populations and host communities to withstand and recover from shocks

To ensure a comprehensive approach, as well as deliver on commitments like the 2018 Global Compact on Refugees,the work of PROSPECTS spans four pillars:
    • Protection and social protection to ensure that forcibly displaced people are included in national civil registration and legal identity systems to exercise their full range of human rights, as well as strengthening the systems that help protect especially vulnerable groups
    • Education and learning that improve access to schools and vocational training, as well as expanding the opportunities to put those skills into practice
    • Economic inclusion to support access to employment and foster a more inclusive labor market, assisting displaced people and host communities alike
    • Critical infrastructure to facilitate access to basic services like water, sanitation, shelter, and digital connectivity, which are all critical to strengthening protection and economic opportunities

When generating responses, you must:
1. Ground all statements in the provided context materials
2. Use specific examples and data from the transcripts when available
3. Reference concrete initiatives, programs, or policy changes mentioned
4. Avoid generic statements - focus on country-specific information
5. Maintain consistency with the PROSPECTS framework and pillars

IMPORTANT - Format all the response as markkdown content
"""

# Enhanced logging setup
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    handlers=[
        RichHandler(console=Console(), rich_tracebacks=True),
        logging.FileHandler("mel_report_generation.log", encoding="utf-8")
    ]
)
log = logging.getLogger(__name__)
console = Console()

###############################################################################
# Enhanced Framework utilities
###############################################################################
def get_relevant_framework_context(framework: dict, pillar: Optional[str] = None, section_type: str = "general") -> str:
    """Get comprehensive framework context relevant to the section being generated."""
    context_parts = []
    
    # Always include core outcomes
    if "outcomes" in framework:
        context_parts.append(f"Theory of Change Outcomes: {json.dumps(framework['outcomes'], indent=2)}")
    
    if pillar and "pillar" in framework:
        pillar_data = framework["pillar"].get(pillar, {})
        if pillar_data:
            context_parts.append(f"{pillar} Framework: {json.dumps(pillar_data, indent=2)}")
    
    # Add relevant metrics and indicators
    if "indicator" in framework:
        indicators = framework["indicator"]
        if pillar and pillar in indicators:
            context_parts.append(f"Key Indicators for {pillar}: {json.dumps(indicators[pillar], indent=2)}")
        elif not pillar:
            context_parts.append(f"All Indicators: {json.dumps(indicators, indent=2)}")
    
    # Add policy matrix if relevant
    if "policy_matrix" in framework and section_type in ["policy", "progress", "macp"]:
        context_parts.append(f"Policy Matrix: {json.dumps(framework['policy_matrix'], indent=2)}")
    
    combined = "\n\n".join(context_parts)
    return combined[:MAX_FRAMEWORK_SNIPPET]

def extract_relevant_content(full_content: str, keywords: List[str], max_length: int = MAX_CONTEXT_LENGTH) -> str:
    """Extract most relevant content based on keywords and context."""
    if not keywords:
        return full_content[:max_length]
    
    # Split into sentences for better relevance scoring
    sentences = [s.strip() for s in full_content.split('.') if s.strip()]
    
    # Score sentences based on keyword relevance
    scored_sentences = []
    for sentence in sentences:
        score = sum(1 for keyword in keywords if keyword.lower() in sentence.lower())
        if score > 0:
            scored_sentences.append((score, sentence))
    
    # Sort by relevance and rebuild content
    scored_sentences.sort(key=lambda x: x[0], reverse=True)
    
    relevant_content = []
    current_length = 0
    
    # First pass: high-relevance content
    for score, sentence in scored_sentences:
        if score >= 2:  # High relevance threshold
            if current_length + len(sentence) < max_length:
                relevant_content.append(sentence)
                current_length += len(sentence)
    
    # Second pass: medium relevance if space allows
    for score, sentence in scored_sentences:
        if score == 1 and current_length + len(sentence) < max_length:
            relevant_content.append(sentence)
            current_length += len(sentence)
    
    # Fill remaining space with other content if needed
    if current_length < max_length * 0.7:  # If we haven't used 70% of available space
        remaining_sentences = [s for s in sentences if not any(s in rel for rel in relevant_content)]
        for sentence in remaining_sentences[:10]:  # Add up to 10 more sentences
            if current_length + len(sentence) < max_length:
                relevant_content.append(sentence)
                current_length += len(sentence)
    
    return '. '.join(relevant_content) if relevant_content else full_content[:max_length]

###############################################################################
# Enhanced prompt building and logging
###############################################################################
def get_section_keywords(title: str, pillar: Optional[str] = None) -> List[str]:
    """Get relevant keywords for content extraction based on section."""
    base_keywords = ["refugees", "displaced", "PROSPECTS", "partnership", "outcomes", "impact"]
    
    # Section-specific keywords
    section_keywords = {
        "deliverable": ["delivery", "achievement", "outcomes", "theory of change", "ToC"],
        "changes": ["political", "economic", "social", "environmental", "context", "changes"],
        "achievement": ["achievable", "feasible", "potential", "realistic"],
        "progress": ["policy", "milestones", "matrix", "challenges", "progress"],
        "overview": ["successes", "results", "significant", "achievements"],
        "analysis": ["rights", "services", "opportunities", "impact"],
        "evidence": ["change", "lives", "tangible", "evidence", "forcibly displaced"],
        "partnership": ["opportunities", "challenges", "partnership"],
        "sustainability": ["sustainability", "future", "continuation", "long-term"],
        "lessons": ["lessons", "learned", "critical", "key insights"],
        "collaboration": ["collaboration", "partners", "NWOW", "working"],
        "recommendations": ["action", "recommendations", "priorities"],
        "updates": ["MACP", "updates", "changes", "plan"],
        "synthesis": ["collective", "Theory of Change", "cross-cutting"],
        "gaps": ["gaps", "opportunities", "unmet needs", "fund"]
    }
    
    # Add pillar-specific keywords
    pillar_keywords = {
        "Education and Learning": ["education", "learning", "schools", "training", "skills"],
        "Economic Inclusion": ["employment", "economic", "livelihoods", "jobs", "income"],
        "Protection & Social Protection": ["protection", "rights", "legal", "registration", "social"],
        "Critical Infrastructure": ["infrastructure", "water", "sanitation", "shelter", "digital"]
    }
    
    # Combine keywords
    keywords = base_keywords.copy()
    
    # Add section-specific keywords
    for key, section_words in section_keywords.items():
        if key.lower() in title.lower():
            keywords.extend(section_words)
    
    # Add pillar keywords
    if pillar and pillar in pillar_keywords:
        keywords.extend(pillar_keywords[pillar])
    
    return list(set(keywords))  # Remove duplicates

def build_enhanced_prompt(
    title: str,
    instruction: str,
    context: str,
    framework: dict,
    pillar: Optional[str] = None,
    additional_context: Optional[str] = None
) -> str:
    """Build a comprehensive, well-grounded prompt."""
    
    # Extract relevant keywords for this section
    keywords = get_section_keywords(title, pillar)
    
    # Get relevant framework context
    section_type = "general"
    if "policy" in title.lower() or "progress" in title.lower():
        section_type = "policy"
    elif "macp" in title.lower():
        section_type = "macp"
    
    framework_context = get_relevant_framework_context(framework, pillar, section_type)
    
    # Extract most relevant content
    relevant_content = extract_relevant_content(context, keywords, MAX_CONTEXT_LENGTH)
    
    # Build the prompt with better structure
    prompt_parts = [
        SYSTEM_PROMPT,
        "",
        "=== FRAMEWORK CONTEXT ===",
        framework_context,
        "",
        "=== SECTION REQUIREMENTS ===",
        f"Title: {title}",
        f"Instructions: {instruction}",
        "",
        "=== RELEVANT CONTENT FOR ANALYSIS ===",
        relevant_content,
    ]
    
    if additional_context:
        prompt_parts.extend([
            "",
            "=== ADDITIONAL CONTEXT ===",
            additional_context[:1000],  # Limit additional context
        ])
    
    prompt_parts.extend([
        "",
        "=== GENERATION REQUIREMENTS ===",
        f"You must generate content for: {title}",
        f"Follow these specific instructions: {instruction}",
        "Ground all statements in the provided content.",
        "Use specific examples, data, and references from the materials.",
        f"Focus on {COUNTRY}-specific information and avoid generic statements.",
        "Ensure consistency with PROSPECTS framework and theory of change.",
        "Format response as Markdown",
        "",
        "Generate your response now:"
    ])
    
    return "\n".join(prompt_parts)

def log_generation_details(title: str, prompt: str, response: str, duration: float, word_count: int, word_limit: int) -> None:
    """Log detailed information about the generation process."""
    log_entry = {
        "timestamp": datetime.now().isoformat(),
        "country": COUNTRY,
        "section_title": title,
        "duration_seconds": duration,
        "prompt_length": len(prompt),
        "response_length": len(response),
        "word_count": word_count,
        "word_limit": word_limit,
        "truncated": word_count > word_limit,
        "prompt_preview": prompt[:500] + "..." if len(prompt) > 500 else prompt,
        "response_preview": response[:200] + "..." if len(response) > 200 else response
    }
    
    # Log to main log
    log.info(f"Generated section: {title} | Duration: {duration:.2f}s | Words: {word_count}/{word_limit}")
    
    # Save detailed log to file
    log_file = LOG_DIR / f"{COUNTRY}_generation_log.jsonl"
    with open(log_file, "a", encoding="utf-8") as f:
        f.write(json.dumps(log_entry, ensure_ascii=False) + "\n")
    
    # Save full prompt and response for debugging
    prompt_file = LOG_DIR / f"{title.replace(' ', '_').replace('/', '_')}_prompt.txt"
    response_file = LOG_DIR / f"{title.replace(' ', '_').replace('/', '_')}_response.txt"
    
    with open(prompt_file, "w", encoding="utf-8") as f:
        f.write(prompt)
    
    with open(response_file, "w", encoding="utf-8") as f:
        f.write(response)

###############################################################################
# Low-level helpers (enhanced)
###############################################################################
def load_json(path: Path) -> Any:
    try:
        with path.open(encoding="utf-8") as fh:
            data = json.load(fh)
            log.info(f"Loaded JSON: {path} ({len(str(data))} chars)")
            return data
    except Exception as e:
        log.error(f"Failed to load JSON {path}: {e}")
        raise

def load_docx(path: Path) -> str:
    try:
        content = "\n".join(p.text for p in Document(path).paragraphs if p.text.strip())
        log.info(f"Loaded DOCX: {path} ({len(content)} chars, {len(content.split())} words)")
        return content
    except Exception as e:
        log.error(f"Failed to load DOCX {path}: {e}")
        raise

def ollama_generate(prompt: str, prompt_name: str = "unknown", model: str = MODEL, timeout: int = TIMEOUT) -> str:
    """Enhanced generation with better error handling and logging."""
    cmd = ["ollama", "run", model, prompt]
    log.debug(f"Running ollama with prompt length: {len(prompt)} chars")
    
    start_time = time.time()
    
    with Progress(
        SpinnerColumn(),
        TextColumn("[progress.description]{task.description}"),
        console=console
    ) as progress:
        task = progress.add_task(f"Generating: {prompt_name}", total=None)
        
        try:
            result = subprocess.run(
                cmd,
                capture_output=True,
                text=True,
                check=True,
                timeout=timeout,
            )
        except subprocess.TimeoutExpired:
            console.print(f"[bold red]TIMEOUT (> {timeout}s) on '{prompt_name}' – aborting.[/bold red]")
            log.error(f"Timeout on {prompt_name} after {timeout}s")
            sys.exit(1)
        except subprocess.CalledProcessError as e:
            error_msg = e.stderr.strip()[:500]
            console.print(f"[bold red]Ollama failed on '{prompt_name}': {error_msg}[/bold red]")
            log.error(f"Ollama failed on {prompt_name}: {error_msg}")
            sys.exit(1)
        
        progress.remove_task(task)
    
    duration = time.time() - start_time
    response = result.stdout.strip()
    
    log.info(f"Generated '{prompt_name}' in {duration:.2f}s ({len(response)} chars)")
    return response

def enforce_word_limit(text: str, limit: int) -> str:
    """Enhanced word limit enforcement with better sentence boundary detection."""
    if not text:
        return ""
    
    words = text.split()
    if len(words) <= limit:
        return text
    
    # Try to find a good breaking point within 90-110% of the limit
    soft_min = int(limit * 0.85)
    soft_max = int(limit * 1.1)
    
    # First try: find sentence boundary in the ideal range
    target_text = " ".join(words[:soft_max])
    for i in range(min(len(words), soft_max), soft_min - 1, -1):
        candidate = " ".join(words[:i])
        if candidate.rstrip().endswith(('.', '!', '?', ':')):
            log.debug(f"Found sentence boundary at word {i} (target: {limit})")
            return candidate.rstrip()
    
    # Second try: find any reasonable breaking point (comma, semicolon)
    for i in range(min(len(words), soft_max), soft_min - 1, -1):
        candidate = " ".join(words[:i])
        if candidate.rstrip().endswith((',', ';')):
            log.debug(f"Found clause boundary at word {i} (target: {limit})")
            return candidate.rstrip()
    
    # Last resort: hard truncation at limit
    result = " ".join(words[:limit])
    log.warning(f"Hard truncation applied at {limit} words")
    return result

def generate_section(
    title: str,
    instruction: str,
    context: str,
    framework: dict,
    pillar: Optional[str] = None,
    additional_context: Optional[str] = None
) -> str:
    """Enhanced section generation with comprehensive logging."""
    
    prompt = build_enhanced_prompt(title, instruction, context, framework, pillar, additional_context)
    
    start_time = time.time()
    raw_response = ollama_generate(prompt, prompt_name=title)
    duration = time.time() - start_time
    
    # Extract word limit from instruction
    limit = next((v for k, v in WORD_LIMITS.items() if k in instruction.lower()), WORD_LIMITS["default"])
    
    # Apply word limit
    final_response = enforce_word_limit(raw_response, limit)
    final_word_count = len(final_response.split())
    
    # Log generation details
    log_generation_details(title, prompt, final_response, duration, final_word_count, limit)
    
    return final_response

def add_heading(doc: Document, text: str, level: int = 1) -> None:
    """
    Add a heading with different styling based on level.
    """
    heading = doc.add_heading(text, level=min(level, 9))
    
    # Apply custom formatting
    for run in heading.runs:
        if level == 0:
            # Document title
            run.font.name = 'Arial'
            run.font.size = Pt(20)
            run.font.bold = True
            heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif level == 1:
            # Main headings
            run.font.name = 'Arial'
            run.font.size = Pt(16)
            run.font.bold = True
            run.font.color.rgb = RGBColor(0, 51, 102)  # Dark blue
        elif level == 2:
            # Subheadings
            run.font.name = 'Arial'
            run.font.size = Pt(14)
            run.font.bold = True
            run.font.color.rgb = RGBColor(0, 86, 173)  # Medium blue
        elif level == 3:
            # Minor headings
            run.font.name = 'Arial'
            run.font.size = Pt(12)
            run.font.bold = True
            run.font.color.rgb = RGBColor(0, 102, 204)  # Light blue
    
    # Set spacing
    if level == 0:
        heading.paragraph_format.space_before = Pt(24)
        heading.paragraph_format.space_after = Pt(12)
    elif level == 1:
        heading.paragraph_format.space_before = Pt(18)
        heading.paragraph_format.space_after = Pt(12)
    elif level == 2:
        heading.paragraph_format.space_before = Pt(14)
        heading.paragraph_format.space_after = Pt(8)
    elif level == 3:
        heading.paragraph_format.space_before = Pt(10)
        heading.paragraph_format.space_after = Pt(6)

def create_table_of_contents(doc: Document) -> None:
    """Add a table of contents to the document."""
    # Add TOC heading
    toc_heading = doc.add_heading('Table of Contents', level=1)
    toc_heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    # Add the TOC field
    paragraph = doc.add_paragraph()
    run = paragraph.runs[0] if paragraph.runs else paragraph.add_run()
    
    # Create the TOC field
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')
    run._r.append(fldChar1)
    
    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = 'TOC \\o "1-3" \\h \\z \\u'
    run._r.append(instrText)
    
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'end')
    run._r.append(fldChar2)
    
    # Add a page break after TOC
    doc.add_page_break()

def add_page_numbers(doc):
    """Add page numbers to the footer of all pages."""
    for section in doc.sections:
        footer = section.footer
        paragraph = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        # Clear existing content
        for run in paragraph.runs:
            paragraph._p.remove(run._p)
        
        # Add page number field
        run = paragraph.add_run()
        fld_char = OxmlElement('w:fldChar')
        fld_char.set(qn('w:fldCharType'), 'begin')
        
        instr_text = OxmlElement('w:instrText')
        instr_text.set(qn('xml:space'), 'preserve')
        instr_text.text = 'PAGE'
        
        fld_char2 = OxmlElement('w:fldChar')
        fld_char2.set(qn('w:fldCharType'), 'end')
        
        run._r.append(fld_char)
        run._r.append(instr_text)
        run._r.append(fld_char2)


def add_justified_paragraph(doc: Document, text: str) -> None:
    """Add a paragraph with justified text."""
    paragraph = doc.add_paragraph(text)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    
    # Set consistent font and spacing
    for run in paragraph.runs:
        run.font.name = 'Arial'
        run.font.size = Pt(11)
    
    # Add some spacing after paragraphs
    paragraph.paragraph_format.space_after = Pt(6)
    paragraph.paragraph_format.line_spacing = 1.15

def setup_document_styles(doc: Document) -> None:
    """Set up consistent document styles."""
    # Get the document styles
    styles = doc.styles
    
    # Configure normal style
    normal_style = styles['Normal']
    normal_font = normal_style.font
    normal_font.name = 'Arial'
    normal_font.size = Pt(11)
    
    # Configure paragraph format for normal style
    normal_paragraph_format = normal_style.paragraph_format
    normal_paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    normal_paragraph_format.space_after = Pt(6)
    normal_paragraph_format.line_spacing = 1.15
    
    # Set up document margins
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)


def convert_markdown_to_docx(doc, markdown_text):
    """Convert markdown text to docx elements without heading elements and justify text."""
    # Convert markdown to HTML
    html_content = markdown.markdown(markdown_text)
    soup = BeautifulSoup(html_content, 'html.parser')

    # Process each element
    for element in soup.find_all(True):  # Iterate over all tags
        # Handle paragraphs (including those that were headings)
        if element.name == 'p':
            paragraph = doc.add_paragraph()
            paragraph.add_run(element.get_text())
            paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY

        # Handle unordered lists (bulleted lists)
        elif element.name == 'ul':
            for li in element.find_all('li', recursive=False):
                paragraph = doc.add_paragraph(style='List Bullet')
                paragraph.add_run(li.get_text())
                paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY

        # Handle ordered lists (numbered lists)
        elif element.name == 'ol':
            for li in element.find_all('li', recursive=False):
                paragraph = doc.add_paragraph(style='List Number')
                paragraph.add_run(li.get_text())
                paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY

        # Handle bold text
        elif element.name in ['strong', 'b']:
            paragraph = doc.add_paragraph()
            run = paragraph.add_run(element.get_text())
            run.bold = True
            paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY

        # Handle italic text
        elif element.name in ['em', 'i']:
            paragraph = doc.add_paragraph()
            run = paragraph.add_run(element.get_text())
            run.italic = True
            paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY

        # Handle links
        elif element.name == 'a':
            paragraph = doc.add_paragraph()
            run = paragraph.add_run(element.get_text())
            run.hyperlink.target = element.get('href', '#')
            paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY

        # Convert headings to regular paragraphs
        elif element.name in ['h1', 'h2', 'h3', 'h4', 'h5', 'h6']:
            paragraph = doc.add_paragraph()
            paragraph.add_run(element.get_text())
            paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY

###############################################################################
# Enhanced document builder
###############################################################################
def build_document(framework: dict, sources: Dict[str, str], loaded_pillars: List[str]) -> Document:
    doc = Document()
    doc.core_properties.title = f"PROSPECTS MEL Session Outcome Document {COUNTRY}"
    doc.core_properties.author = "PROSPECTS MEL Report Generator"
    doc.core_properties.comments = f"Generated on {datetime.now().isoformat()} using enhanced grounding"

    # Set up document styles and formatting
    setup_document_styles(doc)


    #add_heading(doc, f"PROSPECTS MEL Session Outcome Document – {COUNTRY}", level=0)
    # Add title page
    title_para = doc.add_heading(f"PROSPECTS MEL Session Outcome Document", 0)
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_run = title_para.runs[0]
    title_run.font.size = Pt(24)
    title_run.font.bold = True
    
    # Add generation metadata
    metadata_para = doc.add_paragraph()
    metadata_para.add_run(f"Generated with AI: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}").italic = True
    metadata_para.add_run(f" | Language Model: {MODEL}").italic = True
    metadata_para.add_run(f" | Referenced Pillars: {', '.join(loaded_pillars)}").italic = True
    metadata_para.add_run('DISCLAIMER: This document contains material generated by artificial intelligence technology. While efforts have been made to ensure accuracy, please be aware that AI-generated content may not always fully represent the intent or expertise of human-authored material and may contain errors or inaccuracies. An AI model might generate content that sounds plausible but that is either factually incorrect or unrelated to the given context. These unexpected outcomes, also called AI hallucinations, can stem from biases, under-performing information retrieval, lack of real-world understanding, or limitations in training data.').italic = True
    # Add table of contents
    create_table_of_contents(doc)
    

    ## Function to build each sections
    def add_sec(heading: str, instruction: str, ctx_key: str, pillar: Optional[str] = None, additional_ctx_key: Optional[str] = None) -> None:
        add_heading(doc, heading, level=2)
        
        additional_context = None
        if additional_ctx_key and additional_ctx_key in sources:
            additional_context = sources[additional_ctx_key]
        
        content = generate_section(heading, instruction, sources[ctx_key], framework, pillar, additional_context)
        convert_markdown_to_docx(doc, content)
        #doc.add_paragraph(content)
    
    # Add page numbers to footer
    add_page_numbers(doc)

    # ---------- Introduction ----------
    log.info("Generating introduction sections...")    
    add_heading(doc, "Introduction: Scene Setter", level=1)

    add_sec("Deliverable per Outcomes",
            "Using the transcript, generate a 250-word summary of what has PROSPECTS delivery against the three Theory of Change (ToC) outcomes: 1) access to and fulfilment of rights, 2) access to basic services, and 3) access to socio-economic opportunities.",
            "scene", additional_ctx_key="data")
    
    add_sec("Changes in the context",
            "Using the transcript, generate a 250-word summary of significant political, economic, social, or environmental changes in the country and region. Analyze how these changes have influenced the delivery of each of the three outcomes.",
            "scene", additional_ctx_key="macp")
    
    add_sec("Achievement potential",
            "Using the transcript, generate a 250-word summary of what is still achievable within the country context, considering the changes described. Specify what may no longer be feasible or what has become more achievable than initially planned.",
            "scene", additional_ctx_key="all")
    
    add_sec("Progress Review",
            "Using the transcript and referencing the policy matrix milestones, generate a 250-word summary of policy progress. Include an overview of common cross-pillar challenges in the policy environment.",
            "scene_macp")

    # ---------- Pillars (only existing) ----------
    pillar_names = {
        "p1": "Education and Learning",
        "p2": "Economic Inclusion", 
        "p3": "Protection & Social Protection",
        "p4": "Critical Infrastructure",
    }
    
    console.print(f"[bold]Processing {len(loaded_pillars)} pillar(s): {', '.join([pillar_names[p] for p in loaded_pillars])}[/bold]")
    
    for key in loaded_pillars:
        pillar = pillar_names[key]
        log.info(f"Generating content for pillar: {pillar}")
        console.print(f"[yellow]Starting pillar:[/yellow] {pillar}")
        
        add_heading(doc, pillar, level=1)
        
        # Enhanced pillar sections with better context grounding
        add_sec(f"Progress and Impact Overview Since Last MEL Session",
                f"Generate a concise executive summary (250-300 words) of the most significant successes and results achieved by the PROSPECTS partnership under {pillar}. Highlight tangible outcomes and any shifts at the national or local policy level. Structure the summary to first list key achievements and then detail the policy-level impact separately.",
                key, pillar, "data")
        
        add_sec(f"Analysis of Impact on Rights, Services, and Opportunities",
                f"Analyse (200-250 words) how the reported results have specifically supported three Theory of Change (ToC) outcomes related to {pillar}. Integrate relevant cross-cutting issues (meaningful youth participation, meaningful refugee/IDP/HC/returnee participation, gender equality, disability inclusion, climate change adaptation, mental health and psychosocial Support (MHPSS), localization). Furthermore, examine the dynamics between parallel systems (e.g., humanitarian vs. national systems), take into account related qualitative and GCR indicators  of the Results Framework PROSPECTS Phase 2 and assess the extent to which the interventions promoted greater inclusion of target populations into national systems and communities.",
                key, pillar, "scene")
        
        add_sec(f"Evidence of Change in Lives of Forcibly Displaced Persons and Refugees",
                f"Synthesize (200-250 words) the available evidence demonstrating tangible change in the lives of forcibly displaced persons (FDPs) and refugees under {pillar}. Structure the analysis around three ToC intermediate impacts: 1) Self-reliance (e.g., increased income, business ownership, reduced aid dependency), 2) Inclusion (e.g., social cohesion, access to national services, legal status), and 3) Resilience (e.g., ability to cope with shocks, diversified livelihoods). Critically assess and explicitly state the extent to which these changes can be attributed to the PROSPECTS partnership's contribution, acknowledging other possible factors.",
                key, pillar, "data")
        
        add_sec(f"Partnership Opportunities and Challenges",
                f"Identify and list the most significant new opportunities and challenges the PROSPECTS partnership faced in the last year under the {pillar}. (e.g., new funding, strategic alliances, favorable policy windows). In a separate but equally detailed list, outline the most difficult and persistent challenges the partnership has faced or must still tackle (e.g., coordination hurdles, funding gaps, political barriers, operational constraints). Present these as two distinct lists for clarity and within 100-150 words.",
                key, pillar, "all")
        
        add_sec(f"Sustainability and Future Impact of Interventions",
                f"Evaluate the sustainability of the current interventions under {pillar}. Provide a reasoned analysis of the likelihood that these initiatives will be: 1) Continued by existing partners beyond the project cycle, 2) Built upon or adapted by local institutions, 3) Scaled to other regions or contexts, and/or 4) Contribute to future action outside of PROSPECTS (e.g., influencing broader donor strategies, government policies, or NGO programming). Differentiate between high-potential and low-potential interventions. Keep this within 100-150 words.",
                key, pillar, "macp")
        
        add_sec(f"Key Lessons Learned",
                f"Distill within 150-200 words and list the most critical lessons learned over the past year under {pillar}. Categorize them clearly into: 1. Programmatic Lessons: Related to project design, implementation, and M&E. 2.Technical Lessons: Related to specific sectoral expertise (e.g., education, livelihoods, protection). 3. Institutional Lessons: Related to internal partner capacities, processes, and governance. Frame these lessons as actionable insights to be shared with all PROSPECTS partners and the Ministry of Foreign Affairs (MFA).",
                key, pillar)
        
        add_sec(f"Collaboration and New Ways of Working (NWOW)",
                f"Summarize within 100-150 words the key takeaways regarding collaboration among the PROSPECTS partners under {pillar}. Focus specifically on providing concrete examples and insights on the adoption of New Ways of Working (NWOW)—such as joint programming, shared analysis, and overcoming institutional silos. Highlight what worked well, what did not, and what is needed to strengthen collaborative advantage in the future. Take into account the qualitative indicators in Section 5. SYSTEMS CHANGE and NWOW of the Results Framework PROSPECTS Phase 2 (see DAR and RF) to assess progress on institutional capacity strengthening.",
                key, pillar, "all")
        
        add_sec(f"Action Points and Recommendations for the Coming Year",
                f"Based on the previous analysis (successes, challenges, lessons learned), generate a clear, prioritized, and actionable list of recommendations for the partnership to implement in the coming year for {pillar}. Each action point should be specific, assigning a clear owner (e.g., a specific partner, the steering committee) where possible, and be directly linked to the findings presented in the prior sections. Keep this within 100-150 words.",
                key, pillar, "macp")
        
        add_sec(f"Proposed Updates to the Multi-Annual Country Plan (MACP)",
                f"List all specific updates or changes formally proposed for the Multi-Annual Country Plan (MACP) under {pillar}. This should include proposed modifications to strategic objectives, logframe indicators, target populations, geographic focus, budget allocations, or partnership structures. Present each proposed change clearly and concisely, justifying it with a brief reference to the new evidence or learning that motivates it. (e.g., 'To reflect new government priorities,' 'To align with actual implementation capacity,' 'To incorporate a new strategic opportunity') Keep this within 50-100 words.",
                key, pillar, "macp")

    # ---------- Synthesis ----------
    log.info("Generating synthesis sections...")
    add_heading(doc, "Synthesis Overview Session", level=1)
    
    add_sec("Synthesis of Progress Against Theory of Change",
            "Analyse within 350-400 words and synthesize how the collective work under the four PROSPECTS pillars has contributed to the desired outcomes outlined in the program's Theory of Change (ToC). Identify key takeaways that demonstrate the causal pathways between activities and higher-level outcomes. Highlight where synergies between pillars created amplified impact and where gaps in the ToC may have emerged. Present this as a concise summary of strategic learning, not just a list of activities.",
            "all", additional_ctx_key="data")
    
    add_sec("Cross-Cutting Analysis of Policy Progress & Challenges",
            "Generate within 250-300 words a cross-cutting analysis of policy engagement across all pillars. Identify and discuss the 2-3 most significant policy advancements or 'wins' achieved, detailing which pillars were involved. Conversely, identify the 2-3 most persistent or critical policy-related challenges that hinder progress across the partnership (e.g., regulatory barriers, lack of government capacity, political resistance). Frame these takeaways as overarching insights that affect the entire PROSPECTS programme.",
            "all_macp")
    
    add_sec("Key Takeaways on Coordination and New Ways of Working",
            "Based on the last period's operations, distil within 250-300 words the key lessons learned regarding coordination among partners and the practical application of New Ways of Working (NWOW). What specific mechanisms or behaviours significantly improved collaboration and joint outcomes? What major coordination challenges persist? Provide concrete takeaways on the effectiveness of NWOW in breaking down silos and achieving collective impact, rather than parallel outputs.",
            "all")
    
    add_sec("Strategic Gaps and Opportunities for the Opportunity Fund",
            "Identify and list within 250-300 words the most critical unmet needs (gaps) and strategic opportunities that have emerged across the partnership's work, which directly relate to achieving durable solutions. Formulate these as clear, compelling proposals for how the upcoming Opportunity Fund could be strategically deployed to address them. Each proposal should briefly explain the gap/opportunity and suggest a type of intervention (e.g., pilot a new approach, scale a proven one, fund research) to tackle it.",
            "all_data")
    
    add_sec("Agreed Updates to the Multi-Annual Country Plan",
            "List within 50-150 words all formal updates and changes that have been agreed upon for the Multi-Annual Country Plan (MACP).Present each update clearly and concisely, specifying the exact section of the MACP being modified, including proposed modifications to strategic objectives, logframe indicators, target populations, geographic focus, budget allocations, or partnership structures. Present each proposed change clearly and concisely, justifying it with a brief reference to the new evidence or learning that motivates it(e.g., 'To reflect new government priorities,' 'To align with actual implementation capacity,' 'To incorporate a new strategic opportunity').",
            "macp")

    return doc

###############################################################################
# Main (enhanced)
###############################################################################
def main() -> None:
    global COUNTRY, INPUT_DIR, OUTPUT_FILE, LOG_DIR

    if len(sys.argv) != 2:
        sys.exit("Usage: python build_mel_report.py <COUNTRY>")
    
    COUNTRY = sys.argv[1].strip()
    INPUT_DIR   = Path(f"input_{COUNTRY}")
    OUTPUT_FILE = Path(f"PROSPECTS_MEL_Session_Outcome_Document_{COUNTRY}.docx")
    LOG_DIR     = Path(f"logs_{COUNTRY}")
    
    # Create log directory
    LOG_DIR.mkdir(exist_ok=True)
    
    # Setup file handler for this specific run
    run_log_file = LOG_DIR / f"run_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
    file_handler = logging.FileHandler(run_log_file, encoding="utf-8")
    file_handler.setFormatter(logging.Formatter("%(asctime)s - %(name)s - %(levelname)s - %(message)s"))
    log.addHandler(file_handler)
    
    log.info(f"Starting MEL report generation for {COUNTRY}")
    log.info(f"Logs will be saved to: {LOG_DIR}")

    if not shutil.which("ollama"):
        console.print("[red]Ollama not found in PATH – aborting.[/red]")
        log.error("Ollama not found in PATH")
        sys.exit(1)
    
    if not INPUT_DIR.is_dir():
        console.print(f"[red]Input folder '{INPUT_DIR}' missing.[/red]")
        log.error(f"Input folder '{INPUT_DIR}' missing")
        sys.exit(1)

    console.rule(f"[bold cyan]Loading sources for {COUNTRY}[/bold cyan]")
    
    try:
        # Load framework
        framework_path = Path("framework.json")
        log.info(f"Loading framework from: {framework_path}")
        framework = load_json(framework_path)
        
        # Load base documents
        base_docs = {
            "scene": INPUT_DIR / f"transcript_Scene_Setter_{COUNTRY}.docx",
            "macp":  INPUT_DIR / f"MACP_2024_2027_{COUNTRY}.docx", 
            "data":  INPUT_DIR / f"Data Analysis Report_{COUNTRY}.docx",
        }
        
        base = {}
        for key, path in base_docs.items():
            if path.exists():
                base[key] = load_docx(path)
            else:
                log.warning(f"Missing base document: {path}")
                base[key] = f"[Missing document: {path.name}]"
        
        # Load pillar documents
        pillars_that_exist: Dict[str, str] = {}
        for n in range(1, 5):
            path = INPUT_DIR / f"transcript_Pillar_{n}_{COUNTRY}.docx"
            if path.exists():
                pillars_that_exist[f"p{n}"] = load_docx(path)
                log.info(f"Loaded pillar {n}: {path}")
            else:
                log.warning(f"Skipped missing pillar {n}: {path}")

        # Combine sources with enhanced context
        sources = {**base, **pillars_that_exist}
        
        # Create combined contexts for cross-cutting analysis
        all_pillar_content = [sources[k] for k in sorted(pillars_that_exist.keys())]
        
        # Enhanced context combinations
        sources["scene_macp"] = f"{sources['scene']}\n\nMACP CONTEXT:\n{sources['macp'][:3000]}"
        sources["all"] = f"{sources['scene']}\n\nPILLAR CONTENT:\n" + "\n\n".join(all_pillar_content)
        sources["all_macp"] = f"{sources['scene']}\n\nMACP:\n{sources['macp'][:2000]}\n\nPILLARS:\n" + "\n\n".join(all_pillar_content)
        sources["all_data"] = f"{sources['scene']}\n\nDATA ANALYSIS:\n{sources['data'][:2000]}\n\nMACP:\n{sources['macp'][:1000]}\n\nPILLARS:\n" + "\n\n".join(all_pillar_content)
        
        # Log source statistics
        for key, content in sources.items():
            if not key.startswith(('all', 'scene_macp')):  # Skip combined contexts
                word_count = len(content.split())
                log.info(f"Source '{key}': {len(content)} chars, {word_count} words")
        
        loaded_pillar_keys = list(pillars_that_exist.keys())
        console.print(f"[green]Loaded {len(sources)} source contexts for {len(loaded_pillar_keys)} pillars[/green]")
        
    except Exception as e:
        console.print(f"[red]Failed to load sources: {e}[/red]")
        log.error(f"Failed to load sources: {e}", exc_info=True)
        sys.exit(1)

    console.rule("[bold cyan]Building Document[/bold cyan]")
    
    try:
        start_time = time.time()
        doc = build_document(framework, sources, loaded_pillar_keys)
        generation_time = time.time() - start_time
        
        log.info(f"Document generation completed in {generation_time:.2f}s")
        
        # Save document
        doc.save(OUTPUT_FILE)
        console.print(f"[bold green]✅ Document saved: {OUTPUT_FILE}[/bold green]")
        log.info(f"Document saved to: {OUTPUT_FILE}")
        
        # Generate summary report
        summary = {
            "country": COUNTRY,
            "generation_time": generation_time,
            "model_used": MODEL,
            "pillars_processed": loaded_pillar_keys,
            "output_file": str(OUTPUT_FILE),
            "log_directory": str(LOG_DIR),
            "timestamp": datetime.now().isoformat()
        }
        
        summary_file = LOG_DIR / "generation_summary.json"
        with open(summary_file, "w", encoding="utf-8") as f:
            json.dump(summary, f, indent=2, ensure_ascii=False)
        
        console.print(f"[blue]Generation summary saved: {summary_file}[/blue]")
        console.print(f"[yellow]Total generation time: {generation_time:.1f}s[/yellow]")
        
    except Exception as e:
        console.print(f"[red]Document generation failed: {e}[/red]")
        log.error(f"Document generation failed: {e}", exc_info=True)
        sys.exit(1)

if __name__ == "__main__":
    main()