#!/usr/bin/env python3
"""
Build the PROSPECTS MEL Session Outcome Document for a specific country.
Usage:  python build_mel_report.py <COUNTRY>
"""
from __future__ import annotations

import docx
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
    import faiss
    import numpy as np
    from sentence_transformers import SentenceTransformer
    from langchain.text_splitter import RecursiveCharacterTextSplitter
    import pandas as pd
except ModuleNotFoundError as e:
    sys.exit(f"Missing dependency: {e}.  Install with:\n  pip install -r requirements.txt")

###############################################################################
# Constants
###############################################################################
MODEL = "phi3:mini-128k"
# MODEL = "phi3:latest" 

# Meta
#MODEL = "llama3.1:latest"

# Google
# MODEL = "gemma3:4b"

# Mistral
# MODEL = "mistral"

# Deepseek
# MODEL = "deepseek-r1:8b"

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

# Context limits for better grounding
MAX_CONTEXT_LENGTH = 100000  # Increased for better context
MAX_FRAMEWORK_SNIPPET = 5000  # Increased framework context
CONTEXT_OVERLAP = 2000  # Overlap between context chunks
TIMEOUT = 1500 # time out for ollama call

# Set later from CLI
INPUT_DIR:   Path
OUTPUT_FILE: Path
COUNTRY:     str
LOG_DIR:     Path

###############################################################################
# Vector-based Retriever
###############################################################################
class VectorRetriever:
    """Handles embedding, indexing, and retrieving text chunks."""
    def __init__(self, model_name: str = 'all-MiniLM-L6-v2', chunk_size: int = 1000, chunk_overlap: int = 150):
        self.model = SentenceTransformer(model_name)
        self.text_splitter = RecursiveCharacterTextSplitter(
            chunk_size=chunk_size,
            chunk_overlap=chunk_overlap
        )
        self.index = None
        self.chunks = []

    def build_index(self, contexts: Dict[str, str]):
        """Builds a FAISS index from a dictionary of text sources."""
        log.info("Building vector index...")
        
        # First, split all documents into chunks
        for source, text in contexts.items():
            if not text.strip():
                log.warning(f"Source '{source}' is empty, skipping.")
                continue
            
            new_chunks = self.text_splitter.create_documents([text])
            for chunk in new_chunks:
                chunk.metadata['source'] = source
            self.chunks.extend(new_chunks)
        
        if not self.chunks:
            log.error("No text chunks were created. Cannot build index.")
            return

        # Then, embed all chunks
        log.info(f"Embedding {len(self.chunks)} text chunks...")
        embeddings = self.model.encode([chunk.page_content for chunk in self.chunks], show_progress_bar=True)
        
        # Finally, build the FAISS index
        self.index = faiss.IndexFlatL2(embeddings.shape[1])
        self.index.add(np.array(embeddings, dtype=np.float32))
        log.info("Vector index built successfully.")

    def search(self, query: str, k: int = 5) -> List[Dict[str, str]]:
        """Searches the index and returns the top k chunks with their metadata."""
        if self.index is None:
            log.error("Index not built. Cannot perform search.")
            return []
        
        query_embedding = self.model.encode([query])
        distances, indices = self.index.search(np.array(query_embedding, dtype=np.float32), k)
        
        # Return a list of dicts with content and source
        retrieved_chunks = [
            {
                "source": self.chunks[i].metadata.get("source", "unknown"),
                "content": self.chunks[i].page_content,
            }
            for i in indices[0]
        ]
        return retrieved_chunks

def load_excel_sheets(path: Path) -> Dict[str, str]:
    """Loads specific sheets from an Excel file into a text format."""
    sheets_to_load = {
        "policy_matrix": "Tab 3 Policy Matrix",
        "programme_portfolio": "Tab 2 Programme Portfolio",
    }
    
    loaded_content = {}
    
    if not path.exists():
        log.warning(f"Excel file not found at {path}, skipping.")
        return loaded_content

    log.info(f"Loading data from Excel file: {path}")
    for key, sheet_name in sheets_to_load.items():
        try:
            df = pd.read_excel(path, sheet_name=sheet_name, header=None)
            # Convert dataframe to a string representation
            # This is a simple representation; might need refinement based on actual Excel structure
            text_content = df.to_string()
            loaded_content[key] = text_content
            log.info(f"Successfully loaded and converted sheet: {sheet_name}")
        except Exception as e:
            log.warning(f"Could not load sheet '{sheet_name}' from {path}: {e}")
            loaded_content[key] = f"[Content for {key} could not be loaded from Excel]"
            
    return loaded_content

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

Your response format must follow these rules:
- Your entire response must be formatted in Markdown. Use lists, bolding, and italics where appropriate.
- Do NOT repeat the section title in your response. Begin the content directly.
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

###############################################################################
# Enhanced prompt building and logging
###############################################################################
def build_enhanced_prompt(
    title: str,
    instruction: str,
    retrieved_chunks: List[Dict[str, str]],
    framework: dict,
    pillar: Optional[str] = None
) -> str:
    """Build a comprehensive, well-grounded prompt with delineated context."""
    
    # Get relevant framework context
    section_type = "general"
    if "policy" in title.lower() or "progress" in title.lower() or "matrix" in title.lower():
        section_type = "policy"
    elif "macp" in title.lower():
        section_type = "macp"
    
    framework_context = get_relevant_framework_context(framework, pillar, section_type)
    
    # Separate chunks into transcript and grounding documents
    transcript_chunks = []
    grounding_chunks = []
    transcript_keys = ['scene', 'p1', 'p2', 'p3', 'p4'] # keys that identify transcripts
    
    for chunk in retrieved_chunks:
        # Check if any part of the source key is in our list of transcript keys
        is_transcript = any(key in chunk['source'] for key in transcript_keys)
        if is_transcript:
            transcript_chunks.append(f"Source: {chunk['source']}\n{chunk['content']}")
        else:
            grounding_chunks.append(f"Source: {chunk['source']}\n{chunk['content']}")

    # Build the prompt with the new delineated structure
    prompt_parts = [
        SYSTEM_PROMPT,
        "",
        "=== FRAMEWORK CONTEXT ===",
        framework_context,
        "",
        "=== SECTION REQUIREMENTS ===",
        f"Title: {title}",
        f"Instructions: {instruction}",
    ]

    if transcript_chunks:
        prompt_parts.extend([
            "",
            "=== TRANSCRIPT FOR SUMMARY ===",
            "The following text is from the primary session transcript. Use it as the main basis for your summary.",
            "\n\n---\n\n".join(transcript_chunks),
        ])

    if grounding_chunks:
        prompt_parts.extend([
            "",
            "=== SUPPORTING DOCUMENTS FOR GROUNDING ===",
            "The following text is from supporting documents. Use it to provide context, data, and evidence to ground your summary.",
            "\n\n---\n\n".join(grounding_chunks),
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
        "",
        "Generate your response now:"
    ])
    
    return "\n".join(prompt_parts)

def log_generation_details(title: str, prompt: str, response: str, duration: float, word_count: int, word_limit: int, pillar: Optional[str] = None) -> None:
    """Log detailed information about the generation process."""
    log_entry = {
        "timestamp": datetime.now().isoformat(),
        "country": COUNTRY,
        "pillar": pillar,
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
    
    # Sanitize filenames
    def sanitize(name: str) -> str:
        return name.replace(' ', '_').replace('/', '_').replace('&', 'and')

    # Create filename with pillar if available
    base_filename = sanitize(title)
    if pillar:
        base_filename = f"{sanitize(pillar)}_{base_filename}"

    prompt_file = LOG_DIR / f"{base_filename}_prompt.txt"
    response_file = LOG_DIR / f"{base_filename}_response.txt"
    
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

def strip_leading_title(text: str, title: str) -> str:
    """
    Removes the title from the beginning of the text if it's present.
    Handles markdown headings and surrounding whitespace.
    """
    import re
    # Escape special characters in title for regex
    escaped_title = re.escape(title.strip())
    # Pattern to match optional markdown heading (e.g., "## "), whitespace, the title, and more whitespace
    pattern = re.compile(r'^\s*#*\s*' + escaped_title + r'\s*', re.IGNORECASE)
    
    match = pattern.match(text)
    if match:
        # Remove the matched part (the title) from the beginning of the text
        return text[match.end():]
    return text

def generate_section(
    title: str,
    instruction: str,
    retrieved_chunks: List[Dict[str, str]],
    framework: dict,
    pillar: Optional[str] = None
) -> str:
    """Enhanced section generation with comprehensive logging."""
    
    prompt = build_enhanced_prompt(title, instruction, retrieved_chunks, framework, pillar)
    
    start_time = time.time()
    raw_response = ollama_generate(prompt, prompt_name=title)
    duration = time.time() - start_time
    
    # Strip the title from the response in case the LLM repeated it
    cleaned_response = strip_leading_title(raw_response, title)
    
    # Extract word limit from instruction
    limit = next((v for k, v in WORD_LIMITS.items() if k in instruction.lower()), WORD_LIMITS["default"])
    
    # Apply word limit
    final_response = enforce_word_limit(cleaned_response, limit)
    final_word_count = len(final_response.split())
    
    # Log generation details
    log_generation_details(title, prompt, final_response, duration, final_word_count, limit, pillar)
    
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
            run.font.size = Pt(20)
            run.font.bold = True
            heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif level == 1:
            # Main headings
            run.font.size = Pt(16)
            run.font.bold = True
            run.font.color.rgb = RGBColor(0, 51, 102)  # Dark blue
        elif level == 2:
            # Subheadings
            run.font.size = Pt(14)
            run.font.bold = True
            run.font.color.rgb = RGBColor(0, 86, 173)  # Medium blue
        elif level == 3:
            # Minor headings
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
    """
    Create a table of contents in the document.
    Note: This creates a placeholder that Word can update.
    """
    # Add TOC heading
    toc_heading = doc.add_heading("Table of Contents", level=1)
    
    # Add TOC field
    paragraph = doc.add_paragraph()
    run = paragraph.add_run()
    fld_char = OxmlElement('w:fldChar')
    fld_char.set(qn('w:fldCharType'), 'begin')
    
    instr_text = OxmlElement('w:instrText')
    instr_text.set(qn('xml:space'), 'preserve')
    instr_text.text = 'TOC \\o "1-3" \\h \\z \\u'  # TOC for headings 1-3
    
    fld_char2 = OxmlElement('w:fldChar')
    fld_char2.set(qn('w:fldCharType'), 'end')
    
    run._r.append(fld_char)
    run._r.append(instr_text)
    run._r.append(fld_char2)
    
    # Add instruction paragraph
    instruction = doc.add_paragraph()
    instruction.alignment = WD_ALIGN_PARAGRAPH.CENTER
    instruction_run = instruction.add_run(
        "Note: This Table of Contents is a placeholder. To generate it, please right-click on the table in Microsoft Word, select 'Update Field', and then choose 'Update entire table'."
    )
    instruction_run.font.italic = True
    instruction_run.font.size = Pt(10)
    instruction_run.font.color.rgb = RGBColor(128, 128, 128)
    
    # Add page break after TOC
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




def add_hyperlink(paragraph, url, text):
    """
    A function that places a hyperlink within a paragraph object.
    """
    # This gets access to the document's relationship part
    part = paragraph.part
    r_id = part.relate_to(url, docx.opc.constants.RELATIONSHIP_TYPE.HYPERLINK, is_external=True)

    # Create the w:hyperlink tag and add needed values
    hyperlink = docx.oxml.shared.OxmlElement('w:hyperlink')
    hyperlink.set(docx.oxml.shared.qn('r:id'), r_id)

    # Create a w:r element and a w:t element inside it
    new_run = docx.oxml.shared.OxmlElement('w:r')
    rPr = docx.oxml.shared.OxmlElement('w:rPr')

    # Add a hyperlink style to make it look like a link
    hlink_style = docx.oxml.shared.OxmlElement('w:rStyle')
    hlink_style.set(docx.oxml.shared.qn('w:val'), 'Hyperlink')
    rPr.append(hlink_style)

    new_run.append(rPr)
    new_run.text = text
    hyperlink.append(new_run)

    paragraph._p.append(hyperlink)

    return hyperlink

def convert_markdown_to_docx(doc, markdown_text):
    """
    Convert markdown text to docx elements, handling nested lists and basic formatting.
    Headings from markdown are converted to regular paragraphs.
    """
    # Enable the 'extra' extension for features like nested lists.
    html_content = markdown.markdown(markdown_text, extensions=['extra'])
    soup = BeautifulSoup(html_content, 'html.parser')

    def process_element(element, doc, level=0):
        if element.name in ['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6']:
            p = doc.add_paragraph()
            p.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY
            for child in element.children:
                if isinstance(child, str):
                    p.add_run(child)
                elif child.name in ['strong', 'b']:
                    p.add_run(child.get_text()).bold = True
                elif child.name in ['em', 'i']:
                    p.add_run(child.get_text()).italic = True
                elif child.name == 'a':
                    url = child.get('href', '#')
                    text = child.get_text()
                    add_hyperlink(p, url, text)

        elif element.name == 'ul':
            for li in element.find_all('li', recursive=False):
                process_list_item(li, doc, 'List Bullet', level)

        elif element.name == 'ol':
            for li in element.find_all('li', recursive=False):
                process_list_item(li, doc, 'List Number', level)

    def process_list_item(li, doc, style_prefix, level):
        # Extract text from the list item before any nested lists
        item_text = ''.join(c for c in li.children if isinstance(c, str) and c.strip())
        
        if item_text:
            style = f"{style_prefix}"
            if level > 0:
                style = f"{style_prefix} {level + 1}" # e.g., 'List Bullet 2'
            
            # Check if style exists, otherwise fallback
            try:
                p = doc.add_paragraph(style=style)
            except KeyError:
                p = doc.add_paragraph(style=f"{style_prefix}")

            p.add_run(item_text)
            p.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY

        # Recursively process nested lists
        for child_list in li.find_all(['ul', 'ol'], recursive=False):
            process_element(child_list, doc, level + 1)

    # Determine the root element to iterate over; handles cases where no <body> tag is created
    root_elements = soup.body.children if soup.body else soup.children

    for element in root_elements:
        if hasattr(element, 'name') and element.name:
            process_element(element, doc)

###############################################################################
# Enhanced document builder
###############################################################################
def build_document(framework: dict, sources: Dict[str, str], loaded_pillars: List[str], retriever: VectorRetriever) -> Document:
    doc = Document()
    doc.core_properties.title = f"PROSPECTS MEL Session Outcome Document {COUNTRY}"
    doc.core_properties.author = "PROSPECTS MEL Report Generator"
    doc.core_properties.comments = f"Generated on {datetime.now().isoformat()} using enhanced grounding"
    
    # Set up page margins
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)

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
    def add_sec(heading: str, instruction: str, pillar: Optional[str] = None, query_context: Optional[str] = None) -> None:
        add_heading(doc, heading, level=2)
        
        # The query for the retriever should be as specific as possible
        query = f"{heading}: {instruction}"
        if pillar:
            query = f"Pillar: {pillar} | {query}"
        if query_context:
            query = f"{query} | Additional Context: {query_context}"
            
        retrieved_chunks = retriever.search(query, k=5)
        
        content = generate_section(heading, instruction, retrieved_chunks, framework, pillar)
        convert_markdown_to_docx(doc, content)
        #doc.add_paragraph(content)
    
    # Add page numbers to footer
    add_page_numbers(doc)

    # ---------- Introduction ----------
    log.info("Generating introduction sections...")
    add_heading(doc, "Introduction: Scene Setter", level=1)
    
    add_sec("Deliverable per Outcomes",
            "Generate a 250-word summary of what has PROSPECTS delivery against the three Theory of Change (ToC) outcomes: 1) access to and fulfilment of rights, 2) access to basic services, and 3) access to socio-economic opportunities.",
            query_context="scene setter, data analysis")
    
    add_sec("Changes in the context",
            "Generate a 250-word summary of significant political, economic, social, or environmental changes in the country and region. Analyze how these changes have influenced the delivery of each of the three outcomes.",
            query_context="scene setter, MACP")
    
    add_sec("Achievement potential",
            "Generate a 250-word summary of what is still achievable within the country context, considering the changes described. Specify what may no longer be feasible or what has become more achievable than initially planned.",
            query_context="scene setter, all pillars")
    
    add_sec("Progress Review",
            "Referencing the policy matrix milestones, generate a 250-word summary of policy progress. Include an overview of common cross-pillar challenges in the policy environment.",
            query_context="scene setter, MACP, policy matrix")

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
                pillar, query_context="data analysis report")
        
        add_sec(f"Analysis of Impact on Rights, Services, and Opportunities",
                f"Analyse (200-250 words) how the reported results have specifically supported three Theory of Change (ToC) outcomes related to {pillar}. Integrate relevant cross-cutting issues (meaningful youth participation, meaningful refugee/IDP/HC/returnee participation, gender equality, disability inclusion, climate change adaptation, mental health and psychosocial Support (MHPSS), localization). Furthermore, examine the dynamics between parallel systems (e.g., humanitarian vs. national systems), take into account related qualitative and GCR indicators  of the Results Framework PROSPECTS Phase 2 and assess the extent to which the interventions promoted greater inclusion of target populations into national systems and communities.",
                pillar, query_context="scene setter")
        
        add_sec(f"Evidence of Change in Lives of Forcibly Displaced Persons and Refugees",
                f"Synthesize (200-250 words) the available evidence demonstrating tangible change in the lives of forcibly displaced persons (FDPs) and refugees under {pillar}. Structure the analysis around three ToC intermediate impacts: 1) Self-reliance (e.g., increased income, business ownership, reduced aid dependency), 2) Inclusion (e.g., social cohesion, access to national services, legal status), and 3) Resilience (e.g., ability to cope with shocks, diversified livelihoods). Critically assess and explicitly state the extent to which these changes can be attributed to the PROSPECTS partnership's contribution, acknowledging other possible factors.",
                pillar, query_context="data analysis")
        
        add_sec(f"Partnership Opportunities and Challenges",
                f"Identify and list the most significant new opportunities and challenges the PROSPECTS partnership faced in the last year under the {pillar}. (e.g., new funding, strategic alliances, favorable policy windows). In a separate but equally detailed list, outline the most difficult and persistent challenges the partnership has faced or must still tackle (e.g., coordination hurdles, funding gaps, political barriers, operational constraints). Present these as two distinct lists for clarity and within 100-150 words.",
                pillar, query_context="all transcripts")
        
        add_sec(f"Sustainability and Future Impact of Interventions",
                f"Evaluate the sustainability of the current interventions under {pillar}. Provide a reasoned analysis of the likelihood that these initiatives will be: 1) Continued by existing partners beyond the project cycle, 2) Built upon or adapted by local institutions, 3) Scaled to other regions or contexts, and/or 4) Contribute to future action outside of PROSPECTS (e.g., influencing broader donor strategies, government policies, or NGO programming). Differentiate between high-potential and low-potential interventions. Keep this within 100-150 words.",
                pillar, query_context="MACP")
        
        add_sec(f"Key Lessons Learned",
                f"Distill within 150-200 words and list the most critical lessons learned over the past year under {pillar}. Categorize them clearly into: 1. Programmatic Lessons: Related to project design, implementation, and M&E. 2.Technical Lessons: Related to specific sectoral expertise (e.g., education, livelihoods, protection). 3. Institutional Lessons: Related to internal partner capacities, processes, and governance. Frame these lessons as actionable insights to be shared with all PROSPECTS partners and the Ministry of Foreign Affairs (MFA).",
                pillar)
        
        add_sec(f"Collaboration and New Ways of Working (NWOW)",
                f"Based on the previous analysis (successes, challenges, lessons learned), generate a clear, prioritized, and actionable list of recommendations for the partnership to implement in the coming year for {pillar}. Each action point should be specific, assigning a clear owner (e.g., a specific partner, the steering committee) where possible, and be directly linked to the findings presented in the prior sections. Keep this within 100-150 words.",
                pillar, query_context="all transcripts")
        
        add_sec(f"Action Points and Recommendations for the Coming Year",
                f"Based on the previous analysis (successes, challenges, lessons learned), generate a clear, prioritized, and actionable list of recommendations for the partnership to implement in the coming year for {pillar}. Each action point should be specific, assigning a clear owner (e.g., a specific partner, the steering committee) where possible, and be directly linked to the findings presented in the prior sections. Keep this within 100-150 words.",
                pillar, query_context="MACP")
        
        add_sec(f"Proposed Updates to the Multi-Annual Country Plan (MACP)",
                 f"List all specific updates or changes formally proposed for the Multi-Annual Country Plan (MACP) under {pillar}. This should include proposed modifications to strategic objectives, logframe indicators, target populations, geographic focus, budget allocations, or partnership structures. Present each proposed change clearly and concisely, justifying it with a brief reference to the new evidence or learning that motivates it. (e.g., 'To reflect new government priorities,' 'To align with actual implementation capacity,' 'To incorporate a new strategic opportunity') Keep this within 50-100 words.",
                pillar, query_context="MACP")

    # ---------- Synthesis ----------
    log.info("Generating synthesis sections...")
    add_heading(doc, "Synthesis Overview Session", level=1)
    
    add_sec("Synthesis of Progress Against Theory of Change",
            "Analyse within 350-400 words and synthesize how the collective work under the four PROSPECTS pillars has contributed to the desired outcomes outlined in the program's Theory of Change (ToC). Identify key takeaways that demonstrate the causal pathways between activities and higher-level outcomes. Highlight where synergies between pillars created amplified impact and where gaps in the ToC may have emerged. Present this as a concise summary of strategic learning, not just a list of activities.",
            query_context="all pillars, data analysis")
    
    add_sec("Cross-Cutting Analysis of Policy Progress & Challenges",
            "Generate within 250-300 words a cross-cutting analysis of policy engagement across all pillars. Identify and discuss the 2-3 most significant policy advancements or 'wins' achieved, detailing which pillars were involved. Conversely, identify the 2-3 most persistent or critical policy-related challenges that hinder progress across the partnership (e.g., regulatory barriers, lack of government capacity, political resistance). Frame these takeaways as overarching insights that affect the entire PROSPECTS programme.",
            query_context="all pillars, MACP, policy matrix")
    
    add_sec("Key Takeaways on Coordination and New Ways of Working",
            "Based on the last period's operations, distil within 250-300 words the key lessons learned regarding coordination among partners and the practical application of New Ways of Working (NWOW). What specific mechanisms or behaviours significantly improved collaboration and joint outcomes? What major coordination challenges persist? Provide concrete takeaways on the effectiveness of NWOW in breaking down silos and achieving collective impact, rather than parallel outputs.",
            query_context="all pillars")
    
    add_sec("Strategic Gaps and Opportunities for the Opportunity Fund",
            "Identify and list within 250-300 words the most critical unmet needs (gaps) and strategic opportunities that have emerged across the partnership's work, which directly relate to achieving durable solutions. Formulate these as clear, compelling proposals for how the upcoming Opportunity Fund could be strategically deployed to address them. Each proposal should briefly explain the gap/opportunity and suggest a type of intervention (e.g., pilot a new approach, scale a proven one, fund research) to tackle it.",
            query_context="all pillars, data analysis")
    
    add_sec("Agreed Updates to the Multi-Annual Country Plan",
           "List within 50-150 words all formal updates and changes that have been agreed upon for the Multi-Annual Country Plan (MACP).Present each update clearly and concisely, specifying the exact section of the MACP being modified, including proposed modifications to strategic objectives, logframe indicators, target populations, geographic focus, budget allocations, or partnership structures. Present each proposed change clearly and concisely, justifying it with a brief reference to the new evidence or learning that motivates it(e.g., 'To reflect new government priorities,' 'To align with actual implementation capacity,' 'To incorporate a new strategic opportunity').",
            query_context="MACP")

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
        
        # Load Excel data
        excel_path = INPUT_DIR / f"Budget_Portfolio_PolicyMatrix_Risk_{COUNTRY}.xlsx"
        excel_content = load_excel_sheets(excel_path)
        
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
        sources = {**base, **pillars_that_exist, **excel_content}
        
        # Initialize and build the vector retriever
        retriever = VectorRetriever()
        retriever.build_index(sources)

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
        doc = build_document(framework, sources, loaded_pillar_keys, retriever)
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