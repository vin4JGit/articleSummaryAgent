# ====================================================================
# SIMPLE AI RESEARCH SUMMARIZER
# ====================================================================
# This script has 3 main nodes:
# 1. PDF Reading Node - Extracts text from PDFs
# 2. Summary Generation Node - Uses ChatGPT to create summaries
# 3. Document Writing Node - Writes formatted summaries to Word doc
# ====================================================================

import os
import json
from datetime import datetime
from dotenv import load_dotenv
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import re

# Load environment variables
load_dotenv()

# Import AI and PDF libraries
from langchain_community.document_loaders import PyMuPDFLoader
from langchain_openai import ChatOpenAI
from langchain.prompts import ChatPromptTemplate
from langchain.output_parsers import PydanticOutputParser
from pydantic import BaseModel, Field


# ====================================================================
# CONFIGURATION
# ====================================================================

# Folder containing PDF files
PDF_FOLDER = "./new_papers"

# Output Word document
OUTPUT_DOC = "summaries_new_papers.docx"

# ChatGPT API Key
CHATGPT_API_KEY = os.getenv("CHATGPT_API_KEY")


# ====================================================================
# DATA STRUCTURE - Defines what we expect from ChatGPT
# ====================================================================

class PaperSummary(BaseModel):
    """Structure for the summary output"""
    title: str = Field(description="Paper title")
    introduction: str = Field(description="Introduction and Problem Statement section")
    methodology: str = Field(description="Methodology section with numbered points")
    key_findings: str = Field(description="Key Findings and Results section")
    central_argument: str = Field(description="Author's Central Argument section")
    insights: str = Field(description="Insights for Literature Review section")


# ====================================================================
# NODE 1: PDF READING
# ====================================================================

def read_pdf(pdf_path):
    """
    Reads a PDF file and extracts all text content.
    
    Args:
        pdf_path: Path to the PDF file
        
    Returns:
        String containing all text from the PDF
    """
    print(f"  [Node 1] Reading PDF: {os.path.basename(pdf_path)}")
    
    # Use PyMuPDF loader to extract text
    loader = PyMuPDFLoader(pdf_path)
    pages = loader.load()
    
    # Combine all pages into one text string
    full_text = " ".join([page.page_content for page in pages])
    
    # Truncate to safe length (ChatGPT has 128K token context)
    # ~4 chars = 1 token, so 200K chars = ~50K tokens (safe margin)
    truncated_text = full_text[:200000]
    
    print(f"  [Node 1] Extracted {len(full_text)} characters ({len(pages)} pages)")
    
    return truncated_text


# ====================================================================
# NODE 2: SUMMARY GENERATION
# ====================================================================

def generate_summary(paper_text, paper_number):
    """
    Uses ChatGPT to generate a structured summary of the research paper.
    
    Args:
        paper_text: Full text extracted from PDF
        paper_number: Sequential number for this paper
        
    Returns:
        PaperSummary object with all sections filled
    """
    print(f"  [Node 2] Generating summary with ChatGPT...")
    
    # Initialize ChatGPT
    llm = ChatOpenAI(
        model="gpt-4o-mini",
        api_key=CHATGPT_API_KEY,
        temperature=0.3,  # Lower = more consistent, Higher = more creative
        max_tokens=8192   # Maximum output length
    )
    
    # Set up output parser
    parser = PydanticOutputParser(pydantic_object=PaperSummary)
    
    # Load prompt template
    prompt_file = "prompt.txt"
    if os.path.exists("prompt_simple.txt"):
        prompt_file = "prompt_simple.txt"
    
    with open(prompt_file, "r", encoding="utf-8") as f:
        prompt_template = f.read()
    
    # Create prompt chain
    prompt = ChatPromptTemplate.from_template(prompt_template)
    chain = prompt | llm | parser
    
    # Generate summary - pass paper_number to be used in title
    result = chain.invoke({
        "text": paper_text,
        "format_instructions": parser.get_format_instructions()
    })
    
    print(f"  [Node 2] Summary generated successfully")
    
    return result


# ====================================================================
# HELPER FUNCTION - Convert Markdown Bold to Word Bold
# ====================================================================

def add_text_with_bold(paragraph, text):
    """
    Converts markdown bold (**text**) to actual Word bold formatting.
    Handles line breaks properly so numbered points appear on separate lines.
    
    Example:
        "This is **bold text** and regular text"
        becomes: "This is " + BOLD("bold text") + " and regular text"
    
    Args:
        paragraph: Word paragraph object
        text: Text string that may contain **bold** markers and line breaks
    """
    # Split text by **bold** markers
    # Pattern matches: **anything**
    parts = re.split(r'\*\*(.*?)\*\*', text)
    
    for i, part in enumerate(parts):
        if not part:  # Skip empty parts
            continue
        
        # Handle line breaks within each part
        # Split by \n but keep track of them
        lines = part.split('\n')
        
        for j, line in enumerate(lines):
            if not line and j == 0:  # Skip leading empty line
                continue
                
            run = paragraph.add_run(line)
            run.font.size = Pt(12)
            run.font.name = 'Calibri'
            
            # Odd indices are the bold parts (because split includes captured groups)
            if i % 2 == 1:
                run.bold = True
            
            # Add line break after each line except the last one
            if j < len(lines) - 1:
                paragraph.add_run('\n').font.size = Pt(12)


# ====================================================================
# NODE 3: DOCUMENT WRITING
# ====================================================================

def add_formatted_summary_to_doc(doc, summary, paper_number):
    """
    Adds a formatted summary to the Word document.
    Formatting:
    - Title: 16pt, Bold
    - Subtitles: 14pt, Bold  
    - Body text: 12pt, Regular
    
    Args:
        doc: Document object
        summary: PaperSummary object with content
        paper_number: Sequential number for this paper
    """
    print(f"  [Node 3] Writing formatted content to Word document...")
    
    # Add Title (16pt, Bold)
    title_para = doc.add_paragraph()
    title_run = title_para.add_run(f"{paper_number}. {summary.title}")
    title_run.bold = True
    title_run.font.size = Pt(16)
    title_run.font.name = 'Calibri'
    
    # Add spacing after title
    doc.add_paragraph()
    
    # Add Introduction Section
    # Subtitle (14pt, Bold)
    intro_subtitle = doc.add_paragraph()
    intro_subtitle_run = intro_subtitle.add_run("Introduction and Problem Statement")
    intro_subtitle_run.bold = True
    intro_subtitle_run.font.size = Pt(14)
    intro_subtitle_run.font.name = 'Calibri'
    
    # Body text (12pt, Regular) - with markdown bold support
    intro_text = doc.add_paragraph()
    add_text_with_bold(intro_text, summary.introduction)
    
    doc.add_paragraph()  # Spacing
    
    # Add Methodology Section
    # Subtitle (14pt, Bold)
    method_subtitle = doc.add_paragraph()
    method_subtitle_run = method_subtitle.add_run("Methodology")
    method_subtitle_run.bold = True
    method_subtitle_run.font.size = Pt(14)
    method_subtitle_run.font.name = 'Calibri'
    
    # Methodology body (12pt, Regular) - with markdown bold support
    method_text = doc.add_paragraph()
    add_text_with_bold(method_text, summary.methodology)
    
    doc.add_paragraph()  # Spacing
    
    # Add Key Findings Section
    findings_subtitle = doc.add_paragraph()
    findings_subtitle_run = findings_subtitle.add_run("Key Findings and Results")
    findings_subtitle_run.bold = True
    findings_subtitle_run.font.size = Pt(14)
    findings_subtitle_run.font.name = 'Calibri'
    
    findings_text = doc.add_paragraph()
    add_text_with_bold(findings_text, summary.key_findings)
    
    doc.add_paragraph()  # Spacing
    
    # Add Central Argument Section
    argument_subtitle = doc.add_paragraph()
    argument_subtitle_run = argument_subtitle.add_run("Author's Central Argument")
    argument_subtitle_run.bold = True
    argument_subtitle_run.font.size = Pt(14)
    argument_subtitle_run.font.name = 'Calibri'
    
    argument_text = doc.add_paragraph()
    add_text_with_bold(argument_text, summary.central_argument)
    
    doc.add_paragraph()  # Spacing
    
    # Add Insights Section
    insights_subtitle = doc.add_paragraph()
    insights_subtitle_run = insights_subtitle.add_run("Insights for Your Literature Review")
    insights_subtitle_run.bold = True
    insights_subtitle_run.font.size = Pt(14)
    insights_subtitle_run.font.name = 'Calibri'
    
    insights_text = doc.add_paragraph()
    add_text_with_bold(insights_text, summary.insights)
    
    # Add separator line
    doc.add_paragraph()
    separator = doc.add_paragraph()
    separator_run = separator.add_run("=" * 80)
    separator_run.font.size = Pt(10)
    doc.add_paragraph()
    
    print(f"  [Node 3] Formatting complete")


# ====================================================================
# MAIN PROCESSING FUNCTION
# ====================================================================

def process_all_pdfs():
    """
    Main function that orchestrates the entire process:
    1. Finds all PDF files
    2. For each PDF:
       - Read content (Node 1)
       - Generate summary (Node 2)
       - Write to document (Node 3)
    3. Saves final document
    """
    
    print("\n" + "="*80)
    print("STARTING AI RESEARCH SUMMARIZER")
    print("="*80 + "\n")
    
    # Check if PDF folder exists
    if not os.path.exists(PDF_FOLDER):
        print(f"[ERROR] Folder not found: {PDF_FOLDER}")
        return
    
    # Check API key
    if not CHATGPT_API_KEY:
        print("[ERROR] CHATGPT_API_KEY not found in .env file!")
        return
    
    # Create new Word document
    doc = Document()
    
    # Get all PDF files and sort them by filename (now has index numbers)
    pdf_files = sorted([f for f in os.listdir(PDF_FOLDER) if f.lower().endswith('.pdf')])
    print(f"[INFO] Found {len(pdf_files)} PDF files to process\n")
    
    # Processing log
    log = []
    
    # Process each PDF
    for paper_number, filename in enumerate(pdf_files, start=1):
        pdf_path = os.path.join(PDF_FOLDER, filename)
        
        print(f"\n[{paper_number}/{len(pdf_files)}] Processing: {filename}")
        print("-" * 80)
        
        try:
            # NODE 1: Read PDF
            paper_text = read_pdf(pdf_path)
            
            # NODE 2: Generate Summary
            summary = generate_summary(paper_text, paper_number)
            
            # NODE 3: Write to Document
            add_formatted_summary_to_doc(doc, summary, paper_number)
            
            # Log success
            log_entry = {
                "number": paper_number,
                "file": filename,
                "status": "SUCCESS",
                "timestamp": datetime.now().isoformat()
            }
            print(f"\n[SUCCESS] Paper {paper_number} completed!\n")
            
        except Exception as e:
            # Log failure
            log_entry = {
                "number": paper_number,
                "file": filename,
                "status": "FAILED",
                "error": str(e),
                "timestamp": datetime.now().isoformat()
            }
            print(f"\n[ERROR] Failed: {e}\n")
        
        log.append(log_entry)
    
    # Save Word document
    print("\n" + "="*80)
    print("SAVING DOCUMENT...")
    doc.save(OUTPUT_DOC)
    print(f"[SUCCESS] Document saved: {OUTPUT_DOC}")
    
    # Save log file
    with open("processing_log.json", "w", encoding="utf-8") as f:
        json.dump(log, f, indent=2)
    print(f"[SUCCESS] Log saved: processing_log.json")
    
    # Summary
    success_count = sum(1 for entry in log if entry['status'] == 'SUCCESS')
    print("\n" + "="*80)
    print(f"PROCESSING COMPLETE: {success_count}/{len(pdf_files)} papers successful")
    print("="*80 + "\n")


# ====================================================================
# RUN THE SCRIPT
# ====================================================================

if __name__ == "__main__":
    process_all_pdfs()

