
# PROSPECTS MEL Session Outcome Document Generator



## Overview

The `generate_report.py` & `generate_report2.py` Python scripts use Workshop sessions transcripts to automatically generates comprehensive Monitoring, Evaluation, and Learning (MEL) Session Outcome Documents for the PROSPECTS humanitarian-development partnership program. 

The scripts use offline AI-powered open source text generation (via Ollama) to analyze input documents in a confidential way and create structured, country-specific reports based on the PROSPECTS framework.

## What is PROSPECTS?

PROSPECTS is an innovative humanitarian-development partnership organised at country level that addresses the challenges of forced displacement by:
- Supporting **self-reliance** of displaced people and host communities
- Promoting **inclusion** in national systems (education, protection, social services, labor markets)
- Building **resilience** to withstand and recover from shocks

## Features

- **OfflineAI-Enhanced Content Generation**: Uses Ollama with the phi3:mini-128kmodel for intelligent text generation without sending data to an online API
- **Context-Aware Analysis**: Extracts relevant content based on keywords and section requirements
- **Framework Grounding**: All outputs are grounded in the PROSPECTS Theory of Change and framework
- **Comprehensive Logging**: Detailed logging of generation process, timing, and outputs
- **Word Limit Enforcement**: Automatic adherence to specified word limits with intelligent truncation
- **Professional Document Output**: Generates properly formatted Word documents with headings and structure

## Prerequisites

### Software Requirements
- **Python 3.8+**
- **Ollama** (AI model runner) - must be installed and available in PATH
- **phi3:mini-128kmodel** - must be available in Ollama

### Python Dependencies
Install required packages:
```bash
uv venv
uv pip install -r requirements.txt
```

## Installation & Setup

1. **Install Ollama**: Follow instructions at [ollama.ai](https://ollama.ai)

2. **Download phi3:mini-128kmodel**:
```bash
ollama pull phi3:mini-128k
```

3. **Clone/Download this script** and place it in your working directory

4. **Prepare the framework file**: Ensure that the file describing the PROSPECT logical framework: `framework.json` exists in the same directory as the script. It is built from the conversion of an excel file (`prospect_indicators.xlsx`) using a dedicated script `convert_framework.py`. The orginal excel file shall include the following column:  
 `'pillar', 'pillar_desc', 'outcome_type', 'outcome_code', 'outcome', 'indicator', 'indicator_type', 'disaggregation', 'data_collection', 'partner', 'definition'`

Run that script with 
```bash
uv run python3 convert_framework.py
```


## Input Structure

For each country, create an input folder named `input_<COUNTRY>` containing:

### Required Files:
- `transcript_Scene_Setter_<COUNTRY>.docx` - Context setting document
- `MACP_2024_2027_<COUNTRY>.docx` - Multi-Annual Country Plan
- `Data Analysis Report_<COUNTRY>.docx` - Data analysis report
- `Budget_Portfolio_PolicyMatrix_Risk_{COUNTRY}.xlsx` - List of Project Portfolio and policy Matric

### Optional Pillar Files:
- `transcript_Pillar_1_<COUNTRY>.docx` - Education and Learning pillar
- `transcript_Pillar_2_<COUNTRY>.docx` - Economic Inclusion pillar
- `transcript_Pillar_3_<COUNTRY>.docx` - Protection & Social Protection pillar
- `transcript_Pillar_4_<COUNTRY>.docx` - Critical Infrastructure pillar

### Example Directory Structure:
```
project_folder/
├── generate_report.py
├── convert_framework.py
├── prospect_indicators.xlsx
├── framework.json
├── input_Jordan/
│   ├── transcript_Scene_Setter_Jordan.docx
│   ├── MACP_2024_2027_Jordan.docx
│   ├── Budget_Portfolio_PolicyMatrix_Risk_Jordan.xlsx
│   └── Data Analysis Report_Jordan.docx
└── input_Lebanon/
    ├── transcript_Scene_Setter_Lebanon.docx
    ├── MACP_2024_2027_Lebanon.docx
    ├── Data Analysis Report_Lebanon.docx
│   ├── Budget_Portfolio_PolicyMatrix_Risk_Lebanon.xlsx
    ├── transcript_Pillar_1_Lebanon.docx
    ├── transcript_Pillar_2_Lebanon.docx
    └── transcript_Pillar_4_Jordan.docx
```

## Usage

Run the script with the country name as an argument:

```bash
uv run python3  generate_report2.py <COUNTRY>
```

### Examples:
```bash
uv run python3  generate_report2.py Lebanon
uv run python3  generate_report2.py Jordan
```

## Output

The script generates:

### Main Output:
- `PROSPECTS_MEL_Session_Outcome_Document_<COUNTRY>.docx` - The final MEL report

### Logging Directory (`logs_<COUNTRY>/`):
- `<COUNTRY>_generation_log.jsonl` - Detailed generation statistics
- `generation_summary.json` - Summary of the generation process
- `run_<timestamp>.log` - Complete execution log
- Individual prompt and response files for each section

## Document Structure

The generated document includes:

### Introduction Sections:
- **Deliverable per Outcomes** - Progress against Theory of Change outcomes
- **Changes in Context** - Political, economic, social, environmental changes
- **Achievement Potential** - What remains achievable given context changes
- **Progress Review** - Policy matrix milestone progress

### Pillar-Specific Sections (for each available pillar):
- Progress and Impact Overview
- Analysis of Impact on Rights, Services, and Opportunities
- Evidence of Change in Lives of Forcibly Displaced Persons
- Partnership Opportunities and Challenges
- Sustainability and Future Impact
- Key Lessons Learned
- Collaboration and New Ways of Working
- Action Points and Recommendations
- Proposed MACP Updates

### Synthesis Sections:
- Synthesis of Progress Against Theory of Change
- Cross-Cutting Policy Analysis
- Key Takeaways on Coordination
- Strategic Gaps and Opportunities
- Agreed MACP Updates

## Configuration

### Key Constants (modify in script if needed):
- `MODEL` - Ollama model to use - see https://ollama.com/library/
- `MAX_CONTEXT_LENGTH` - Maximum context for AI generation - 
- `WORD_LIMITS` - Word limits for different section types
- `SYSTEM_PROMPT` - Base prompt defining PROSPECTS context

## Advanced Features

### Context-Aware Content Extraction
The script intelligently extracts relevant content based on:
- Section-specific keywords
- Pillar-related terminology
- PROSPECTS framework concepts
- Relevance scoring of content segments

### Enhanced Prompt Building
Each section gets a customized prompt including:
- PROSPECTS framework context
- Section-specific requirements
- Relevant extracted content
- Country-specific instructions

### Intelligent Word Limit Enforcement
- Tries to break at sentence boundaries
- Falls back to clause boundaries
- Hard truncation only as last resort
- Maintains readability and completeness


## Compare version

Another script is offered to analyse the differences between multiple versions of the document

```bash
uv run python3 document_comparator.py <path_to_doc1.docx> <path_to_doc2.docx>
## Example
uv run python3 document_comparator.py "Lebanon_MEL Session Outcome Document_2024.doc
x" "PROSPECTS_MEL_Session_Outcome_Document_Lebanon.docx"
```


## Troubleshooting

### Common Issues:

1. **"Ollama not found in PATH"**
   - Ensure Ollama is properly installed and accessible from command line
   - Try running `ollama --version` to verify

2. **"Missing dependency" errors**
   - Install required packages: `uv pip install -r requirements.txt`

3. **"Input folder missing"**
   - Ensure the `input_<COUNTRY>` folder exists
   - Check that folder name matches the command line argument exactly

4. **Timeout errors**
   - Large documents may take time to process
   - Default timeout is 180 seconds per section
   - Check Ollama is responding: `ollama run phi3:mini-128k"test"`

5. **Model not found**
   - Download the phi3:mini-128kmodel: `ollama pull phi3:mini-128k`
   - Verify available models: `ollama list`

### Performance Tips:
- Ensure sufficient system resources (RAM/CPU) for Ollama

```bash
# identyfy process and kill
nvidia-smi
kill <PID>
``` 

- Close other resource-intensive applications during generation
- Consider using a more powerful model if available

## Logging and Debugging

The script provides extensive logging for troubleshooting:
- Real-time console output with progress indicators
- Detailed generation logs with timing and word counts
- Full prompt and response files for each section
- Error logs with stack traces

Check the `logs_<COUNTRY>/` directory for detailed information about any issues.

## Customization

### Adding New Sections:
1. Add section to `build_document()` function using `add_sec()`
2. Define appropriate keywords in `get_section_keywords()`
3. Update word limits in `WORD_LIMITS` if needed

### Modifying Prompts:
- Edit `SYSTEM_PROMPT` for overall context changes
- Modify `build_enhanced_prompt()` for prompt structure changes
- Adjust `get_relevant_framework_context()` for framework integration

### Changing Models:
- Update `MODEL` constant
- Ensure the model is available in Ollama
- Test with smaller documents first

## Support

For issues with this script:
1. Check the troubleshooting section above
2. Review log files in the `logs_<COUNTRY>/` directory
3. Ensure all input files are properly formatted Word documents
4. Verify Ollama and phi3:mini-128kmodel are working independently

For PROSPECTS program questions, consult the official program documentation and stakeholders.

