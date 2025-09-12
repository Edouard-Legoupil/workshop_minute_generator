import ollama
import docx
import json
import os
import sys
from typing import Dict, Any

def read_docx(filepath: str) -> str:
    """
    Reads a Word document (.docx) and extracts its text content.

    Args:
        filepath: The path to the Word document.

    Returns:
        A string containing the concatenated text from all paragraphs.
    """
    if not os.path.exists(filepath):
        raise FileNotFoundError(f"The file '{filepath}' was not found.")

    doc = docx.Document(filepath)
    full_text = []
    for para in doc.paragraphs:
        full_text.append(para.text)
    return "\n".join(full_text)

def compare_documents_ollama(doc_a_text: str, doc_b_text: str) -> Dict[str, Any]:
    """
    Compares two text documents using a local Ollama language model.
    It returns a structured analysis including a similarity score and key differences.

    Args:
        doc_a_text: The text content of the first document.
        doc_b_text: The text content of the second document.

    Returns:
        A dictionary containing the comparison results.
    """
    prompt = f"""
    You are a document analysis assistant. Your task is to compare two versions of a text document.
    Analyze the following two documents and provide a detailed comparison.

    Document A (Original Version):
    ---
    {doc_a_text}
    ---

    Document B (New Version):
    ---
    {doc_b_text}
    ---

    Based on your analysis, provide a JSON response with the following metrics:
    1.  A "similarity_score" (integer, 0-100) representing how similar the two documents are.
    2.  A "key_differences" (list of strings) summarizing the most important changes, additions, or deletions.
    3.  A "thematic_shift" (string) describing if there's a noticeable change in the core topic or tone.

    Your response MUST be a valid JSON object.
    """

    try:
        # Use a small, fast model for a quick response.
        # Ensure the model is downloaded and Ollama is running.
        response = ollama.chat(
            model="llama3.1:latest", # Or another suitable model 
            messages=[{'role': 'user', 'content': prompt}],
            options={'temperature': 0.1} # Lower temperature for factual, less creative output
        )
        content = response['message']['content']
        
        # Some models may prepend "```json" and "```"
        if content.strip().startswith('```json'):
            content = content.strip()[7:-3].strip()

        return json.loads(content)
        
    except json.JSONDecodeError as e:
        print(f"Error decoding JSON from Ollama response: {e}")
        print("Raw LLM response content:", content)
        return {"error": "JSON Decode Error", "raw_response": content}
    except Exception as e:
        print(f"An error occurred: {e}")
        return {"error": str(e)}

if __name__ == '__main__':
    # --- Configuration ---
    # NOTE: You MUST have Ollama running locally.
    # NOTE: You MUST have the 'phi3:mini-128k' model downloaded (e.g., run `ollama pull phi3:mini-128k`).

    # Check for command-line arguments
    if len(sys.argv) != 3:
        print("Usage: uv run python3 document_comparator.py <path_to_doc1.docx> <path_to_doc2.docx>")
        sys.exit(1)

    # Assign arguments to file paths
    file_path_a = sys.argv[1]
    file_path_b = sys.argv[2]

    try:
        print("Reading Document A...")
        text_a = read_docx(file_path_a)
        print(f"{text_a}")

        print("Reading Document B...")
        text_b = read_docx(file_path_b)
        print(f"{text_b}")

        print("Sending documents to Ollama for analysis...")
        analysis_result = compare_documents_ollama(text_a, text_b)
        
        print("\n--- Document Comparison Report ---")
        if 'error' in analysis_result:
            print(f"Analysis failed: {analysis_result['error']}")
            print("Please check your Ollama server and model configuration.")
        else:
            print(f"{analysis_result}")
            # print(f"Similarity Score: {analysis_result.get('similarity_score', 'N/A')}/100")
            # print("\nKey Differences:")
            # for diff in analysis_result.get('key_differences', []):
            #     print(f"- {diff}")
            
            # print("\nThematic Shift:")
            # print(analysis_result.get('thematic_shift', 'N/A'))

    except FileNotFoundError as e:
        print(e)
    except Exception as e:
        print(f"An unexpected error occurred: {e}")
