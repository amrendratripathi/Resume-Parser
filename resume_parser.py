import os
import json
from pathlib import Path
import google.generativeai as genai
from docx import Document

# Configure Gemini API
API_KEY = "AIzaSyBYdISPy_tVSSAwDhLFjbjDQYoXw8p3rrg"
genai.configure(api_key=API_KEY)

# Directory paths
RESUMES_DIR = Path(__file__).parent / "Resumes"
OUTPUT_DIR = Path(__file__).parent / "Parsed_Resumes"

# Create output directory if it doesn't exist
OUTPUT_DIR.mkdir(exist_ok=True)

def extract_text_from_docx(docx_path):
    """Extract text from a DOCX file."""
    try:
        doc = Document(docx_path)
        text = []
        for para in doc.paragraphs:
            if para.text.strip():
                text.append(para.text)
        return "\n".join(text)
    except Exception as e:
        print(f"Error reading {docx_path}: {e}")
        return None

def parse_resume_with_gemini(resume_text):
    """Use Gemini API to extract structured information from resume text."""
    try:
        model = genai.GenerativeModel('gemini-2.5-flash')
        
        # More concise prompt for faster processing
        prompt = f"""Extract resume data and return ONLY valid JSON (no markdown):
{{
  "full_name": null,
  "email": null,
  "phone": null,
  "location": null,
  "skills": [],
  "experiences": [],
  "education": [],
  "certifications": [],
  "total_experience_years": null
}}

Resume text:
{resume_text[:3000]}"""
        
        response = model.generate_content(prompt)
        
        # Try to parse the response as JSON
        try:
            response_text = response.text.strip()
            if response_text.startswith("```"):
                response_text = response_text.replace("```json", "").replace("```", "").strip()
            
            parsed_data = json.loads(response_text)
            return parsed_data
        except json.JSONDecodeError:
            return {"error": "Failed to parse", "raw_data": response_text[:500]}
    
    except Exception as e:
        return {"error": str(e)}

def process_resumes():
    """Process all DOCX files in the Resumes folder."""
    if not RESUMES_DIR.exists():
        print(f"Error: Resumes folder not found at {RESUMES_DIR}")
        return
    
    docx_files = list(RESUMES_DIR.glob("*.docx"))
    total_files = len(docx_files)
    
    print(f"Found {total_files} resume files to process...")
    
    processed = 0
    failed = 0
    skipped = 0
    
    for idx, docx_file in enumerate(docx_files, 1):
        output_filename = docx_file.stem + ".json"
        output_path = OUTPUT_DIR / output_filename
        
        # Skip if already processed
        if output_path.exists():
            skipped += 1
            print(f"[{idx}/{total_files}] SKIP: {docx_file.name} (already processed)")
            continue
        
        print(f"[{idx}/{total_files}] Processing: {docx_file.name}", end=" ")
        
        # Extract text from DOCX
        resume_text = extract_text_from_docx(docx_file)
        if not resume_text:
            print("✗ Failed to extract text")
            failed += 1
            continue
        
        try:
            # Parse with Gemini
            parsed_data = parse_resume_with_gemini(resume_text)
            
            # Save to JSON
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(parsed_data, f, indent=2, ensure_ascii=False)
            print("✓")
            processed += 1
        except Exception as e:
            print(f"✗ Error: {str(e)[:50]}")
            failed += 1
    
    print(f"\n{'='*60}")
    print(f"Processing complete!")
    print(f"Successfully processed: {processed} new files")
    print(f"Already processed: {skipped} files")
    print(f"Failed: {failed} files")
    print(f"Output folder: {OUTPUT_DIR}")

if __name__ == "__main__":
    process_resumes()
