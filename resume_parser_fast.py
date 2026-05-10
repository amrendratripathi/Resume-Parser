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

def parse_resume_with_gemini(resume_text, timeout=30):
    """Use Gemini API to extract structured information from resume text."""
    try:
        model = genai.GenerativeModel('gemini-2.5-flash')
        
        # More concise prompt for faster processing
        prompt = f"""Extract resume data and return ONLY valid JSON:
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

Resume:
{resume_text[:3000]}"""
        
        response = model.generate_content(prompt, request_options={"timeout": timeout})
        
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

def process_sample_resumes(limit=5):
    """Process a sample of resumes for testing."""
    if not RESUMES_DIR.exists():
        print(f"Error: Resumes folder not found at {RESUMES_DIR}")
        return
    
    docx_files = sorted(list(RESUMES_DIR.glob("*.docx")))[:limit]
    total_files = len(docx_files)
    
    print(f"Processing {total_files} sample resume(s)...\n")
    
    processed = 0
    failed = 0
    
    for idx, docx_file in enumerate(docx_files, 1):
        print(f"[{idx}/{total_files}] Processing: {docx_file.name}", end=" ")
        
        # Extract text from DOCX
        resume_text = extract_text_from_docx(docx_file)
        if not resume_text:
            print("✗")
            failed += 1
            continue
        
        try:
            # Parse with Gemini
            parsed_data = parse_resume_with_gemini(resume_text)
            
            # Save to JSON
            output_filename = docx_file.stem + ".json"
            output_path = OUTPUT_DIR / output_filename
            
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(parsed_data, f, indent=2, ensure_ascii=False)
            print("✓")
            processed += 1
        except Exception as e:
            print(f"✗")
            failed += 1
    
    print(f"\n{'='*60}")
    print(f"Sample processing complete!")
    print(f"Successfully processed: {processed} files")
    print(f"Failed: {failed} files")
    print(f"Output folder: {OUTPUT_DIR}")

if __name__ == "__main__":
    process_sample_resumes(limit=5)  # Change limit for more/fewer samples
