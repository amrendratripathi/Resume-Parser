import os
import json
import re
from pathlib import Path
from docx import Document
import spacy

# Load spaCy NLP model
try:
    nlp = spacy.load('en_core_web_sm')
except OSError:
    print("spaCy model not found. Installing...")
    os.system('python -m spacy download en_core_web_sm')
    nlp = spacy.load('en_core_web_sm')

# Directory paths
RESUMES_DIR = Path(__file__).parent / "Resumes"
OUTPUT_DIR = Path(__file__).parent / "Parsed_Resumes"

# Create output directory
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

def extract_email(text):
    """Extract email from text using regex."""
    pattern = r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}'
    matches = re.findall(pattern, text)
    return matches[0] if matches else None

def extract_phone(text):
    """Extract phone number from text using regex."""
    patterns = [
        r'\+?1?\s*\(?([0-9]{3})\)?[-.\s]?([0-9]{3})[-.\s]?([0-9]{4})',
        r'\(?([0-9]{3})\)?[-.\s]?([0-9]{3})[-.\s]?([0-9]{4})',
    ]
    for pattern in patterns:
        matches = re.findall(pattern, text)
        if matches:
            match = matches[0]
            if isinstance(match, tuple):
                return f"{match[0]}-{match[1]}-{match[2]}"
            return match
    return None

def extract_skills(text):
    """Extract technical skills from text."""
    skill_keywords = [
        'Python', 'Java', 'JavaScript', 'C++', 'C#', 'Ruby', 'PHP', 'Go', 'Rust',
        'SQL', 'MySQL', 'PostgreSQL', 'MongoDB', 'Oracle', 'NoSQL', 'Firebase',
        'AWS', 'Azure', 'GCP', 'Docker', 'Kubernetes', 'Jenkins', 'Git', 'SVN',
        'React', 'Angular', 'Vue', 'Node.js', 'Express', 'Django', 'Flask',
        'Spring', 'Hibernate', 'JPA', 'REST', 'GraphQL', 'API', 'HTML', 'CSS',
        'Linux', 'Windows', 'Unix', 'Mac', 'iOS', 'Android', 'Agile', 'Scrum',
        'JIRA', 'Confluence', 'ML', 'AI', 'TensorFlow', 'PyTorch', 'Pandas',
        'Tableau', 'Power BI', 'Excel', 'Salesforce', 'SAP', 'ERP', 'CRM',
        'Apache', 'Hadoop', 'Spark', 'Kafka', 'Elasticsearch', 'Nginx', 'IIS',
        'Microservices', 'SOA', 'Design Patterns', 'OOP', 'FP', 'ETL', 'BI'
    ]
    
    found_skills = []
    for skill in skill_keywords:
        if re.search(r'\b' + re.escape(skill) + r'\b', text, re.IGNORECASE):
            found_skills.append(skill)
    
    return list(set(found_skills))

def extract_education(text):
    """Extract education information."""
    education_list = []
    degree_patterns = [
        r"(?:Bachelor|Bachelor's|B\.?(?:A|S|Tech|Com)|B\.\s?[A-Z]\.?[A-Z]?.?)",
        r"(?:Master|Master's|M\.?(?:A|S|Tech|Com|B\.?A)|M\.\s?[A-Z]\.?[A-Z]?.?)",
        r"(?:Ph\.?D|Doctorate)",
        r"(?:Associate|Diploma|Certificate)",
    ]
    
    for pattern in degree_patterns:
        matches = re.finditer(pattern, text, re.IGNORECASE)
        for match in matches:
            start = max(0, match.start() - 100)
            end = min(len(text), match.end() + 100)
            context = text[start:end]
            
            education_list.append({
                "degree": match.group(),
                "context": context.strip()
            })
    
    return education_list[:5] if education_list else []


def find_section_lines(lines, headings):
    """Return start line index for first matching heading in headings, else -1."""
    for i, ln in enumerate(lines):
        l = ln.strip().lower()
        for h in headings:
            if l.startswith(h.lower()):
                return i
    return -1


def parse_date(token):
    """Parse a date token like 'Jan 2015' or '2015' into (year, month).
    Month is 1-12 or 0 if unknown.
    """
    token = token.strip()
    months = {m.lower(): i for i, m in enumerate(['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'],1)}
    # try formats
    m = re.search(r'([A-Za-z]{3,9})\s+(\d{4})', token)
    if m:
        mon = m.group(1)[:3].lower()
        year = int(m.group(2))
        mon_idx = months.get(mon, 0)
        return (year, mon_idx)
    # year only
    m2 = re.search(r'(\d{4})', token)
    if m2:
        return (int(m2.group(1)), 0)
    return (0, 0)


def months_between(start, end):
    """Return number of months between two (year,month) tuples. month may be 0 (unknown), treat as mid-year."""
    sy, sm = start
    ey, em = end
    if sy == 0 or ey == 0:
        return 0
    if sm == 0:
        sm = 6
    if em == 0:
        em = 6
    return max(0, (ey - sy) * 12 + (em - sm))


def extract_skills_from_section(lines, start_idx):
    """Collect bullet lines under Skills heading starting at start_idx."""
    skills = []
    for ln in lines[start_idx+1:]:
        if not ln.strip():
            # stop on blank line after we have some skills
            if skills:
                break
            else:
                continue
        # stop when encountering a new section heading (all caps words or ends with ':')
        if re.match(r'^[A-Z\s]{3,}$', ln.strip()) or ln.strip().endswith(':'):
            break
        # bullets or comma-separated
        if ln.strip().startswith(('-', '•', '*')) or ',' in ln:
            parts = re.split(r'[•\-*]\s*|,', ln)
            for p in parts:
                t = p.strip()
                if t:
                    skills.append(t)
        else:
            # single-line skill entries
            skills.append(ln.strip())
    # normalize
    cleaned = []
    for s in skills:
        s = re.sub(r'\s{2,}',' ', s)
        # only keep short tokens
        if len(s) > 1 and len(s) < 80:
            cleaned.append(s)
    return list(dict.fromkeys(cleaned))


def parse_experience_section(lines, start_idx):
    """Parse experience blocks starting at start_idx. Return list of jobs with durations and total months."""
    jobs = []
    cur_block = []
    for ln in lines[start_idx+1:]:
        if not ln.strip():
            if cur_block:
                jobs.append('\n'.join(cur_block).strip())
                cur_block = []
            continue
        # stop when next major section appears
        if re.match(r'^[A-Z\s]{3,}$', ln.strip()) and len(ln.strip()) < 50:
            if cur_block:
                jobs.append('\n'.join(cur_block).strip())
            break
        cur_block.append(ln)
    if cur_block:
        jobs.append('\n'.join(cur_block).strip())

    parsed_jobs = []
    total_months = 0
    for block in jobs:
        # find date range in block
        dr = re.search(r'([A-Za-z]{3,9}\s+\d{4}|\d{4})\s*[-–to]+\s*([A-Za-z]{3,9}\s+\d{4}|\d{4}|Present|present)', block)
        if not dr:
            # try single year
            dr_s = re.search(r'(\d{4})\s*[–-]\s*(\d{4}|Present|present)', block)
            if dr_s:
                dr = dr_s
        if dr:
            start_token = dr.group(1)
            end_token = dr.group(2)
            start = parse_date(start_token)
            if end_token.lower().startswith('present'):
                from datetime import datetime
                now = datetime.now()
                end = (now.year, now.month)
            else:
                end = parse_date(end_token)
            months = months_between(start, end)
            total_months += months
        else:
            months = 0
            start_token = end_token = None

        # heuristics to extract company and title: first line often contains name/title
        lines_block = block.splitlines()
        title = lines_block[0].strip()
        company = None
        if len(lines_block) > 1:
            # look for line with 'Company' or capitalized words
            for l in lines_block[1:3]:
                if len(l.strip()) > 2 and any(c.isupper() for c in l.strip()[:3]):
                    company = l.strip()
                    break
        # fallback: try to extract 'at COMPANY' pattern
        atm = re.search(r'at\s+([A-Za-z0-9&\-\.\s]{2,})', block, re.IGNORECASE)
        if atm and not company:
            company = atm.group(1).strip()

        parsed_jobs.append({
            'title': title,
            'company': company,
            'start': start_token,
            'end': end_token,
            'duration_months': months,
            'description': '\n'.join(lines_block[2:]).strip() if len(lines_block) > 2 else ''
        })

    total_years = round(total_months / 12, 2) if total_months else None
    return parsed_jobs, total_years

def extract_experience_years(text):
    """Extract total years of experience."""
    patterns = [
        r"(\d+)\s*(?:\+)?\s*years?\s+(?:of\s+)?(?:experience|exp)",
        r"(?:experience|exp)[\s\w]*?(\d+)\s*(?:\+)?\s*years?",
        r"(\d+)\s*(?:\+)?\s*(?:years?|yrs?)",
    ]
    
    for pattern in patterns:
        matches = re.findall(pattern, text, re.IGNORECASE)
        if matches:
            try:
                years = int(matches[0])
                if 0 < years < 80:  # Reasonable range
                    return years
            except:
                pass
    return None

def parse_resume_with_local_tools(docx_path):
    """Parse resume using spaCy and regex without API calls."""
    try:
        # Convert DOCX to text first
        text = extract_text_from_docx(docx_path)
        if not text:
            return {"error": "Failed to extract text"}
        
        # Process with spaCy
        nlp_doc = nlp(text[:5000])
        
        # Extract names (using spaCy NER)
        names = [ent.text for ent in nlp_doc.ents if ent.label_ == 'PERSON']
        full_name = names[0] if names else None
        
        # Extract contact info
        email = extract_email(text)
        phone = extract_phone(text)
        
        # Extract location
        locations = [ent.text for ent in nlp_doc.ents if ent.label_ == 'GPE']
        location = locations[0] if locations else None
        
        # Prepare lines for section parsing
        lines = text.splitlines()

        # Skills: prefer bullet-list under Skills heading
        skills = []
        skill_idx = find_section_lines(lines, ['skills', 'technical skills', 'skillset'])
        if skill_idx != -1:
            skills = extract_skills_from_section(lines, skill_idx)
        if not skills:
            skills = extract_skills(text)

        # Education: try to parse from Education section first
        education = []
        edu_idx = find_section_lines(lines, ['education', 'academic background'])
        if edu_idx != -1:
            # collect a few lines after heading
            edu_block = []
            for l in lines[edu_idx+1:edu_idx+8]:
                if not l.strip():
                    break
                edu_block.append(l)
            education_text = '\n'.join(edu_block)
            education = extract_education(education_text)
        if not education:
            education = extract_education(text)

        # Experiences: look for common headings and parse job blocks
        exp_idx = find_section_lines(lines, ['experience', 'work experience', 'professional experience', 'employment history'])
        experiences = []
        total_years = None
        if exp_idx != -1:
            experiences, total_years = parse_experience_section(lines, exp_idx)
        else:
            # fallback: try to parse generic experience years and leave details empty
            total_years = extract_experience_years(text)

        # Extract certifications (common certification keywords)
        cert_keywords = ['PMP', 'AWS', 'CISCI', 'Azure', 'GCP', 'CPA', 'CFA', 'ITIL', 'CSM', 'SCRUM', 'SAP']
        certifications = [cert for cert in cert_keywords if re.search(r'\b' + cert + r'\b', text, re.IGNORECASE)]
        
        # Compile final result
        result = {
            "full_name": full_name,
            "email": email,
            "phone": phone,
            "location": location,
            "skills": skills,
            "experiences": experiences,
            "education": education[:5],
            "certifications": certifications,
            "total_experience_years": total_years
        }
        
        return result
    
    except Exception as e:
        return {"error": str(e)}

def process_resumes():
    """Process all DOCX files in the Resumes folder."""
    if not RESUMES_DIR.exists():
        print(f"Error: Resumes folder not found at {RESUMES_DIR}")
        return
    
    docx_files = sorted(list(RESUMES_DIR.glob("*.docx")))
    total_files = len(docx_files)
    
    print(f"Found {total_files} resume files to process...\n")
    
    processed = 0
    failed = 0
    skipped = 0
    
    for idx, docx_file in enumerate(docx_files, 1):
        output_filename = docx_file.stem + ".json"
        output_path = OUTPUT_DIR / output_filename
        
        # Skip if already processed
        if output_path.exists():
            # Check if it's an error file — open with UTF-8 and tolerate encoding issues
            try:
                with open(output_path, 'r', encoding='utf-8', errors='replace') as f:
                    existing = json.load(f)
                if "error" not in existing:
                    skipped += 1
                    print(f"[{idx}/{total_files}] SKIP: {docx_file.name}")
                    continue
            except Exception:
                # If file can't be read/parsed, reprocess it
                pass
        
        print(f"[{idx}/{total_files}] Processing: {docx_file.name}", end=" ")
        
        try:
            # Parse with spaCy + regex
            parsed_data = parse_resume_with_local_tools(docx_file)
            
            # Save to JSON
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(parsed_data, f, indent=2, ensure_ascii=False)
            print("✓")
            processed += 1
        except Exception as e:
            print(f"✗")
            failed += 1
    
    print(f"\n{'='*60}")
    print(f"Processing complete!")
    print(f"Successfully processed: {processed} files")
    print(f"Already processed: {skipped} files")
    print(f"Failed: {failed} files")
    print(f"Output folder: {OUTPUT_DIR}")

if __name__ == "__main__":
    process_resumes()
