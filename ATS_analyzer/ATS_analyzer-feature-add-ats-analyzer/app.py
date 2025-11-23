import os
import PyPDF2
import docx
import rapidfuzz
import nltk
import re
import json
import tempfile
import shutil
from pathlib import Path
from flask import Flask, request, render_template_string, jsonify, send_file, abort

# Track missing optional dependencies for warning banner
missing_dependencies = []

# Resilient imports and fallbacks

# PyPDF2 import
try:
    from PyPDF2 import PdfReader
except ImportError:
    PdfReader = None
    missing_dependencies.append(("PyPDF2", "pip install PyPDF2"))

# python-docx import
try:
    import docx
    from docx import Document
except ImportError:
    Document = None
    missing_dependencies.append(("python-docx", "pip install python-docx"))

# rapidfuzz import
try:
    from rapidfuzz import fuzz
    def fuzzy_partial_ratio(s1, s2):
        return fuzz.partial_ratio(s1, s2)
except ImportError:
    import difflib
    missing_dependencies.append(("rapidfuzz", "pip install rapidfuzz"))
    def fuzzy_partial_ratio(s1, s2):
        # Simple fallback fuzzy partial ratio using difflib.SequenceMatcher
        # Returns ratio 0-100
        if not s1 or not s2:
            return 0
        seqMatch = difflib.SequenceMatcher(None, s1.lower(), s2.lower())
        ratio = seqMatch.ratio()
        return int(ratio * 100)

# nltk import and nltk data
nltk_available = False
nltk_data_available = False
try:
    import nltk
    from nltk.corpus import stopwords
    from nltk.tokenize import word_tokenize, sent_tokenize
    nltk_available = True
    try:
        # Check if stopwords and punkt data available
        stopwords.words('english')
        nltk.data.find('tokenizers/punkt')
        nltk_data_available = True
    except LookupError:
        try:
            nltk.download('stopwords')
            nltk.download('punkt')
            nltk_data_available = True
        except Exception:
            nltk_data_available = False
            missing_dependencies.append(("nltk-data", "nltk download failed; using internal fallback"))
except ImportError:
    missing_dependencies.append(("nltk", "pip install nltk"))

# Hard-coded fallback stopwords if nltk data unavailable or nltk missing
HARDCODED_STOPWORDS = set([
    'a', 'an', 'and', 'are', 'as', 'at', 'be', 'but', 'by', 'for', 'if', 'in',
    'into', 'is', 'it', 'no', 'not', 'of', 'on', 'or', 'such', 'that', 'the',
    'their', 'then', 'there', 'these', 'they', 'this', 'to', 'was', 'will', 'with',
    # Plus common words to exclude per prompt
    'responsible', 'ability', 'work', 'experience',
])

def tokenize(text):
    text = text or ""
    if nltk_available and nltk_data_available:
        try:
            return word_tokenize(text.lower())
        except Exception:
            # fallback to regex
            return re.findall(r"\b\w+\b", text.lower())
    else:
        # fallback regex tokenizer
        return re.findall(r"\b\w+\b", text.lower())

def sent_tokenize_fallback(text):
    # fallback sent_tokenize using regex split on punctuation
    return re.split(r'(?<=[.!?]) +', text or "")

def sent_tokenize_wrapper(text):
    if nltk_available and nltk_data_available:
        try:
            return sent_tokenize(text)
        except Exception:
            return sent_tokenize_fallback(text)
    else:
        return sent_tokenize_fallback(text)

def get_stopwords():
    if nltk_available and nltk_data_available:
        try:
            return set(stopwords.words('english')).union(HARDCODED_STOPWORDS)
        except Exception:
            return HARDCODED_STOPWORDS
    else:
        return HARDCODED_STOPWORDS

# Text extraction utils

def extract_text_from_pdf(path):
    if PdfReader is None:
        raise RuntimeError("PyPDF2 library is not installed, cannot parse PDF files.")
    try:
        reader = PdfReader(path)
        full_text = []
        for page in reader.pages:
            page_text = page.extract_text()
            if page_text:
                full_text.append(page_text)
        return "\n".join(full_text)
    except Exception as e:
        raise RuntimeError(f"Error parsing PDF: {str(e)}")

def extract_text_from_docx(path):
    if Document is None:
        raise RuntimeError("python-docx library is not installed, cannot parse DOCX files.")
    try:
        doc = Document(path)
        full_text = []
        for para in doc.paragraphs:
            full_text.append(para.text)
        return "\n".join(full_text)
    except Exception as e:
        raise RuntimeError(f"Error parsing DOCX: {str(e)}")

def extract_text_from_txt(path):
    try:
        return Path(path).read_text(encoding='utf-8', errors='ignore')
    except Exception as e:
        raise RuntimeError(f"Error reading text file: {str(e)}")

def extract_text(path):
    # Determine suffix and call appropriate parser with fallbacks
    suffix = Path(path).suffix.lower()
    text = ""
    last_err = None
    if suffix == ".pdf":
        if PdfReader is None:
            last_err = "PyPDF2 library missing, PDF not supported."
        else:
            try:
                text = extract_text_from_pdf(path)
            except Exception as e:
                last_err = str(e)
        # fallback to txt parsing if fails
        if not text:
            try:
                text = extract_text_from_txt(path)
            except Exception as e:
                if last_err is None:
                    last_err = str(e)
    elif suffix == ".docx":
        if Document is None:
            last_err = "python-docx library missing, DOCX not supported."
        else:
            try:
                text = extract_text_from_docx(path)
            except Exception as e:
                last_err = str(e)
        # fallback to txt parsing if fails
        if not text:
            try:
                text = extract_text_from_txt(path)
            except Exception as e:
                if last_err is None:
                    last_err = str(e)
    elif suffix == ".txt":
        try:
            text = extract_text_from_txt(path)
        except Exception as e:
            last_err = str(e)
    else:
        # Unknown suffix, fallback reading as txt
        try:
            text = extract_text_from_txt(path)
        except Exception as e:
            last_err = str(e)

    if not text and last_err:
        raise RuntimeError(last_err)
    return text

def normalize_text(text):
    # Normalize spaces, remove newlines and tabs, collapse multiple spaces to one
    if not text:
        return ""
    text = text.replace("\n", " ").replace("\t", " ")
    text = re.sub(r"\s+", " ", text)
    return text.strip()

# Contact info extraction with regex
def extract_contact_info(text):
    # Email regex
    email_regex = r'[a-zA-Z0-9_.+-]+@[a-zA-Z0-9-]+\.[a-zA-Z0-9-.]+'
    # Phone regex: simple patterns allowing digits, spaces, dashes, parentheses, + sign (international)
    phone_regex = r'(\+?\d{1,3}[\s.-]?)?(\(?\d{3}\)?[\s.-]?)?[\d\s.-]{7,15}'
    emails = re.findall(email_regex, text)
    phones_raw = re.findall(phone_regex, text)
    # phones_raw is tuples from groups, flatten and filter
    phones = []
    for groups in phones_raw:
        # join groups and clean
        phone = "".join(groups)
        phone_clean = re.sub(r"[^\d+]", "", phone)
        if phone_clean and len(phone_clean) >= 7:
            phones.append(phone_clean)
    # Deduplicate
    emails = list(set(emails))
    phones = list(set(phones))
    return emails, phones

# Scoring function implementation

def compute_score(resume_text, jd_text):
    # Normalize texts first
    resume_text_norm = normalize_text(resume_text).lower()
    jd_text_norm = normalize_text(jd_text).lower()

    # Get stopwords for keyword extraction
    stop_words = get_stopwords()

    # 1. Keyword Match Score (40%)
    # Tokenize JD, remove stopwords + prompt additional stopwords, find top 50 keywords by freq
    jd_tokens = tokenize(jd_text_norm)
    # Filter tokens to include only alphabet words longer than 1
    jd_tokens_filtered = [t for t in jd_tokens if t.isalpha() and t not in stop_words and len(t) > 1]
    jd_freq = {}
    for token in jd_tokens_filtered:
        jd_freq[token] = jd_freq.get(token, 0) + 1
    # Sort descending freq and take top 50
    jd_keywords = sorted(jd_freq, key=jd_freq.get, reverse=True)[:50]
    total_keywords = len(jd_keywords) if jd_keywords else 1  # avoid div 0

    exact_matches = 0
    fuzzy_matches = 0

    for kw in jd_keywords:
        # Exact match count presence in resume text (simple substring search)
        if kw in resume_text_norm:
            exact_matches += 1
        else:
            # Fuzzy partial ratio fallback with threshold >= 82
            # To optimize performance, only check fuzzy if exact failed
            # We do partial ratio between kd and resume text? Actually partial ratio between keyword and resume text segments is tricky.
            # Simplify: check fuzzy partial ratio between keyword and resume text in rolling windows or just between keyword and full text.
            # To keep simple, just fuzzy partial ratio kw vs resume_text normalized
            ratio = fuzzy_partial_ratio(kw, resume_text_norm)
            if ratio >= 82:
                fuzzy_matches += 1

    keyword_score_raw = (exact_matches + 0.6 * fuzzy_matches) / total_keywords
    keyword_score = 40 * min(1.0, keyword_score_raw)

    # 2. Section Presence Score (20%)
    # Look for presence of key sections: Summary/Profile, Experience, Education, Skills, Contact
    sections = {
        "summary": ["summary", "profile"],
        "experience": ["experience"],
        "education": ["education", "academic"],
        "skills": ["skills", "technical skills"],
        "contact": ["contact", "contact information", "contact info"]
    }
    section_found_count = 0
    resume_text_lower = resume_text_norm.lower()
    for sec_name, keywords in sections.items():
        if any(k in resume_text_lower for k in keywords):
            section_found_count += 1
    section_score = 20 * (section_found_count / 5)

    # 3. Skill Density Score (20%)
    # Extract text following "Skills" section in resume, next 400 chars
    skills_block = ""
    skills_pos = None
    skills_search = re.search(r"skills", resume_text_lower)
    if skills_search:
        skills_pos = skills_search.end()
        skills_block = resume_text_lower[skills_pos:skills_pos + 400]
    if not skills_block:
        skill_density_score = 0
    else:
        # Count how many JD keywords appear in skills_block over total keywords
        skills_block_words = set(tokenize(skills_block))
        matched_skills = sum(1 for kw in jd_keywords if kw in skills_block_words)
        skill_density_score = 20 * (matched_skills / total_keywords)

    # 4. Formatting / Contact Score (10%)
    contact_score = 0
    emails, phones = extract_contact_info(resume_text_norm)
    if emails:
        contact_score += 5
    if phones:
        contact_score += 5
    # Minor penalties for word count
    word_count = len(tokenize(resume_text_norm))
    if word_count < 250:
        contact_score -= 2
    elif word_count > 1600:
        contact_score -= 2
    # Clamp minimum 0
    if contact_score < 0:
        contact_score = 0

    # 5. Extras / Bonus Score (10%)
    bonus_keywords = ['certification', 'project', 'internship', 'bachelor', 'master', 'phd']
    bonus_found = 0
    for bonus_kw in bonus_keywords:
        if bonus_kw in resume_text_lower:
            bonus_found += 1
    bonus_score = min(10, bonus_found * (10 / len(bonus_keywords)))

    # Total score sum
    final_score = keyword_score + section_score + skill_density_score + contact_score + bonus_score
    final_score = min(100, max(0, round(final_score, 2)))  # clamp to 0-100 rounded

    # Detailed breakdown dict
    breakdown = {
        "Keyword Match Score": round(keyword_score, 2),
        "Section Presence Score": round(section_score, 2),
        "Skill Density Score": round(skill_density_score, 2),
        "Formatting/Contact Score": round(contact_score, 2),
        "Extras/Bonus Score": round(bonus_score, 2),
        "Word Count": word_count,
        "Emails Found": emails,
        "Phones Found": phones,
        "Total Score": final_score,
        "Exact Keyword Matches": exact_matches,
        "Fuzzy Keyword Matches": fuzzy_matches,
        "Total Keywords": total_keywords,
        "Sections Found": section_found_count,
        "Bonus Keywords Matched": bonus_found,
    }

    return final_score, breakdown

# Create Flask app
app = Flask(__name__)

# Temp folder for extracted resume txt files downloads
TMP_EXTRACTED_FOLDER = os.path.join(tempfile.gettempdir(), "ats_score_extracted")
os.makedirs(TMP_EXTRACTED_FOLDER, exist_ok=True)

# HTML Template with Tailwind CSS via CDN
INDEX_HTML = """
<!DOCTYPE html>
<html lang="en" class="scroll-smooth" >
<head>
    <meta charset="UTF-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>ATS Score Analyzer</title>
    <script src="https://cdn.tailwindcss.com"></script>
</head>
<body class="bg-gray-900 text-gray-300 min-h-screen flex flex-col items-center py-8">
    <div class="w-full max-w-3xl bg-gray-800 rounded shadow-lg p-6 border border-gray-700">
        <h1 class="text-3xl font-bold mb-6 text-center text-white">ATS Resume/Job Description Match Analyzer</h1>
        {% if missing_deps %}
        <div class="mb-6 p-4 border border-red-700 bg-red-900 text-red-400 rounded">
            <h2 class="font-semibold mb-2">Warning: Missing Optional Dependencies</h2>
            <ul class="list-disc pl-5">
            {% for dep, install_cmd in missing_deps %}
                <li><strong>{{ dep }}</strong>: To install, run <code class="bg-gray-700 px-1 rounded">{{ install_cmd }}</code></li>
            {% endfor %}
            </ul>
            <p class="mt-2 font-semibold">The app will work with fallbacks but some features may be limited.</p>
        </div>
        {% endif %}
        <form id="analyze-form" class="space-y-6" enctype="multipart/form-data">
            <div>
                <label class="block mb-2 font-medium text-gray-300" for="resume_file">Upload Resume File (.pdf, .docx, .txt):</label>
                <input class="block w-full border border-gray-600 bg-gray-900 rounded py-2 px-3 text-gray-300 placeholder-gray-500 focus:border-blue-500 focus:ring-1 focus:ring-blue-500" type="file" id="resume_file" name="resume_file" accept=".pdf,.docx,.txt" required />
            </div>
            <div>
                <label class="block mb-2 font-medium text-gray-300" for="jd_text">Paste Job Description Text:</label>
                <textarea class="block w-full border border-gray-600 bg-gray-900 rounded py-2 px-3 h-36 resize-y text-gray-300 placeholder-gray-500 focus:border-blue-500 focus:ring-1 focus:ring-blue-500" id="jd_text" name="jd_text" required></textarea>
            </div>
            <button class="bg-blue-600 text-white font-semibold py-2 px-4 rounded hover:bg-blue-700" type="submit">Analyze</button>
        </form>
        <div id="result" class="mt-8 hidden bg-gray-700 border border-gray-600 rounded p-6 text-center">
            <h2 class="text-4xl font-extrabold mb-4 text-blue-400">ATS Score: <span id="score-value" class="text-green-400"></span></h2>
            <button id="reset-btn" class="mt-4 px-4 py-2 bg-blue-600 text-white rounded hover:bg-blue-700">Analyze Again</button>
            <div id="download-section" class="mt-4 hidden">
                <a href="#" id="download-link" class="text-blue-400 hover:underline text-lg font-medium">Download Extracted Resume Text</a>
            </div>
        </div>
    </div>
    <script>
    const form = document.getElementById('analyze-form');
    const resultDiv = document.getElementById('result');
    const scoreValue = document.getElementById('score-value');
    const resetBtn = document.getElementById('reset-btn');
    const downloadSection = document.getElementById('download-section');
    const downloadLink = document.getElementById('download-link');

    resetBtn.addEventListener('click', () => {
        scoreValue.textContent = '';
        downloadLink.href = '#';
        downloadSection.classList.add('hidden');
        resultDiv.classList.add('hidden');
        form.reset();
    });

    form.addEventListener('submit', async (event) => {
        event.preventDefault();

        // Clear previous results
        scoreValue.textContent = '';
        downloadLink.href = '#';
        downloadSection.classList.add('hidden');
        resultDiv.classList.add('hidden');

        const formData = new FormData(form);

        try {
            const response = await fetch('/analyze', {
                method: 'POST',
                body: formData
            });
            if (!response.ok) {
                const errorData = await response.json();
                alert("Error: " + (errorData.message || "Unknown error"));
                return;
            }
            const data = await response.json();
            scoreValue.textContent = data.score + " / 100";
            resultDiv.classList.remove('hidden');
            if (data.download_filename) {
                downloadLink.href = `/download?file=${encodeURIComponent(data.download_filename)}`;
                downloadSection.classList.remove('hidden');
            }
        } catch (err) {
            alert("Request failed: " + err.message);
        }
    });
    </script>
</body>
</html>
"""

@app.route("/", methods=["GET"])
def index():
    return render_template_string(INDEX_HTML, missing_deps=missing_dependencies)

@app.route("/analyze", methods=["POST"])
def analyze():
    if "resume_file" not in request.files:
        return jsonify({"message": "Resume file is required."}), 400
    resume_file = request.files["resume_file"]

    jd_text = request.form.get("jd_text", "").strip()
    if not jd_text:
        return jsonify({"message": "Job Description text is required."}), 400

    # Save uploaded file to temp file
    temp_resume_file = None
    extracted_txt_file = None
    try:
        temp_resume_file = tempfile.NamedTemporaryFile(delete=False, suffix=Path(resume_file.filename).suffix.lower())
        resume_file.save(temp_resume_file.name)
        temp_resume_file.close()

        # Extract text with resilient parser
        try:
            resume_text = extract_text(temp_resume_file.name)
        except Exception as e:
            resume_text = ""
            # Inform user of parsing error along with fallback attempt
            return jsonify({"message": f"Failed to parse resume file: {str(e)}"}), 400

        # Normalize extracted text
        resume_text_norm = normalize_text(resume_text)

        # Save extracted resume text to separate txt file for download
        extracted_txt_file = tempfile.NamedTemporaryFile(delete=False, suffix=".txt", dir=TMP_EXTRACTED_FOLDER, prefix="resume_", mode='w', encoding='utf-8')
        extracted_txt_file.write(resume_text_norm)
        extracted_txt_file.close()
        extracted_txt_filename = Path(extracted_txt_file.name).name

        # Compute ATS score
        final_score, breakdown = compute_score(resume_text_norm, jd_text)

        response_data = {
            "score": final_score,
            "breakdown": breakdown,
            "download_filename": extracted_txt_filename,
        }
        return jsonify(response_data)
    finally:
        # Cleanup uploaded temp resume file
        if temp_resume_file:
            try:
                os.unlink(temp_resume_file.name)
            except Exception:
                pass

@app.route("/download")
def download():
    # Serve extracted txt file securely from TMP_EXTRACTED_FOLDER only
    filename = request.args.get("file", "")
    if not filename or "/" in filename or "\\" in filename:
        # Prevent directory traversal
        abort(400, "Invalid file parameter")
    abs_path = os.path.abspath(os.path.join(TMP_EXTRACTED_FOLDER, filename))
    # Confirm within TMP_EXTRACTED_FOLDER
    if not abs_path.startswith(os.path.abspath(TMP_EXTRACTED_FOLDER) + os.sep):
        abort(400, "Invalid file path")
    if not os.path.isfile(abs_path):
        abort(404, "File not found")
    return send_file(abs_path, as_attachment=True, download_name=filename, mimetype="text/plain")

if __name__ == "__main__":
    app.run(debug=True)
