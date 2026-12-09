import os
import re
from collections import Counter

from flask import Flask, render_template, request
from werkzeug.utils import secure_filename
from PyPDF2 import PdfReader
from docx import Document


app = Flask(__name__)

UPLOAD_FOLDER = "uploads"
ALLOWED_EXTENSIONS = {"pdf", "docx"}

app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER
app.config["MAX_CONTENT_LENGTH"] = 5 * 1024 * 1024

os.makedirs(UPLOAD_FOLDER, exist_ok=True)


# ---------------------------------------------------------
# SKILLS + LEARNING RESOURCES
# ---------------------------------------------------------

SKILLS = {
    "Python": ["python"],
    "Java": ["java"],
    "C": ["c programming", " c "],
    "C++": ["c++", "cpp"],
    "JavaScript": ["javascript", "js"],
    "HTML": ["html"],
    "CSS": ["css"],
    "Bootstrap": ["bootstrap"],
    "React": ["react", "react.js", "reactjs"],
    "Node.js": ["node.js", "nodejs", "node js"],
    "Express.js": ["express.js", "expressjs", "express js"],
    "Flask": ["flask"],
    "Django": ["django"],
    "SQL": ["sql"],
    "MySQL": ["mysql"],
    "PostgreSQL": ["postgresql", "postgres"],
    "MongoDB": ["mongodb", "mongo db"],
    "Git": ["git"],
    "GitHub": ["github"],
    "Docker": ["docker"],
    "Kubernetes": ["kubernetes"],
    "REST API": ["rest api", "restful api", "rest"],
    "Machine Learning": ["machine learning", "machine-learning"],
    "Deep Learning": ["deep learning", "deep-learning"],
    "Artificial Intelligence": [
        "artificial intelligence",
        "artificial intelligence"
    ],
    "Data Science": ["data science", "data-science"],
    "Pandas": ["pandas"],
    "NumPy": ["numpy"],
    "Scikit-learn": ["scikit-learn", "sklearn"],
    "TensorFlow": ["tensorflow"],
    "PyTorch": ["pytorch"],
    "Data Structures": [
        "data structures",
        "data structure"
    ],
    "Algorithms": ["algorithms", "algorithm"],
    "OOP": [
        "object oriented programming",
        "object-oriented programming",
        "oop"
    ],
    "DBMS": [
        "dbms",
        "database management system"
    ],
    "Operating Systems": [
        "operating systems",
        "operating system"
    ],
    "Computer Networks": [
        "computer networks",
        "computer network"
    ],
    "AWS": ["aws", "amazon web services"],
    "Azure": ["azure"],
    "Linux": ["linux"],
}


RESOURCES = {
    "Python": [
        ("Python Official Tutorial", "https://docs.python.org/3/tutorial/"),
        ("freeCodeCamp Python", "https://www.freecodecamp.org/learn/scientific-computing-with-python/")
    ],

    "Java": [
        ("Oracle Java Tutorials", "https://docs.oracle.com/javase/tutorial/"),
        ("W3Schools Java", "https://www.w3schools.com/java/")
    ],

    "C": [
        ("Programiz C Tutorial", "https://www.programiz.com/c-programming"),
        ("GeeksforGeeks C", "https://www.geeksforgeeks.org/c-programming-language/")
    ],

    "C++": [
        ("LearnCpp", "https://www.learncpp.com/"),
        ("cppreference", "https://en.cppreference.com/w/")
    ],

    "JavaScript": [
        ("MDN JavaScript", "https://developer.mozilla.org/en-US/docs/Web/JavaScript"),
        ("freeCodeCamp JavaScript", "https://www.freecodecamp.org/learn/javascript-algorithms-and-data-structures-v8/")
    ],

    "HTML": [
        ("MDN HTML", "https://developer.mozilla.org/en-US/docs/Web/HTML"),
        ("freeCodeCamp HTML", "https://www.freecodecamp.org/learn/2022/responsive-web-design/")
    ],

    "CSS": [
        ("MDN CSS", "https://developer.mozilla.org/en-US/docs/Web/CSS"),
        ("freeCodeCamp CSS", "https://www.freecodecamp.org/learn/2022/responsive-web-design/")
    ],

    "React": [
        ("React Official Documentation", "https://react.dev/learn"),
        ("freeCodeCamp React", "https://www.freecodecamp.org/learn/front-end-development-libraries/")
    ],

    "Node.js": [
        ("Node.js Documentation", "https://nodejs.org/docs/latest/api/"),
        ("freeCodeCamp Node.js", "https://www.freecodecamp.org/learn/back-end-development-and-apis/")
    ],

    "Express.js": [
        ("Express.js Documentation", "https://expressjs.com/"),
        ("MDN Express", "https://developer.mozilla.org/en-US/docs/Learn/Server-side/Express_Nodejs")
    ],

    "Flask": [
        ("Flask Documentation", "https://flask.palletsprojects.com/"),
        ("freeCodeCamp Flask", "https://www.freecodecamp.org/news/how-to-build-a-web-app-with-python/")
    ],

    "Django": [
        ("Django Documentation", "https://docs.djangoproject.com/"),
        ("MDN Django", "https://developer.mozilla.org/en-US/docs/Learn/Server-side/Django")
    ],

    "SQL": [
        ("SQLBolt", "https://sqlbolt.com/"),
        ("W3Schools SQL", "https://www.w3schools.com/sql/")
    ],

    "MySQL": [
        ("MySQL Documentation", "https://dev.mysql.com/doc/"),
        ("W3Schools MySQL", "https://www.w3schools.com/mysql/")
    ],

    "PostgreSQL": [
        ("PostgreSQL Documentation", "https://www.postgresql.org/docs/")
    ],

    "MongoDB": [
        ("MongoDB University", "https://learn.mongodb.com/"),
        ("MongoDB Documentation", "https://www.mongodb.com/docs/")
    ],

    "Git": [
        ("Git Documentation", "https://git-scm.com/doc"),
        ("GitHub Git Handbook", "https://docs.github.com/en/get-started/learning-to-code/getting-started-with-git")
    ],

    "GitHub": [
        ("GitHub Skills", "https://skills.github.com/"),
        ("GitHub Documentation", "https://docs.github.com/")
    ],

    "Docker": [
        ("Docker Get Started", "https://docs.docker.com/get-started/"),
        ("Docker Documentation", "https://docs.docker.com/")
    ],

    "Kubernetes": [
        ("Kubernetes Basics", "https://kubernetes.io/docs/tutorials/kubernetes-basics/"),
        ("Kubernetes Documentation", "https://kubernetes.io/docs/")
    ],

    "REST API": [
        ("MDN HTTP", "https://developer.mozilla.org/en-US/docs/Web/HTTP"),
        ("REST API Tutorial", "https://restfulapi.net/")
    ],

    "Machine Learning": [
        ("Scikit-learn User Guide", "https://scikit-learn.org/stable/user_guide.html"),
        ("Google Machine Learning", "https://developers.google.com/machine-learning/crash-course")
    ],

    "Deep Learning": [
        ("TensorFlow Tutorials", "https://www.tensorflow.org/tutorials"),
        ("PyTorch Tutorials", "https://docs.pytorch.org/tutorials/")
    ],

    "Artificial Intelligence": [
        ("Google AI", "https://ai.google/"),
        ("CS50 AI", "https://cs50.harvard.edu/ai/")
    ],

    "Data Science": [
        ("Kaggle Learn", "https://www.kaggle.com/learn"),
        ("freeCodeCamp Data Analysis", "https://www.freecodecamp.org/learn/data-analysis-with-python/")
    ],

    "Pandas": [
        ("Pandas Documentation", "https://pandas.pydata.org/docs/")
    ],

    "NumPy": [
        ("NumPy Documentation", "https://numpy.org/doc/")
    ],

    "Scikit-learn": [
        ("Scikit-learn Documentation", "https://scikit-learn.org/stable/user_guide.html")
    ],

    "TensorFlow": [
        ("TensorFlow Tutorials", "https://www.tensorflow.org/tutorials")
    ],

    "PyTorch": [
        ("PyTorch Tutorials", "https://docs.pytorch.org/tutorials/")
    ],

    "Data Structures": [
        ("GeeksforGeeks DSA", "https://www.geeksforgeeks.org/data-structures/"),
        ("LeetCode", "https://leetcode.com/")
    ],

    "Algorithms": [
        ("GeeksforGeeks Algorithms", "https://www.geeksforgeeks.org/fundamentals-of-algorithms/"),
        ("LeetCode", "https://leetcode.com/")
    ],

    "OOP": [
        ("GeeksforGeeks OOP", "https://www.geeksforgeeks.org/object-oriented-programming-oops-concept-in-java/"),
        ("W3Schools OOP", "https://www.w3schools.com/java/java_oop.asp")
    ],

    "DBMS": [
        ("GeeksforGeeks DBMS", "https://www.geeksforgeeks.org/dbms/"),
        ("W3Schools SQL", "https://www.w3schools.com/sql/")
    ],

    "Operating Systems": [
        ("GeeksforGeeks OS", "https://www.geeksforgeeks.org/operating-systems/"),
        ("MIT OS", "https://pdos.csail.mit.edu/6.1810/2024/")
    ],

    "Computer Networks": [
        ("GeeksforGeeks Computer Networks", "https://www.geeksforgeeks.org/computer-network-tutorials/"),
        ("Cisco Networking Basics", "https://www.cisco.com/site/us/en/learn/topics/networking/what-is-computer-networking.html")
    ],

    "AWS": [
        ("AWS Training", "https://aws.amazon.com/training/"),
        ("AWS Documentation", "https://docs.aws.amazon.com/")
    ],

    "Azure": [
        ("Microsoft Learn Azure", "https://learn.microsoft.com/en-us/training/azure/")
    ],

    "Linux": [
        ("Linux Documentation", "https://www.kernel.org/doc/html/latest/"),
        ("Linux Journey", "https://linuxjourney.com/")
    ],
}


STOPWORDS = {
    "the", "and", "for", "with", "from", "that", "this", "are",
    "you", "your", "our", "have", "has", "will", "can", "into",
    "using", "used", "use", "job", "role", "work", "working",
    "years", "year", "required", "preferred", "skills", "skill",
    "candidate", "experience", "knowledge", "ability", "good",
    "strong", "looking", "responsibilities", "requirements",
    "should", "must", "their", "they", "them", "about", "also",
    "than", "then", "been", "being", "who", "what", "where",
    "when", "which", "while", "within", "through", "such"
}


# ---------------------------------------------------------
# FILE FUNCTIONS
# ---------------------------------------------------------

def allowed_file(filename):
    return (
        "." in filename
        and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS
    )


def extract_pdf_text(path):
    text = []

    reader = PdfReader(path)

    for page in reader.pages:
        page_text = page.extract_text()

        if page_text:
            text.append(page_text)

    return "\n".join(text)


def extract_docx_text(path):
    document = Document(path)

    paragraphs = []

    for paragraph in document.paragraphs:
        if paragraph.text.strip():
            paragraphs.append(paragraph.text)

    return "\n".join(paragraphs)


def extract_resume_text(path):
    extension = path.rsplit(".", 1)[1].lower()

    if extension == "pdf":
        return extract_pdf_text(path)

    if extension == "docx":
        return extract_docx_text(path)

    return ""


# ---------------------------------------------------------
# TEXT PROCESSING
# ---------------------------------------------------------

def normalize(text):
    text = text.lower()
    text = text.replace("\n", " ")
    text = re.sub(r"\s+", " ", text)

    return text


def contains_term(text, term):
    text = normalize(text)
    term = normalize(term)

    # Special handling for short/symbol based terms
    if term in {"c++", "c#"}:
        return term in text

    pattern = r"(?<![a-z0-9])" + re.escape(term) + r"(?![a-z0-9])"

    return bool(re.search(pattern, text))


def extract_skills(text):
    found = []

    for skill, aliases in SKILLS.items():

        for alias in aliases:

            if contains_term(text, alias):
                found.append(skill)
                break

    return sorted(set(found))


def extract_keywords(text, limit=20):
    words = re.findall(r"[a-zA-Z][a-zA-Z+#.-]{2,}", text.lower())

    filtered = []

    for word in words:

        cleaned = word.strip(".-")

        if cleaned in STOPWORDS:
            continue

        if len(cleaned) < 3:
            continue

        filtered.append(cleaned)

    counts = Counter(filtered)

    return [word for word, _ in counts.most_common(limit)]


def calculate_keyword_score(resume_text, jd_text):
    resume_words = set(extract_keywords(resume_text, 100))
    jd_words = set(extract_keywords(jd_text, 100))

    if not jd_words:
        return 0

    overlap = resume_words.intersection(jd_words)

    return round((len(overlap) / len(jd_words)) * 100)


def calculate_score(resume_text, jd_text, resume_skills, jd_skills):
    if jd_skills:

        matched = set(resume_skills).intersection(set(jd_skills))

        skill_score = (len(matched) / len(jd_skills)) * 100

        keyword_score = calculate_keyword_score(
            resume_text,
            jd_text
        )

        # Skills have higher importance than normal words.
        final_score = (skill_score * 0.8) + (keyword_score * 0.2)

        return round(min(final_score, 100))

    return calculate_keyword_score(resume_text, jd_text)


def get_missing_keywords(resume_text, jd_text):
    resume_words = set(extract_keywords(resume_text, 100))
    jd_words = extract_keywords(jd_text, 100)

    missing = []

    for word in jd_words:
        if word not in resume_words:
            missing.append(word)

    return missing[:15]


def get_resources(missing_skills):
    recommendations = []

    for skill in missing_skills:

        resources = RESOURCES.get(
            skill,
            [
                (
                    "Search learning resources",
                    "https://www.freecodecamp.org/"
                )
            ]
        )

        recommendations.append({
            "skill": skill,
            "resources": resources
        })

    return recommendations


# ---------------------------------------------------------
# ROUTES
# ---------------------------------------------------------

@app.route("/", methods=["GET"])
def home():
    return render_template("index.html")


@app.route("/analyze", methods=["POST"])
def analyze():

    resume = request.files.get("resume")
    job_description = request.form.get("job_description", "").strip()

    if not resume or resume.filename == "":
        return render_template(
            "index.html",
            error="Please upload your resume."
        )

    if not allowed_file(resume.filename):
        return render_template(
            "index.html",
            error="Only PDF and DOCX files are supported."
        )

    if not job_description:
        return render_template(
            "index.html",
            error="Please enter the Job Description."
        )

    filename = secure_filename(resume.filename)

    filepath = os.path.join(
        app.config["UPLOAD_FOLDER"],
        filename
    )

    resume.save(filepath)

    try:
        resume_text = extract_resume_text(filepath)

    except Exception as error:
        return render_template(
            "index.html",
            error=f"Unable to read resume: {error}"
        )

    if not resume_text.strip():
        return render_template(
            "index.html",
            error="Could not extract text from the resume. Please use a text-based PDF/DOCX."
        )

    resume_skills = extract_skills(resume_text)
    jd_skills = extract_skills(job_description)

    matched_skills = sorted(
        set(resume_skills).intersection(set(jd_skills))
    )

    missing_skills = sorted(
        set(jd_skills).difference(set(resume_skills))
    )

    missing_keywords = get_missing_keywords(
        resume_text,
        job_description
    )

    score = calculate_score(
        resume_text,
        job_description,
        resume_skills,
        jd_skills
    )

    resources = get_resources(missing_skills)

    result = {
        "score": score,
        "resume_skills": resume_skills,
        "jd_skills": jd_skills,
        "matched_skills": matched_skills,
        "missing_skills": missing_skills,
        "missing_keywords": missing_keywords,
        "resources": resources,
        "word_count": len(resume_text.split())
    }

    return render_template(
        "index.html",
        result=result
    )


if __name__ == "__main__":
    app.run(
        debug=True,
        host="127.0.0.1",
        port=5000
    )