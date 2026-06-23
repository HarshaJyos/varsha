# Resume Screener - Automated Resume Screening System

Resume Screener is a machine-learning-powered web application designed to help recruiters and hiring managers efficiently filter, screen, and rank job applicants. By automatically analyzing resumes against job descriptions, the system identifies the best-fitting candidates, saving time and removing manual bias from the initial screening process.

---

## 📖 Table of Contents
1. [About the Project](#-about-the-project)
2. [How it Works & Key Algorithms](#-how-it-works--key-algorithms)
3. [File Structure & Component Workings](#-file-structure--component-workings)
4. [Prerequisites & Requirements](#-prerequisites--requirements)
5. [Getting Started (Running Locally)](#-getting-started-running-locally)
6. [Running with Docker](#-running-with-docker)
7. [Author](#-author)

---

## 💡 About the Project

In modern recruitment, HR teams are often flooded with hundreds of resumes for a single job opening. Manually screening these documents to find the top candidates is tedious and time-consuming.

**Resume Screener** solves this problem by using **Content-Based Filtering** and **Fuzzy Semantic Matching** to evaluate the relevancy of a set of resumes against a job description or custom search query.

### Key Features
* **Resume Uploading:** Support for single (normal) or multiple (bulk) uploads of resumes in PDF, DOCX, and DOC formats.
* **Resume Screening:** Automatic parsing, summarization, and vector-matching of resumes against an uploaded job description.
* **Semantic Search:** A search field allowing recruiters to type queries (e.g., "React Native, 5 years experience") and retrieve a ranked list of matched candidates.
* **Modern Interface:** Styled with a clean, responsive paper-like aesthetic (using Paper CSS).

---

## 🧠 How it Works & Key Algorithms

The system processes resumes and matches them to job requirements using two main pipelines:

### 1. The Resume Screening Pipeline (Tf-Idf + KNN)
When a user selects a job description and clicks "Screen", the following happens:
* **Text Extraction:** Resumes (PDF, DOCX, DOC) are parsed, and the raw text is extracted.
* **Text Summarization:** A custom, extractive summarizer reduces the text size of both the job description and the resumes to 100 key words. This isolates the most critical keywords and skills.
* **Vectorization (TF-IDF):** The summarized job description is analyzed using **TfidfVectorizer** from `scikit-learn` to transform text into numerical feature vectors. The Tf-Idf algorithm evaluates how important a word is to a document relative to a collection of documents.
* **Similarity Computation (K-Nearest Neighbors - KNN):** The vectorizer transforms all the resumes into the same vector space. A **Nearest Neighbors (KNN)** model fits the resume vectors. By querying the model with the job description vector, the system calculates the mathematical distance (similarity) between each resume and the job description. Resumes are then sorted in ascending order of distance (closest match first).

### 2. The Semantic Search Pipeline (LCS + Spelling Correction)
When a user searches for specific terms:
* **Spelling Correction:** input queries are processed using the `autocorrect` library, which automatically fixes minor spelling mistakes to ensure better match quality.
* **NLP Normalization:** Text is tokenized, stripped of non-ASCII characters, punctuation, and English stopwords (using `nltk`). Words are then reduced to their base form using the **Lancaster Stemmer** and **WordNet Lemmatizer**.
* **Longest Common Subsequence (LCS):** To find the best match for custom queries, the system uses a custom LCS dynamic programming algorithm. It determines the length of the longest subsequence of words matching between the search query and each resume. The resumes are ranked based on the highest LCS score.

---

## 📂 File Structure & Component Workings

Here is an overview of the core files in the repository:

* **[`app.py`](file:///c:/Users/manda/Downloads/Varsha_Project/app.py)**  
  * *What it does:* The main entry point of the Web Application.
  * *How it is written:* A Python Flask app. It handles routing (`/`, `/login`, `/logout`, `/results`, `/resultsearch`, `/upload`), session state, and file uploading.
  * *Why:* It binds the backend Python analysis models to the frontend templates, allowing a user to upload resumes and view the ranked results.

* **[`screen.py`](file:///c:/Users/manda/Downloads/Varsha_Project/screen.py)**  
  * *What it does:* Implements the resume screening logic (Tf-Idf + KNN).
  * *How it is written:* It searches the `Original_Resumes` directory recursively. It parses `.pdf` files using `pypdf`, `.docx` files using `docx2txt`, and `.doc` files using a `win32com` Word API fallback.
  * *Why:* Contains a custom `summarize` function using word-frequencies to boil down resumes/JDs to their core context, making vector matching highly efficient.

* **[`search.py`](file:///c:/Users/manda/Downloads/Varsha_Project/search.py)**  
  * *What it does:* Implements the semantic search bar.
  * *How it is written:* It tokenizes and normalizes the input query and the resumes using `nltk`, applies `autocorrect` spelling correction, and uses the `lcs` function to find match scores.
  * *Why:* Provides an alternate query-based candidate finding mechanism that differs from the rigid TF-IDF matching.

* **[`templates/`](file:///c:/Users/manda/Downloads/Varsha_Project/templates/)**  
  * `index.html`: The main dashboard containing the job description selector and the drag/drop file upload container.
  * `result.html`: Renders the sorted list of matching resumes with their ranks and direct download links.
  * `login.html`: Secure login portal page.

* **[`static/`](file:///c:/Users/manda/Downloads/Varsha_Project/static/)**  
  * Contains stylesheets (such as `paper.css`, `demo.css`, and `style.css`) and Javascript libraries used to style the UI and power interactions.

---

## 🛠 Prerequisites & Requirements

The project has been upgraded to run under **Python 3.10** (originally written for Python 3.6).

The updated dependencies (found in `requirements.txt`) are:
* `Flask>=2.2.0` (Web server framework)
* `pypdf>=3.0.0` (Pure-python PDF extraction)
* `docx2txt>=0.8` (Pure-python DOCX extraction)
* `pywin32>=300` (Legacy MS Word COM connector for Windows)
* `scikit-learn>=1.0.0` (For vectorization & KNN)
* `nltk>=3.7` (For natural language tokenization and lemmatization)
* `autocorrect>=2.6.0` (For spelling correction)
* `numpy>=1.22.0`
* `requests>=2.28.0`
* `contractions>=0.1.72`
* `textsearch>=0.0.24`
* `inflect>=6.0.0`
* `pdfminer.six>=20260107`

---

## 🚀 Getting Started (Running Locally)

Follow these steps to run the application on your computer:

### 1. Clone the repository and navigate to the directory
```bash
cd Varsha_Project
```

### 2. Create the Virtual Environment (Python 3.10)
```bash
py -3.10 -m venv venv
```

### 3. Activate the Virtual Environment
* **Windows (Command Prompt):**
  ```cmd
  venv\Scripts\activate.bat
  ```
* **Windows (PowerShell):**
  ```powershell
  .\venv\Scripts\Activate.ps1
  ```
* **macOS/Linux:**
  ```bash
  source venv/bin/activate
  ```

### 4. Install Dependencies
```bash
python -m pip install -r requirements.txt
```
*Note: NLTK corpora (such as `punkt`, `stopwords`, etc.) will be downloaded automatically by the application on the first run.*

### 5. Run the Application
```bash
python app.py
```

Open a web browser and go to: **`http://localhost:5000`**

### 6. Log In
Click on the **log in** link and authenticate:
* **Username:** `admin`
* **Password:** `whitetigers2018`

---

## 🐳 Running with Docker

You can also run the application using a Docker container:

1. **Build the image:**
   ```bash
   docker build -t varsha-arss .
   ```

2. **Run the container:**
   ```bash
   docker run -it -p 5000:5000 varsha-arss
   ```
Access the application on `http://localhost:5000`.

---

## ✍️ Author

* **@Varsha**
