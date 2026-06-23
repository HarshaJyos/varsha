import glob
import os
import warnings
import docx2txt
import pypdf
import nltk
from flask import (Flask, json, Blueprint, jsonify, redirect, render_template, request,
                   url_for)
from sklearn.feature_extraction.text import CountVectorizer, TfidfVectorizer
from sklearn.neighbors import NearestNeighbors
from werkzeug.utils import secure_filename

# Download NLTK requirements automatically if needed
for res in ['punkt', 'punkt_tab', 'stopwords', 'wordnet', 'omw-1.4']:
    try:
        nltk.download(res, quiet=True)
    except Exception as e:
        print(f"Error downloading NLTK resource {res}: {e}")

class ResultElement:
    def __init__(self, rank, filename):
        self.rank = rank
        self.filename = filename


def getfilepath(loc, resumes_dir):
    temp = os.path.relpath(loc, start=resumes_dir)
    temp = temp.replace('\\', '/')
    return temp


def summarize(text, word_count=100):
    from nltk.tokenize import word_tokenize, sent_tokenize
    from nltk.corpus import stopwords
    import string

    try:
        sentences = sent_tokenize(text)
    except Exception:
        sentences = [s.strip() for s in text.split('.') if s.strip()]

    if not sentences:
        return ""

    if len(text.split()) <= word_count:
        return text

    try:
        stop_words = set(stopwords.words('english') + list(string.punctuation))
    except Exception:
        stop_words = set(list(string.punctuation))

    # Calculate word frequency
    freq = {}
    for sentence in sentences:
        try:
            words = word_tokenize(sentence.lower())
        except Exception:
            words = sentence.lower().split()
        for word in words:
            if word not in stop_words:
                freq[word] = freq.get(word, 0) + 1

    if not freq:
        return " ".join(sentences[:5])

    # Score sentences
    sent_scores = {}
    for sentence in sentences:
        score = 0
        try:
            words = word_tokenize(sentence.lower())
        except Exception:
            words = sentence.lower().split()
        for word in words:
            if word in freq:
                score += freq[word]
        sent_scores[sentence] = score

    # Sort sentences
    sorted_sentences = sorted(sentences, key=lambda s: sent_scores.get(s, 0), reverse=True)

    summary_words = []
    for sentence in sorted_sentences:
        summary_words.extend(sentence.split())
        if len(summary_words) >= word_count:
            break

    return " ".join(summary_words[:word_count])


def extract_text_from_doc(file_path):
    try:
        import win32com.client
        import pythoncom
        pythoncom.CoInitialize()
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        abs_path = os.path.abspath(file_path)
        doc = word.Documents.Open(abs_path)
        text = doc.Content.Text
        doc.Close()
        word.Quit()
        return text
    except Exception as e:
        print(f"Could not read .doc file {file_path} using win32com: {e}")
        # Return fallback text indicating COM extraction failed
        return f"Extraction failed for legacy Word doc. Please convert to docx. Error: {e}"



def res(jobfile):
    Resume_Vector = []
    Ordered_list_Resume = []
    Ordered_list_Resume_Score = []
    Resumes = []
    
    APP_ROOT = os.path.dirname(os.path.abspath(__file__))
    resumes_dir = os.path.join(APP_ROOT, 'Original_Resumes')
    job_desc_dir = os.path.join(APP_ROOT, 'Job_Description')

    # Gather PDF, DOC, and DOCX files recursively
    LIST_OF_FILES_PDF = glob.glob(os.path.join(resumes_dir, '**/*.pdf'), recursive=True)
    LIST_OF_FILES_DOC = glob.glob(os.path.join(resumes_dir, '**/*.doc'), recursive=True)
    LIST_OF_FILES_DOCX = glob.glob(os.path.join(resumes_dir, '**/*.docx'), recursive=True)

    LIST_OF_FILES = LIST_OF_FILES_DOC + LIST_OF_FILES_DOCX + LIST_OF_FILES_PDF
    print("This is LIST OF FILES")
    print(LIST_OF_FILES)

    print("####### PARSING ########")
    for nooo, i in enumerate(LIST_OF_FILES):
        Ordered_list_Resume.append(i)
        Temp = i.split(".")
        ext = Temp[-1].lower()
        
        if ext == "pdf":
            try:
                print("This is PDF", nooo)
                temp_pdf_text = ""
                with open(i, 'rb') as pdf_file:
                    read_pdf = pypdf.PdfReader(pdf_file)
                    number_of_pages = len(read_pdf.pages)
                    for page_number in range(number_of_pages): 
                        page = read_pdf.pages[page_number]
                        page_content = page.extract_text()
                        if page_content:
                            page_content = page_content.replace('\n', ' ')
                            temp_pdf_text += page_content
                Resumes.append(temp_pdf_text)
            except Exception as e:
                print(e)
                Resumes.append("")
                
        elif ext == "doc":
            print("This is DOC", i)
            try:
                text = extract_text_from_doc(i)
                text = text.replace('\n', ' ').replace('\r', ' ')
                Resumes.append(text)
            except Exception as e:
                print(e)
                Resumes.append("")
                
        elif ext == "docx":
            print("This is DOCX", i)
            try:
                text = docx2txt.process(i)
                text = text.replace('\n', ' ').replace('\r', ' ')
                Resumes.append(text)
            except Exception as e:
                print(e)
                Resumes.append("")
        else:
            Resumes.append("")

    print("Done Parsing.")

    # Read Job Description
    job_file_path = os.path.join(job_desc_dir, jobfile)
    with open(job_file_path, 'r', encoding='utf-8', errors='ignore') as f:
        text = f.read()
        
    try:
        tttt = str(text)
        tttt = summarize(tttt, word_count=100)
        text = [tttt]
    except Exception as e:
        print(f"Error summarizing job description: {e}")
        text = 'None'

    vectorizer = TfidfVectorizer(stop_words='english')
    vectorizer.fit(text)
    vector = vectorizer.transform(text)
    Job_Desc = vector.toarray()

    for i in Resumes:
        text = i
        tttt = str(text)
        try:
            tttt = summarize(tttt, word_count=100) 
            text = [tttt]
            vector = vectorizer.transform(text)
            Resume_Vector.append(vector.toarray())
        except Exception as e:
            print(f"Error processing resume: {e}")
            try:
                vector = vectorizer.transform([''])
                Resume_Vector.append(vector.toarray())
            except Exception:
                pass

    for idx, i in enumerate(Resume_Vector):
        samples = i
        neigh = NearestNeighbors(n_neighbors=1)
        neigh.fit(samples) 
        NearestNeighbors(algorithm='auto', leaf_size=30)

        try:
            distance = neigh.kneighbors(Job_Desc)[0][0].tolist()
            Ordered_list_Resume_Score.extend(distance)
        except Exception as e:
            print(f"Error calculating neighbors for resume {idx}: {e}")
            Ordered_list_Resume_Score.append(9999.0)

    Z = [x for _, x in sorted(zip(Ordered_list_Resume_Score, Ordered_list_Resume))]
    print(Ordered_list_Resume)
    print(Ordered_list_Resume_Score)
    flask_return = []

    for n, i in enumerate(Z):
        name = getfilepath(i, resumes_dir)
        rank = n + 1
        res = ResultElement(rank, name)
        flask_return.append(res)
        print(f"Rank {res.rank} :\t {res.filename}")
    return flask_return


if __name__ == '__main__':
    # Simple self-test
    pass
