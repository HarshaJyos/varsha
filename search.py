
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

from autocorrect import Speller
spell = Speller(lang='en')


app = Flask(__name__)


app.config['UPLOAD_FOLDER'] = 'Original_Resumes/'
app.config['ALLOWED_EXTENSIONS'] = set(['txt', 'pdf', 'png', 'jpg', 'jpeg', 'gif'])


class ResultElement:
    def __init__(self, rank, filename):
        self.rank = rank
        self.filename = filename


def allowed_file(filename):
    return '.' in filename and \
           filename.rsplit('.', 1)[1] in app.config['ALLOWED_EXTENSIONS']




import re, string, unicodedata
import nltk
import contractions
import inflect
from nltk import word_tokenize, sent_tokenize
from nltk.corpus import stopwords
from nltk.stem import LancasterStemmer, WordNetLemmatizer

def remove_non_ascii(words):
    """Remove non-ASCII characters from list of tokenized words"""
    new_words = []
    for word in words:
        new_word = unicodedata.normalize('NFKD', word).encode('ascii', 'ignore').decode('utf-8', 'ignore')
        new_words.append(new_word)
    return new_words

def to_lowercase(words):
    """Convert all characters to lowercase from list of tokenized words"""
    new_words = []
    for word in words:
        new_word = word.lower()
        new_words.append(new_word)
    return new_words

def remove_punctuation(words):
    """Remove punctuation from list of tokenized words"""
    new_words = []
    for word in words:
        new_word = re.sub(r'[^\w\s]', '', word)
        if new_word != '':
            new_words.append(new_word)
    return new_words

def replace_numbers(words):
    """Replace all interger occurrences in list of tokenized words with textual representation"""
    p = inflect.engine()
    new_words = []
    for word in words:
        if word.isdigit():
            new_word = p.number_to_words(word)
            new_words.append(new_word)
        else:
            new_words.append(word)
    return new_words

def remove_stopwords(words):
    """Remove stop words from list of tokenized words"""
    new_words = []
    for word in words:
        # print(word)
        if word not in stopwords.words('english'):
            new_words.append(word)
    return new_words

def stem_words(words):
    """Stem words in list of tokenized words"""
    stemmer = LancasterStemmer()
    stems = []
    for word in words:
        stem = stemmer.stem(word)
        stems.append(stem)
    return stems

def lemmatize_verbs(words):
    """Lemmatize verbs in list of tokenized words"""
    lemmatizer = WordNetLemmatizer()
    lemmas = []
    for word in words:
        lemma = lemmatizer.lemmatize(word, pos='v')
        lemmas.append(lemma)
    return lemmas

def normalize(words):
    words = remove_non_ascii(words)
    words = to_lowercase(words)
    words = remove_punctuation(words)
    # words = replace_numbers(words)
    words = remove_stopwords(words)
    words = stem_words(words)
    words = lemmatize_verbs(words)
    return words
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
        return f"Extraction failed for legacy Word doc. Please convert to docx. Error: {e}"


def getfilepath(loc, resumes_dir):
    temp = os.path.relpath(loc, start=resumes_dir)
    temp = temp.replace('\\', '/')
    return temp


def res(jobfile):
    Final_Array = []
    
    def lcs(X, Y):
        try:
            mat = []
            for i in range(0,len(X)):
                row = []
                for j in range(0,len(Y)):
                    if X[i] == Y[j]:
                        if i == 0 or j == 0:
                            row.append(1)
                        else:
                            val = 1 + int( mat[i-1][j-1] )
                            row.append(val)
                    else:
                        row.append(0)
                mat.append(row)
            new_mat = []
            for r in  mat:
                r.sort()
                r.reverse()
                new_mat.append(r)
            lcs = 0
            for r in new_mat:
                if lcs < r[0]:
                    lcs = r[0]
            return lcs
        except:
            return -9999
    
    def spellCorrect(string):
        words = string.split(" ")
        correctWords = []
        for i in words:
            correctWords.append(spell(i))
        return " ".join(correctWords)
    
    def semanticSearch(searchString, searchSentencesList):
        result = None
        searchString = spellCorrect(searchString)
        bestScore = 0
        for i in searchSentencesList:
            score = lcs(searchString, i)
            print(score , i[0:100])
            print("")
            temp = [score]
            Final_Array.extend(temp)
            if score > bestScore:
                bestScore = score
                result = i
        return result
    
    APP_ROOT = os.path.dirname(os.path.abspath(__file__))
    resumes_dir = os.path.join(APP_ROOT, 'Original_Resumes')

    Resume_Vector = []
    Ordered_list_Resume = []
    LIST_OF_FILES = []
    LIST_OF_FILES_PDF = []
    LIST_OF_FILES_DOC = []
    LIST_OF_FILES_DOCX = []
    Resumes_File_Names = []
    Resumes = []
    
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
                Resumes_File_Names.append(i)
            except Exception as e:
                print(e)
                
        elif ext == "doc":
            print("This is DOC", i)
            try:
                text = extract_text_from_doc(i)
                text = text.replace('\n', ' ').replace('\r', ' ')
                Resumes.append(text)
                Resumes_File_Names.append(i)
            except Exception as e:
                print(e)
                
        elif ext == "docx":
            print("This is DOCX", i)
            try:
                text = docx2txt.process(i)
                text = text.replace('\n', ' ').replace('\r', ' ')
                Resumes.append(text)
                Resumes_File_Names.append(i)
            except Exception as e:
                print(e)

    for m, i in enumerate(Resumes):
        Resumes[m] = nltk.word_tokenize(Resumes[m])
        Resumes[m] = normalize(Resumes[m])
        Resumes[m] = ' '.join(map(str, Resumes[m]))

    jobfile = nltk.word_tokenize(jobfile)
    jobfile = normalize(jobfile)
    jobfile = ' '.join(map(str, jobfile))

    print("This is len Resumes : ", len(Resumes))
    print("#############################################################")
    print("\n\n")
    print("Printing Scores of all Resumes...")
    print("\n")
    result = semanticSearch(jobfile, Resumes)
    print("\n")
    print("Printing 1 Best Result.....")
    print("\n")
    print(result)
    print("\n\n")
    print("#########################################################")
    print(Final_Array)
    print("This is len Final_Array : ", len(Final_Array))
    print(Resumes_File_Names)
    print("This is len Resumes_File_Names : ", len(Resumes_File_Names))

    Z = [x for _, x in sorted(zip(Final_Array, Resumes_File_Names), reverse=True)]
    flask_return = []

    for n, i in enumerate(Z):
        name = getfilepath(i, resumes_dir)
        rank = n
        res = ResultElement(rank, name)
        flask_return.append(res)
    return flask_return

