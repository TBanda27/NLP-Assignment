import pandas as pd, re, warnings, numpy as np
warnings.filterwarnings('ignore')
import nltk
from nltk.corpus import stopwords
from nltk.stem import WordNetLemmatizer
from sklearn.feature_extraction.text import TfidfVectorizer, CountVectorizer
from sklearn.naive_bayes import MultinomialNB, ComplementNB
from sklearn.linear_model import LogisticRegression
from sklearn.svm import LinearSVC
from sklearn.model_selection import train_test_split, cross_val_score, StratifiedKFold
from sklearn.metrics import accuracy_score, classification_report, confusion_matrix

SEED = 42
lemmatizer = WordNetLemmatizer()
stop_words_list = set(stopwords.words('english'))

def preprocess(text):
    if not isinstance(text, str):
        return ''
    text = text.encode('ascii', errors='ignore').decode('ascii')
    text = text.lower()
    text = re.sub(r'http\S+|www\.\S+', '', text)
    text = re.sub(r'[^a-z\s]', ' ', text)
    text = re.sub(r'\s+', ' ', text).strip()
    tokens = text.split()
    tokens = [lemmatizer.lemmatize(w) for w in tokens
              if w not in stop_words_list and len(w) > 2]
    return ' '.join(tokens)

df = pd.read_excel('B9AI006 - BLOG GENDER BALANCED.xlsx')
df = df.dropna(subset=['BLOG'])
df['BLOG_CLEAN'] = df['BLOG'].apply(preprocess)
df = df[df['BLOG_CLEAN'].str.strip().str.len() > 0]

print(f"Records after cleaning: {len(df)}")

X_train, X_test, y_train, y_test = train_test_split(
    df['BLOG_CLEAN'], df['GENDER'],
    test_size=0.20, random_state=SEED, stratify=df['GENDER']
)
print(f"Train: {len(X_train)} | Test: {len(X_test)}")

# --- Representations ---
tfidf_word = TfidfVectorizer(analyzer='word', ngram_range=(1,2),
                              max_features=50000, min_df=2, sublinear_tf=True)
tfidf_char = TfidfVectorizer(analyzer='char_wb', ngram_range=(3,5),
                              max_features=50000, min_df=3, sublinear_tf=True)
bow = CountVectorizer(analyzer='word', ngram_range=(1,1),
                       max_features=20000, min_df=2)

X_tr_w = tfidf_word.fit_transform(X_train); X_te_w = tfidf_word.transform(X_test)
X_tr_c = tfidf_char.fit_transform(X_train); X_te_c = tfidf_char.transform(X_test)
X_tr_b = bow.fit_transform(X_train);        X_te_b = bow.transform(X_test)

cv = StratifiedKFold(n_splits=5, shuffle=True, random_state=SEED)

reps = {
    'TF-IDF Word (1,2)': (X_tr_w, X_te_w),
    'TF-IDF Char (3,5)': (X_tr_c, X_te_c),
    'BoW Unigram':        (X_tr_b, X_te_b),
}

models = {
    'Multinomial NB':      MultinomialNB(alpha=0.1),
    'Complement NB':       ComplementNB(alpha=0.1),
    'Logistic Regression': LogisticRegression(C=1.0, max_iter=1000, random_state=SEED),
    'Linear SVM':          LinearSVC(C=1.0, max_iter=3000, random_state=SEED),
}

print()
print(f"{'Representation':<22} {'Model':<22} {'CV Acc':>8} {'CV Std':>7} {'Test Acc':>10}")
print('-' * 72)

best_acc = 0
best_combo = None

for rep_name, (X_tr, X_te) in reps.items():
    for model_name, model in models.items():
        cv_scores = cross_val_score(model, X_tr, y_train, cv=cv,
                                     scoring='accuracy', n_jobs=1)
        model.fit(X_tr, y_train)
        test_acc = accuracy_score(y_test, model.predict(X_te))
        print(f"{rep_name:<22} {model_name:<22} {cv_scores.mean():>8.4f} "
              f"{cv_scores.std():>7.4f} {test_acc:>10.4f}")
        if test_acc > best_acc:
            best_acc = test_acc
            best_combo = (rep_name, model_name, model, X_te)

print()
print(f"=== BEST: {best_combo[1]} with {best_combo[0]} (Test Acc={best_acc:.4f}) ===")
print()
print(classification_report(y_test, best_combo[2].predict(best_combo[3]),
                              target_names=['Female (F)', 'Male (M)']))

cm = confusion_matrix(y_test, best_combo[2].predict(best_combo[3]))
print("Confusion Matrix:")
print(cm)
