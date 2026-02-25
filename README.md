# B9AI006 — Natural Language Processing | CA1

**Module:** B9AI006 Natural Language Processing
**Programme:** MSc Artificial Intelligence — Dublin Business School

---

## Repository Structure

```
├── Task1/
│   └── NLP_Paper_Critique.docx        # Task 1: Research paper critique
│
└── Task2/
    ├── code/
    │   ├── blog_gender_classifier.ipynb          # Main notebook (source)
    │   ├── blog_gender_classifier_executed.ipynb # Executed notebook with outputs
    │   ├── verify_results.py                      # Standalone results verification script
    │   └── generate_report.py                     # Report generation script (python-docx)
    └── report/
        └── Task2_CRISP_DM_Report.docx             # CRISP-DM written report
```

## Task 2 Summary

**Dataset:** Blog Gender Balanced (2,600 entries, 50/50 F/M)
**Task:** Binary gender classification from blog text
**Framework:** CRISP-DM methodology

### Results

| Model | Representation | Test Accuracy |
|---|---|---|
| Multinomial NB | TF-IDF Char (3,5)-gram | **72.31%** |
| Linear SVM | TF-IDF Word (1,2)-gram | 71.73% |
| Logistic Regression | TF-IDF Char (3,5)-gram | 71.35% |

### Dependencies
```
pip install scikit-learn nltk pandas openpyxl matplotlib seaborn wordcloud joblib python-docx
```

> Note: The dataset file (`.xlsx`) is not included in this repository as it is provided by the college.
> Place `B9AI006 - BLOG GENDER BALANCED.xlsx` in the same directory as the notebook before running.
