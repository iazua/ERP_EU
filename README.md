# GenAI Comments Processing & Classification

This repository contains two Python pipelines designed to process operational support comments stored in Excel files using a **local GenAI model served by LM Studio**.

The solution is split into two stages:

1. **GenAI Comment Rewriting**
   - Reads raw comments from Excel
   - Sends each comment to a local LLM running in **LM Studio**
   - Produces a short, normalized, dashboard-friendly English summary

2. **GenAI / Hybrid Comment Classification**
   - Reads the output of the first stage
   - Uses the generated summary (`genai_comment_en`) as the classification input
   - Assigns a business category to each comment

---

## Project Goals

This project was built to make raw customer or operational notes easier to:

- read
- standardize
- summarize
- classify
- visualize in dashboards and tables

Typical source comments may include:

- abbreviations
- multilingual text
- noise such as dates, names, IDs, amounts, or long operational descriptions

The GenAI layer converts those comments into short, consistent summaries that are easier to consume analytically.

---

## Repository Contents

```text
.
├── genai_excel_comment_rewriter.py
├── genai_classify_comments_excel.py
├── README.md
└── artifacts / input-output files (optional)
```

### `genai_excel_comment_rewriter.py`
Processes an Excel file containing raw comments and generates a new column with a normalized summary.

### `genai_classify_comments_excel.py`
Takes the GenAI summary column and classifies each row into a business category.

---

## Expected Input Data

The first script expects an Excel file with at least these columns:

- `Customer Number`
- `Latest User Notes`

Example:

| Customer Number | Latest User Notes |
|---|---|
| 10001 | cust adv still not wrkng after update, pending rev by ops |
| 10002 | payment received and case closed |

---

## Stage 1: GenAI Comment Rewriting

### Purpose

Convert noisy raw comments into a clean, concise, standardized English summary.

### Example

**Input**

```text
cust adv still not wrkng after update, pending rev by ops
```

**Output**

```text
Issue still unresolved and pending internal review.
```

### Output column

The script adds a new column:

- `genai_comment_en`

Optional helper/error column:

- `genai_error`

---

## Stage 2: Comment Classification

### Purpose

Classify the generated summary (`genai_comment_en`) into one business category.

### Current categories

- `PTP`
- `Work in progress`
- `Not resolved`
- `Cleared`

### Business logic

#### `PTP`
Used only when the comment indicates a **promise to pay / payment commitment**.

Examples:
- customer will pay tomorrow
- payment commitment received
- promised to pay

#### `Work in progress`
Used when the issue is **actively being reviewed, investigated, or handled internally** by the responsible team.

Examples:
- under review
- being investigated
- handled internally
- assigned to responsible team

#### `Not resolved`
Used when **no concrete response or resolution has been provided** and the comment **cannot** be classified as `Work in progress`.

Examples:
- unresolved issue
- no concrete answer
- still unresolved
- issue remains open

#### `Cleared`
Used only when:
- the money has been received, or
- the case is explicitly closed

Examples:
- payment received
- funds received
- case closed

---

## End-to-End Workflow

```text
Raw Excel file
   ↓
GenAI rewriting script
   ↓
Excel with genai_comment_en
   ↓
Classification script
   ↓
Excel with final business category
```

---

## Requirements

### Python
Recommended:
- Python 3.11+

### Python packages
Install the required libraries in your virtual environment:

```bash
python -m pip install openai pandas openpyxl
```

---

## LM Studio Requirements

This project assumes:

- LM Studio is installed locally
- a local model is loaded and available through the LM Studio server
- the server is running at:

```text
http://localhost:1234/v1
```

### Example validated model

```text
qwen/qwen2.5-vl-7b
```

### Example model check

```python
from openai import OpenAI

client = OpenAI(
    base_url="http://localhost:1234/v1",
    api_key="lm-studio"
)

models = client.models.list()
for m in models.data:
    print(m.id)
```

---

## Script 1: How to Run the Comment Rewriter

### Input configuration
Inside `genai_excel_comment_rewriter.py`, update:

```python
INPUT_FILE = "raw_comments.xlsx"
OUTPUT_FILE = "raw_comments_genai_output.xlsx"
MODEL_NAME = "qwen/qwen2.5-vl-7b"
```

### Run

```bash
python genai_excel_comment_rewriter.py
```

### Output
A new Excel file will be created, for example:

```text
raw_comments_genai_output.xlsx
```

With additional column:

- `genai_comment_en`

---

## Script 2: How to Run the Classifier

### Input configuration
Inside `genai_classify_comments_excel.py`, update:

```python
INPUT_FILE = "raw_comments_genai_output.xlsx"
OUTPUT_FILE = "raw_comments_genai_classified.xlsx"
MODEL_NAME = "qwen/qwen2.5-vl-7b"
```

### Run

```bash
python genai_classify_comments_excel.py
```

### Output
A new Excel file will be created, for example:

```text
raw_comments_genai_classified.xlsx
```

With additional columns:

- `category`
- `category_method`
- `category_error`

---

## Suggested Output Schema

After both scripts, your final table may look like this:

| Customer Number | Latest User Notes | genai_comment_en | category |
|---|---|---|---|
| 10001 | cust adv still not wrkng after update, pending rev by ops | Issue still unresolved and pending internal review. | Work in progress |
| 10002 | payment received and case closed | Payment received and case closed. | Cleared |
| 10003 | customer promised to pay next week | Payment commitment received. | PTP |

---

## Recommended Usage Notes

### Start small
Before processing a large production file:
- test with 20 to 50 rows
- validate quality manually
- adjust prompts or business rules if needed

### Review outputs
Even if the model performs well, always review a representative sample of outputs before using them in production dashboards.

### Keep prompts strict
For dashboard scenarios, short prompts and strict rules usually improve consistency.

---

## Typical Use Cases

- Dashboard table standardization
- Support note normalization
- Category tagging for operations teams
- Input simplification before ML / BI analysis
- Better readability for operational review

---

## Future Improvements

Possible next steps for this repository:

- confidence scoring for classifications
- rationale column for auditability
- Power BI integration
- batch performance optimization
- prompt versioning
- supervised classifier trained on reviewed labels
- end-to-end single pipeline

---

## Important Notes

- The quality of the final output depends heavily on the prompt and the local model.
- The current implementation is optimized for **operational comment summarization**, not for long-form document summarization.
- Classification logic should always be aligned with business definitions.
- If business rules change, update the classification prompt and keyword heuristics accordingly.

---

## Authoring Notes

This repository was designed for a workflow where:

1. raw comments are first standardized with GenAI
2. those standardized comments are then classified using business logic + local GenAI

This two-step structure generally performs better than classifying raw comments directly.

---
