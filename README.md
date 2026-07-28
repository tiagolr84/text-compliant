# Text Compliant

A command-line checker for document submissions. It reports:

- body word count against a configurable limit;
- whether body paragraphs use relative double spacing;
- whether a supplied author name appears in the document;
- whether the final paragraph resembles a signature.

DOCX files are supported directly. DOC, ODT, and RTF files can also be checked
when [LibreOffice](https://www.libreoffice.org/) is installed.

## Installation

Python 3.9 or newer is recommended.

```bash
python3 -m pip install -r requirements.txt
```

## Usage

```bash
python3 document_submission_checker.py ./submissions
```

Useful options:

```bash
python3 document_submission_checker.py ./submissions \
  --word-limit 3000 \
  --author "Jane Smith" \
  --output results.csv
```

By default, the first non-empty paragraph is treated as a title and excluded
from the word count and spacing check. Pass `--include-title` to include it.

The checker writes a CSV report inside the submissions directory unless an
absolute output path is supplied.
