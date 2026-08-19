# QBAN — Question Bank Asset Normalizer

A lightweight Node.js utility that automates the normalization of question and solution image assets from question-bank exports.

## Overview

The existing workflow for question-bank preparation relies on manually taking screenshots from the master question-paper PDF and renaming them sequentially:

```text
Q1.png
S1.png
Q2.png
S2.png
...
```

However, the platform already provides a ZIP containing individual question and solution images. The main problem is that those images have randomized filenames and are not stored in a useful human-readable order. 

QBAN uses the Excel metadata as the mapping layer between those randomized filenames and the required display order. Instead of taking new screenshots, it follows this workflow:

```text
Excel metadata + ZIP assets
          ↓
      Parse metadata
          ↓
      Extract ZIP
          ↓
     Map image names
          ↓
   Validate referenced files
          ↓
   Rename to Q1 / S1 / Q2 / S2...
          ↓
      Generate QA report
          ↓
    Repackage cleaned assets
```

This directly addresses the manual screenshot-and-renaming workflow described in Task 03 of the screening assignment.

## What QBAN does

QBAN currently supports:

* Reading the question-bank Excel metadata.
* Using **Display Order\*** to determine question numbering.
* Reading the **Question Image** and **Sol Image** columns.
* Extracting the supplied ZIP automatically.
* Renaming question images to `Q<number>.png`.
* Renaming solution images to `S<number>.png`.
* Validating the randomized filename hash against the `QBG Question id`.
* Detecting missing question or solution images.
* Detecting existing destination filenames.
* Continuing the batch when individual assets are missing.
* Running in dry-run mode without modifying files.
* Generating an HTML validation report.
* Creating a cleaned ZIP containing the normalized assets.

The implementation reads the first worksheet from the supplied workbook and converts it into row data for processing.

## Why this improves the original workflow

The original process requires an employee to open the master PDF, find each question and solution, take screenshots manually, rename every screenshot, and repeat this for the full paper.

QBAN instead uses the files that already exist in the exported batch. The Excel file acts as the mapping source, while the ZIP provides the actual image assets. **No new screenshots are required.**

This makes the workflow:

* **Manual screenshot workflow:** PDF → find question → screenshot → rename → repeat
* **QBAN workflow:** Excel + ZIP → automatic mapping → validation → normalized assets

The goal is not to recreate content from the PDF, but to make the existing exported assets usable.

## Validation and Data Integrity

QBAN performs more than a simple rename operation.

### Hash validation
The original filenames contain an identifier such as:
* `QUES_ENG_<hash>.png`
* `SOLU_ENG_<hash>.png`

QBAN extracts that identifier and compares it with the `QBG Question id` value from the Excel metadata. If they do not match, the asset is not silently treated as correct. Instead, the mismatch is recorded as a warning in the generated report.

### Missing files
If an image referenced by the Excel file cannot be found inside the ZIP, QBAN records the asset as missing and continues processing the remaining rows instead of stopping the entire batch.

### Existing destination files
If a target name such as `Q12.png` or `S12.png` already exists, the tool records a warning before replacing it during a normal run.

### Dry-run mode
For cases where the user wants to review the intended operations first, QBAN supports a dry-run flag:
```bash
node rename.js --excel "path/to/metadata.xlsx" --zip "path/to/images.zip" --dry-run
```
In dry-run mode:
* The ZIP is still read and inspected.
* The expected renames are displayed.
* Validation is still performed.
* No image rename is committed.
* The cleaned ZIP is not generated.

## QA Report

After processing, QBAN generates a `report.html` file. The report provides a row-by-row summary including:

* Question number
* Question image status
* Solution image status
* Overall status
* Warnings and validation details

It also provides a batch-level summary showing the number of questions processed and the number of rows with warnings. This makes it possible to review the result without manually inspecting every renamed file.

## Output

A successful run produces an output directory similar to:

```text
QBAN_Output/
├── Q1.png
├── S1.png
├── Q2.png
├── S2.png
├── ...
├── Cleaned_Images.zip
├── report.html
└── temp_extracted/
```

The cleaned ZIP contains the normalized image assets, while `report.html` provides the verification record.

## Requirements

* [Node.js](https://nodejs.org/)
* npm

The project uses:
* `xlsx` — Excel workbook parsing
* `adm-zip` — ZIP extraction and creation
* Node.js built-in `fs`, `path`, and `readline` modules

The main script is a local CLI utility and does not require a database or external API.

## Installation

Clone the repository and install the dependencies:

```bash
npm install
```

## Usage

### Interactive mode
Run:
```bash
node rename.js
```
The script will ask for the Excel metadata file and the ZIP asset archive. The default output directory is `./QBAN_Output/`. The script also accepts file paths by command line, which can be useful when dragging files into a terminal on supported systems.

### Command-line mode
```bash
node rename.js --excel "path/to/metadata.xlsx" --zip "path/to/images.zip"
```

### Custom output directory
```bash
node rename.js --excel "path/to/metadata.xlsx" --zip "path/to/images.zip" --output "./my-output"
```

### Dry run
```bash
node rename.js --excel "path/to/metadata.xlsx" --zip "path/to/images.zip" --dry-run
```

## Expected input structure

The Excel metadata should contain the fields used by the script, including:
* `Display Order*`
* `QBG Question id`
* `Question Image`
* `Sol Image`

The ZIP should contain the corresponding PNG assets referenced by the Excel file. The script expects the ZIP itself as input; the user does not need to manually extract it first.

## Edge cases handled

QBAN is designed to continue processing when individual assets are imperfect. Examples include:
* Missing Excel file
* Missing ZIP file
* A folder supplied instead of a ZIP
* An unsupported ZIP extension
* Missing image references
* Missing files inside the ZIP
* Missing display-order values
* Filename hash mismatches
* Existing destination filenames

Warnings are retained in the generated report so that the batch does not silently appear successful when some assets require attention.

## Design approach

The main design decision was to reuse the data that already exists instead of recreating it. The ZIP already contains the required images, and the Excel file already describes which image belongs to which question. The tool therefore treats the Excel workbook as the mapping/ordering source and the ZIP as the source asset collection.

This avoids unnecessary image generation, keeps the workflow local, and makes the result easier to validate.

## Project structure

```text
.
├── rename.js
├── package.json
├── package-lock.json
├── .gitignore
└── QBAN_Output/        # generated locally, ignored by Git
```

## Task context

This project was developed for **Task 03 — Fix a Broken Workflow** of the Physics Wallah Internship Screening Assignment.

The task asks whether the existing ZIP assets can replace the manual screenshot workflow and, if so, to automate the production of correctly named question and solution files. 

The implementation goes a little beyond simple renaming by also providing validation, dry-run support, missing-file handling, and a QA report so the resulting asset set can be reviewed before being used downstream.

## Author

Built as part of the Physics Wallah Internship Screening Assignment.
