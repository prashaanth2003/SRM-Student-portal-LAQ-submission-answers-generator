usage guide step by step guide: https://drive.google.com/drive/folders/1V12h19xEJ70QH5Ry8iD17m7tESr-kHsX?usp=sharing

<img width="868" height="775" alt="WhatsApp Image 2026-12-02 at 10 35 18 PM" src="https://github.com/user-attachments/assets/8a44c225-bd63-4144-b43c-e2c4aaae80ab" />


# SRM-Student-portal-LAQ-submission-answers-generator
Upload Your TLM and Question answer will be generated without any ai and time saving fully local python code open source created by vibe coding on gemini

# Offline TLM Long-Answer Word Generator (`.docx`)

A 100% local, offline Python application that converts Teaching Learning Material (TLM) documents and an assignment question into a professionally formatted Microsoft Word (`.docx`) long answer—**with zero AI or external API calls**.

## Key Features

- **Multi-Format TLM Support:** Accepts `.zip` archives (automatically extracting `.html`/`.htm` files inside, including nested folders, plus `.pdf`, `.docx`, `.txt`, and `.md`), standalone `.html`/`.htm`, `.pdf`, `.docx`, `.txt`, and `.md` files.
- **100% Offline Rule-Based Engine:** Uses deterministic BM25 ranking, heading/bigram weighting, and structural section extraction—no internet connection, API keys, or LLMs required.
- **Academic Word Formatting:** Generates `.docx` files with:
  - **Typography:** Times New Roman (`17 pt` centered bold title, `10.5 pt` italic subtitle, `14 pt` Heading 1, `12 pt` Heading 2, `12 pt` justified body text with `1.35` line spacing and `8 pt` paragraph spacing).
  - **Margins:** `0.72"` top/bottom and `0.85"` left/right.
  - **Built-in Color Themes:** `classic_academic` (`#365F91` / `#4F81BD`) and `executive_navy` (`#1B365D` / `#334155`).
  - **Styled Tables & Callouts:** Assignment question highlight box, `Table Grid` comparative summary tables with shaded headers and zebra rows (`#F8FAFC`), plus running headers and dynamic Word page numbers.
- **Template Style Cloning:** Optionally upload any reference `.docx` file to automatically inspect and clone its margins, font, heading sizes/colors, and table header shading.
- **Automatic Keyword File Naming:** Names the exported `.docx` file using the core keywords from your question (e.g., *"What is Break-Even Analysis?"* -> `Break_Even_Analysis.docx`).
- **Dual Interface:** Includes both a local **Desktop GUI** (`tkinter`) and a **Command-Line Interface (CLI)**.

## Requirements

- Python `3.9` – `3.14`
- Dependencies listed in `requirements.txt` (`python-docx`, `pdfplumber`, `pypdf`)

## Installation

```bash
git clone https://github.com/<YOUR_USERNAME>/<YOUR_REPO_NAME>.git
cd <YOUR_REPO_NAME>
pip install -r requirements.txt
```

## Usage

### 1. Desktop GUI (Recommended)

Launch the file-upload window with no arguments:

```bash
python tlm_long_answer_generator.py
```

1. Click **Browse TLM...** and upload one or more TLM files (`.zip`, `.html`, `.htm`, `.pdf`, `.docx`, `.txt`, or `.md`).
2. Paste your assignment question (or leave it blank to structure the full TLM).
3. *(Optional)* Select a reference `.docx` template to clone its exact formatting.
4. Choose a color theme (`classic_academic` or `executive_navy`) and depth (`standard`, `comprehensive`, or `exhaustive`).
5. Click **Generate Formatted Word Document (.docx)**.

### 2. Command-Line Interface (CLI)

**From a `.zip` TLM (auto-named from question keywords in the ZIP's folder):**

```bash
python tlm_long_answer_generator.py --tlm "Unit2_TLM.zip" --question "Compare centralization and decentralization along with span of control."
```

**From an `.html` TLM saved into a specific output folder:**

```bash
python tlm_long_answer_generator.py --tlm "chapter1.html" --question "What is Break-Even Analysis?" --output "./answers/"
```

**Clone formatting from a reference `.docx` template:**

```bash
python tlm_long_answer_generator.py --tlm "Unit1_TLM.zip" --question "Explain horizontal and vertical financial statement analysis." --template "Reference_Template.docx" --preset executive_navy --depth comprehensive
```

### CLI Options

| Flag | Description | Default |
|---|---|---|
| `--tlm` | One or more TLM file paths (`.zip`, `.html`, `.htm`, `.pdf`, `.docx`, `.txt`, `.md`). Omit to open GUI. | *(Launches GUI)* |
| `--question`, `-q` | Assignment question to answer. Omit to generate a full guide from the TLM. | `""` |
| `--output`, `-o` | Output folder or explicit `.docx` file path. Omit to auto-name from question keywords. | Auto-named in TLM folder |
| `--preset` | Built-in formatting preset (`classic_academic` or `executive_navy`). | `classic_academic` |
| `--template` | Optional reference `.docx` file to inspect and clone styles from. | `None` |
| `--depth` | Section coverage depth (`standard`, `comprehensive`, or `exhaustive`). | `comprehensive` |

## Project Structure

```text
.
├── tlm_long_answer_generator.py   # Main offline GUI & CLI application
├── requirements.txt               # Python package dependencies
├── README.md                      # Project documentation
└── .gitignore                     # Git ignore rules
```
