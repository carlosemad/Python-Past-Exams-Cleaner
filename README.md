# Past Exams Cleaner

A Python command-line tool that removes the "Solution:" blocks from GIU exam `.docx` files and leaves blank lines in their place, so the exam can be used for practice.

## Install

```bash
git clone https://github.com/carlosemad/Python-Past-Exams-Cleaner.git
cd Python-Past-Exams-Cleaner
pip install python-docx
```

## Use

Clean every `.docx` in a folder. Each result is saved beside the original as `<name>-cleaned.docx`:

```bash
python cleaner.py --folder path/to/folder
```

Clean one file:

```bash
python cleaner.py input.docx output.docx
```

| Option | What it does |
|---|---|
| `--blank-lines N` | Blank lines left for each answer (default 8) |
| `--pdf` | Also saves each result as a PDF. Needs LibreOffice |

## What it recognises

- "Solution:" headings in the "Heading 1" style
- "Solution:" as a normal paragraph, or at the end of a question

If a whole document is in italics, the tool removes the italics before cleaning it.

## License

[MIT](LICENSE). Copyright (c) 2026 Carlos Habib.
