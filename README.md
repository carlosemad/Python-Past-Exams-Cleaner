# Past Exams Cleaner

A lightweight, automated Python tool designed to sanitize academic `.docx` files by programmatically stripping out specific solution blocks or instructional content while preserving 100% of the original complex formatting.

## 🚀 The Problem & Solution
During exam preparation, students often need clean copies of past papers to practice effectively. Manually deleting solutions or headers from hundreds of pages is highly repetitive and prone to human error. 

**Past Exams Cleaner** automates this workflow. It parses Microsoft Word documents, identifies target blocks (like bold subheadings or specific text markers), and removes them without breaking the document's native XML styling and structural integrity.

## ✨ Key Features
* **Automated Content Redaction:** Scans documents for user-defined triggers to delete content.
* **100% Style Preservation:** Leverages advanced handling of the `python-docx` library to keep fonts, tables, margins, and complex alignments perfectly intact.
* **Optimized Local Execution:** Built as a pure-Python command-line utility for speed and offline security.

## 🛠️ Tech Stack
* **Language:** Python 3.x
* **Core Library:** `python-docx` (for manipulating OpenXML Word files)
* **Environment:** Linux / Windows Terminal

## 📦 Installation & Setup

1. **Clone the repository:**
   ```bash
   git clone [https://github.com/your-username/past-exams-cleaner.git](https://github.com/your-username/past-exams-cleaner.git)
   cd past-exams-cleaner
   ```

## License

[MIT](LICENSE). Copyright (c) 2026 Carlos Habib.
