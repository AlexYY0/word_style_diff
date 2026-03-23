# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Architecture

This project is a GUI-based Word document formatting comparator. It uses `customtkinter` for the user interface and `python-docx` to analyze and compare document styles.

### Core Components
- **`main.py`**: Handles the GUI application, drag-and-drop file functionality (`tkinterdnd2`), and orchestrates the comparison process.
- **`comparator.py`**: Contains the core logic for document analysis and comparison.
  - It resolves font and paragraph properties by considering both explicit run properties and inherited paragraph styles.
  - It builds a reference of style properties from a template document.
  - It compares a target document against the template's style reference, reporting discrepancies in font or paragraph properties.

## Development Tasks

### Running the Application
To run the application, execute:
```bash
python main.py
```

### Dependencies
The project relies on `customtkinter`, `python-docx`, and `tkinterdnd2`. Ensure they are installed in your environment (as indicated by the `venv` directory in the project).
