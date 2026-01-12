# Track Changes and Comments Extractor

A Python tool to extract all track changes and comments from Microsoft Word DOCX files. The extracted data is displayed in the terminal and saved to a DOCX file.

**All processing is done locally - no external API calls or cloud services are used.**

## Features

- Extract track changes (insertions and deletions) with author, date, and content
- Extract comments with author, date, comment text, and referenced text
- Display formatted output in the terminal
- Generate a professionally formatted DOCX report

## Requirements

- Python 3.11+
- UV package manager

## Installation

1. Clone or navigate to the project directory
2. Install dependencies:
   ```bash
   uv sync
   ```

## Usage

Extract track changes and comments from a DOCX file:

```bash
uv run extract.py path/to/your/document.docx
```

### Example

```bash
uv run extract.py confidential_document.docx
```

### Output

The tool generates two outputs:

1. **Terminal Output**: Formatted display of all track changes and comments
2. **DOCX File**: `output_extracted_changes.docx` containing a professional report with tables

## Privacy & Security

- All processing happens locally on your machine
- No data is sent to external services
- No cloud APIs are used
- Perfect for confidential documents

## Development

### Running Code Quality Checks

```bash
# Format code
uv run ruff format .

# Lint code
uv run ruff check .

# Type check
uv run mypy extract.py --ignore-missing-imports
```

## License

This project is open source.
