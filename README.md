# HTML to PowerPoint Converter

A Python application that converts HTML files to PowerPoint presentations, preserving text, tables, and images.

## Features

- **Text Conversion**: Converts headings, paragraphs, and lists from HTML to PPT slides
- **Table Support**: Extracts and recreates HTML tables in PowerPoint
- **Image Handling**: Downloads and embeds images (both local and remote URLs)
- **Automatic Formatting**: Maintains structure and hierarchy from HTML

## Installation

1. Install the required dependencies:
```bash
pip install -r requirements.txt
```

## Usage

### Basic Usage

```bash
python html_to_ppt.py input.html output.pptx
```

### Python API

```python
from html_to_ppt_converter import HTMLToPPTConverter

converter = HTMLToPPTConverter()
converter.convert('input.html', 'output.pptx')
```

## Supported HTML Elements

- Headings (h1, h2, h3, h4, h5, h6)
- Paragraphs (p)
- Lists (ul, ol)
- Tables (table, tr, td, th)
- Images (img with src attribute)
- Divs and sections

## Example

An example HTML file (`example.html`) is included in the project for testing.

## Requirements

- Python 3.7+
- python-pptx
- beautifulsoup4
- lxml
- Pillow
- requests

## License

MIT License
