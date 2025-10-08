# Quick Start Guide

## Installation

1. **Install Dependencies**
   
   Run the installation script:
   ```bash
   install.bat
   ```
   
   Or manually install:
   ```bash
   pip install -r requirements.txt
   ```

## Usage

### Option 1: Command Line Interface (CLI)

Convert an HTML file to PowerPoint:

```bash
python html_to_ppt.py input.html output.pptx
```

**Example:**
```bash
python html_to_ppt.py example.html my_presentation.pptx
```

With verbose output:
```bash
python html_to_ppt.py example.html output.pptx -v
```

### Option 2: Graphical User Interface (GUI)

1. Run the GUI application:
   ```bash
   python html_to_ppt_gui.py
   ```
   
   Or double-click:
   ```
   run_gui.bat
   ```

2. Click "Browse..." to select your HTML file
3. Choose where to save the PowerPoint file
4. Click "Convert to PowerPoint"

### Option 3: Python API

Use in your own Python scripts:

```python
from html_to_ppt_converter import HTMLToPPTConverter

# Convert from file
converter = HTMLToPPTConverter()
converter.convert('input.html', 'output.pptx')

# Convert from HTML string
html_content = "<h1>Hello</h1><p>World</p>"
converter.convert_from_string(html_content, 'output.pptx')
```

## Testing

Try the example file:

```bash
python html_to_ppt.py example.html example_output.pptx
```

This will create a PowerPoint presentation from the included `example.html` file.

## Supported HTML Elements

- ✓ Headings (h1, h2, h3, h4, h5, h6)
- ✓ Paragraphs (p)
- ✓ Lists (ul, ol, li)
- ✓ Tables (table, tr, td, th)
- ✓ Images (img) - both local and remote URLs
- ✓ Divs and sections

## Tips

1. **Headings create new slides** - Each h1-h6 tag starts a new slide
2. **Tables get their own slide** - Complex tables are placed on dedicated slides
3. **Images are auto-scaled** - Images maintain aspect ratio and fit within slides
4. **Remote images work** - URLs starting with http:// or https:// are downloaded automatically
5. **Local images** - Use relative or absolute paths for local image files

## Troubleshooting

**Issue: Module not found**
- Solution: Run `install.bat` or `pip install -r requirements.txt`

**Issue: Image not loading**
- Solution: Check that image paths are correct (relative to HTML file location)

**Issue: Table formatting**
- Solution: Ensure your HTML table has proper `<tr>`, `<td>`, and `<th>` tags

## Examples

### Basic HTML
```html
<h1>My Presentation</h1>
<p>This is a paragraph.</p>
<ul>
  <li>Item 1</li>
  <li>Item 2</li>
</ul>
```

### With Table
```html
<h2>Data Table</h2>
<table>
  <tr>
    <th>Name</th>
    <th>Value</th>
  </tr>
  <tr>
    <td>Item 1</td>
    <td>100</td>
  </tr>
</table>
```

### With Image
```html
<h2>Image Example</h2>
<img src="image.png" alt="Description">
<img src="https://example.com/image.jpg" alt="Remote image">
```

## Need Help?

Check the full README.md for detailed documentation.
