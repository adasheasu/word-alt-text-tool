# Word Document Alt Text Tool

A Python tool to add alternative text (alt text) to images in Microsoft Word documents (.docx files) for improved accessibility.

## Description

This tool processes Word documents and adds descriptive alt text to embedded images, making them accessible to screen readers and assistive technologies. It's particularly useful for educational materials like math teaching documents where equations are displayed as images.

## Features

- Automatically adds alt text to all images in a Word document
- Preserves the original document structure and formatting
- Supports custom alt text descriptions for different images
- Easy to extend with new image descriptions

## Requirements

- Python 3.6 or higher
- python-docx library

## Installation

1. Clone this repository:
```bash
git clone https://github.com/adasheasu/word-alt-text-tool.git
cd word-alt-text-tool
```

2. Install dependencies:
```bash
pip install -r requirements.txt
```

## Usage

1. Edit the `alt_texts` dictionary in `add_alt_text.py` to include your image filenames and their corresponding alt text descriptions.

2. Update the input and output paths in the script:
```python
input_path = 'path/to/your/document.docx'
output_path = 'path/to/output/document-with-alt-text.docx'
```

3. Run the script:
```bash
python3 add_alt_text.py
```

The script will create a new document with alt text added to all images.

## Example

```python
alt_texts = {
    'image1.png': 'Mathematical equation: 250 times (1 + 0.05/12)^5 = 255.25',
    'image2.png': 'Graph showing exponential growth over time',
    # Add more image descriptions as needed
}
```

## License

MIT License

## Contributing

Contributions are welcome! Please feel free to submit a Pull Request.
