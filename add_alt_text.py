#!/usr/bin/env python3
"""Script to add alt text to images in a Word document."""

from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
import os

# Alt text descriptions for each image
alt_texts = {
    'image1.png': 'Mathematical equation: 250 times the quantity 1 plus 0.05 divided by 12, raised to the 5th power, equals 255.25',
    'image2.png': 'Mathematical equation: 250 times the quantity 1 plus 0.05 divided by 12, raised to the 4th power, equals 254.19',
    'image3.png': 'Mathematical equation: 250 times the quantity 1 plus 0.05 divided by 12, raised to the 3rd power, equals 253.14',
    'image4.png': 'Mathematical equation: 250 times the quantity 1 plus 0.05 divided by 12, raised to the 0 power, equals 250.00',
    'image5.png': 'Mathematical equation: 250 times the quantity 1 plus 0.05 divided by 12, raised to the 1st power, equals 251.04',
    'image6.png': 'Future value of annuity formula: A equals PMT times the quantity, open bracket, the quantity 1 plus r divided by n, raised to the power nt, close quantity minus 1, close bracket, divided by the quantity r divided by n',
    'image7.png': 'Mathematical equation: 250 times the quantity 1 plus 0.05 divided by 12, raised to the 2nd power, equals 252.09',
    'image8.png': 'Annuity calculation: equals 250 times the quantity, open bracket, the quantity 1 plus 0.05 divided by 12, raised to the 6th power, minus 1, close bracket, divided by the quantity, open parenthesis, 1 plus 0.05 divided by 12, close parenthesis, minus 1, equals 1515.71',
    'image9.png': 'Sum of compound interest terms: 250 times the quantity, open bracket, the quantity 1 plus 0.05 divided by 12, raised to the 5th power, plus the quantity 1 plus 0.05 divided by 12, raised to the 4th power, plus the quantity 1 plus 0.05 divided by 12, raised to the 3rd power, plus the quantity 1 plus 0.05 divided by 12, raised to the 2nd power, plus the quantity 1 plus 0.05 divided by 12, raised to the 1st power, plus the quantity 1 plus 0.05 divided by 12, raised to the 0 power, close bracket'
}

def add_alt_text_to_images(docx_path, output_path):
    """Add alt text to all images in a Word document."""
    doc = Document(docx_path)

    # Counter for processed images
    images_processed = 0

    # Iterate through all elements in the document
    for element in doc.element.body.iter():
        # Look for drawing elements (images)
        if element.tag.endswith('}drawing'):
            # Find the blip element which contains the image reference
            for blip in element.iter():
                if blip.tag.endswith('}blip'):
                    # Get the relationship ID
                    embed = blip.get('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed')
                    if embed:
                        # Find the image in relationships
                        for rel in doc.part.rels.values():
                            if rel.rId == embed:
                                # Get the image filename
                                image_filename = os.path.basename(rel.target_ref)

                                if image_filename in alt_texts:
                                    # Find the docPr element (document properties) in the drawing
                                    for doc_pr in element.iter():
                                        if doc_pr.tag.endswith('}docPr'):
                                            # Set the title and description (alt text)
                                            doc_pr.set('title', alt_texts[image_filename])
                                            doc_pr.set('descr', alt_texts[image_filename])
                                            images_processed += 1
                                            print(f"Added alt text to: {image_filename}")
                                            break

    # Save the modified document
    doc.save(output_path)
    print(f"\nTotal images processed: {images_processed}")
    print(f"Document saved to: {output_path}")

if __name__ == '__main__':
    input_path = '/Users/alejandradashe/Downloads/MAT142-Unit4-Annuity.docx'
    output_path = '/Users/alejandradashe/Downloads/MAT142-Unit4-Annuity-with-alt-text.docx'

    add_alt_text_to_images(input_path, output_path)
