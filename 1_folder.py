import os
import pandas as pd
from pptx import Presentation
from pptx.util import Pt
from PIL import Image
import comtypes.client

def create_certificate(name):
    print(f"Creating certificate for: {name}")  # Print the name being processed
    # Load the certificate template
    prs = Presentation('certificate_template.pptx')

    # Replace the name field in the template with the user's name
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    if '[name]' in paragraph.text:
                        paragraph.text = paragraph.text.replace('[name]', name)
                        paragraph.font.name = 'Montserrat Bold'
                        paragraph.font.size = Pt(32)
                        paragraph.font.bold = True

    # Save the updated certificate as a PowerPoint document with the user's name as the filename
    filename = f'{name}_certificate.pptx'
    prs.save(filename)

    # Convert PPTX to PNG image
    png_filename = f'{name}_certificate.png'

    powerpoint = comtypes.client.CreateObject("Powerpoint.Application")
    presentation = powerpoint.Presentations.Open(os.path.abspath(filename))
    presentation.Export(os.path.abspath(png_filename), "PNG")
    presentation.Close()

    # Quit PowerPoint application
    powerpoint.Quit()

# Load the Excel file containing the usernames
df = pd.read_excel('certificates.xlsx')

# Generate certificates and convert to images for each user
for index, row in df.iterrows():
    name = row['usernames']
    create_certificate(name)
