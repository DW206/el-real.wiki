I have created a clean menu and saved it as a Word document. You can download it using the link below:

El Real Menu

Next, I'll generate a QR code for online ordering and include it in the document. ​​


Analyzed

python

# Generate a QR code for the ordering URL
ordering_url = "https://DaWestLife.com/chosenlife"
qr_code_img = qrcode.make(ordering_url)

# Save the QR code image
qr_code_path = '/mnt/data/El_Real_QR_Code.png'
qr_code_img.save(qr_code_path)

qr_code_path

Result
'/mnt/data/El_Real_QR_Code.png'

I have generated a QR code for the ordering URL. You can download it using the link below:

El Real QR Code

Now, I will add the QR code to the Word document. ​​


Analyzed

python

from docx.shared import Inches

# Open the existing document
doc = Document(doc_path)

# Add QR code to the end of the document
doc.add_page_break()
doc.add_heading('Order Online', level=1).alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

qr_code_paragraph = doc.add_paragraph()
qr_code_run = qr_code_paragraph.add_run()
qr_code_run.add_picture(qr_code_path, width=Inches(2))
qr_code_paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

# Add the ordering URL below the QR code
url_paragraph = doc.add_paragraph()
url_run = url_paragraph.add_run(ordering_url)
url_run.bold = True
url_paragraph.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER

# Save the updated document
updated_doc_path = '/mnt/data/El_Real_Menu_with_QR_Code.docx'
doc.save(updated_doc_path)

updated_doc_path

Result
'/mnt/data/El_Real_Menu_with_QR_Code.docx'
I have added the QR code to the Word document. You can download the updated menu using the link below:

El Real Menu with QR Code

This document includes the menu along with a QR code for online ordering, making it easy to integrate with Go High Level and Lead Connector. Let me know if there's anything else you need! ​​







