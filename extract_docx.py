from docx import Document

doc = Document('/vercel/sandbox/uploads/Project Report correction3.docx')

for para in doc.paragraphs:
    print(para.text)
