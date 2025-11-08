from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Create a new Document
doc = Document()

# Set default font
style = doc.styles['Normal']
font = style.font
font.name = 'Times New Roman'
font.size = Pt(12)

# Title Page
title = doc.add_heading('PROJECT REPORT', 0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

subtitle = doc.add_heading('MARKETING MIX AT VALLHABHA MILK PRODUCTS', level=1)
subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER

doc.add_page_break()

# CHAPTER 1
doc.add_heading('CHAPTER - 1', 0)
doc.add_heading('THEORETICAL FRAMEWORK', level=1)

doc.add_heading('The Concept of Marketing Mix', level=2)
doc.add_paragraph(
    'Marketing mix is the set of controllable tactical marketing tools – product, price, place and promotion – '
    'that the firm blends to produce the response it wants in the target market. Marketing mix consists of '
    'everything the firm can do to influence the demand for its product.'
)

doc.add_heading('Elements of Marketing Mix', level=2)
doc.add_paragraph(
    'The four basic elements viz. product, price, promotion and place constitute the marketing mix. '
    'These four elements called 4 Ps are used for grouping different marketing activities under these heads. '
    'Therefore, the marketing mix consists of the following four major activities usually referred to as elements of marketing mix:'
)

# Product
doc.add_heading('Product', level=3)
doc.add_paragraph(
    'Product means the goods and service combinations the company offers to the target market and activities '
    'relating to the product services etc.'
)

# Price
doc.add_heading('Price', level=3)
doc.add_paragraph(
    'It is the amount of money the customer pays to obtain the product.'
)

# Place
doc.add_heading('Place', level=3)
doc.add_paragraph(
    'Place includes company activities that make the product available to the target consumer, '
    'i.e., delivery/distribution of product.'
)

# Promotion
doc.add_heading('Promotion', level=3)
doc.add_paragraph(
    'Promotion means those activities the company undertakes to communicate and promote its product to the target market.'
)

doc.add_paragraph(
    'An effective marketing programme blends all the elements of the marketing mix into a coordinated way to achieve '
    'the company\'s marketing objective by delivering value to the customer. The marketing mix constitutes the company\'s '
    'practical toolkit for establishing strong positioning in target markets.'
)

doc.add_paragraph(
    'It may be noted here that the 4 Ps represent the seller\'s view of the marketing tools available for influencing buyers. '
    'From a consumer viewpoint, each marketing tool is designed to deliver a customer benefit. According to one marketing expert, '
    'the companies should view the four Ps in terms of the customers\' four Cs: Customer solution, Cost, Convenience, and Communication.'
)

