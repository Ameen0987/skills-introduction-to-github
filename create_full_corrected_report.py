from docx import Document
from docx.shared import Pt, Inches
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

# Activities under 4 Ps
doc.add_heading('Activities Under the 4 Ps of the Marketing Mix', level=2)

doc.add_heading('Product Activities', level=3)
doc.add_paragraph('Product activities include policies and procedures relating to:')
p = doc.add_paragraph('Product variety, quality, features, design, brand name, packaging, sizes, services, warranties and returns', style='List Bullet')
p = doc.add_paragraph('Markets to sell – whom, where and in what quantity', style='List Bullet')
p = doc.add_paragraph('New product policy, R&D programmes', style='List Bullet')

doc.add_heading('Pricing Activities', level=3)
doc.add_paragraph('Pricing activities include policies and procedures relating to:')
p = doc.add_paragraph('List prices', style='List Bullet')
p = doc.add_paragraph('Discounts', style='List Bullet')
p = doc.add_paragraph('Allowances', style='List Bullet')
p = doc.add_paragraph('Payment period', style='List Bullet')
p = doc.add_paragraph('Credit terms', style='List Bullet')
doc.add_paragraph(
    'Generally, marketers consider the following factors while setting price: target customers, cost, competition, and social responsibility.'
)

doc.add_heading('Promotional Activities', level=3)
doc.add_paragraph('Promotional activities include policies and procedures relating to:')
p = doc.add_paragraph('Advertising: media mix, budget allocations and programme', style='List Bullet')
p = doc.add_paragraph('Personal selling: objectives, quality of sales force, cost level, level of motivation', style='List Bullet')
p = doc.add_paragraph('Promotion: special selling plans/devices directed at or through the trade. Forms of these devices are consumer promotions and trade promotions', style='List Bullet')
p = doc.add_paragraph('Publicity and public relations', style='List Bullet')

doc.add_heading('Place/Distribution Activities', level=3)
doc.add_paragraph(
    'Basically, place or distribution activities are used to transfer ownership to consumer and to place products, '
    'services, ideas at the right time and place. Distribution is made up of two components: physical distribution and channels of distribution.'
)

doc.add_heading('Physical Distribution', level=4)
doc.add_paragraph('Activities involved in moving products or services from producer to consumer are:')
p = doc.add_paragraph('Transportation', style='List Bullet')
p = doc.add_paragraph('Warehousing and storage', style='List Bullet')
p = doc.add_paragraph('Order processing', style='List Bullet')
p = doc.add_paragraph('Inventory control', style='List Bullet')

doc.add_heading('Channels of Distribution', level=4)
doc.add_paragraph('Channels of distribution are the routes taken by goods from producer to consumer. It includes:')
p = doc.add_paragraph('Types of intermediaries', style='List Bullet')
p = doc.add_paragraph('Channel design', style='List Bullet')
p = doc.add_paragraph('Location of outlets', style='List Bullet')
p = doc.add_paragraph('Channel remuneration', style='List Bullet')
p = doc.add_paragraph('Dealer-principal relations', style='List Bullet')

doc.add_paragraph(
    'In brief, the four \'ingredients\' in the mix are interrelated. These are also known as marketing decision variables.'
)

# Factors Affecting Marketing Mix
doc.add_heading('FACTORS AFFECTING THE MARKETING MIX', level=2)

doc.add_heading('Market Factors', level=3)
doc.add_paragraph(
    'Market factors are those on which the company has no direct control but they affect the working of the market programme. '
    'They are the consumer behaviour, competition, pattern of the distribution system and government control.'
)

doc.add_heading('Marketing Factors', level=3)
doc.add_paragraph(
    'These are the factors which the company has direct control over. They are product planning, brand policy, '
    'distribution channel, personnel selling policy, sales promotion and market research.'
)

doc.add_paragraph(
    'The market factors influence the company such that it has no control over their products. It loses its independence '
    'regarding fixing a price for their products. Vallhabha Dairy is also facing market factors such that it has no power '
    'to fix a price particularly outside the state. Within the state, the dairy can fix price according to the member '
    'cooperative society union.'
)

# Marketing Mix in Vallhabha Dairy
doc.add_page_break()
doc.add_heading('MARKETING MIX IN VALLHABHA DAIRY', level=2)

doc.add_paragraph(
    'Marketing of milk is one of the important operations in the dairy industries as this will fetch immediate revenue '
    'and at the same time meet the requirement of consumers. It is very important that the milk distribution should reach '
    'the consumer in time and with full assurance of quality.'
)

doc.add_paragraph(
    'Vallhabha Dairy, Guntur is unique in the country in processing best quality of milk, besides the advanced dairy '
    'farming practices adopted. It has a close network of chilling centers operated with modern technology. This dairy '
    'produces superior quality products, which have earned good reputation in certain Gulf countries also. Vallhabha Dairy '
    'has a well-equipped laboratory, which looks after quality control ensuring superior quality products to the market.'
)

doc.add_heading('Milk Composition', level=3)
doc.add_paragraph(
    'Milk is a very complex composition. Its constituents are like chlorides, sodium and potassium and molecular particles '
    'mixing up with the liquid solution. Milk constituents are mainly divided into three groups namely:'
)
p = doc.add_paragraph('Water', style='List Bullet')
p = doc.add_paragraph('Fat', style='List Bullet')
p = doc.add_paragraph('Solids (S.N.F)', style='List Bullet')

doc.add_paragraph(
    'The constituents other than water are called total solids (TS). Total solids minus butterfat are called '
    'solids-not-fat (S.N.F). All the constituents except the fat are known as the milk serum.'
)

doc.add_heading('Marketing Department', level=3)
doc.add_paragraph(
    'The marketing department in Vallhabha Dairy is under the control of the marketing officer. The assistant marketing officer, '
    '19 supervisors and 48 other executive staff assist him for distribution and sale of milk and milk products.'
)

doc.add_paragraph(
    'The dairy is selling liquid milk in polythene pouches to the consumers in Guntur and its nearest places. For the bulk '
    'consumers like hospitals, hotels etc., the dairy is supplying milk in cans. The dairy is selling milk to all government '
    'hospitals, student hostels, canteens, and jails etc.'
)

