from pptx import Presentation

# Create a presentation object
presentation = Presentation()

# Slide 1: Title Slide
slide_1 = presentation.slides.add_slide(presentation.slide_layouts[0])
title = slide_1.shapes.title
subtitle = slide_1.placeholders[1]

title.text = "Sanitation and Housing in Nigeria"
subtitle.text = "An Overview"

# Slide 2: Definitions
slide_2 = presentation.slides.add_slide(presentation.slide_layouts[1])
slide_2.shapes.title.text = "Definitions"
content_2 = slide_2.placeholders[1]
content_2.text = "Sanitation refers to the provision of facilities and services for the safe disposal of human urine and feces. Housing refers to the physical structures that provide shelter and living space for individuals and families."

# Slide 3: Global Perspective
slide_3 = presentation.slides.add_slide(presentation.slide_layouts[1])
slide_3.shapes.title.text = "Global Perspective"
content_3 = slide_3.placeholders[1]
content_3.text = "Globally, over 2 billion people lack access to safely managed sanitation services. Housing shortages affect millions worldwide, exacerbating issues linked to poverty and underdevelopment."

# Slide 4: Nigeria Statistics
slide_4 = presentation.slides.add_slide(presentation.slide_layouts[1])
slide_4.shapes.title.text = "Nigeria Statistics"
content_4 = slide_4.placeholders[1]
content_4.text = "In Nigeria, approximately 32 million people are without adequate sanitation facilities. Over 17 million housing units are needed to meet the current demand."

# Slide 5: Housing Crisis
slide_5 = presentation.slides.add_slide(presentation.slide_layouts[1])
slide_5.shapes.title.text = "Housing Crisis"
content_5 = slide_5.placeholders[1]
content_5.text = "The housing crisis in Nigeria is driven by rapid urbanization, population growth, and inadequate housing policies, leading to the proliferation of slums."

# Slide 6: Cultural Context
slide_6 = presentation.slides.add_slide(presentation.slide_layouts[1])
slide_6.shapes.title.text = "Cultural Context"
content_6 = slide_6.placeholders[1]
content_6.text = "Cultural perceptions of housing and sanitation vary widely; traditional practices impact modern solutions, as communal living is common in many areas."

# Slide 7: Legal Context
slide_7 = presentation.slides.add_slide(presentation.slide_layouts[1])
slide_7.shapes.title.text = "Legal Context"
content_7 = slide_7.placeholders[1]
content_7.text = "Legal frameworks governing sanitation and housing in Nigeria are often weak, leading to inadequate enforcement and policy gaps that hinder access to services."

# Slide 8: Interconnections with Other Challenges
slide_8 = presentation.slides.add_slide(presentation.slide_layouts[1])
slide_8.shapes.title.text = "Interconnections with Other Challenges"
content_8 = slide_8.placeholders[1]
content_8.text = "Sanitation and housing interlink with issues such as health, education, and economic stability, creating a cycle of poverty and underdevelopment."

# Slide 9: Resources
slide_9 = presentation.slides.add_slide(presentation.slide_layouts[1])
slide_9.shapes.title.text = "Resources"
content_9 = slide_9.placeholders[1]
content_9.text = "Resources for improving sanitation and housing are available through governmental and non-governmental organizations, partnerships, and community initiatives."

# Slide 10: References
slide_10 = presentation.slides.add_slide(presentation.slide_layouts[1])
slide_10.shapes.title.text = "References"
content_10 = slide_10.placeholders[1]
content_10.text = "1. World Health Organization. (2020). Sanitation and Health. \n2. UN-Habitat. (2019). Housing for All. \n3. National Bureau of Statistics, Nigeria (2021). Housing Data."

# Save the presentation
presentation.save('Sanitation_and_Housing_Nigeria.pptx')