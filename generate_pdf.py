import os
from docxtpl import DocxTemplate
from docx2pdf import convert

# 1. Template Word file load karein
doc = DocxTemplate("template.docx")

# 2. Customer ki details (Naye customer par ise badlein)
context = {
    'consumer_name': 'Mr. Ravindra Kumar Choudhary',
    'address': 'H.No.-28, Kanchan Nagar, Awadhpuri, Bhopal',
    'mobile_no': '8965950721',
    'plant_capacity': '5.3 kWp',
    'quotation_no': '2026/Q-412',
    'date': '08/08/2026'
}

# 3. Word file me data fill karein
doc.render(context)
temp_word = "output_temp.docx"
doc.save(temp_word)

# 4. Word ko PDF me convert karein
print("PDF generate ho rahi hai...")
convert(temp_word, "Final_Quotation.pdf")

# 5. Extra temporary file delete karein
if os.path.exists(temp_word):
    os.remove(temp_word)

print("Success! Final_Quotation.pdf ban chuki hai.")