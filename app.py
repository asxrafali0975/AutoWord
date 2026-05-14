from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from data import data #data coming from 




# Convert text → dictionary

abbreviations = {}
lines = data.strip().split("\n")
for line in lines:
    line = line.replace("–", "-")  # normalize dash
    if "-" in line:
        key, value = line.split("-", 1)
        abbreviations[key.strip()] = value.strip()


# Create Word document & table

doc = Document()
table = doc.add_table(rows=len(abbreviations), cols=2) # here rows = size of dictionary

# Function to set borders
def set_table_borders(table):
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    tbl_borders = OxmlElement('w:tblBorders')

    for border_name in ['top','left','bottom','right','insideH','insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'),'single')
        border.set(qn('w:sz'),'4')
        border.set(qn('w:space'),'0')
        border.set(qn('w:color'),'000000')
        tbl_borders.append(border)

    tbl_pr.append(tbl_borders)

# Apply borders

set_table_borders(table)


#  Fill table with dictionary

for i, (abbr, full) in enumerate(abbreviations.items()):
    table.rows[i].cells[0].text = abbr
    table.rows[i].cells[1].text = full


#  Save document

doc.save(r"C:\Users\hp\Desktop\output.doc")
print("✅ Word table with borders and data created!")
