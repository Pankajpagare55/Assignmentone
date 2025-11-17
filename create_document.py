from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

# Create a new Document
doc = Document()

# Add the first paragraph
p1 = doc.add_paragraph()
p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
run1 = p1.add_run('Sandbox Environment: ')
run1.bold = True
run1.font.size = Pt(11)
run2 = p1.add_run('Your commands will get executed in a sandbox environment with Amazon linux 2023 with dnf package manager and node 22 runtime.If the project required python, Python 3 is available in the environment. Pip should be installed before proceeding with dependency installations')
run2.font.size = Pt(11)

# Add a blank line
doc.add_paragraph()

# Add the second paragraph
p2 = doc.add_paragraph()
p2.alignment = WD_ALIGN_PARAGRAPH.LEFT
run3 = p2.add_run('PROJECT CONTEXT: ')
run3.bold = True
run3.font.size = Pt(11)
run4 = p2.add_run('This is a Unknown project. ')
run4.font.size = Pt(11)
run5 = p2.add_run('IMPORTANT: ')
run5.bold = True
run5.font.size = Pt(11)
run6 = p2.add_run('You MUST create files and write code that are appropriate for Unknown ONLY. Use the correct file extensions, syntax, libraries, and conventions specific to Unknown. DO NOT mix languages or create files in a different programming language than Unknown.')
run6.font.size = Pt(11)

# Save the document
doc.save('/vercel/sandbox/document.docx')
print("Word document created successfully: document.docx")
