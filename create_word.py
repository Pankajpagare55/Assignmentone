from docx import Document

# Create a new Document
doc = Document()

# Add the exact text as paragraphs
doc.add_paragraph('Sandbox Environment: Your commands will get executed in a sandbox environment with Amazon linux 2023 with dnf package manager and node 22 runtime.If the project required python, Python 3 is available in the environment. Pip should be installed before proceeding with dependency installations')

doc.add_paragraph('PROJECT CONTEXT: This is a Unknown project. IMPORTANT: You MUST create files and write code that are appropriate for Unknown ONLY. Use the correct file extensions, syntax, libraries, and conventions specific to Unknown. DO NOT mix languages or create files in a different programming language than Unknown.')

# Save the document
doc.save('output.docx')