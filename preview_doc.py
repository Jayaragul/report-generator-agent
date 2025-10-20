from docx import Document

# Open the generated document
doc = Document('solar_energy_report.docx')

print("=" * 80)
print("GENERATED WORD DOCUMENT - CONTENT PREVIEW")
print("=" * 80)
print()

# Display first few paragraphs from each section
para_count = 0
max_paras = 50

for para in doc.paragraphs:
    if para_count >= max_paras:
        break
    
    text = para.text.strip()
    if text:
        # Check if it's a heading
        if para.style.name.startswith('Heading') or any(text.startswith(f"{i}.") for i in range(1, 20)):
            print(f"\n{'-' * 60}")
            print(f"{'[SECTION]'} {text}")
            print('-' * 60)
        else:
            # Print first 200 chars of content
            preview = text[:200] + "..." if len(text) > 200 else text
            print(preview)
        
        para_count += 1

print()
print("=" * 80)
print(f"Total paragraphs in document: {len(doc.paragraphs)}")
print("=" * 80)
