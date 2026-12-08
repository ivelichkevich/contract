import zipfile
import xml.etree.ElementTree as ET
import os

def extract_text(docx_path):
    with zipfile.ZipFile(docx_path, 'r') as z:
        xml = z.read('word/document.xml')
        root = ET.fromstring(xml)
        texts = [e.text for e in root.iter() if e.tag.endswith('}t') and e.text]
        return ' '.join(texts)

templates_dir = '/home/ihar/projects/java/contract/templates/'
for fname in sorted(os.listdir(templates_dir)):
    if fname.endswith('.docx'):
        path = os.path.join(templates_dir, fname)
        try:
            text = extract_text(path)
            print(f'=== {fname} ===')
            print(text)
            print()
        except Exception as e:
            print(f'Error reading {fname}: {e}')
            print()