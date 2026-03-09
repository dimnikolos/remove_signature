from docx import Document
from lxml import etree
import os
import sys

# Namespace for WordprocessingML
NSMAP = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}

def remove_sdt_blocks_by_alias(docx_path, alias_to_remove):
    # Load original document
    doc = Document(docx_path)
    ct_doc = doc._element  # CT_Document (root of document.xml)
    
    # Parse as lxml element
    xml_str = etree.tostring(ct_doc, encoding='utf-8')
    root = etree.fromstring(xml_str)

    # Remove SDT blocks matching alias
    removed_count = 0
    for sdt in root.xpath('.//w:sdt', namespaces=NSMAP):
        alias_el = sdt.xpath('./w:sdtPr/w:alias', namespaces=NSMAP)
        if alias_el:
            alias_val = alias_el[0].get(f"{{{NSMAP['w']}}}val")
            if alias_val and alias_val.lower() == alias_to_remove.lower():
                sdt.getparent().remove(sdt)
                removed_count += 1

    # Replace the document's XML with modified tree
    ct_doc.clear()  # Clears current content
    for child in root:
        ct_doc.append(child)

    # Save modified document
    base, ext = os.path.splitext(docx_path)
    new_path = f"{base}_protocol{ext}"
    doc.save(new_path)

    print(f"✅ Removed {removed_count} SDT(s) with alias '{alias_to_remove}'. Saved to: {new_path}")


# Usage
remove_sdt_blocks_by_alias(sys.argv[1], "signatures")
