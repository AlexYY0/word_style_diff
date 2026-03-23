from docx import Document
from comparator import get_resolved_font_properties

def test_bold_detection(doc_path):
    doc = Document(doc_path)
    for i, p in enumerate(doc.paragraphs):
        if not p.text.strip(): continue
        print(f"Paragraph {i}: '{p.text.strip()[:20]}'")
        print(f"  Style: {p.style.name}")
        for j, run in enumerate(p.runs):
            if not run.text.strip(): continue
            props = get_resolved_font_properties(run, p)
            print(f"    Run {j}: '{run.text.strip()[:10]}'")
            print(f"      Run.font.bold: {run.font.bold}")
            print(f"      Resolved properties (size, name, color, bold, italic): {props}")

if __name__ == "__main__":
    # 需要用户提供一个测试文档路径
    test_bold_detection('C:/Users/EmperorWS/Desktop/论文.docx')
    # import sys
    # if len(sys.argv) > 1:
    #     test_bold_detection(sys.argv[1])
    # else:
    #     print("Please provide a path to a word document.")
