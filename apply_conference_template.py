from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

ROOT = Path(r"E:\SeniorProject")
SOURCE = ROOT / "GitLab_PhotoFinder_IEEE_Report.docx"
OUTPUT = ROOT / "GitLab_PhotoFinder_IEEE_Conference_Report.docx"


def set_font(font, size=10, bold=False, italic=False, name="Times New Roman"):
    font.name = name
    font.size = Pt(size)
    font.bold = bold
    font.italic = italic


def set_columns(section, count=2, space_twips=720):
    sect_pr = section._sectPr
    cols = sect_pr.find(qn("w:cols"))
    if cols is None:
        cols = OxmlElement("w:cols")
        sect_pr.append(cols)
    cols.set(qn("w:num"), str(count))
    cols.set(qn("w:space"), str(space_twips))


def remove_element(element):
    element.getparent().remove(element)


def insert_paragraph_before(paragraph, text="", style=None):
    new_p = OxmlElement("w:p")
    paragraph._p.addprevious(new_p)
    from docx.text.paragraph import Paragraph
    result = Paragraph(new_p, paragraph._parent)
    if style:
        result.style = style
    if text:
        result.add_run(text)
    return result


def set_page_layout(doc):
    for section in doc.sections:
        section.page_width = Inches(8.5)
        section.page_height = Inches(11)
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(0.62)
        section.right_margin = Inches(0.62)
        section.header_distance = Inches(0.5)
        section.footer_distance = Inches(0.5)
        set_columns(section)
        for paragraph in section.footer.paragraphs:
            paragraph.text = ""
        for paragraph in section.header.paragraphs:
            paragraph.text = ""


def configure_styles(doc):
    styles = doc.styles
    normal = styles["Normal"]
    set_font(normal.font, 10)
    normal.paragraph_format.line_spacing = 1.0
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    body = styles["Body Text"]
    set_font(body.font, 9)
    body.paragraph_format.first_line_indent = Inches(0.16)
    body.paragraph_format.line_spacing = 1.0
    body.paragraph_format.space_after = Pt(3)
    body.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    for name in ["Heading 1", "Heading 2", "Heading 3", "Heading 4", "Heading 5"]:
        style = styles[name]
        set_font(style.font, 9, bold=(name == "Heading 1"), italic=(name in ["Heading 2", "Heading 3"]))
        style.paragraph_format.keep_with_next = True
        style.paragraph_format.space_before = Pt(5)
        style.paragraph_format.space_after = Pt(2)
        style.paragraph_format.line_spacing = 1.0

    set_font(styles["Title"].font, 24)
    set_font(styles["Subtitle"].font, 10)


def remove_thesis_front_matter(doc):
    body = doc._element.body
    chapter = None
    for child in list(body):
        if child.tag == qn("w:p"):
            text = "".join(child.itertext()).strip()
            if text.startswith("CHAPTER 1"):
                chapter = child
                break
    if chapter is None:
        raise RuntimeError("Could not locate Chapter 1 in the source report.")
    for child in list(body):
        if child is chapter:
            break
        remove_element(child)
    return doc.paragraphs[0]


def add_conference_front_matter(first_paragraph):
    title = insert_paragraph_before(first_paragraph, "PhotoFinder: AI-Powered Event Photo Retrieval Platform", "Title")
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(title.runs[0].font, 24)
    authors = insert_paragraph_before(
        first_paragraph,
        "Woranut Khwanpongdee, Wilasinee Mangkorn, Phonepadith Kongsengchanh, and Sai Seng Main",
        "Subtitle",
    )
    authors.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(authors.runs[0].font, 11)
    affiliation = insert_paragraph_before(
        first_paragraph,
        "School of Information Technology, Mae Fah Luang University, Chiang Rai, Thailand",
        "Subtitle",
    )
    affiliation.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_font(affiliation.runs[0].font, 9, italic=True)
    abstract = insert_paragraph_before(first_paragraph, "Abstract—", "Body Text")
    abstract.add_run(
        "University events create large collections of photographs that are difficult for participants to search manually. "
        "PhotoFinder addresses this problem through a consent-first, web-based platform for discovering event photographs "
        "with face-based retrieval. The project is implemented and maintained in GitLab as two independently deployable "
        "services: a Next.js 16 TypeScript web application and a Python/FastAPI image-processing service. PostgreSQL with "
        "the pgvector extension stores event metadata and 512-dimensional face embeddings, while Cloudinary provides media "
        "storage and delivery. The development method combines iterative requirements engineering, modular service design, "
        "GitLab CI/CD, container image scanning, and Kubernetes deployment. The evaluation plan covers functional workflows, "
        "privacy controls, API integration, vector-search behavior, and deployment gates. Repository evidence verifies source "
        "validation, Prisma generation, AI-service compilation, Helm validation, Docker image construction, Trivy vulnerability "
        "gates, release-manifest creation, and Kubernetes-oriented deployment stages. Runtime accuracy, latency, throughput, "
        "and user-study values are reserved for a final consented dataset and controlled test run. The resulting design "
        "demonstrates that useful face search must be evaluated together with access control, consent, deletion, auditability, "
        "and operational safety."
    )
    for run in abstract.runs:
        set_font(run.font, 9, bold=False)
    keywords = insert_paragraph_before(first_paragraph, "Index Terms—Automated Testing; Face Embeddings; GitLab CI/CD; Microservices; Privacy Engineering; Vector Search.", "Body Text")
    for run in keywords.runs:
        set_font(run.font, 9, italic=True)


def convert_headings(doc):
    chapter_names = {
        "CHAPTER 1  INTRODUCTION": "I. INTRODUCTION",
        "CHAPTER 2  LITERATURE REVIEW & RELATED WORK": "II. LITERATURE REVIEW AND RELATED WORK",
        "CHAPTER 3  SOFTWARE REQUIREMENTS SPECIFICATION (IEEE 830 / 29148)": "III. SOFTWARE REQUIREMENTS SPECIFICATION",
        "CHAPTER 4  SYSTEM ARCHITECTURE & DESIGN (IEEE 1016)": "IV. SYSTEM ARCHITECTURE AND DESIGN",
        "CHAPTER 5  IMPLEMENTATION & ENGINEERING DETAILS": "V. IMPLEMENTATION AND ENGINEERING DETAILS",
        "CHAPTER 6  TESTING, EVALUATION & RESULTS (IEEE 829)": "VI. TESTING, EVALUATION AND RESULTS",
        "CHAPTER 7  CONCLUSION & FUTURE WORK": "VII. CONCLUSION AND FUTURE WORK",
        "REFERENCES": "REFERENCES",
    }
    chapter = 0
    subsection = 0
    for paragraph in doc.paragraphs:
        text = paragraph.text.strip()
        if text in chapter_names:
            paragraph.text = chapter_names[text]
            paragraph.style = "Heading 1"
            chapter += 1
            subsection = 0
            if paragraph.runs:
                set_font(paragraph.runs[0].font, 9, bold=True)
        elif paragraph.style.name == "Heading 2":
            subsection += 1
            letter = chr(ord("A") + subsection - 1)
            label = text
            if label and label[0].isdigit():
                label = label.split(" ", 1)[1] if " " in label else label
                if label.startswith("."):
                    label = label.lstrip(". ")
            paragraph.text = f"{letter}. {label}"
            paragraph.style = "Heading 2"
            if paragraph.runs:
                set_font(paragraph.runs[0].font, 9, italic=True)
        elif paragraph.style.name == "Heading 3":
            paragraph.style = "Heading 3"
            for run in paragraph.runs:
                set_font(run.font, 9, italic=True)
        elif text.startswith("Figure "):
            paragraph.style = "Caption"
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in paragraph.runs:
                set_font(run.font, 8)


def clean_paragraphs(doc):
    for paragraph in doc.paragraphs:
        if paragraph.style.name in ["Normal", "Body Text", "List Bullet", "List Number"]:
            if paragraph.text.strip():
                paragraph.style = "Body Text"
                paragraph.paragraph_format.first_line_indent = Inches(0.16)
                paragraph.paragraph_format.line_spacing = 1.0
                paragraph.paragraph_format.space_after = Pt(2)
                for run in paragraph.runs:
                    set_font(run.font, 9)
    for table in doc.tables:
        table.autofit = True
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    paragraph.paragraph_format.space_after = Pt(0)
                    for run in paragraph.runs:
                        set_font(run.font, 7.5)
    for shape in doc.inline_shapes:
        shape.width = Inches(3.2)


def remove_page_breaks(doc):
    for paragraph in doc.paragraphs:
        for run in paragraph.runs:
            for br in run._r.findall(qn("w:br")):
                if br.get(qn("w:type")) == "page":
                    run._r.remove(br)


def main():
    doc = Document(SOURCE)
    set_page_layout(doc)
    configure_styles(doc)
    first = remove_thesis_front_matter(doc)
    add_conference_front_matter(first)
    remove_page_breaks(doc)
    convert_headings(doc)
    clean_paragraphs(doc)
    doc.core_properties.title = "PhotoFinder: AI-Powered Event Photo Retrieval Platform"
    doc.core_properties.subject = "IEEE conference paper formatted using the supplied Conference Template Letter"
    doc.core_properties.author = "PhotoFinder Project Team"
    doc.save(OUTPUT)
    print(OUTPUT)


if __name__ == "__main__":
    main()
