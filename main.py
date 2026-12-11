
import os
import re
import copy
import subprocess
import tkinter as tk

from tkinter import ttk, filedialog, messagebox

from docx import Document
from docx.oxml.ns import qn


APP_NAME = "University Research Paper Formatter"
VERSION = "4.0"

MAX_PREVIEW_CHARS = 100000


# ---------------------------------------------------------
# SECTION DETECTION
# ---------------------------------------------------------

HEADING_ALIASES = {
    "abstract": "abstract",
    "summary": "abstract",
    "keywords": "keywords",
    "key words": "keywords",
    "index terms": "keywords",
    "introduction": "introduction",
    "literature review": "literature",
    "related work": "literature",
    "related studies": "literature",
    "methodology": "methodology",
    "proposed methodology": "methodology",
    "proposed method": "methodology",
    "materials and methods": "methodology",
    "system architecture": "architecture",
    "proposed system": "architecture",
    "results": "results",
    "experimental results": "results",
    "results and discussion": "results",
    "discussion": "discussion",
    "conclusion": "conclusion",
    "conclusions": "conclusion",
    "future work": "future",
    "future scope": "future",
    "references": "references",
    "bibliography": "references",
}


def normalize_heading(text):
    text = text.strip().lower()
    text = re.sub(r"^\s*\d+(\.\d+)*\.?\s*", "", text)
    text = re.sub(r"^\s*[ivxlcdm]+\.\s*", "", text)
    text = re.sub(r"[\s:.\-]+$", "", text)
    return text.strip()


def detect_heading(text):
    return HEADING_ALIASES.get(normalize_heading(text))


def paragraph_style_name(paragraph):
    try:
        return paragraph.style.name.lower()
    except Exception:
        return ""


def classify_paragraph(paragraph, index):
    """
    Classify a research paragraph so that an appropriate
    reference style can be applied.
    """
    text = paragraph.text.strip()

    if not text:
        return "blank"

    detected = detect_heading(text)
    if detected:
        return "heading"

    style_name = paragraph_style_name(paragraph)

    if "title" in style_name:
        return "title"

    if "subtitle" in style_name:
        return "subtitle"

    if "heading 1" in style_name:
        return "heading1"

    if "heading 2" in style_name:
        return "heading2"

    if "heading 3" in style_name:
        return "heading3"

    if "caption" in style_name:
        return "caption"

    if "quote" in style_name:
        return "quote"

    if "reference" in style_name or "bibliography" in style_name:
        return "reference"

    # First non-empty paragraph may be the paper title.
    if index == 0 and len(text) < 250:
        return "title"

    return "body"


# ---------------------------------------------------------
# DOCUMENT INFORMATION
# ---------------------------------------------------------

def document_preview_text(path):
    doc = Document(path)
    output = []

    for paragraph in doc.paragraphs:
        if paragraph.text.strip():
            output.append(paragraph.text)

    for table_index, table in enumerate(doc.tables, start=1):
        output.append("")
        output.append(f"[TABLE {table_index}]")

        for row in table.rows:
            values = [cell.text.replace("\n", " / ") for cell in row.cells]
            output.append(" | ".join(values))

        output.append("")

    return "\n\n".join(output)


def document_statistics(path):
    doc = Document(path)

    paragraphs = len(doc.paragraphs)
    tables = len(doc.tables)
    sections = len(doc.sections)

    words = 0
    for paragraph in doc.paragraphs:
        words += len(paragraph.text.split())

    return {
        "paragraphs": paragraphs,
        "tables": tables,
        "sections": sections,
        "words": words,
    }


# ---------------------------------------------------------
# REFERENCE STYLE ENGINE
# ---------------------------------------------------------

def copy_reference_style_definitions(reference_doc, research_doc):
    """
    Copy reference style XML definitions into the research
    document. Research content remains untouched.
    """
    reference_styles = reference_doc.styles.element
    research_styles = research_doc.styles.element

    existing_styles = {
        style.get("styleId"): style
        for style in research_styles
        if style.get("styleId")
    }

    for reference_style in reference_styles:
        style_id = reference_style.get("styleId")

        if not style_id:
            continue

        new_style = copy.deepcopy(reference_style)

        if style_id in existing_styles:
            research_styles.replace(
                existing_styles[style_id],
                new_style
            )
        else:
            research_styles.append(new_style)


def copy_reference_page_layout(reference_doc, research_doc):
    """
    Apply page dimensions, margins, columns and page borders
    from the first reference section to all research sections.
    """
    if not reference_doc.sections:
        return

    reference_section = reference_doc.sections[0]

    layout_elements = [
        "pgSz",
        "pgMar",
        "cols",
        "pgBorders",
        "docGrid",
        "titlePg",
    ]

    for research_section in research_doc.sections:
        ref_properties = reference_section._sectPr
        target_properties = research_section._sectPr

        for element_name in layout_elements:
            tag = qn("w:" + element_name)

            ref_element = ref_properties.find(tag)
            target_element = target_properties.find(tag)

            if ref_element is None:
                continue

            new_element = copy.deepcopy(ref_element)

            if target_element is not None:
                target_properties.replace(
                    target_element,
                    new_element
                )
            else:
                target_properties.append(new_element)


def find_reference_style(reference_doc, candidates, fallback):
    """
    Find the first available style from the reference paper.
    """
    available = {
        style.name.lower(): style.name
        for style in reference_doc.styles
    }

    for candidate in candidates:
        if candidate.lower() in available:
            return available[candidate.lower()]

    return fallback


def create_style_mapping(reference_doc):
    """
    Map paragraph roles to style names in the reference document.
    """
    return {
        "title": find_reference_style(
            reference_doc,
            ["Title", "Document Title"],
            "Normal"
        ),
        "subtitle": find_reference_style(
            reference_doc,
            ["Subtitle"],
            "Normal"
        ),
        "heading": find_reference_style(
            reference_doc,
            ["Heading 1", "Heading 2"],
            "Normal"
        ),
        "heading1": find_reference_style(
            reference_doc,
            ["Heading 1"],
            "Normal"
        ),
        "heading2": find_reference_style(
            reference_doc,
            ["Heading 2"],
            "Normal"
        ),
        "heading3": find_reference_style(
            reference_doc,
            ["Heading 3"],
            "Normal"
        ),
        "body": find_reference_style(
            reference_doc,
            ["Normal", "Body Text"],
            "Normal"
        ),
        "caption": find_reference_style(
            reference_doc,
            ["Caption"],
            "Normal"
        ),
        "quote": find_reference_style(
            reference_doc,
            ["Quote", "Intense Quote"],
            "Normal"
        ),
        "reference": find_reference_style(
            reference_doc,
            ["Bibliography", "References", "Normal"],
            "Normal"
        ),
    }


def apply_styles_to_research(reference_doc, research_doc):
    """
    Apply styles from the reference to the research document.
    Does not replace research paragraphs or research text.
    """
    copy_reference_style_definitions(reference_doc, research_doc)
    copy_reference_page_layout(reference_doc, research_doc)

    style_mapping = create_style_mapping(reference_doc)

    for index, paragraph in enumerate(research_doc.paragraphs):
        role = classify_paragraph(paragraph, index)

        if role == "blank":
            continue

        style_name = style_mapping.get(role, style_mapping["body"])

        try:
            paragraph.style = research_doc.styles[style_name]
        except Exception:
            try:
                paragraph.style = research_doc.styles["Normal"]
            except Exception:
                pass

    # Apply reference table style where available.
    table_style = find_reference_style(
        reference_doc,
        ["Table Grid", "Table Normal"],
        "Normal"
    )

    for table in research_doc.tables:
        try:
            table.style = research_doc.styles[table_style]
        except Exception:
            pass

    return style_mapping


# ---------------------------------------------------------
# VALIDATION
# ---------------------------------------------------------

def validate_documents(reference_path, research_path, output_path):
    reference_doc = Document(reference_path)
    research_doc = Document(research_path)
    output_doc = Document(output_path)

    original_text = [
        p.text.strip()
        for p in research_doc.paragraphs
        if p.text.strip()
    ]

    output_text = [
        p.text.strip()
        for p in output_doc.paragraphs
        if p.text.strip()
    ]

    original_words = sum(len(p.split()) for p in original_text)
    output_words = sum(len(p.split()) for p in output_text)

    original_tables = len(research_doc.tables)
    output_tables = len(output_doc.tables)

    # The output must not accidentally become a copy of
    # the reference document.
    ref_text = [
        p.text.strip()
        for p in reference_doc.paragraphs
        if p.text.strip()
    ]

    if original_text and not output_text:
        raise ValueError("Output contains no research text.")

    if original_tables != output_tables:
        raise ValueError(
            "Table count changed during formatting. "
            "Please inspect the output."
        )

    if original_words and output_words == 0:
        raise ValueError("Output word count is zero.")

    # Warn if the output looks like the reference paper.
    if ref_text and original_text:
        if (
            len(ref_text) > 3
            and len(original_text) > 3
            and ref_text[:4] == output_text[:4]
            and ref_text[:4] != original_text[:4]
        ):
            raise ValueError(
                "Output appears to contain reference paper text. "
                "Generation stopped."
            )

    return {
        "research_words": original_words,
        "output_words": output_words,
        "research_tables": original_tables,
        "output_tables": output_tables,
        "reference_paragraphs": len(ref_text),
    }


# ---------------------------------------------------------
# PDF EXPORT
# ---------------------------------------------------------

def find_libreoffice():
    for command in ["soffice", "libreoffice"]:
        try:
            result = subprocess.run(
                [command, "--version"],
                capture_output=True,
                text=True,
                timeout=10
            )

            if result.returncode == 0:
                return command

        except Exception:
            pass

    # Common Windows installation paths.
    possible_paths = [
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]

    for path in possible_paths:
        if os.path.exists(path):
            return path

    return None


def export_pdf(docx_path):
    executable = find_libreoffice()

    if not executable:
        raise RuntimeError(
            "LibreOffice is not installed. DOCX was created, "
            "but PDF export is unavailable."
        )

    output_dir = os.path.dirname(os.path.abspath(docx_path))

    subprocess.run(
        [
            executable,
            "--headless",
            "--convert-to",
            "pdf",
            "--outdir",
            output_dir,
            os.path.abspath(docx_path),
        ],
        check=True,
        capture_output=True,
        text=True,
        timeout=120
    )

    pdf_path = os.path.splitext(docx_path)[0] + ".pdf"

    if not os.path.exists(pdf_path):
        raise RuntimeError("PDF conversion did not create the expected file.")

    return pdf_path


# ---------------------------------------------------------
# MAIN FORMATTING OPERATION
# ---------------------------------------------------------

def format_research_document(reference_path, research_path, output_path):
    if not reference_path.lower().endswith(".docx"):
        raise ValueError("Reference file must be DOCX.")

    if not research_path.lower().endswith(".docx"):
        raise ValueError(
            "Research file must be DOCX in this version. "
            "Convert PDF to DOCX before formatting."
        )

    if os.path.abspath(reference_path) == os.path.abspath(research_path):
        raise ValueError(
            "Reference Paper and Research Paper must be different files."
        )

    if os.path.abspath(output_path) in (
        os.path.abspath(reference_path),
        os.path.abspath(research_path)
    ):
        raise ValueError(
            "Output path must be different from both input files."
        )

    # Reference is opened only to read formatting.
    reference_doc = Document(reference_path)

    # Research is the actual output base.
    research_doc = Document(research_path)

    mapping = apply_styles_to_research(
        reference_doc,
        research_doc
    )

    # Save research document, not reference document.
    research_doc.save(output_path)

    validation = validate_documents(
        reference_path,
        research_path,
        output_path
    )

    return mapping, validation


# ---------------------------------------------------------
# USER INTERFACE
# ---------------------------------------------------------

class UniversityFormatter:

    def __init__(self, root):
        self.root = root

        self.root.title(
            f"{APP_NAME} V{VERSION}"
        )

        self.root.geometry("1450x850")
        self.root.minsize(1050, 650)

        self.reference_path = ""
        self.research_path = ""
        self.output_folder = ""
        self.output_path = ""

        self.create_interface()

    def create_interface(self):
        header = ttk.Frame(self.root)
        header.pack(fill="x", padx=12, pady=10)

        ttk.Label(
            header,
            text="UNIVERSITY RESEARCH PAPER FORMATTER",
            font=("Arial", 19, "bold")
        ).pack()

        ttk.Label(
            header,
            text="Reference Formatting Engine | Research Content Preservation | Dual Paper Preview"
        ).pack(pady=4)

        # File selection area
        file_frame = ttk.LabelFrame(
            self.root,
            text="Document Selection"
        )
        file_frame.pack(fill="x", padx=12, pady=5)

        file_frame.columnconfigure(1, weight=1)

        ttk.Button(
            file_frame,
            text="Select Reference Paper",
            command=self.select_reference
        ).grid(row=0, column=0, padx=8, pady=7, sticky="ew")

        self.reference_label = ttk.Label(
            file_frame,
            text="No reference document selected"
        )
        self.reference_label.grid(
            row=0, column=1, padx=8, sticky="w"
        )

        ttk.Button(
            file_frame,
            text="Select Research Paper",
            command=self.select_research
        ).grid(row=1, column=0, padx=8, pady=7, sticky="ew")

        self.research_label = ttk.Label(
            file_frame,
            text="No research document selected"
        )
        self.research_label.grid(
            row=1, column=1, padx=8, sticky="w"
        )

        ttk.Button(
            file_frame,
            text="Select Output Folder",
            command=self.select_output
        ).grid(row=2, column=0, padx=8, pady=7, sticky="ew")

        self.output_label = ttk.Label(
            file_frame,
            text="No output folder selected"
        )
        self.output_label.grid(
            row=2, column=1, padx=8, sticky="w"
        )

        # Operations
        action_frame = ttk.Frame(self.root)
        action_frame.pack(fill="x", padx=12, pady=8)

        ttk.Button(
            action_frame,
            text="LOAD REFERENCE PREVIEW",
            command=self.load_reference_preview
        ).pack(side="left", padx=5)

        ttk.Button(
            action_frame,
            text="LOAD RESEARCH PREVIEW",
            command=self.load_research_preview
        ).pack(side="left", padx=5)

        ttk.Button(
            action_frame,
            text="FORMAT & GENERATE",
            command=self.generate
        ).pack(side="left", padx=5)

        ttk.Button(
            action_frame,
            text="VIEW FORMATTED OUTPUT",
            command=self.load_output_preview
        ).pack(side="left", padx=5)

        ttk.Button(
            action_frame,
            text="EXPORT PDF",
            command=self.generate_pdf
        ).pack(side="left", padx=5)

        ttk.Button(
            action_frame,
            text="OPEN OUTPUT FOLDER",
            command=self.open_output
        ).pack(side="left", padx=5)

        # Two independent preview panels.
        preview_frame = ttk.Frame(self.root)
        preview_frame.pack(
            fill="both",
            expand=True,
            padx=12,
            pady=8
        )

        preview_frame.columnconfigure(0, weight=1)
        preview_frame.columnconfigure(1, weight=1)
        preview_frame.rowconfigure(0, weight=1)

        left_frame = ttk.LabelFrame(
            preview_frame,
            text="VIEW 1 — REFERENCE PAPER"
        )
        left_frame.grid(
            row=0,
            column=0,
            sticky="nsew",
            padx=(0, 5)
        )

        right_frame = ttk.LabelFrame(
            preview_frame,
            text="VIEW 2 — FORMATTED RESEARCH PAPER"
        )
        right_frame.grid(
            row=0,
            column=1,
            sticky="nsew",
            padx=(5, 0)
        )

        self.reference_preview = self.create_text_view(left_frame)
        self.output_preview = self.create_text_view(right_frame)

        # Status and validation
        bottom_frame = ttk.LabelFrame(
            self.root,
            text="Processing and Validation Log"
        )
        bottom_frame.pack(
            fill="x",
            padx=12,
            pady=(0, 10)
        )

        self.status = tk.Text(
            bottom_frame,
            height=6,
            wrap="word",
            font=("Consolas", 9)
        )
        self.status.pack(
            fill="both",
            expand=True,
            padx=7,
            pady=7
        )

        self.log(
            "Application ready.\n"
            "Reference = Formatting only.\n"
            "Research = Original content and output document.\n"
            "Select both DOCX files to begin."
        )

    def create_text_view(self, parent):
        container = ttk.Frame(parent)
        container.pack(fill="both", expand=True, padx=5, pady=5)

        text = tk.Text(
            container,
            wrap="word",
            font=("Times New Roman", 10),
            undo=False
        )

        scrollbar = ttk.Scrollbar(
            container,
            orient="vertical",
            command=text.yview
        )

        text.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        text.pack(side="left", fill="both", expand=True)

        return text

    def log(self, message):
        self.status.insert("end", message + "\n")
        self.status.see("end")
        self.root.update_idletasks()

    def select_reference(self):
        path = filedialog.askopenfilename(
            title="Select Reference Paper",
            filetypes=[("Word Documents", "*.docx")]
        )

        if path:
            self.reference_path = path
            self.reference_label.config(
                text=os.path.basename(path)
            )
            self.log("Reference selected: " + path)
            self.load_reference_preview()

    def select_research(self):
        path = filedialog.askopenfilename(
            title="Select Research Paper",
            filetypes=[("Word Documents", "*.docx")]
        )

        if path:
            self.research_path = path
            self.research_label.config(
                text=os.path.basename(path)
            )
            self.log("Research selected: " + path)
            self.load_research_preview()

    def select_output(self):
        path = filedialog.askdirectory(
            title="Select Output Folder"
        )

        if path:
            self.output_folder = path
            self.output_label.config(text=path)
            self.log("Output folder selected: " + path)

    def show_preview(self, widget, path):
        if not path or not os.path.exists(path):
            raise FileNotFoundError("Selected document does not exist.")

        content = document_preview_text(path)

        widget.delete("1.0", "end")
        widget.insert(
            "1.0",
            content[:MAX_PREVIEW_CHARS]
        )

        if len(content) > MAX_PREVIEW_CHARS:
            widget.insert(
                "end",
                "\n\n[Preview truncated. Open the DOCX file to see all content.]"
            )

    def load_reference_preview(self):
        if not self.reference_path:
            messagebox.showwarning(
                "Reference Missing",
                "Select the reference paper first."
            )
            return

        try:
            self.show_preview(
                self.reference_preview,
                self.reference_path
            )
            self.log("Reference preview loaded.")
        except Exception as error:
            messagebox.showerror("Preview Error", str(error))

    def load_research_preview(self):
        if not self.research_path:
            messagebox.showwarning(
                "Research Missing",
                "Select the research paper first."
            )
            return

        try:
            self.show_preview(
                self.output_preview,
                self.research_path
            )
            self.log("Research paper preview loaded.")
        except Exception as error:
            messagebox.showerror("Preview Error", str(error))

    def generate(self):
        if not self.reference_path:
            messagebox.showwarning(
                "Missing Reference",
                "Select the reference paper."
            )
            return

        if not self.research_path:
            messagebox.showwarning(
                "Missing Research",
                "Select the research paper."
            )
            return

        if not self.output_folder:
            messagebox.showwarning(
                "Missing Output Folder",
                "Select an output folder."
            )
            return

        base_name = os.path.splitext(
            os.path.basename(self.research_path)
        )[0]

        self.output_path = os.path.join(
            self.output_folder,
            base_name + "_University_Formatted.docx"
        )

        try:
            self.log("\nFormatting process started...")
            self.log("Reading reference styles and page layout...")

            mapping, validation = format_research_document(
                self.reference_path,
                self.research_path,
                self.output_path
            )

            self.log("Reference formatting applied.")
            self.log("Output saved: " + self.output_path)

            self.log("Applied style mapping:")
            for role, style_name in mapping.items():
                self.log(f"  {role}: {style_name}")

            self.log("Validation results:")
            for key, value in validation.items():
                self.log(f"  {key}: {value}")

            self.load_output_preview()

            messagebox.showinfo(
                "Formatting Completed",
                "Formatted Research Paper generated successfully!\n\n"
                + self.output_path
                + "\n\nThe output is based on your second Research Paper."
            )

        except Exception as error:
            self.log("ERROR: " + str(error))
            messagebox.showerror(
                "Formatting Failed",
                str(error)
            )

    def load_output_preview(self):
        if not self.output_path or not os.path.exists(self.output_path):
            messagebox.showwarning(
                "Output Not Available",
                "Generate the formatted paper first."
            )
            return

        try:
            self.show_preview(
                self.output_preview,
                self.output_path
            )
            self.log("Formatted output preview loaded.")
        except Exception as error:
            messagebox.showerror("Preview Error", str(error))

    def generate_pdf(self):
        if not self.output_path or not os.path.exists(self.output_path):
            messagebox.showwarning(
                "No Output",
                "Generate the formatted DOCX first."
            )
            return

        try:
            pdf_path = export_pdf(self.output_path)
            self.log("PDF generated: " + pdf_path)

            messagebox.showinfo(
                "PDF Export Completed",
                "PDF created successfully:\n" + pdf_path
            )

        except Exception as error:
            self.log("PDF export error: " + str(error))
            messagebox.showerror(
                "PDF Export Error",
                str(error)
            )

    def open_output(self):
        if not self.output_folder:
            messagebox.showwarning(
                "Output Folder",
                "Select the output folder first."
            )
            return

        if os.path.isdir(self.output_folder):
            os.startfile(self.output_folder)


# ---------------------------------------------------------
# START APPLICATION
# ---------------------------------------------------------

if __name__ == "__main__":
    root = tk.Tk()
    app = UniversityFormatter(root)
    root.mainloop()
