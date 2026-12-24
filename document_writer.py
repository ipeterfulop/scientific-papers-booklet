from docx import Document
from bs4 import BeautifulSoup
from datetime import datetime
import os
import re
from pathlib import Path
from docx.shared import Cm, Inches, Pt
from docx.enum.text import WD_BREAK
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
from bs4.element import Comment, Tag

# Markup that Word leaves behind when a document with review comments is pasted as HTML.
WORD_REVIEW_COMMENT_CSS_CLASSES = frozenset({
    "msocomanchor",
    "msocomtxt",
    "msocomoff",
    "MsoCommentReference",
    "MsoCommentText",
})
WORD_REVIEW_COMMENT_STYLE_MARKER = "mso-element:comment"

ACKNOWLEDGEMENTS_LABEL = "Acknowledgements: "
# Some authors typed the label into the field themselves.
TYPED_ACKNOWLEDGEMENTS_LABEL_PATTERN = re.compile(
    r"^\s*acknowledge?ments?\s*:\s*", re.IGNORECASE
)

class DocumentWriter:
    def __init__(self):
        self.document = Document()
        self.output_dir = Path("output")
        # Create output directory if it doesn't exist
        self.output_dir.mkdir(exist_ok=True)

    def set_arial_font(self, run):
        """Sets the font for a run to Arial."""
        run.font.name = 'Arial'
        # This line ensures compatibility with East Asian languages
        run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Arial')

    def _generate_filename(self):
        """Generate a filename with current timestamp."""
        timestamp = datetime.now().strftime("%Y_%m_%d_%H_%M_%S")
        return f"output_{timestamp}.docx"

    def _handle_html_formatting(self, paragraph, soup, bold_override=False):
        """
        Recursively parses BeautifulSoup elements and applies formatting to a paragraph.
        If bold_override is True, all runs will be bold.
        """
        for element in soup.children:
            if element.name == 'br':
                run = paragraph.add_run()
                run.add_break(WD_BREAK.LINE)
            elif element.name == 'strong':
                run = paragraph.add_run(element.get_text())
                run.bold = True
                self.set_arial_font(run)
            elif element.name == 'em':
                run = paragraph.add_run(element.get_text())
                run.italic = True
                if bold_override:
                    run.bold = True
                self.set_arial_font(run)
            elif element.name == 'u':
                run = paragraph.add_run(element.get_text())
                run.underline = True
                if bold_override:
                    run.bold = True
                self.set_arial_font(run)
            elif element.name in ('sup', 'sub'):
                self._add_superscript_or_subscript_run(paragraph, element, bold_override)
            elif element.name is not None and element.find(['sup', 'sub']):
                # A wrapper such as <span><sup>2</sup></span> has a .string of its own,
                # so it must be descended into before the plain-text branch below.
                self._handle_html_formatting(paragraph, element, bold_override=bold_override)
            elif element.string:
                run = paragraph.add_run(element.string)
                if bold_override:
                    run.bold = True
                self.set_arial_font(run)
            elif hasattr(element, 'children'):
                self._handle_html_formatting(paragraph, element, bold_override=bold_override)

    def _add_superscript_or_subscript_run(self, paragraph: Paragraph, element: Tag, bold_override: bool) -> None:
        """Adds the text of a <sup> or <sub> element as a superscript or subscript run."""
        run = paragraph.add_run(element.get_text())
        if element.name == 'sup':
            run.font.superscript = True
        else:
            run.font.subscript = True
        if bold_override:
            run.bold = True
        self.set_arial_font(run)

    def add_hanging_indent_html_paragraph(self, code, html_content, indent_in_inches=0.75, bold_override=False):
        """
        Adds a paragraph with a hanging indent, perfect for long titles that wrap.
        The first line (with the code) is outdented, and subsequent wrapped lines
        are indented to align with the start of the title. It fully supports HTML formatting.

        Args:
            code (str): The code/identifier (e.g., 'P1.2').
            html_content (str): The HTML content for the title.
            indent_in_inches (float): The indentation size.
        """
        p = self.document.add_paragraph()
        p_format = p.paragraph_format

        # Step 1: Define the indentation for the main body of text.
        indent = Inches(indent_in_inches)
        p_format.left_indent = indent

        # Step 2: Use a negative first_line_indent to create the "hanging" effect.
        p_format.first_line_indent = -indent

        # Step 3: Add a tab stop at the same position as the left indent.
        tab_stops = p_format.tab_stops
        tab_stops.add_tab_stop(indent)

        # Add the code part, followed by a tab character
        code_run = p.add_run(f"{code}\t")
        code_run.bold = True if bold_override else False
        self.set_arial_font(code_run)

        # Parse the HTML and add the formatted content, all bold
        soup = BeautifulSoup(html_content, 'html.parser')
        self._handle_html_formatting(p, soup, bold_override=True)

    def add_heading(self, text, level=2):
        """Adds a heading with Arial font."""
        heading = self.document.add_heading(text, level=level)
        for run in heading.runs:
            self.set_arial_font(run)
        return heading

    def save(self):
        """Save the document with a timestamped filename."""
        filename = self._generate_filename()
        output_path = self.output_dir / filename
        self.document.save(str(output_path))
        return output_path

class AbstractBookWriter(DocumentWriter):
    """
    A specialized document writer for generating abstract books.
    Changes the output filename prefix and provides methods for adding HTML content.
    """

    def _generate_filename(self):
        """Generate a filename with current timestamp using abstract_book prefix."""
        timestamp = datetime.now().strftime("%Y_%m_%d_%H_%M_%S")
        return f"abstract_book_{timestamp}.docx"

    def add_html_content_to_paragraph(self, paragraph, html_content):
        """
        Adds HTML content to an existing paragraph, converting HTML formatting to Word formatting.

        Args:
            paragraph: The paragraph to add content to.
            html_content (str): The HTML content to add.
        """
        if not html_content:
            return
        soup = BeautifulSoup(html_content, 'html.parser')
        self._remove_html_comments(soup)
        self._remove_word_review_comments(soup)
        self._handle_html_formatting(paragraph, soup, bold_override=False)

    def _remove_html_comments(self, soup: BeautifulSoup) -> None:
        """Drops HTML comments, including Word's conditional ones such as [if !supportLists]."""
        for comment in soup.find_all(string=lambda text: isinstance(text, Comment)):
            comment.extract()

    def _is_word_review_comment_markup(self, tag: Tag) -> bool:
        """True for Word review-comment anchors (e.g. [ZR(h1]) and comment text blocks."""
        css_classes = tag.get("class") or []
        if WORD_REVIEW_COMMENT_CSS_CLASSES.intersection(css_classes):
            return True
        style_without_spaces = (tag.get("style") or "").replace(" ", "")
        return WORD_REVIEW_COMMENT_STYLE_MARKER in style_without_spaces

    def _remove_word_review_comments(self, soup: BeautifulSoup) -> None:
        """Drops Word review-comment anchors and the reviewers' comment texts."""
        for tag in soup.find_all(self._is_word_review_comment_markup):
            tag.extract()

    def add_acknowledgements(self, acknowledgements_text: str | None) -> None:
        """Adds the acknowledgements in italics below the abstract, if there are any."""
        text_without_label = TYPED_ACKNOWLEDGEMENTS_LABEL_PATTERN.sub(
            "", acknowledgements_text or ""
        )
        lines = [line.strip() for line in text_without_label.splitlines() if line.strip()]
        if not lines:
            return
        # Left-aligned, because justifying long grant numbers leaves wide gaps.
        paragraph = self.document.add_paragraph()
        paragraph.paragraph_format.left_indent = Cm(2)
        self._add_acknowledgements_run(paragraph, ACKNOWLEDGEMENTS_LABEL, bold=True)
        self._add_acknowledgements_run(paragraph, "\n".join(lines), bold=False)

    def _add_acknowledgements_run(self, paragraph: Paragraph, text: str, bold: bool) -> None:
        """Adds an italic run in the same size as the affiliations."""
        run = paragraph.add_run(text)
        run.italic = True
        run.bold = bold
        run.font.size = Pt(10)
        self.set_arial_font(run)


# Example usage:
if __name__ == "__main__":
    writer = DocumentWriter()

    writer.add_heading("Example of Corrected Hanging Indents", level=1)

    # Example content, including a very long title to demonstrate wrapping
    tab_content = [
        ("P1.2", "This is a short and simple title that does not need to wrap."),
        ("P1.3", "This is a <strong>much longer title</strong> that is specifically designed to be long enough to wrap onto the next line, demonstrating that the indentation is now working correctly for all lines of the paragraph."),
        ("P1.4", "A title with <em>italic</em> and <u>underlined</u> text."),
        ("P1.5", "This final example includes multiple<br>manual line breaks<br>and also <strong><em>nested HTML tags</em></strong> to show that everything works together as expected.")
    ]

    # Add the content using the new, corrected method
    for code, content in tab_content:
        writer.add_hanging_indent_html_paragraph(code, content)
        # An empty paragraph can be used for spacing if desired
        writer.document.add_paragraph()

    # Save the document
    output_file = writer.save()
    print(f"Document saved as: {output_file}")