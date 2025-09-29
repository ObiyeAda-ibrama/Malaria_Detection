import os
import logging
import io
from docxtpl import DocxTemplate
from docx import Document

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)


def _normalize_header_key(header: str) -> str:
    """Normalizes a header to the expected dictionary key format."""
    return header.lower().replace(" ", "_")


def _format_item_text(item: dict, headers: list) -> str:
    """Builds a single-line string from an item using the provided headers order."""
    parts = []
    for header in headers:
        key = _normalize_header_key(header)
        value = item.get(key, "N/A")
        parts.append(str(value))
    # Use an en dash to separate columns when rendered as a list item
    return " — ".join(parts)


def add_numbered_list(doc: Document, placeholder_text: str, data: list, headers: list) -> None:
    """
    Finds a placeholder paragraph and replaces it with a numbered list
    where each item is rendered as a single line composed from `headers`.
    """
    placeholder_paragraph = None
    for p in doc.paragraphs:
        if placeholder_text in p.text:
            placeholder_paragraph = p
            break

    if not placeholder_paragraph:
        logger.warning(f"Placeholder '{placeholder_text}' not found in the template. Skipping list.")
        return

    if not data:
        # Remove placeholder even if no data; keeps the document clean
        parent = placeholder_paragraph._p.getparent()
        parent.remove(placeholder_paragraph._p)
        return

    # Insert items above the placeholder in reverse order to preserve input ordering
    for item in reversed(data):
        text = _format_item_text(item, headers)
        placeholder_paragraph.insert_paragraph_before(text, style="List Number")

    # Remove the placeholder paragraph after inserting the list
    parent = placeholder_paragraph._p.getparent()
    parent.remove(placeholder_paragraph._p)


def create_report_from_template(context: dict):
    """
    Generates a DOCX report from a template, filling text placeholders and
    dynamically creating numbered lists instead of tables. Returns the
    generated DOCX file as a byte stream.
    """
    template_path = "template.docx"  # Ensure this template exists
    if not os.path.exists(template_path):
        logger.error(f"Template file not found at '{template_path}'")
        raise FileNotFoundError(f"The specified template '{template_path}' does not exist.")

    try:
        # --- Stage 1: Render simple text placeholders with DocxTemplate ---
        doc = DocxTemplate(template_path)
        doc.render(context)

        # Save to an in-memory stream to pass to the next stage
        temp_stream = io.BytesIO()
        doc.save(temp_stream)
        temp_stream.seek(0)  # Rewind the stream to be read

        # --- Stage 2: Open the rendered document and add dynamic numbered lists ---
        final_doc = Document(temp_stream)

        # Threat Actors (numbered)
        if "threat_actors" in context:
            add_numbered_list(
                final_doc,
                placeholder_text="$$THREAT_ACTOR_TABLE$$",
                data=context["threat_actors"],
                headers=["Name", "Description", "URL"],
            )

        # Malware & Tools (numbered)
        if "malware_and_tools" in context:
            add_numbered_list(
                final_doc,
                placeholder_text="$$MALWARE_TABLE$$",
                data=context["malware_and_tools"],
                headers=["Name", "Description", "URL"],
            )

        # TTPs (numbered)
        if "ttps" in context:
            add_numbered_list(
                final_doc,
                placeholder_text="$$TTP_TABLE$$",
                data=context["ttps"],
                headers=["Name", "Description", "URL"],
            )

        # Mitigations (numbered)
        if "mitigations" in context and context["mitigations"]:
            add_numbered_list(
                final_doc,
                placeholder_text="$$MITIGATION_TABLE$$",
                data=context["mitigations"],
                headers=["ID", "Name", "Associated Technique", "Description"],
            )

        # --- Stage 3: Save final document to a byte stream and return ---
        final_report_stream = io.BytesIO()
        final_doc.save(final_report_stream)
        final_report_stream.seek(0)

        logger.info("DOCX report generated successfully with numbered lists.")
        return final_report_stream.read()

    except Exception as e:
        logger.error(f"Failed to generate DOCX report: {e}", exc_info=True)
        return None

