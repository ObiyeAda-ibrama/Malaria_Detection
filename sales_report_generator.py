import base64
import io
import logging
import os
import re
from datetime import datetime
from typing import Any, Dict, Iterable, List, Optional
from urllib.parse import urlparse

import requests
from docx import Document
from docx.shared import Inches
from docxtpl import DocxTemplate
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

logger = logging.getLogger(__name__)

CLEARBIT_BASE_URL = "https://logo.clearbit.com/"


# -----------------------------
# Utility helpers
# -----------------------------

def _sanitize_filename(name: str) -> str:
    sanitized = re.sub(r"[^A-Za-z0-9_.-]+", "_", name).strip("._")
    return sanitized or "company"


def _extract_domain(url: str) -> Optional[str]:
    if not url:
        return None
    parsed = urlparse(url if "://" in url else f"https://{url}")
    domain = parsed.netloc or parsed.path
    if domain.startswith("www."):
        domain = domain[4:]
    return domain or None


# -----------------------------
# Logos via Clearbit
# -----------------------------

def fetch_company_logos(
    key_players_data: List[Dict[str, Any]],
    save_dir: str = "logos",
    encode_base64: bool = False,
    timeout: float = 10.0,
    session: Optional[requests.Session] = None,
) -> List[Dict[str, Any]]:
    """
    Fetch logos from Clearbit for each company and augment items with either
    `logo_path` or `logo_base64`.

    Args:
        key_players_data: List of dicts. Each item should have keys: `name`, `url`.
        save_dir: Directory to save PNG logos (when not base64-encoding).
        encode_base64: If True, attach `logo_base64` instead of saving files.
        timeout: HTTP request timeout per logo.
        session: Optional requests.Session for connection reuse.

    Returns:
        The same list with added `logo_path` or `logo_base64` when available.
    """
    if not key_players_data:
        return key_players_data

    os.makedirs(save_dir, exist_ok=True)
    http = session or requests.Session()

    for player in key_players_data:
        name = player.get("name") or "Unknown"
        url = player.get("url", "")
        domain = _extract_domain(url)
        if not domain:
            logger.warning("No valid domain for %s", name)
            continue

        clearbit_url = f"{CLEARBIT_BASE_URL}{domain}"
        try:
            resp = http.get(clearbit_url, timeout=timeout)
            if resp.status_code == 200 and resp.content:
                if encode_base64:
                    player["logo_base64"] = base64.b64encode(resp.content).decode("utf-8")
                else:
                    filename = f"{_sanitize_filename(name)}.png"
                    logo_path = os.path.join(save_dir, filename)
                    if os.path.exists(logo_path):
                        stem, ext = os.path.splitext(filename)
                        counter = 2
                        while os.path.exists(os.path.join(save_dir, f"{stem}_{counter}{ext}")):
                            counter += 1
                        logo_path = os.path.join(save_dir, f"{stem}_{counter}{ext}")
                    with open(logo_path, "wb") as f:
                        f.write(resp.content)
                    player["logo_path"] = logo_path
                logger.info("Fetched logo for %s (%s)", name, domain)
            else:
                logger.warning(
                    "Logo not found for %s (%s) - HTTP %s",
                    name,
                    domain,
                    resp.status_code,
                )
        except requests.RequestException as exc:
            logger.error("Error fetching logo for %s: %s", name, exc)

    return key_players_data


# -----------------------------
# Document helpers
# -----------------------------

def add_numbered_list(
    doc: Document,
    placeholder_text: str,
    data: Iterable[Dict[str, Any]],
) -> bool:
    """
    Insert a numbered list before the paragraph containing `placeholder_text`.

    Returns True if placeholder was found and processed.
    """
    if not data:
        return False

    for paragraph in doc.paragraphs:
        if placeholder_text in paragraph.text:
            paragraph.text = paragraph.text.replace(placeholder_text, "")
            style_name = "List Number"
            for index, item in enumerate(data, start=1):
                name = str(item.get("name", "N/A")).strip() or "N/A"
                desc = str(item.get("description", "N/A")).replace("\n", " ")
                url = str(item.get("url", "N/A")).strip() or "N/A"
                text = f"{index}. {name} — {desc} — {url}"
                try:
                    paragraph.insert_paragraph_before(text, style=style_name)
                except KeyError:
                    paragraph.insert_paragraph_before(text, style="Normal")
            return True
    return False


def add_key_players_section(
    doc: Document,
    placeholder_text: str,
    key_players_data: List[Dict[str, Any]],
    fetch_logos: bool = True,
) -> bool:
    """Add key players with optional logos and descriptions at the placeholder."""
    if not key_players_data:
        return False

    data = key_players_data
    if fetch_logos:
        data = fetch_company_logos(list(key_players_data))

    for paragraph in doc.paragraphs:
        if placeholder_text in paragraph.text:
            paragraph.text = paragraph.text.replace(placeholder_text, "")

            for player in data:
                name = str(player.get("name", "Unknown")).strip() or "Unknown"
                desc = str(player.get("description", "No description available.")).replace("\n", " ")
                logo_path = player.get("logo_path")

                # Image paragraph (if logo available)
                if logo_path and os.path.exists(logo_path):
                    img_para = paragraph.insert_paragraph_before()
                    try:
                        img_para.add_run().add_picture(logo_path, width=Inches(1.2))
                    except Exception as exc:
                        logger.warning("Failed to add logo for %s (%s)", name, exc)
                        img_para.add_run(f"[Logo missing for {name}]")
                else:
                    paragraph.insert_paragraph_before(f"[Logo missing for {name}]")

                # Text paragraph: bold name + description
                text_para = paragraph.insert_paragraph_before()
                name_run = text_para.add_run(f"{name}: ")
                name_run.bold = True
                text_para.add_run(desc)

                # Spacer line
                paragraph.insert_paragraph_before("")

            return True
    return False


def add_related_products_section(doc: Document, placeholder_text: str, products_data: List[Dict[str, Any]]) -> bool:
    """
    Adds a 'Related Products' section where each product is displayed
    inside a VML textbox with the specified border color.
    """
    if not products_data:
        return False

    target_paragraph = None
    for paragraph in doc.paragraphs:
        if placeholder_text in paragraph.text:
            target_paragraph = paragraph
            break

    if not target_paragraph:
        return False

    # Remove placeholder text
    target_paragraph.text = target_paragraph.text.replace(placeholder_text, "")

    for product in products_data:
        name = str(product.get("name", "Unknown Product"))
        desc = str(product.get("description", "No description provided."))

        # Anchor paragraph before the placeholder for the textbox
        p = target_paragraph.insert_paragraph_before()
        p_xml = p._p

        # Build: w:r -> w:pict -> v:shape -> v:textbox -> w:txbxContent -> (w:p name, w:p desc)
        run = OxmlElement("w:r")

        pict = OxmlElement("w:pict")

        shape = OxmlElement("v:shape")
        shape.set("id", f"ProductBox_{_sanitize_filename(name)}")
        # Width roughly matches page content width (~6.5in = 468pt). Height generous for two lines.
        shape.set("style", "width:468pt;height:80pt;mso-wrap-style:square")
        shape.set("strokecolor", "#a02b93")
        shape.set("strokeweight", "1pt")
        shape.set("fillcolor", "#F2F2F2")

        textbox = OxmlElement("v:textbox")
        textbox.set("inset", "5pt,5pt,5pt,5pt")
        # Let text expand if needed
        textbox.set("style", "mso-fit-shape-to-text:t")
        shape.append(textbox)

        txbx_content = OxmlElement("w:txbxContent")

        # Name paragraph (bold)
        name_p = OxmlElement("w:p")
        name_r = OxmlElement("w:r")
        name_rpr = OxmlElement("w:rPr")
        name_b = OxmlElement("w:b")
        name_rpr.append(name_b)
        name_r.append(name_rpr)
        name_t = OxmlElement("w:t")
        name_t.set(qn("xml:space"), "preserve")
        name_t.text = name
        name_r.append(name_t)
        name_p.append(name_r)
        txbx_content.append(name_p)

        # Description paragraph (regular)
        desc_p = OxmlElement("w:p")
        desc_r = OxmlElement("w:r")
        desc_t = OxmlElement("w:t")
        desc_t.set(qn("xml:space"), "preserve")
        desc_t.text = desc
        desc_r.append(desc_t)
        desc_p.append(desc_r)
        txbx_content.append(desc_p)

        textbox.append(txbx_content)
        pict.append(shape)
        run.append(pict)
        p_xml.append(run)

        # Spacer line between boxes
        target_paragraph.insert_paragraph_before("")

    logger.info("Related Products section successfully added as textboxes.")
    return True


# -----------------------------
# Report creation
# -----------------------------

def _ensure_placeholder_tokens(context: Dict[str, Any]) -> Dict[str, Any]:
    """Ensure context contains placeholder tokens for docxtpl render stage."""
    ctx = dict(context)

    token_map = {
        "key_players_placeholder": "$$KEY_PLAYERS$$",
        "threat_actor_placeholder": "$$THREAT_ACTOR$$",
        "malware_placeholder": "$$MALWARE$$",
        "ttp_placeholder": "$$TTP$$",
        "related_products_placeholder": "$$RELATED_PRODUCTS$$",
    }
    for k, v in token_map.items():
        ctx.setdefault(k, v)

    legacy_keys = {
        "key_players_data_placeholder": "$$KEY_PLAYERS$$",
        "key_players_data_placeholder ": "$$KEY_PLAYERS$$",
        "threat_actor_table_placeholder": "$$THREAT_ACTOR$$",
        "malware_table_placeholder": "$$MALWARE$$",
        "ttp_table_placeholder": "$$TTP$$",
        "related_products_table_placeholder": "$$RELATED_PRODUCTS$$",
    }
    for k, v in legacy_keys.items():
        ctx.setdefault(k, v)

    return ctx


def create_report_from_template(
    context: Dict[str, Any],
    template_path: str = "SalesReportTemplate.docx",
    output_path: Optional[str] = None,
) -> Optional[str]:
    """
    Generate a DOCX report from a template, filling text placeholders via
    docxtpl, then dynamically injecting sections where placeholder tokens are.

    Args:
        context: Data for both jinja placeholders and dynamic blocks.
        template_path: Path to a DOCX template compatible with docxtpl.
        output_path: Optional explicit output path. If None, a timestamped
            filename is generated.

    Returns:
        The path to the generated DOCX file, or None on failure.
    """
    if not os.path.exists(template_path):
        logger.error("Template file not found at '%s'", template_path)
        raise FileNotFoundError(
            f"The specified template '{template_path}' does not exist."
        )

    try:
        # Stage 1: Render simple text placeholders with DocxTemplate
        tpl = DocxTemplate(template_path)
        render_ctx = _ensure_placeholder_tokens(context)
        tpl.render(render_ctx)

        temp_stream = io.BytesIO()
        tpl.save(temp_stream)
        temp_stream.seek(0)

        # Stage 2: Open rendered doc and add dynamic sections
        doc = Document(temp_stream)

        # Key players with logos
        if isinstance(context.get("key_players_data"), list):
            logger.info("Inserting key players section…")
            added = add_key_players_section(
                doc,
                placeholder_text=render_ctx.get("key_players_placeholder", "$$KEY_PLAYERS$$"),
                key_players_data=context["key_players_data"],
            )
            if not added:
                add_key_players_section(
                    doc,
                    placeholder_text=render_ctx.get(
                        "key_players_data_placeholder", "$$KEY_PLAYERS$$"
                    ),
                    key_players_data=context["key_players_data"],
                )
        else:
            logger.info("No key_players_data provided in context.")

        # Related products
        if isinstance(context.get("related_products"), list):
            add_related_products_section(
                doc,
                placeholder_text=render_ctx.get("related_products_placeholder", "$$RELATED_PRODUCTS$$"),
                products_data=context["related_products"],
            )

        # Numbered lists for threats/malware/TTPs
        if isinstance(context.get("threat_actors"), list):
            add_numbered_list(
                doc,
                placeholder_text=render_ctx.get("threat_actor_placeholder", "$$THREAT_ACTOR$$"),
                data=context["threat_actors"],
            )
        if isinstance(context.get("malware_and_tools"), list):
            add_numbered_list(
                doc,
                placeholder_text=render_ctx.get("malware_placeholder", "$$MALWARE$$"),
                data=context["malware_and_tools"],
            )
        if isinstance(context.get("ttps"), list):
            add_numbered_list(
                doc,
                placeholder_text=render_ctx.get("ttp_placeholder", "$$TTP$$"),
                data=context["ttps"],
            )

        # Stage 3: Save final document
        final_path = (
            output_path
            if output_path
            else f"Threat_Report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
        )
        doc.save(final_path)
        logger.info("DOCX report generated successfully: %s", final_path)
        return final_path

    except Exception as exc:  # Keep traceback in logs for debugging
        logger.error("Failed to generate DOCX report: %s", exc, exc_info=True)
        return None
