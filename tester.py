import base64
import logging
import os
from datetime import datetime

from docx import Document
from sales_report_generator import create_report_from_template

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
)
logger = logging.getLogger(__name__)

# -----------------------------
# Demo data
# -----------------------------

narrative_content = {
    "threat_landscape": "This is a placeholder for the threat landscape.",
}

threat_actors_data = [
    {
        "name": "APT-Example1",
        "description": "A fictional threat actor for demo purposes.",
        "url": "https://example.com/threat-actor1",
    },
    {
        "name": "APT-Example2",
        "description": "A fictional threat actor for demo purposes.",
        "url": "https://example.com/threat-actor2",
    },
]

malware_data = [
    {
        "name": "ExampleMalware1",
        "description": "A sample malware used for demonstration.",
        "url": "https://example.com/malware1",
    },
    {
        "name": "ExampleMalware2",
        "description": "A sample malware used for demonstration.",
        "url": "https://example.com/malware2",
    },
]

ttps_data = [
    {
        "name": "T1059",
        "description": "Command and scripting interpreter.",
        "url": "https://attack.mitre.org/techniques/T1059/",
    },
    {
        "name": "T1058",
        "description": "example technique.",
        "url": "https://attack.mitre.org/techniques/T1058/",
    },
]

key_players = [
    {
        "name": "Siemens",
        "description": (
            "A significant player with its own cybersecurity offerings, including "
            "AI-driven monitoring and detection services for the energy industry."
        ),
        "url": "https://www.siemens.com",
    },
    {
        "name": "IBM",
        "description": (
            "A large technology provider with offerings for the cloud security market "
            "within the energy sector."
        ),
        "url": "https://www.ibm.com",
    },
    {
        "name": "Nozomi Networks",
        "description": (
            "Focuses on operational technology (OT) and industrial internet of things "
            "(IIoT) cybersecurity, with deployments in major utilities like Enel and GE Power."
        ),
        "url": "https://www.nozominetworks.com",
    },
]

related_products_data = [
    {
        "name": "Managed Firewall Security",
        "description": "Protects the most important assets, with a dedicated team of security experts and constantly evolving technology.",
    },
    {
        "name": "Managed Cloud Security",
        "description": "Combines leading cloud security solutions with our managed services and security consulting.",
    },
]


# -----------------------------
# Context for template rendering
# -----------------------------

report_context = {
    # Simple text placeholders (docxtpl jinja in the template)
    "threat_landscape": narrative_content.get(
        "threat_landscape", "Landscape analysis could not be generated."
    ),

    # Explicit tokens that will be left in the doc after render, and then
    # replaced with dynamic content by our helper functions.
    "key_players_placeholder": "$$KEY_PLAYERS$$",
    "threat_actor_placeholder": "$$THREAT_ACTOR$$",
    "malware_placeholder": "$$MALWARE$$",
    "ttp_placeholder": "$$TTP$$",
    "related_products_placeholder": "$$RELATED_PRODUCTS$$",

    # Back-compat: support older template variable names
    "key_players_data_placeholder": "$$KEY_PLAYERS$$",
    "key_players_data_placeholder ": "$$KEY_PLAYERS$$",
    "threat_actor_table_placeholder": "$$THREAT_ACTOR$$",
    "malware_table_placeholder": "$$MALWARE$$",
    "ttp_table_placeholder": "$$TTP$$",
    "related_products_table_placeholder": "$$RELATED_PRODUCTS$$",

    # Data blocks
    "key_players_data": key_players,
    "threat_actors": threat_actors_data,
    "malware_and_tools": malware_data,
    "ttps": ttps_data,
    "related_products": related_products_data,
}

# -----------------------------
# Generate report
# -----------------------------

def ensure_template_exists(path: str = "SalesReportTemplate.docx") -> None:
    if os.path.exists(path):
        return
    # Create a minimal template with jinja fields and dynamic tokens
    doc = Document()
    doc.add_heading("Threat Report", level=1)
    doc.add_paragraph("Threat Landscape:")
    p = doc.add_paragraph()
    p.add_run("{{ threat_landscape }}")
    doc.add_paragraph("")

    doc.add_paragraph("Key Players:")
    doc.add_paragraph("$$KEY_PLAYERS$$")
    doc.add_paragraph("")

    doc.add_paragraph("Threat Actors:")
    doc.add_paragraph("$$THREAT_ACTOR$$")
    doc.add_paragraph("")

    doc.add_paragraph("Malware & Tools:")
    doc.add_paragraph("$$MALWARE$$")
    doc.add_paragraph("")

    doc.add_paragraph("TTPs:")
    doc.add_paragraph("$$TTP$$")
    doc.add_paragraph("")

    doc.add_paragraph("Related Products:")
    doc.add_paragraph("$$RELATED_PRODUCTS$$")

    doc.save(path)


def main():
    ensure_template_exists()
    output_path = create_report_from_template(report_context)

    if output_path:
        logger.info("Report saved to: %s", output_path)
        with open(output_path, "rb") as f:
            b64 = base64.b64encode(f.read()).decode("utf-8")
        logger.info("Base64 length: %s", len(b64))
    else:
        logger.error("Report generation failed. See logs above.")


if __name__ == "__main__":
    main()
