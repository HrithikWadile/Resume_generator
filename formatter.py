"""
formatter.py
------------
ATS-safe text formatting utilities.
Handles bullet truncation, keyword injection, and content normalization.
"""

import re
from typing import List, Optional

# Max characters per bullet before truncation (≈ 2 printed lines at ~95 chars/line)
MAX_BULLET_CHARS = 190

# High-value ATS keywords to preserve / inject when --role is used
ROLE_KEYWORD_MAP = {
    "ai engineer": [
        "LLM", "RAG", "LangChain", "LangGraph", "Transformer", "Inference",
        "Prompt Engineering", "Vector DB", "Embeddings", "AI/ML Pipeline",
    ],
    "backend engineer": [
        "FastAPI", "REST API", "Microservices", "PostgreSQL", "Redis",
        "Docker", "Kubernetes", "CI/CD", "Scalability", "Async",
    ],
    "data engineer": [
        "ETL", "Spark", "Hadoop", "Airflow", "Data Pipeline", "Snowflake",
        "dbt", "S3", "Kafka", "SQL", "Data Warehouse",
    ],
    "mlops engineer": [
        "MLflow", "Model Registry", "Feature Store", "CI/CD", "Docker",
        "Kubernetes", "Monitoring", "Drift Detection", "Kubeflow", "Sagemaker",
    ],
    "devops engineer": [
        "CI/CD", "Jenkins", "GitHub Actions", "Terraform", "Ansible",
        "Docker", "Kubernetes", "Monitoring", "Linux", "Infrastructure as Code",
    ],
}


# ---------------------------------------------------------------------------
# Public helpers
# ---------------------------------------------------------------------------

def clean_text(text: str) -> str:
    """Strip emojis, icons, and non-ASCII decorative characters."""
    # Remove emoji unicode ranges
    emoji_pattern = re.compile(
        "[\U0001F600-\U0001F64F"
        "\U0001F300-\U0001F5FF"
        "\U0001F680-\U0001F6FF"
        "\U0001F1E0-\U0001F1FF"
        "\U00002500-\U00002BEF"
        "\U0001F900-\U0001F9FF"
        "\U0001FA00-\U0001FA6F"
        "\U0001FA70-\U0001FAFF"
        "\u2702-\u27B0"
        "\u24C2-\U0001F251"
        "]+",
        flags=re.UNICODE,
    )
    text = emoji_pattern.sub("", text)
    # Remove bullet unicode chars and replace with plain "-"
    text = re.sub(r"[•◦▸▹►▻‣⁃∙]", "-", text)
    # Collapse multiple spaces
    text = re.sub(r" {2,}", " ", text)
    return text.strip()


def truncate_bullet(bullet: str, max_chars: int = MAX_BULLET_CHARS) -> str:
    """
    Truncate a bullet point to fit within max_chars.
    Cuts at the last complete word before the limit and appends '…'.
    """
    bullet = clean_text(bullet)
    if len(bullet) <= max_chars:
        return bullet
    truncated = bullet[:max_chars].rsplit(" ", 1)[0]
    return truncated.rstrip(".,;:") + "..."


def format_bullets(bullets: List[str], max_chars: int = MAX_BULLET_CHARS) -> List[str]:
    """Clean and truncate a list of bullet points."""
    return [truncate_bullet(b, max_chars) for b in bullets if b.strip()]


def format_date_range(start: str, end: str) -> str:
    """Return a standardized date range string."""
    if not end or not end.strip():
        return start.strip()
    end = end.strip() if end.strip().lower() != "present" else "Present"
    return f"{start.strip()} – {end}"


def format_contact_line(data: dict) -> str:
    """Build a single-line contact string for ATS text extraction."""
    parts = []
    if data.get("phone"):
        parts.append(data["phone"])
    if data.get("email"):
        parts.append(data["email"])
    if data.get("linkedin"):
        parts.append(data["linkedin"])
    if data.get("github"):
        parts.append(data["github"])
    return "  |  ".join(parts)


def get_role_keywords(role: Optional[str]) -> List[str]:
    """Return ATS keywords for a given role string (case-insensitive lookup)."""
    if not role:
        return []
    role_lower = role.lower().strip()
    for key, keywords in ROLE_KEYWORD_MAP.items():
        if key in role_lower or role_lower in key:
            return keywords
    return []


def inject_keywords_into_summary(summary: str, keywords: List[str]) -> str:
    """
    Append missing high-value keywords to the summary in a natural way.
    Only adds keywords not already present (case-insensitive).
    """
    # Disabled keyword stuffing at user request to ensure CV remains clean
    return summary


def normalize_skills(skills: dict) -> dict:
    """Ensure all skill values are lists of strings."""
    normalized = {}
    for category, items in skills.items():
        if isinstance(items, list):
            normalized[category] = [str(i).strip() for i in items if str(i).strip()]
        elif isinstance(items, str):
            normalized[category] = [s.strip() for s in items.split(",") if s.strip()]
        else:
            normalized[category] = [str(items).strip()]
    return normalized
