"""E-mail signature templates and rendering (issue #40).

Pure functions with no Graph or MCP dependency, so the rules are unit-tested
in isolation. The server never inserts a signature into outgoing mail: the
``get_mail_signature`` tool renders one from the signed-in user's profile and
the served ``mail-signature`` skill tells the client where to put it.

Template syntax
---------------
A template is HTML (or plain text) containing ``{{field}}`` placeholders, one
of :data:`SIGNATURE_FIELDS`. Rendering is line based: **a line that refers to
a field with no value is left out**, so a missing job title or phone number
removes its whole line (label included) instead of leaving ``Phone: `` behind.
Put each optional field on its own line: a one-line (minified) template loses
everything when any field on it is empty, which the tool reports as a failure.
Lines without placeholders are always kept. Values are HTML-escaped in the
HTML template and inserted verbatim (after control characters are removed)
in the text template.
"""

from __future__ import annotations

import html
import re
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import urlsplit

from mcp_microsoft.common.text import strip_html

SIGNATURE_FIELDS: tuple[str, ...] = (
    "display_name",
    "job_title",
    "email",
    "business_phone",
    "mobile_phone",
    "office_location",
    "logo_url",
)

# Bounds: a template is operator configuration, not a document store.
MAX_TEMPLATE_BYTES = 16 * 1024
MAX_FIELD_CHARS = 256
MAX_LOGO_URL_CHARS = 2048

_PLACEHOLDER = re.compile(r"\{\{\s*([a-z_]+)\s*\}\}")
_ANY_BRACES = re.compile(r"\{\{.*?\}\}")
_CONTROL_CHARS = re.compile(r"[\x00-\x1f\x7f]+")

DEFAULT_HTML_TEMPLATE = """\
<div style="font-family:Segoe UI,Helvetica,Arial,sans-serif;font-size:10pt;line-height:1.4;color:#333333">
<img src="{{logo_url}}" alt="" style="display:block;max-height:48px;margin-bottom:6px">
<strong>{{display_name}}</strong><br>
{{job_title}}<br>
{{office_location}}<br>
<a href="mailto:{{email}}">{{email}}</a><br>
Phone: {{business_phone}}<br>
Mobile: {{mobile_phone}}
</div>"""

# "-- " (dash dash space) is the conventional plain-text signature separator.
DEFAULT_TEXT_TEMPLATE = "-- \n" + """\
{{display_name}}
{{job_title}}
{{office_location}}
{{email}}
Phone: {{business_phone}}
Mobile: {{mobile_phone}}"""


class SignatureConfigError(ValueError):
    """Operator signature configuration is invalid (raised at startup)."""


@dataclass(frozen=True)
class SignatureTemplates:
    """Validated templates plus the operator logo URL."""

    html: str
    text: str | None
    """``None`` means: derive the text form from the rendered HTML."""
    logo_url: str = ""


@dataclass(frozen=True)
class RenderedSignature:
    html: str
    text: str
    fields_used: tuple[str, ...]
    missing_fields: tuple[str, ...]


def clean_field(value: str | None) -> str:
    """Collapse control characters (newlines included) and bound the length."""
    if not value:
        return ""
    cleaned = _CONTROL_CHARS.sub(" ", value).strip()
    return cleaned[:MAX_FIELD_CHARS]


def validate_template(template: str, *, source: str) -> str:
    """Reject templates that are too large or use unknown placeholders."""
    if len(template.encode("utf-8")) > MAX_TEMPLATE_BYTES:
        raise SignatureConfigError(
            f"{source} is larger than {MAX_TEMPLATE_BYTES} bytes"
        )
    # Every "{{" / "}}" must belong to a known placeholder: a misspelt one
    # ({{Display_Name}}, {{ job-title }}) would otherwise reach recipients as
    # literal text.
    unknown = sorted(
        {name for name in _PLACEHOLDER.findall(template)} - set(SIGNATURE_FIELDS)
    )
    leftover = _PLACEHOLDER.sub("", template)
    if "{{{" in template or "}}}" in template or "{{" in leftover or "}}" in leftover:
        unknown.extend(
            sorted({token.strip() for token in _ANY_BRACES.findall(leftover)})
            or ["(unbalanced braces)"]
        )
    if unknown:
        raise SignatureConfigError(
            f"{source} uses unknown or malformed placeholder(s) "
            f"{', '.join(unknown)}; allowed: "
            + ", ".join("{{" + name + "}}" for name in SIGNATURE_FIELDS)
        )
    if not template.strip():
        raise SignatureConfigError(f"{source} is empty")
    return template


def validate_logo_url(url: str) -> str:
    """Accept only an absolute https:// URL (it is embedded in outgoing mail)."""
    if not url:
        return ""
    if len(url) > MAX_LOGO_URL_CHARS or _CONTROL_CHARS.search(url) or " " in url:
        raise SignatureConfigError(
            "MCP_MAIL_SIGNATURE_LOGO_URL must be a single https:// URL "
            f"of at most {MAX_LOGO_URL_CHARS} characters"
        )
    parts = urlsplit(url)
    if parts.scheme.lower() != "https" or not parts.hostname:
        raise SignatureConfigError(
            "MCP_MAIL_SIGNATURE_LOGO_URL must be an absolute https:// URL"
        )
    return url


def _read_template_file(path: str, env_name: str) -> str:
    file_path = Path(path).expanduser()
    try:
        size = file_path.stat().st_size
        if size > MAX_TEMPLATE_BYTES:
            raise SignatureConfigError(
                f"{env_name} file is larger than {MAX_TEMPLATE_BYTES} bytes"
            )
        content = file_path.read_text(encoding="utf-8")
    except SignatureConfigError:
        raise
    except (OSError, UnicodeDecodeError) as exc:
        raise SignatureConfigError(
            f"{env_name} could not be read as a UTF-8 file ({type(exc).__name__})"
        ) from exc
    return validate_template(content, source=env_name)


def load_signature_templates(
    *,
    html_template_file: str = "",
    text_template_file: str = "",
    logo_url: str = "",
) -> SignatureTemplates:
    """Load and validate operator templates, falling back to the defaults.

    With a custom HTML template and no text template, the text form is
    derived from the rendered HTML so both forms carry the same content.
    """
    logo = validate_logo_url(logo_url)
    if html_template_file:
        html_template = _read_template_file(
            html_template_file, "MCP_MAIL_SIGNATURE_TEMPLATE_FILE"
        )
        text_template: str | None = None
    else:
        html_template = DEFAULT_HTML_TEMPLATE
        text_template = DEFAULT_TEXT_TEMPLATE
    if text_template_file:
        text_template = _read_template_file(
            text_template_file, "MCP_MAIL_SIGNATURE_TEXT_TEMPLATE_FILE"
        )
    return SignatureTemplates(html=html_template, text=text_template, logo_url=logo)


def _render_lines(template: str, values: dict[str, str], *, escape: bool) -> str:
    kept: list[str] = []
    for line in template.splitlines():
        names = _PLACEHOLDER.findall(line)
        if any(not values.get(name) for name in names):
            continue

        def substitute(match: re.Match[str]) -> str:
            value = values[match.group(1)]
            return html.escape(value, quote=True) if escape else value

        kept.append(_PLACEHOLDER.sub(substitute, line))
    return "\n".join(kept)


def _text_from_html(rendered_html: str) -> str:
    # Side-by-side table cells would otherwise run together ("AnnCTO").
    spaced = re.sub(r"</t[dh]\s*>", " ", rendered_html, flags=re.IGNORECASE)
    lines = [" ".join(line.split()) for line in strip_html(spaced).splitlines()]
    body = "\n".join(line for line in lines if line)
    return f"-- \n{body}" if body else ""


def render_signature(
    templates: SignatureTemplates, fields: dict[str, str | None]
) -> RenderedSignature:
    """Render both forms of the signature from profile values.

    ``fields`` maps names from :data:`SIGNATURE_FIELDS` (except ``logo_url``,
    which comes from the operator configuration) to values; missing or blank
    values drop their template lines.
    """
    values = {name: clean_field(fields.get(name)) for name in SIGNATURE_FIELDS}
    values["logo_url"] = templates.logo_url

    rendered_html = _render_lines(templates.html, values, escape=True)
    if templates.text is None:
        rendered_text = _text_from_html(rendered_html)
    else:
        rendered_text = _render_lines(templates.text, values, escape=False)

    referenced = set(_PLACEHOLDER.findall(templates.html))
    if templates.text is not None:
        referenced |= set(_PLACEHOLDER.findall(templates.text))
    ordered = [name for name in SIGNATURE_FIELDS if name in referenced]
    return RenderedSignature(
        html=rendered_html,
        text=rendered_text,
        fields_used=tuple(name for name in ordered if values[name]),
        # The logo is operator configuration, not a profile value the user
        # could supply, so an unset logo is not reported as missing.
        missing_fields=tuple(
            name for name in ordered if not values[name] and name != "logo_url"
        ),
    )
