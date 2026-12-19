"""
E-mail signature support (issue #40), served as an MCP skill.

When ``MCP_ENABLE_MAIL_SIGNATURE`` is on, the server publishes:

- the ``mail-signature`` skill (``skill://mail-signature/SKILL.md``) through
  FastMCP's Skills provider. It is readable as an MCP resource by any client
  and listed through the MCP Skills extension (SEP-2640) for clients that
  support it. It explains when and where to put the signature for every
  send, reply, forward and draft tool;
- the read-only ``get_mail_signature`` tool, which renders the signature from
  the signed-in user's directory profile (``GET /me``) and the operator's
  template. A client cannot build this itself: the template and logo are
  server configuration, and there is no other tool that returns the profile;
- a short pointer in the send/draft tool descriptions and the server
  instructions, because many clients never read skills or resources on their
  own.

The server never changes a message body. Outgoing mail is exactly what the
client sends, so a draft can never pick up a second copy on ``send_draft``.

Implemented:
  - get_mail_signature
"""

from __future__ import annotations

from pydantic import BaseModel, ConfigDict, Field

from mcp_microsoft.common.request_model import ToolRequestModel
from mcp_microsoft.common.signature import (
    MAX_FIELD_CHARS,
    SignatureTemplates,
    load_signature_templates,
    render_signature,
)
from mcp_microsoft.common.tooling import READ_ONLY_TOOL, register_tool
from mcp_microsoft.config import AppConfig, get_app_config
from mcp_microsoft.feature_flags import is_mail_signature_enabled
from mcp_microsoft.graph import get_graph
from mcp_microsoft.graph_types import GraphUserProfile
from mcp_microsoft.models import MailSignatureResponse

SKILL_NAME = "mail-signature"
SKILL_URI = f"skill://{SKILL_NAME}/SKILL.md"

# Every field is in Graph's default user property set, so the same $select
# works for work/school and personal Microsoft accounts.
_PROFILE_SELECT = (
    "displayName,jobTitle,mail,userPrincipalName,businessPhones,"
    "mobilePhone,officeLocation"
)

# Tools whose description gains a pointer to the skill when it is served.
SIGNATURE_AWARE_TOOLS: frozenset[str] = frozenset(
    {
        "send_email",
        "reply_email",
        "forward_email",
        "create_draft",
        "create_reply_draft",
        "update_draft",
        "send_draft",
    }
)

_COMPOSE_NOTE = (
    "E-mail signature: this server serves the mail-signature skill "
    f"({SKILL_URI}). Unless the user asked for no signature, call "
    "get_mail_signature first and add the returned signature once, at the end "
    "of the user's own text and above any quoted history. Replies with a "
    "signature go through create_reply_draft, update_draft "
    "(preserve_history=true, body_type='html') and send_draft. Placement for "
    "each tool is described in the skill and in get_mail_signature."
)
_SEND_DRAFT_NOTE = (
    "E-mail signature: send_draft sends the draft as it is. Never add a "
    "signature here; add it when the draft is created or updated "
    f"(see the mail-signature skill, {SKILL_URI})."
)

SERVER_INSTRUCTIONS = (
    "E-mail signatures: this server does not add signatures to outgoing mail. "
    f"It serves the mail-signature skill ({SKILL_URI}). Before send_email, "
    "reply_email, forward_email, create_draft, create_reply_draft or "
    "update_draft, follow that skill: call get_mail_signature and add the "
    "signature once, at the end of the user's text and above quoted history, "
    "unless the user asked for none. Reply through create_reply_draft, "
    "update_draft and send_draft when adding a signature. Never add one in "
    "send_draft."
)

_templates: SignatureTemplates | None = None


def signature_tool_note(tool_name: str, config: AppConfig | None = None) -> str | None:
    """Description paragraph for a send/draft tool, or None when not served."""
    if tool_name not in SIGNATURE_AWARE_TOOLS or not is_mail_signature_enabled(config):
        return None
    return _SEND_DRAFT_NOTE if tool_name == "send_draft" else _COMPOSE_NOTE


class SignatureOverrides(BaseModel):
    """Values that replace the directory profile for this call only."""

    model_config = ConfigDict(extra="forbid")

    display_name: str | None = Field(default=None, max_length=MAX_FIELD_CHARS)
    job_title: str | None = Field(default=None, max_length=MAX_FIELD_CHARS)
    email: str | None = Field(default=None, max_length=MAX_FIELD_CHARS)
    business_phone: str | None = Field(default=None, max_length=MAX_FIELD_CHARS)
    mobile_phone: str | None = Field(default=None, max_length=MAX_FIELD_CHARS)
    office_location: str | None = Field(default=None, max_length=MAX_FIELD_CHARS)


class GetMailSignatureInput(ToolRequestModel):
    overrides: SignatureOverrides | None = Field(
        default=None,
        description=(
            "Optional values the user gave you to use instead of their directory "
            "profile for this call, such as a job title missing from the "
            "directory. Use only values the user stated; never guess. An "
            "empty string removes that field from the signature."
        ),
    )
    profile: str | None = None


async def get_mail_signature(params: GetMailSignatureInput) -> MailSignatureResponse:
    """
    Render the signed-in user's e-mail signature. Sends nothing and changes nothing.

    The signature comes from the user's directory profile (display name, job
    title, e-mail, phones, office) and the template configured by the server's
    operator. Lines for fields with no value are left out and listed in
    missing_fields. Requires the delegated Microsoft Graph ``User.Read``
    permission.

    Placement: add the signature once, at the end of the user's own text and
    above any quoted history. Use `html` with body_type='html' in send_email,
    create_draft and update_draft. For a reply, call create_reply_draft
    without body, then update_draft(preserve_history=true, body_type='html',
    body=reply + '<br><br>' + html), then send_draft. Graph does not document
    how a reply or forward comment is rendered, so use `text` (after a blank
    line) only in the forward_email comment. Never add a signature in
    send_draft or when the text already contains it. Skip it when the user
    asks for no signature. The full procedure is the served mail-signature
    skill (skill://mail-signature/SKILL.md).

    Args:
        overrides: Optional values to use instead of the directory profile.
        profile: Microsoft 365 profile to use. Omit to use the default profile.
            Pass the same profile the message will be sent from.

    Returns:
        The signature as HTML and plain text, the fields used, and the fields
        that were missing.
    """
    templates = _get_templates()
    g = get_graph(params.profile)
    raw = await g.get("/me", params={"$select": _PROFILE_SELECT})
    profile = GraphUserProfile.model_validate(raw or {})

    fields: dict[str, str | None] = {
        "display_name": profile.display_name,
        "job_title": profile.job_title,
        "email": profile.mail or profile.user_principal_name,
        "business_phone": next(
            (phone for phone in profile.business_phones if phone and phone.strip()),
            None,
        ),
        "mobile_phone": profile.mobile_phone,
        "office_location": profile.office_location,
    }
    if params.overrides is not None:
        fields.update(params.overrides.model_dump(exclude_unset=True))

    rendered = render_signature(templates, fields)
    # A template that names profile fields but finds none of them would only
    # carry its static frame (logo, labels): report that instead of a
    # signature with no identity in it. Either form coming out empty (a
    # one-line template that lost its only line) is a failure too, so a
    # client never sends an unsigned message believing it is signed.
    referenced = {*rendered.fields_used, *rendered.missing_fields} - {"logo_url"}
    found = set(rendered.fields_used) - {"logo_url"}
    error: str | None = None
    if referenced and not found:
        error = (
            "No signature: the directory profile has none of the fields the "
            "template uses. Ask the user for the values and pass them in "
            "overrides, or send without a signature."
        )
    elif not rendered.html.strip() or not rendered.text.strip():
        error = (
            "No signature: every template line refers to a field that is "
            f"empty ({', '.join(rendered.missing_fields)}). Ask the user for "
            "the values and pass them in overrides, or send without a "
            "signature. Operators: put each optional field on its own "
            "template line."
        )
    if error is not None:
        return MailSignatureResponse(
            success=False,
            action="get_mail_signature",
            error=error,
            missing_fields=list(rendered.missing_fields),
            skill_uri=SKILL_URI,
        )
    return MailSignatureResponse(
        success=True,
        action="get_mail_signature",
        html=rendered.html,
        text=rendered.text,
        fields_used=list(rendered.fields_used),
        missing_fields=list(rendered.missing_fields),
        skill_uri=SKILL_URI,
    )


def _get_templates() -> SignatureTemplates:
    if _templates is None:
        configure_templates(get_app_config())
    assert _templates is not None
    return _templates


def configure_templates(config: AppConfig) -> SignatureTemplates:
    """Load and validate the operator templates (raises SignatureConfigError)."""
    global _templates
    _templates = load_signature_templates(
        html_template_file=config.mail_signature_template_file,
        text_template_file=config.mail_signature_text_template_file,
        logo_url=config.mail_signature_logo_url,
    )
    return _templates


def build_skill_provider():
    """The Skills provider serving the packaged ``mail-signature`` skill."""
    from fastmcp import Skill
    from fastmcp.skills.provider import SkillCatalogProvider

    return SkillCatalogProvider(
        [Skill.from_package("mcp_microsoft", f"skills/{SKILL_NAME}")]
    )


def register(server, config: AppConfig | None = None) -> None:
    """Serve the skill and the tool. Templates are validated here, so a bad
    template or logo URL stops the server at startup instead of at send time."""
    runtime_config = config or get_app_config()
    configure_templates(runtime_config)
    server.add_provider(build_skill_provider())
    register_tool(server, get_mail_signature, annotations=READ_ONLY_TOOL)
