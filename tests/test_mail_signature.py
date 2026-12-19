"""Mail signature served as an MCP skill (issue #40).

The server renders a signature (get_mail_signature) and serves the
mail-signature skill that tells the client where to put it. It never changes
an outgoing message body itself.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from fastmcp import Client, FastMCP
from fastmcp.skills import SkillsClientExtension

from mcp_microsoft.common.signature import (
    DEFAULT_HTML_TEMPLATE,
    MAX_TEMPLATE_BYTES,
    SignatureConfigError,
    SignatureTemplates,
    load_signature_templates,
    render_signature,
)
from mcp_microsoft.config import AppConfig, reset_app_config
from mcp_microsoft.models import MailSignatureResponse
from mcp_microsoft.runtime import reset_runtime_state
from mcp_microsoft.tools import drafts, mail, signature

_TENANT_GUID = "11111111-2222-3333-4444-555555555555"

_FULL_PROFILE = {
    "displayName": "Dana Swope",
    "jobTitle": "Head of Sales",
    "mail": "dana@contoso.com",
    "userPrincipalName": "dana@contoso.onmicrosoft.com",
    "businessPhones": ["+1 425 555 0100"],
    "mobilePhone": "+1 425 555 0101",
    "officeLocation": "Building 4",
}

_SIGNATURE_ENV = (
    "MCP_ENABLE_MAIL_SIGNATURE",
    "MCP_MAIL_SIGNATURE_TEMPLATE_FILE",
    "MCP_MAIL_SIGNATURE_TEXT_TEMPLATE_FILE",
    "MCP_MAIL_SIGNATURE_LOGO_URL",
    "MCP_TRANSPORT",
    "MCP_ENABLE_TEAMS",
    "MCP_ENABLE_SHAREPOINT",
)


@pytest.fixture(autouse=True)
def _isolated(monkeypatch: pytest.MonkeyPatch, tmp_path: Path):
    for name in _SIGNATURE_ENV:
        monkeypatch.delenv(name, raising=False)
    monkeypatch.setenv("MS365_CREDENTIALS_DIR", str(tmp_path / "creds"))
    monkeypatch.setenv("MS365_CLIENT_ID", "boot-client")
    monkeypatch.setenv("MS365_TENANT_ID", "consumers")
    monkeypatch.setenv("MCP_ENABLE_TEAMS", "false")
    monkeypatch.setenv("MCP_ENABLE_SHAREPOINT", "false")
    reset_runtime_state()
    reset_app_config()
    monkeypatch.setattr(signature, "_templates", None)
    yield
    reset_runtime_state()
    reset_app_config()


class _ProfileGraph:
    def __init__(self, profile: dict) -> None:
        self.profile = profile
        self.calls: list[tuple[str, dict | None]] = []

    async def get(self, path: str, params: dict | None = None, **_: object):
        self.calls.append((path, params))
        return self.profile


def _use_profile(monkeypatch: pytest.MonkeyPatch, profile: dict) -> _ProfileGraph:
    graph = _ProfileGraph(profile)
    monkeypatch.setattr(signature, "get_graph", lambda _profile: graph)
    return graph


def _default_templates(logo_url: str = "") -> SignatureTemplates:
    return load_signature_templates(logo_url=logo_url)


def _build_server(monkeypatch: pytest.MonkeyPatch, **env: str):
    import mcp_microsoft.server as server_mod

    for name, value in env.items():
        monkeypatch.setenv(name, value)
    reset_runtime_state()
    return server_mod.get_mcp_server(reset=True)


# ---------------------------------------------------------------------------
# Rendering rules
# ---------------------------------------------------------------------------


def test_default_signature_contains_every_profile_field() -> None:
    rendered = render_signature(
        _default_templates("https://cdn.contoso.com/logo.png"),
        {
            "display_name": "Dana Swope",
            "job_title": "Head of Sales",
            "email": "dana@contoso.com",
            "business_phone": "+1 425 555 0100",
            "mobile_phone": "+1 425 555 0101",
            "office_location": "Building 4",
        },
    )

    assert '<img src="https://cdn.contoso.com/logo.png"' in rendered.html
    assert "<strong>Dana Swope</strong>" in rendered.html
    assert 'href="mailto:dana@contoso.com"' in rendered.html
    assert "Phone: +1 425 555 0100" in rendered.html
    assert rendered.text.startswith("-- \nDana Swope\nHead of Sales\n")
    assert rendered.missing_fields == ()
    assert "logo_url" in rendered.fields_used


def test_missing_fields_drop_their_whole_line() -> None:
    rendered = render_signature(
        _default_templates(),
        {"display_name": "Dana Swope", "email": "dana@contoso.com", "job_title": "  "},
    )

    assert "Phone:" not in rendered.html
    assert "Mobile:" not in rendered.html
    assert "<img" not in rendered.html  # no logo configured
    assert "Phone:" not in rendered.text
    assert rendered.text == "-- \nDana Swope\ndana@contoso.com"
    # The logo is operator configuration, never reported as missing.
    assert set(rendered.missing_fields) == {
        "job_title",
        "business_phone",
        "mobile_phone",
        "office_location",
    }
    assert rendered.fields_used == ("display_name", "email")


def test_profile_values_are_html_escaped_and_single_line() -> None:
    rendered = render_signature(
        _default_templates(),
        {"display_name": '<script>alert("x")</script>', "job_title": "R&D\nLead\x00"},
    )

    assert "<script>" not in rendered.html
    assert "&lt;script&gt;alert(&quot;x&quot;)&lt;/script&gt;" in rendered.html
    assert "R&amp;D Lead<br>" in rendered.html
    # Text form is not HTML: values are verbatim but cannot add lines.
    assert "R&D Lead" in rendered.text
    assert "\x00" not in rendered.text


def test_custom_html_template_derives_the_text_form(tmp_path: Path) -> None:
    template = tmp_path / "sig.html"
    template.write_text(
        "<p><b>{{display_name}}</b> | Contoso Ltd</p>\n<p>{{job_title}}</p>\n",
        encoding="utf-8",
    )

    templates = load_signature_templates(html_template_file=str(template))
    rendered = render_signature(templates, {"display_name": "Dana"})

    assert rendered.html == "<p><b>Dana</b> | Contoso Ltd</p>"
    assert rendered.text == "-- \nDana | Contoso Ltd"
    assert rendered.missing_fields == ("job_title",)


def test_custom_text_template_is_used_verbatim(tmp_path: Path) -> None:
    text_template = tmp_path / "sig.txt"
    text_template.write_text("Regards,\n{{display_name}}\n", encoding="utf-8")

    templates = load_signature_templates(text_template_file=str(text_template))
    rendered = render_signature(templates, {"display_name": "Dana"})

    assert templates.html == DEFAULT_HTML_TEMPLATE
    assert rendered.text == "Regards,\nDana"


def test_template_with_unknown_placeholder_is_rejected(tmp_path: Path) -> None:
    template = tmp_path / "sig.html"
    template.write_text("{{display_name}} {{manager}}", encoding="utf-8")

    with pytest.raises(SignatureConfigError, match="manager"):
        load_signature_templates(html_template_file=str(template))


@pytest.mark.parametrize(
    "template",
    [
        "<b>{{Display_Name}}</b>",
        "{{ job-title }}",
        "{{display_name1}}",
        "{{{display_name}}}",
        "Name: {{display_name}} }}",
    ],
)
def test_misspelt_or_malformed_placeholders_are_rejected(template: str) -> None:
    from mcp_microsoft.common.signature import validate_template

    with pytest.raises(SignatureConfigError, match="malformed"):
        validate_template(template, source="T")


def test_oversized_or_unreadable_template_is_rejected(tmp_path: Path) -> None:
    big = tmp_path / "big.html"
    big.write_text("x" * (MAX_TEMPLATE_BYTES + 1), encoding="utf-8")
    with pytest.raises(SignatureConfigError, match="larger than"):
        load_signature_templates(html_template_file=str(big))

    with pytest.raises(SignatureConfigError, match="could not be read"):
        load_signature_templates(html_template_file=str(tmp_path / "missing.html"))


@pytest.mark.parametrize(
    "url",
    [
        "http://cdn.contoso.com/logo.png",
        "javascript:alert(1)",
        "//cdn.contoso.com/logo.png",
        "https://cdn.contoso.com/a b.png",
        "file:///etc/passwd",
    ],
)
def test_logo_url_must_be_absolute_https(url: str) -> None:
    with pytest.raises(SignatureConfigError, match="MCP_MAIL_SIGNATURE_LOGO_URL"):
        load_signature_templates(logo_url=url)


# ---------------------------------------------------------------------------
# get_mail_signature
# ---------------------------------------------------------------------------


@pytest.mark.asyncio
async def test_get_mail_signature_reads_only_the_default_profile_properties(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    graph = _use_profile(monkeypatch, _FULL_PROFILE)

    result = await signature.get_mail_signature(signature.GetMailSignatureInput())

    assert isinstance(result, MailSignatureResponse)
    assert result.success is True
    assert result.skill_uri == "skill://mail-signature/SKILL.md"
    assert "Head of Sales" in result.html
    assert "dana@contoso.com" in result.text
    assert graph.calls == [
        (
            "/me",
            {
                "$select": "displayName,jobTitle,mail,userPrincipalName,"
                "businessPhones,mobilePhone,officeLocation"
            },
        )
    ]


@pytest.mark.asyncio
async def test_get_mail_signature_handles_sparse_personal_profile(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    _use_profile(
        monkeypatch,
        {
            "displayName": "Sam",
            "jobTitle": None,
            "mail": None,
            "userPrincipalName": "sam@outlook.com",
            "businessPhones": ["", " "],
            "mobilePhone": None,
        },
    )

    result = await signature.get_mail_signature(signature.GetMailSignatureInput())

    assert result.success is True
    # Personal accounts often have no mail property; the sign-in name is used.
    assert result.text == "-- \nSam\nsam@outlook.com"
    assert "business_phone" in result.missing_fields
    assert "job_title" in result.missing_fields


@pytest.mark.asyncio
async def test_overrides_replace_or_remove_profile_values(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    _use_profile(monkeypatch, _FULL_PROFILE)

    result = await signature.get_mail_signature(
        signature.GetMailSignatureInput(
            overrides={"job_title": "VP Sales", "mobile_phone": ""},
        )
    )

    assert "VP Sales" in result.text
    assert "Head of Sales" not in result.text
    assert "Mobile:" not in result.text
    assert "mobile_phone" in result.missing_fields


@pytest.mark.asyncio
async def test_empty_profile_is_a_structured_failure(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    _use_profile(monkeypatch, {})

    result = await signature.get_mail_signature(signature.GetMailSignatureInput())

    assert result.success is False
    assert result.html == "" and result.text == ""
    assert "none of the fields" in (result.error or "")


def test_overrides_reject_unknown_and_oversized_values() -> None:
    with pytest.raises(ValueError):
        signature.GetMailSignatureInput(overrides={"manager": "x"})
    with pytest.raises(ValueError):
        signature.GetMailSignatureInput(overrides={"job_title": "x" * 257})


# ---------------------------------------------------------------------------
# Schema and registration
# ---------------------------------------------------------------------------


@pytest.mark.asyncio
async def test_get_mail_signature_schema_and_annotations() -> None:
    mcp = FastMCP("test-server")
    signature.register(mcp, AppConfig(enable_mail_signature=True))

    tools = {tool.name: tool for tool in await mcp.list_tools(run_middleware=False)}
    tool = tools["get_mail_signature"]

    assert tool.annotations.read_only_hint is True
    assert tool.annotations.destructive_hint is not True
    assert set(tool.parameters["properties"]) == {"overrides", "profile"}
    assert tool.parameters.get("required", []) == []
    assert tool.parameters["additionalProperties"] is False
    ref = tool.parameters["properties"]["overrides"]["anyOf"][0]["$ref"]
    overrides = tool.parameters["$defs"][ref.rsplit("/", 1)[-1]]
    assert overrides["additionalProperties"] is False
    assert set(overrides["properties"]) == {
        "display_name",
        "job_title",
        "email",
        "business_phone",
        "mobile_phone",
        "office_location",
    }
    output = tool.output_schema["properties"]
    for field in ("success", "html", "text", "fields_used", "missing_fields", "skill_uri"):
        assert field in output
    assert "User.Read" in tool.description
    assert "send_draft" in tool.description
    assert "skill://mail-signature/SKILL.md" in tool.description


@pytest.mark.asyncio
async def test_disabled_by_default_serves_nothing(monkeypatch: pytest.MonkeyPatch) -> None:
    mcp = _build_server(monkeypatch)

    tools = {tool.name: tool for tool in await mcp.list_tools(run_middleware=False)}
    resources = [str(r.uri) for r in await mcp.list_resources(run_middleware=False)]

    assert "get_mail_signature" not in tools
    assert not any(uri.startswith("skill://") for uri in resources)
    assert mcp.instructions is None
    assert "signature" not in (tools["send_email"].description or "").lower()


@pytest.mark.asyncio
async def test_enabled_server_serves_skill_tool_and_pointers(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    mcp = _build_server(monkeypatch, MCP_ENABLE_MAIL_SIGNATURE="true")

    async with Client(mcp, extensions=[SkillsClientExtension()]) as client:
        tools = {tool.name: tool for tool in await client.list_tools()}
        entries = await client.list_skills()
        skill = await client.read_skill("skill://mail-signature/SKILL.md")
        resources = {str(r.uri) for r in await client.list_resources()}

    assert "get_mail_signature" in tools
    assert [entry.uri for entry in entries] == ["skill://mail-signature/SKILL.md"]
    assert skill.name == "mail-signature"
    # Clients without the Skills extension can still read it as a resource.
    assert "skill://mail-signature/SKILL.md" in resources
    assert mcp.instructions == signature.SERVER_INSTRUCTIONS

    for name in signature.SIGNATURE_AWARE_TOOLS:
        description = tools[name].description or ""
        assert "skill://mail-signature/SKILL.md" in description, name
    assert "Never add a signature here" in tools["send_draft"].description
    assert "call get_mail_signature first" in tools["send_email"].description
    # Tools unrelated to composing mail are untouched.
    assert "signature" not in (tools["list_emails"].description or "").lower()


@pytest.mark.asyncio
async def test_http_mode_serves_skill_alongside_auth_and_middleware(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    mcp = _build_server(
        monkeypatch,
        MCP_TRANSPORT="http",
        MCP_BASE_URL="https://mcp.example.com",
        MCP_AUTH_CLIENT_ID="cid",
        MCP_AUTH_CLIENT_SECRET="secret",
        MCP_AUTH_TENANT_ID=_TENANT_GUID,
        MCP_ENABLE_MAIL_SIGNATURE="true",
    )

    tools = {tool.name for tool in await mcp.list_tools(run_middleware=False)}
    resources = {str(r.uri) for r in await mcp.list_resources(run_middleware=False)}

    assert "get_mail_signature" in tools
    assert "skill://mail-signature/SKILL.md" in resources


def test_bad_template_stops_server_startup(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    import mcp_microsoft.server as server_mod

    monkeypatch.setenv("MCP_ENABLE_MAIL_SIGNATURE", "true")
    monkeypatch.setenv("MCP_MAIL_SIGNATURE_LOGO_URL", "http://insecure.example/logo.png")
    reset_runtime_state()

    with pytest.raises(SignatureConfigError):
        server_mod.get_mcp_server(reset=True)
    with pytest.raises(SystemExit, match="MCP_MAIL_SIGNATURE_LOGO_URL"):
        server_mod._build_server_or_exit()


def test_packaged_skill_covers_every_signature_aware_tool() -> None:
    provider = signature.build_skill_provider()
    (skill,) = provider._static.values()
    body = skill.files["SKILL.md"].decode("utf-8")

    assert skill.name == signature.SKILL_NAME
    for name in signature.SIGNATURE_AWARE_TOOLS | {"get_mail_signature"}:
        assert f"`{name}`" in body, name


# ---------------------------------------------------------------------------
# Scopes and configuration
# ---------------------------------------------------------------------------


def test_user_read_is_requested_only_when_enabled(monkeypatch: pytest.MonkeyPatch) -> None:
    from mcp_microsoft.profiles import build_default_scopes
    from mcp_microsoft.server import build_graph_authorize_scopes

    assert "User.Read" not in build_default_scopes()
    monkeypatch.setenv("MCP_ENABLE_MAIL_SIGNATURE", "true")
    reset_app_config()
    assert "User.Read" in build_default_scopes()

    base = dict(
        transport="http",
        base_url="https://mcp.example.com",
        auth_client_id="cid",
        auth_client_secret="secret",
        auth_tenant_id=_TENANT_GUID,
    )
    assert "https://graph.microsoft.com/User.Read" not in build_graph_authorize_scopes(
        AppConfig(**base)
    )
    assert "https://graph.microsoft.com/User.Read" in build_graph_authorize_scopes(
        AppConfig(**base, enable_mail_signature=True)
    )


def test_signature_env_parsing(monkeypatch: pytest.MonkeyPatch) -> None:
    assert AppConfig.from_env().enable_mail_signature is False

    monkeypatch.setenv("MCP_ENABLE_MAIL_SIGNATURE", "yes")
    monkeypatch.setenv("MCP_MAIL_SIGNATURE_TEMPLATE_FILE", " /etc/sig.html ")
    monkeypatch.setenv("MCP_MAIL_SIGNATURE_TEXT_TEMPLATE_FILE", "/etc/sig.txt")
    monkeypatch.setenv("MCP_MAIL_SIGNATURE_LOGO_URL", "https://cdn.example/logo.png")
    config = AppConfig.from_env()

    assert config.enable_mail_signature is True
    assert config.mail_signature_template_file == "/etc/sig.html"
    assert config.mail_signature_text_template_file == "/etc/sig.txt"
    assert config.mail_signature_logo_url == "https://cdn.example/logo.png"


# ---------------------------------------------------------------------------
# The server never injects a signature
# ---------------------------------------------------------------------------


@pytest.mark.asyncio
async def test_send_and_draft_bodies_are_sent_unchanged_when_enabled(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setenv("MCP_ENABLE_MAIL_SIGNATURE", "true")
    reset_app_config()
    posted: list[dict] = []

    class RecordingGraph:
        async def post(self, path: str, json: dict | None = None, **_: object):
            posted.append(json or {})
            return {"id": "draft-1", "isDraft": True}

        async def get(self, *_: object, **__: object):  # pragma: no cover - guard
            raise AssertionError("send tools must not read the profile")

    monkeypatch.setattr(mail, "get_graph", lambda _profile: RecordingGraph())
    monkeypatch.setattr(drafts, "get_graph", lambda _profile: RecordingGraph())

    await mail.send_email(
        mail.SendEmailInput(to="a@example.com", subject="s", body="Hello")
    )
    await drafts.create_draft(
        drafts.CreateDraftInput(to="a@example.com", subject="s", body="Hello")
    )
    await drafts.create_reply_draft(
        drafts.CreateReplyDraftInput(message_id="m1", body="Thanks")
    )

    assert posted[0]["message"]["body"]["content"] == "Hello"
    assert posted[1]["body"]["content"] == "Hello"
    assert posted[2] == {"comment": "Thanks"}


@pytest.mark.asyncio
async def test_static_operator_template_needs_no_profile_fields(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    template = tmp_path / "static.html"
    template.write_text("<p>Contoso Ltd · contoso.com</p>", encoding="utf-8")
    signature.configure_templates(
        AppConfig(enable_mail_signature=True, mail_signature_template_file=str(template))
    )
    _use_profile(monkeypatch, {})

    result = await signature.get_mail_signature(signature.GetMailSignatureInput())

    assert result.success is True
    assert result.html == "<p>Contoso Ltd · contoso.com</p>"
    assert result.text == "-- \nContoso Ltd · contoso.com"


def test_derived_text_separates_table_cells(tmp_path: Path) -> None:
    template = tmp_path / "table.html"
    template.write_text(
        "<table><tr>\n<td>{{display_name}}</td><td>{{job_title}}</td>\n</tr></table>",
        encoding="utf-8",
    )

    rendered = render_signature(
        load_signature_templates(html_template_file=str(template)),
        {"display_name": "Ann", "job_title": "CTO"},
    )

    assert rendered.text == "-- \nAnn CTO"


@pytest.mark.asyncio
async def test_one_line_template_that_loses_its_line_is_a_failure(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    template = tmp_path / "minified.html"
    template.write_text(
        "<table><tr><td><b>{{display_name}}</b><br>{{job_title}}<br>"
        "M: {{mobile_phone}}</td></tr></table>",
        encoding="utf-8",
    )
    signature.configure_templates(
        AppConfig(enable_mail_signature=True, mail_signature_template_file=str(template))
    )
    _use_profile(monkeypatch, {"displayName": "Ann", "jobTitle": "CTO"})

    result = await signature.get_mail_signature(signature.GetMailSignatureInput())

    assert result.success is False
    assert result.html == ""
    assert "mobile_phone" in (result.error or "")


@pytest.mark.asyncio
async def test_enabling_the_flag_only_appends_the_note(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    plain = FastMCP("plain")
    mail.register(plain)
    drafts.register(plain)
    before = {t.name: t.description for t in await plain.list_tools(run_middleware=False)}

    monkeypatch.setenv("MCP_ENABLE_MAIL_SIGNATURE", "true")
    reset_app_config()
    noted = FastMCP("noted")
    mail.register(noted)
    drafts.register(noted)
    after = {t.name: t.description for t in await noted.list_tools(run_middleware=False)}

    for name in signature.SIGNATURE_AWARE_TOOLS:
        note = signature.signature_tool_note(name)
        assert after[name] == f"{before[name]}\n\n{note}", name
        assert "Returns:" not in after[name]
    assert after["list_drafts"] == before["list_drafts"]
