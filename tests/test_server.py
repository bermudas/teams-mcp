"""Smoke + unit tests for mcp-server-teams."""


def test_import():
    """Package imports without error."""
    from mcp_server_teams import __version__
    assert __version__


def test_server_has_tools():
    """FastMCP server registers all expected tools."""
    from mcp_server_teams.server import mcp
    tools = mcp._tool_manager._tools
    expected = {
        "login", "login-complete", "logout",
        "list-chats", "list-chats-next",
        "list-chat-messages", "list-chat-messages-next",
        "list-chat-members",
        "find-chat", "read-chat-by-name",
        "send-chat-message",
        "search-messages",
        "list-joined-teams", "list-team-channels", "list-channel-messages",
        "search-files", "get-file-content",
    }
    missing = expected - set(tools.keys())
    assert not missing, f"Missing tools: {missing}"


def test_auth_class_instantiates():
    """TeamsAuth can be created without errors."""
    from mcp_server_teams.auth import TeamsAuth
    auth = TeamsAuth()
    assert auth._client_id
    assert auth._tenant_id


# ---------------------------------------------------------------------------
# Scope resolution
# ---------------------------------------------------------------------------

def test_extra_scopes_merge(monkeypatch):
    """TEAMS_EXTRA_SCOPES are appended without duplicating base scopes."""
    from mcp_server_teams import auth as auth_mod
    monkeypatch.setenv("TEAMS_EXTRA_SCOPES", "ChannelMessage.Read.All, Chat.Read")
    scopes = auth_mod._resolve_scopes()
    assert "ChannelMessage.Read.All" in scopes
    # base scope present exactly once despite being repeated in the env var
    assert scopes.count("Chat.Read") == 1


def test_no_extra_scopes_is_base(monkeypatch):
    """Without the env var, resolved scopes equal the base set."""
    from mcp_server_teams import auth as auth_mod
    monkeypatch.delenv("TEAMS_EXTRA_SCOPES", raising=False)
    assert auth_mod._resolve_scopes() == auth_mod.SCOPES


# ---------------------------------------------------------------------------
# HTML → text
# ---------------------------------------------------------------------------

def test_html_to_text_basic():
    from mcp_server_teams.text import html_to_text
    out = html_to_text("<p>Hello <b>world</b></p><p>second line</p>")
    assert "Hello world" in out
    assert "second line" in out
    assert "<" not in out


def test_html_to_text_mentions_and_breaks():
    from mcp_server_teams.text import html_to_text
    html = '<div>Hi <at id="0">John</at><br>line two</div>'
    out = html_to_text(html)
    assert "John" in out
    assert "line two" in out
    assert "\n" in out


def test_html_to_text_plain_passthrough():
    from mcp_server_teams.text import html_to_text
    assert html_to_text("just text") == "just text"
    assert html_to_text("") == ""


def test_html_to_text_entities():
    from mcp_server_teams.text import html_to_text
    assert html_to_text("<p>a &amp; b &lt; c</p>") == "a & b < c"


# ---------------------------------------------------------------------------
# Time helpers
# ---------------------------------------------------------------------------

def test_normalize_since_until():
    from mcp_server_teams.text import normalize_since, normalize_until
    assert normalize_since("2026-05-27") == "2026-05-27T00:00:00Z"
    assert normalize_until("2026-05-27") == "2026-05-27T23:59:59Z"
    # datetimes pass through untouched
    assert normalize_since("2026-05-27T09:30:00Z") == "2026-05-27T09:30:00Z"
    assert normalize_since("") == ""


def test_iso_utc_days_ago_format():
    from mcp_server_teams.text import iso_utc_days_ago
    val = iso_utc_days_ago(7)
    assert val.endswith("Z") and "T" in val and len(val) == 20


# ---------------------------------------------------------------------------
# Message parsing / filtering
# ---------------------------------------------------------------------------

def test_parse_message_as_text():
    from mcp_server_teams.server import _parse_message
    raw = {
        "id": "1",
        "from": {"user": {"displayName": "Jane", "id": "u1"}},
        "body": {"contentType": "html", "content": "<p>Hello <b>there</b></p>"},
        "createdDateTime": "2026-05-27T10:00:00Z",
        "messageType": "message",
    }
    parsed = _parse_message(raw, {}, as_text=True)
    assert parsed["contentType"] == "text"
    assert parsed["body"] == "Hello there"
    assert parsed["from"]["displayName"] == "Jane"


def test_is_real_message():
    from mcp_server_teams.server import _is_real_message
    assert _is_real_message({"messageType": "message"})
    assert _is_real_message({})  # default treated as a real message
    assert not _is_real_message({"messageType": "systemEventMessage"})


# ---------------------------------------------------------------------------
# Disambiguation
# ---------------------------------------------------------------------------

def test_best_chat_match_single():
    from mcp_server_teams.server import _best_chat_match
    matches = [{"id": "a", "topic": "anything"}]
    assert _best_chat_match(matches, "whatever")["id"] == "a"


def test_best_chat_match_exact_topic():
    from mcp_server_teams.server import _best_chat_match
    matches = [
        {"id": "a", "topic": "Project X"},
        {"id": "b", "topic": "Project X Planning"},
    ]
    assert _best_chat_match(matches, "Project X")["id"] == "a"


def test_best_chat_match_ambiguous():
    from mcp_server_teams.server import _best_chat_match
    matches = [
        {"id": "a", "topic": "Project X Planning"},
        {"id": "b", "topic": "Project X Standup"},
    ]
    assert _best_chat_match(matches, "Project X") is None


def test_best_chat_match_by_person():
    from mcp_server_teams.server import _best_chat_match
    matches = [
        {"id": "a", "matchedUser": "Alex", "chatType": "oneOnOne"},
        {"id": "b", "matchedUser": "Alex Johnson", "chatType": "group"},
    ]
    assert _best_chat_match(matches, "alex")["id"] == "a"
