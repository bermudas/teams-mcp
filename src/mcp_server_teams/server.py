"""FastMCP server definition and tool handlers."""
from __future__ import annotations

import os
from typing import Any

import httpx
from mcp.server.fastmcp import FastMCP

from mcp_server_teams.auth import TeamsAuth
from mcp_server_teams.contacts import (
    _load_contacts,
    _resolve_sender,
    _search_contacts,
    _update_contacts_from_chats,
    _update_contacts_from_members,
)
from mcp_server_teams.graph import (
    _NOT_AUTHENTICATED,
    _graph_get,
    _graph_post,
    _silence_noisy_loggers,
)
from mcp_server_teams.text import (
    html_to_text,
    iso_utc_days_ago,
    normalize_since,
    normalize_until,
)

# ---------------------------------------------------------------------------
# FastMCP server + tools
# ---------------------------------------------------------------------------

_page_links: dict[str, str] = {}

mcp = FastMCP(
    "teams",
    instructions=(
        "MS Teams MCP server. Call 'login' first to authenticate via device code flow. "
        "Then use chat and team tools to read and send messages.\n\n"
        "Reading a specific conversation: prefer 'read-chat-by-name' (resolves a person "
        "or group chat by name and returns its messages in one step). Under the hood it "
        "uses 'find-chat' then 'list-chat-messages'; call those directly if you need to.\n"
        "Time windows: 'list-chat-messages' (and 'read-chat-by-name') accept last_days (e.g. "
        "7 for the past week), since/until ISO dates for an explicit range, limit for a fixed "
        "count, and as_text=true to get clean plain text instead of HTML. Page mode exposes a "
        "cursor — call 'list-chat-messages-next' when hasMore is true.\n"
        "Finding content across everything: 'search-messages' does a full-text search over all "
        "your chats (no chatId needed).\n"
        "Channels: 'list-joined-teams' → 'list-team-channels' → 'list-channel-messages' (the last "
        "needs the ChannelMessage.Read.All scope; see README/TEAMS_EXTRA_SCOPES).\n"
        "Transcripts/files: 'search-files' then 'get-file-content' (e.g. .vtt meeting transcripts "
        "in OneDrive).\n"
        "The server maintains a contacts cache so repeated lookups are fast."
    ),
)
auth = TeamsAuth()


@mcp.tool()
async def login() -> dict[str, Any]:
    """Start authentication to Microsoft Teams via device code flow.

    Returns a user_code and URL. The user must open the URL in a browser
    and enter the code. Then call 'login-complete' to finish authentication.
    """
    return await auth.device_code_login_start()


@mcp.tool(name="login-complete")
async def login_complete() -> dict[str, Any]:
    """Complete the device code login after user entered the code in browser.

    Call this after the user has entered the code from 'login' at the URL.
    Blocks until authentication completes (up to 15 minutes).
    """
    return await auth.device_code_login_complete()


@mcp.tool()
def logout() -> dict[str, str]:
    """Log out of Microsoft Teams and clear cached tokens."""
    auth.logout()
    return {"status": "logged out", "message": "Token cache cleared. Call 'login' to re-authenticate."}


@mcp.tool(name="list-chats")
async def list_chats(
    limit: int = 50, expand_members: bool = False, slim: bool = False,
) -> dict[str, Any]:
    """List your recent Teams chats.

    Args:
        limit: Max chats per page (1-50). One page per call.
        expand_members: If True, include member list per chat (slower, larger response).
        slim: If True, return only id, chatType, topic (smallest response).
    """
    page_size = min(max(1, limit), 50)
    params: dict[str, str] = {"$top": str(page_size)}
    if expand_members:
        params["$expand"] = "members"
    params["$orderby"] = "lastMessagePreview/createdDateTime desc"
    if not slim:
        params["$select"] = (
            "id,chatType,topic,createdDateTime,lastMessagePreview"
        )
    else:
        params["$select"] = "id,chatType,topic"

    data = await _graph_get(auth, "/chats", params)
    if "error" in data:
        return data

    raw_chats = data.get("value", [])
    has_more = "@odata.nextLink" in data

    _update_contacts_from_chats(raw_chats)

    chats = []
    for c in raw_chats:
        chat: dict[str, Any] = {
            "id": c.get("id"),
            "chatType": c.get("chatType"),
            "topic": c.get("topic"),
        }
        if not slim:
            chat["createdDateTime"] = c.get("createdDateTime")
            preview = c.get("lastMessagePreview")
            if preview:
                chat["lastMessage"] = {
                    "from": (preview.get("from") or {}).get("user", {}).get("displayName"),
                    "content": (preview.get("body") or {}).get("content", "")[:200],
                    "createdDateTime": preview.get("createdDateTime"),
                }
            if expand_members:
                chat["members"] = [
                    {
                        "displayName": m.get("displayName") or "",
                        "email": m.get("email") or "",
                    }
                    for m in c.get("members", [])
                ]
        chats.append(chat)

    next_link = data.get("@odata.nextLink")
    if next_link:
        _page_links["chats"] = next_link

    return {"chats": chats, "count": len(chats), "hasMore": has_more}


@mcp.tool(name="list-chats-next")
async def list_chats_next(slim: bool = False) -> dict[str, Any]:
    """Fetch the next page of chats (call after list-chats returned hasMore=true).

    Args:
        slim: If True, return only id, chatType, topic.
    """
    _silence_noisy_loggers()
    next_link = _page_links.get("chats")
    if not next_link:
        return {"chats": [], "count": 0, "hasMore": False, "error": "No next page. Call list-chats first."}

    token = auth.get_token()
    if not token:
        return {"error": _NOT_AUTHENTICATED}

    async with httpx.AsyncClient(timeout=30.0) as client:
        resp = await client.get(next_link, headers={"Authorization": f"Bearer {token}"})
    if resp.status_code == 401:
        return {"error": "Token expired or invalid. Call 'login' to re-authenticate."}
    if resp.status_code in (403, 404):
        _page_links.pop("chats", None)
        return {"chats": [], "count": 0, "hasMore": False}
    resp.raise_for_status()
    data = resp.json()

    has_more = "@odata.nextLink" in data
    if has_more:
        _page_links["chats"] = data["@odata.nextLink"]
    else:
        _page_links.pop("chats", None)

    chats = []
    for c in data.get("value", []):
        chat: dict[str, Any] = {
            "id": c.get("id"),
            "chatType": c.get("chatType"),
            "topic": c.get("topic"),
        }
        if not slim:
            chat["createdDateTime"] = c.get("createdDateTime")
            preview = c.get("lastMessagePreview")
            if preview:
                chat["lastMessage"] = {
                    "from": (preview.get("from") or {}).get("user", {}).get("displayName"),
                    "content": (preview.get("body") or {}).get("content", "")[:200],
                    "createdDateTime": preview.get("createdDateTime"),
                }
        chats.append(chat)
    return {"chats": chats, "count": len(chats), "hasMore": has_more}


def _is_real_message(m: dict[str, Any]) -> bool:
    """True for normal user messages, False for system events (joins, calls, etc.)."""
    return m.get("messageType", "message") == "message"


def _parse_message(
    m: dict[str, Any], user_cache: dict, as_text: bool = False
) -> dict[str, Any]:
    """Parse a raw Graph API message into a clean dict.

    When ``as_text`` is True, HTML bodies are flattened to plain text.
    """
    from_user = (m.get("from") or {}).get("user") or {}
    raw_mentions = m.get("mentions") or []
    mentions = [
        {
            "displayName": (mn.get("mentioned") or {}).get("user", {}).get("displayName", ""),
            "userId": (mn.get("mentioned") or {}).get("user", {}).get("id", ""),
        }
        for mn in raw_mentions
        if (mn.get("mentioned") or {}).get("user")
    ]
    body = m.get("body") or {}
    content = body.get("content", "")
    content_type = body.get("contentType")
    if as_text and content_type == "html":
        content = html_to_text(content)
        content_type = "text"

    raw_atts = m.get("attachments") or []
    attachments = [
        {"name": a.get("name"), "contentType": a.get("contentType")} for a in raw_atts
    ] or None

    return {
        "id": m.get("id"),
        "from": _resolve_sender(from_user, user_cache),
        "body": content,
        "contentType": content_type,
        "createdDateTime": m.get("createdDateTime"),
        "messageType": m.get("messageType"),
        "attachments": attachments,
        "mentions": mentions if mentions else None,
    }


async def _fetch_messages_range(
    base_url: str,
    since_dt: str,
    until_dt: str,
    cap: int,
    max_pages: int = 40,
) -> tuple[list[dict[str, Any]], bool, dict[str, Any] | None]:
    """Paginate a messages endpoint (newest-first) collecting messages in range.

    Keeps messages with ``since_dt <= createdDateTime <= until_dt`` (either bound
    optional). Stops once messages fall below ``since_dt`` or ``cap`` is reached.

    Returns ``(messages, truncated, error)`` where ``error`` is a ready-to-return
    dict on failure (and the other fields are empty), else None.
    """
    token = auth.get_token()
    if not token:
        return [], False, {"error": _NOT_AUTHENTICATED}

    raw: list[dict[str, Any]] = []
    url: str | None = base_url
    stop = False
    truncated = False
    pages = 0

    async with httpx.AsyncClient(timeout=30.0) as client:
        while url and not stop and pages < max_pages:
            pages += 1
            resp = await client.get(url, headers={"Authorization": f"Bearer {token}"})
            if resp.status_code == 401:
                return [], False, {"error": "Token expired or invalid. Call 'login' to re-authenticate."}
            if resp.status_code == 403:
                return [], False, {
                    "error": (
                        "Permission denied. This endpoint needs a scope you have not "
                        "consented to (e.g. ChannelMessage.Read.All). See README / "
                        "TEAMS_EXTRA_SCOPES, then 'logout' and 'login' again."
                    )
                }
            if resp.status_code != 200:
                break
            page = resp.json()
            for m in page.get("value", []):
                dt = m.get("createdDateTime", "")
                if since_dt and dt < since_dt:
                    stop = True
                    break
                if until_dt and dt > until_dt:
                    continue
                raw.append(m)
                if len(raw) >= cap:
                    stop = True
                    truncated = True
                    break
            url = page.get("@odata.nextLink") if not stop else None

    return raw, truncated, None


@mcp.tool(name="list-chat-messages")
async def list_chat_messages(
    chatId: str,
    limit: int = 30,
    since: str = "",
    until: str = "",
    last_days: int = 0,
    max_messages: int = 200,
    as_text: bool = False,
    include_system: bool = False,
) -> dict[str, Any]:
    """Read messages from a specific chat, by count or by time window.

    Two modes:
      • Page mode (default): returns the latest ``limit`` messages. If more exist,
        ``hasMore`` is true — call 'list-chat-messages-next' with the same chatId.
      • Range mode (when since / until / last_days is set): auto-paginates and
        returns every message in the window, up to ``max_messages``.

    Args:
        chatId: The chat ID (from find-chat / read-chat-by-name / list-chats).
        limit: Page-mode message count (1-50, default 30). Ignored in range mode.
        since: Lower-bound ISO date/datetime, e.g. '2026-05-27' or '2026-05-27T09:00:00Z'.
        until: Upper-bound ISO date/datetime (inclusive). Pairs with since for a range.
        last_days: Convenience for since = N days ago (e.g. 7 = past week). Overridden by since.
        max_messages: Safety cap for range mode (1-1000, default 200).
        as_text: If True, convert HTML message bodies to clean plain text (fewer tokens).
        include_system: If True, keep system events (joins, calls); default drops them.
    """
    user_cache = _load_contacts().get("users", {})
    range_mode = bool(since or until or last_days)

    if range_mode:
        since_dt = iso_utc_days_ago(last_days) if (last_days and not since) else normalize_since(since)
        until_dt = normalize_until(until)
        cap = max(1, min(max_messages, 1000))
        base = f"https://graph.microsoft.com/v1.0/chats/{chatId}/messages?$top=50"

        raw, truncated, err = await _fetch_messages_range(base, since_dt, until_dt, cap)
        if err:
            return err
        if not include_system:
            raw = [m for m in raw if _is_real_message(m)]

        messages = [_parse_message(m, user_cache, as_text) for m in raw]
        result: dict[str, Any] = {"messages": messages, "count": len(messages)}
        if since_dt:
            result["since"] = since_dt
        if until_dt:
            result["until"] = until_dt
        if truncated:
            result["truncated"] = True
            result["note"] = f"Stopped at max_messages={cap}; narrow the range or raise max_messages."
        return result

    # --- page mode (no time filter) ---
    limit = max(1, min(limit, 50))
    data = await _graph_get(auth, f"/chats/{chatId}/messages", {"$top": str(limit)})
    if "error" in data:
        return data
    raw = data.get("value", [])
    if not include_system:
        raw = [m for m in raw if _is_real_message(m)]
    messages = [_parse_message(m, user_cache, as_text) for m in raw]

    next_link = data.get("@odata.nextLink")
    key = f"messages:{chatId}"
    if next_link:
        _page_links[key] = next_link
    else:
        _page_links.pop(key, None)
    return {"messages": messages, "count": len(messages), "hasMore": bool(next_link)}


@mcp.tool(name="list-chat-messages-next")
async def list_chat_messages_next(
    chatId: str, as_text: bool = False, include_system: bool = False
) -> dict[str, Any]:
    """Fetch the next page of chat messages (call when list-chat-messages returned hasMore=true).

    Args:
        chatId: The same chat ID passed to list-chat-messages.
        as_text: If True, convert HTML message bodies to clean plain text.
        include_system: If True, keep system event messages; default drops them.
    """
    _silence_noisy_loggers()
    key = f"messages:{chatId}"
    next_link = _page_links.get(key)
    if not next_link:
        return {
            "messages": [], "count": 0, "hasMore": False,
            "error": "No next page. Call list-chat-messages first.",
        }

    token = auth.get_token()
    if not token:
        return {"error": _NOT_AUTHENTICATED}

    async with httpx.AsyncClient(timeout=30.0) as client:
        resp = await client.get(next_link, headers={"Authorization": f"Bearer {token}"})
    if resp.status_code == 401:
        return {"error": "Token expired or invalid. Call 'login' to re-authenticate."}
    if resp.status_code != 200:
        _page_links.pop(key, None)
        return {"messages": [], "count": 0, "hasMore": False}
    data = resp.json()

    next2 = data.get("@odata.nextLink")
    if next2:
        _page_links[key] = next2
    else:
        _page_links.pop(key, None)

    user_cache = _load_contacts().get("users", {})
    raw = data.get("value", [])
    if not include_system:
        raw = [m for m in raw if _is_real_message(m)]
    messages = [_parse_message(m, user_cache, as_text) for m in raw]
    return {"messages": messages, "count": len(messages), "hasMore": bool(next2)}


@mcp.tool(name="list-chat-members")
async def list_chat_members(chatId: str) -> dict[str, Any]:
    """List members of a specific chat.

    Args:
        chatId: The chat ID (from list-chats or find-chat results).
    """
    data = await _graph_get(auth, f"/chats/{chatId}/members")
    if "error" in data:
        return data
    members = []
    for m in data.get("value", []):
        members.append({
            "displayName": m.get("displayName") or "",
            "email": m.get("email") or "",
            "roles": m.get("roles") or [],
        })
    _update_contacts_from_members(chatId, members)
    return {"members": members, "count": len(members)}


@mcp.tool(name="find-chat")
async def find_chat(query: str) -> dict[str, Any]:
    """Find a chat by person name, topic, or keyword.

    Searches the local contacts cache first; on a miss it refreshes the chat list
    (expanding members so 1:1 and group chats resolve by person name) and retries.

    Args:
        query: Person name, chat topic, or keyword to search for.
    """
    query_lower = query.lower()
    matches = _search_contacts(query_lower)

    if matches:
        return {"matches": matches[:10], "count": len(matches), "source": "cache"}

    # Cache miss: pull recent chats WITH members so person-name lookups work,
    # even for 1:1 chats that have no topic.
    fresh = await list_chats(limit=50, expand_members=True)
    if "error" in fresh:
        return fresh

    matches = _search_contacts(query_lower)
    if matches:
        return {"matches": matches[:10], "count": len(matches), "source": "fresh"}
    return {"matches": [], "count": 0, "message": f"No chats found matching '{query}'."}


def _best_chat_match(matches: list[dict[str, Any]], query: str) -> dict[str, Any] | None:
    """Pick a single unambiguous chat from find-chat results, or None.

    A match wins outright if exactly one candidate exists, or if exactly one
    candidate's topic / matched person name equals the query (case-insensitive).
    """
    if not matches:
        return None
    if len(matches) == 1:
        return matches[0]
    q = query.strip().lower()
    exact = [
        m for m in matches
        if (m.get("topic") or "").strip().lower() == q
        or (m.get("matchedUser") or "").strip().lower() == q
    ]
    return exact[0] if len(exact) == 1 else None


@mcp.tool(name="read-chat-by-name")
async def read_chat_by_name(
    name: str,
    limit: int = 30,
    since: str = "",
    until: str = "",
    last_days: int = 0,
    max_messages: int = 200,
    as_text: bool = True,
    include_system: bool = False,
) -> dict[str, Any]:
    """Resolve a chat by person/group name and read its messages in one step.

    Combines find-chat + list-chat-messages. If the name maps to a single chat,
    its messages are returned (defaulting to clean plain text). If several chats
    match, returns ``needsDisambiguation`` with the candidates so you can pick one
    and call list-chat-messages with its id.

    Args:
        name: Person name or group-chat topic (e.g. 'Alex', 'Project X standup').
        limit: Page-mode message count (1-50). Ignored when a time window is set.
        since / until: ISO date/datetime bounds for a range (see list-chat-messages).
        last_days: Convenience for since = N days ago (e.g. 7 = past week).
        max_messages: Safety cap for range mode (1-1000, default 200).
        as_text: Convert HTML bodies to plain text (default True here).
        include_system: Keep system event messages (default drops them).
    """
    found = await find_chat(name)
    if "error" in found:
        return found
    matches = found.get("matches", [])
    if not matches:
        return {"error": f"No chat found matching '{name}'.", "matches": []}

    chosen = _best_chat_match(matches, name)
    if not chosen:
        return {
            "needsDisambiguation": True,
            "message": f"{len(matches)} chats match '{name}'. Pick one and call list-chat-messages with its id.",
            "matches": matches[:10],
        }

    result = await list_chat_messages(
        chosen["id"],
        limit=limit,
        since=since,
        until=until,
        last_days=last_days,
        max_messages=max_messages,
        as_text=as_text,
        include_system=include_system,
    )
    if isinstance(result, dict):
        result["chat"] = chosen
    return result


@mcp.tool(name="send-chat-message")
async def send_chat_message(
    chatId: str, content: str, contentType: str = "text"
) -> dict[str, Any]:
    """Send a message to a Teams chat.

    Args:
        chatId: The chat ID (from list-chats or find-chat results).
        content: Message content (text or HTML).
        contentType: 'text' or 'html' (default 'text').
    """
    body = {"body": {"contentType": contentType, "content": content}}
    data = await _graph_post(auth, f"/chats/{chatId}/messages", body)
    if "error" in data:
        return data
    return {
        "status": "sent",
        "messageId": data.get("id"),
        "createdDateTime": data.get("createdDateTime"),
    }


@mcp.tool(name="list-joined-teams")
async def list_joined_teams() -> dict[str, Any]:
    """List Microsoft Teams you have joined."""
    data = await _graph_get(auth, "/me/joinedTeams")
    if "error" in data:
        return data
    teams = [
        {
            "id": t.get("id"),
            "displayName": t.get("displayName"),
            "description": t.get("description"),
        }
        for t in data.get("value", [])
    ]
    return {"teams": teams, "count": len(teams)}


@mcp.tool(name="list-team-channels")
async def list_team_channels(teamId: str) -> dict[str, Any]:
    """List channels in a specific team.

    Args:
        teamId: The team ID (from list-joined-teams).
    """
    data = await _graph_get(auth, f"/teams/{teamId}/channels")
    if "error" in data:
        return data
    channels = [
        {
            "id": ch.get("id"),
            "displayName": ch.get("displayName"),
            "description": ch.get("description"),
            "membershipType": ch.get("membershipType"),
        }
        for ch in data.get("value", [])
    ]
    return {"channels": channels, "count": len(channels)}


@mcp.tool(name="list-channel-messages")
async def list_channel_messages(
    teamId: str,
    channelId: str,
    limit: int = 30,
    since: str = "",
    until: str = "",
    last_days: int = 0,
    max_messages: int = 200,
    as_text: bool = False,
    include_system: bool = False,
) -> dict[str, Any]:
    """Read top-level messages from a team channel.

    Requires the ``ChannelMessage.Read.All`` scope, which usually needs admin
    consent. Enable it by setting ``TEAMS_EXTRA_SCOPES=ChannelMessage.Read.All``
    then re-running 'logout' and 'login'. Without it you get a clear permission error.

    Args mirror list-chat-messages: a fixed count via ``limit``, or a time window
    via ``since`` / ``until`` / ``last_days`` (range mode). ``as_text`` flattens HTML.
    Get teamId from list-joined-teams and channelId from list-team-channels.
    """
    user_cache = _load_contacts().get("users", {})
    range_mode = bool(since or until or last_days)
    endpoint_path = f"/teams/{teamId}/channels/{channelId}/messages"

    if range_mode:
        since_dt = iso_utc_days_ago(last_days) if (last_days and not since) else normalize_since(since)
        until_dt = normalize_until(until)
        cap = max(1, min(max_messages, 1000))
        base = f"https://graph.microsoft.com/v1.0{endpoint_path}?$top=50"

        raw, truncated, err = await _fetch_messages_range(base, since_dt, until_dt, cap)
        if err:
            return err
        if not include_system:
            raw = [m for m in raw if _is_real_message(m)]

        messages = [_parse_message(m, user_cache, as_text) for m in raw]
        result: dict[str, Any] = {"messages": messages, "count": len(messages)}
        if since_dt:
            result["since"] = since_dt
        if until_dt:
            result["until"] = until_dt
        if truncated:
            result["truncated"] = True
            result["note"] = f"Stopped at max_messages={cap}; narrow the range or raise max_messages."
        return result

    limit = max(1, min(limit, 50))
    data = await _graph_get(auth, endpoint_path, {"$top": str(limit)})
    if "error" in data:
        return data
    raw = data.get("value", [])
    if not include_system:
        raw = [m for m in raw if _is_real_message(m)]
    messages = [_parse_message(m, user_cache, as_text) for m in raw]
    return {"messages": messages, "count": len(messages), "hasMore": "@odata.nextLink" in data}


@mcp.tool(name="search-messages")
async def search_messages(
    query: str, limit: int = 20, as_text: bool = True
) -> dict[str, Any]:
    """Full-text search across ALL your Teams chat messages (no chatId needed).

    Uses the Microsoft Search API — ideal for 'what did <person> say about <topic>'
    or locating a conversation when you don't know which chat it's in. Each hit
    includes a snippet, sender, timestamp, and the chatId so you can open the full
    thread with list-chat-messages.

    Args:
        query: Free-text query. KQL operators work, e.g. 'invoice', 'from:Alex budget'.
        limit: Max hits to return (1-50, default 20).
        as_text: Convert HTML snippets/bodies to plain text (default True).
    """
    size = max(1, min(limit, 50))
    body = {
        "requests": [
            {
                "entityTypes": ["chatMessage"],
                "query": {"queryString": query},
                "from": 0,
                "size": size,
            }
        ]
    }
    try:
        data = await _graph_post(auth, "/search/query", body)
    except httpx.HTTPError as exc:
        return {"error": f"Search request failed: {exc}"}
    if "error" in data:
        return data

    user_cache = _load_contacts().get("users", {})
    results: list[dict[str, Any]] = []
    more = False
    for container in data.get("value", []):
        for hc in container.get("hitsContainers", []):
            more = more or bool(hc.get("moreResultsAvailable"))
            for hit in hc.get("hits", []):
                res = hit.get("resource") or {}
                from_user = (res.get("from") or {}).get("user") or {}
                content = (res.get("body") or {}).get("content", "")
                summary = hit.get("summary", "")
                if as_text:
                    content = html_to_text(content)
                    summary = html_to_text(summary)
                ci = res.get("channelIdentity") or {}
                results.append({
                    "chatId": res.get("chatId"),
                    "channelIdentity": (
                        {"teamId": ci.get("teamId"), "channelId": ci.get("channelId")}
                        if ci else None
                    ),
                    "from": _resolve_sender(from_user, user_cache),
                    "createdDateTime": res.get("createdDateTime"),
                    "summary": summary,
                    "body": content,
                })
    return {"results": results, "count": len(results), "hasMore": more}


# ---------------------------------------------------------------------------
# OneDrive / transcript tools
# ---------------------------------------------------------------------------


@mcp.tool(name="search-files")
async def search_files(query: str, limit: int = 20) -> dict[str, Any]:
    """Search OneDrive/SharePoint for files by name or content.

    Useful for finding meeting transcripts (.vtt), recordings, and documents.

    Args:
        query: Search term (e.g. 'transcript', 'Alex', '.vtt', 'Recordings').
        limit: Max results to return (1-50).
    """
    token = auth.get_token()
    if not token:
        return {"error": _NOT_AUTHENTICATED}

    top = min(max(1, limit), 50)
    async with httpx.AsyncClient(timeout=30.0) as client:
        resp = await client.get(
            f"https://graph.microsoft.com/v1.0/me/drive/root/search(q='{query}')",
            headers={"Authorization": f"Bearer {token}"},
            params={"$top": str(top), "$select": "id,name,createdDateTime,size,webUrl,file,parentReference"},
        )
    if resp.status_code == 401:
        return {"error": "Token expired. Call 'login' to re-authenticate."}
    if resp.status_code == 403:
        return {"error": "Files.Read permission required. Call 'login' again to re-consent."}
    data = resp.json()
    if "error" in data:
        return data

    items = [
        {
            "name": item.get("name"),
            "createdDateTime": item.get("createdDateTime", "")[:10],
            "size": item.get("size"),
            "webUrl": item.get("webUrl"),
            "id": item.get("id"),
            "path": (item.get("parentReference") or {}).get("path", ""),
        }
        for item in data.get("value", [])
    ]
    return {"files": items, "count": len(items)}


@mcp.tool(name="get-file-content")
async def get_file_content(file_id: str) -> dict[str, Any]:
    """Download and return the text content of a OneDrive file by its ID.

    Works best with text files: .vtt transcripts, .txt, .md, .json.
    Returns the raw text content (up to 500KB).

    Args:
        file_id: The OneDrive item ID from search-files results.
    """
    token = auth.get_token()
    if not token:
        return {"error": _NOT_AUTHENTICATED}

    async with httpx.AsyncClient(timeout=60.0, follow_redirects=True) as client:
        # Get download URL
        meta_resp = await client.get(
            f"https://graph.microsoft.com/v1.0/me/drive/items/{file_id}",
            headers={"Authorization": f"Bearer {token}"},
            params={"$select": "id,name,size,file,@microsoft.graph.downloadUrl"},
        )
        if meta_resp.status_code != 200:
            return {"error": f"Could not fetch file metadata: {meta_resp.status_code}"}
        meta = meta_resp.json()
        if "error" in meta:
            return meta

        name = meta.get("name", "")
        size = meta.get("size", 0)
        if size > 500_000:
            return {"error": f"File too large ({size} bytes). Max 500KB for text content."}

        download_url = meta.get("@microsoft.graph.downloadUrl")
        if not download_url:
            return {"error": "No download URL available for this file."}

        content_resp = await client.get(download_url)
        if content_resp.status_code != 200:
            return {"error": f"Download failed: {content_resp.status_code}"}

    try:
        text = content_resp.content.decode("utf-8")
    except UnicodeDecodeError:
        try:
            text = content_resp.content.decode("latin-1")
        except Exception:
            return {"error": "Could not decode file as text."}

    return {"name": name, "size": size, "content": text}


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

async def serve(
    client_id: str | None = None,
    tenant_id: str | None = None,
) -> None:
    """Run the MCP server with stdio transport."""
    global auth
    # Allow CLI args to override env vars
    if client_id:
        os.environ["TEAMS_CLIENT_ID"] = client_id
    if tenant_id:
        os.environ["TEAMS_TENANT_ID"] = tenant_id
    auth = TeamsAuth(client_id=client_id, tenant_id=tenant_id)
    await mcp.run_stdio_async()


def main() -> None:
    """CLI entry point (legacy, prefer package __init__.main)."""
    import asyncio
    asyncio.run(serve())
