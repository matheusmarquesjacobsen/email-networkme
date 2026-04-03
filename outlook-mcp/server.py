#!/usr/bin/env python3
"""
Outlook MCP Server — Microsoft Graph API
Permite que o Claude leia, organize e responda e-mails do Outlook.
"""

import json
import os
import re
import sys
import urllib.parse
from typing import Optional

import httpx
import msal
from mcp.server.fastmcp import FastMCP

# ── Inicialização ────────────────────────────────────────────────────────────
mcp = FastMCP("outlook_mcp")

GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"
SCOPES = ["Mail.Read", "Mail.ReadWrite", "Mail.Send"]
TOKEN_CACHE_FILE = os.path.expanduser("~/.outlook_mcp_token_cache.json")
CLIENT_ID = os.environ.get("OUTLOOK_CLIENT_ID", "")
TENANT_ID = os.environ.get("OUTLOOK_TENANT_ID", "common")


# ── Autenticação ─────────────────────────────────────────────────────────────

def get_access_token() -> str:
    print(f"[DEBUG] TOKEN_CACHE_FILE: {TOKEN_CACHE_FILE}", file=sys.stderr)
    print(f"[DEBUG] Arquivo existe: {os.path.exists(TOKEN_CACHE_FILE)}", file=sys.stderr)
    print(f"[DEBUG] CLIENT_ID: {CLIENT_ID[:8]}...", file=sys.stderr)
    print(f"[DEBUG] TENANT_ID: {TENANT_ID}", file=sys.stderr)

    cache = msal.SerializableTokenCache()
    if os.path.exists(TOKEN_CACHE_FILE):
        with open(TOKEN_CACHE_FILE, "r") as f:
            content = f.read()
            cache.deserialize(content)
            print(f"[DEBUG] Cache lido: {len(content)} bytes", file=sys.stderr)
    else:
        raise RuntimeError(
            f"Arquivo de token não encontrado: {TOKEN_CACHE_FILE}\n"
            "Execute auth.py primeiro."
        )

    app = msal.PublicClientApplication(
        client_id=CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}",
        token_cache=cache,
    )

    accounts = app.get_accounts()
    print(f"[DEBUG] Contas encontradas: {len(accounts)}", file=sys.stderr)
    for a in accounts:
        print(f"[DEBUG] Conta: {a.get('username')}", file=sys.stderr)

    if not accounts:
        raise RuntimeError(
            "Nenhuma conta encontrada no cache. Execute auth.py novamente."
        )

    result = app.acquire_token_silent(SCOPES, account=accounts[0])
    print(f"[DEBUG] Resultado silent: {'ok' if result and 'access_token' in result else result}", file=sys.stderr)

    if result and "access_token" in result:
        if cache.has_state_changed:
            with open(TOKEN_CACHE_FILE, "w") as f:
                f.write(cache.serialize())
        return result["access_token"]

    # Tentar com refresh token explícito
    if result and "error" in result:
        raise RuntimeError(f"Falha na autenticação: {result.get('error')} - {result.get('error_description','')}")

    raise RuntimeError("Token expirado ou inválido. Execute auth.py novamente.")


# ── Cliente HTTP ─────────────────────────────────────────────────────────────

async def graph(method: str, endpoint: str, **kwargs) -> dict:
    token = get_access_token()
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    async with httpx.AsyncClient(timeout=30.0) as client:
        r = await client.request(method, f"{GRAPH_BASE_URL}/{endpoint}", headers=headers, **kwargs)
        r.raise_for_status()
        return {} if r.status_code == 204 else r.json()


def err(e: Exception) -> str:
    if isinstance(e, httpx.HTTPStatusError):
        c = e.response.status_code
        if c == 401:
            if os.path.exists(TOKEN_CACHE_FILE):
                os.remove(TOKEN_CACHE_FILE)
            return "Erro 401: Token expirado. Execute auth.py novamente."
        if c == 403: return "Erro 403: Permissão negada. Verifique os escopos do app Azure."
        if c == 404: return "Erro 404: Recurso não encontrado."
        if c == 429: return "Erro 429: Rate limit. Aguarde e tente novamente."
        return f"Erro HTTP {c}: {e.response.text[:200]}"
    if isinstance(e, httpx.TimeoutException):
        return "Erro: Timeout. Tente novamente."
    return f"Erro: {type(e).__name__}: {str(e)}"


def strip_html(html: str) -> str:
    text = re.sub(r"<br\s*/?>", "\n", html, flags=re.IGNORECASE)
    text = re.sub(r"<p[^>]*>", "\n", text, flags=re.IGNORECASE)
    text = re.sub(r"<[^>]+>", "", text)
    return re.sub(r"\n{3,}", "\n\n", text).strip()


# ── Ferramentas ───────────────────────────────────────────────────────────────

@mcp.tool()
async def outlook_list_emails(
    folder: str = "inbox",
    limit: int = 20,
    unread_only: bool = False,
) -> str:
    """Lista e-mails do Outlook. Use folder='inbox' para caixa de entrada.
    Defina unread_only=True para ver apenas não lidos."""
    try:
        f = "&$filter=isRead eq false" if unread_only else ""
        data = await graph(
            "GET",
            f"me/mailFolders/{folder}/messages"
            f"?$top={limit}"
            f"&$select=id,subject,from,receivedDateTime,isRead,hasAttachments,bodyPreview"
            f"&$orderby=receivedDateTime desc{f}",
        )
        emails = data.get("value", [])
        if not emails:
            return f"Nenhum e-mail{'  não lido' if unread_only else ''} em '{folder}'."

        lines = [f"## {len(emails)} e-mail(s) em '{folder}'\n"]
        for e in emails:
            s = e.get("from", {}).get("emailAddress", {})
            status = "🔵" if not e.get("isRead") else "✅"
            lines += [
                f"{status} **ID**: `{e['id']}`",
                f"   **De**: {s.get('name','')} <{s.get('address','')}>",
                f"   **Assunto**: {e.get('subject','(sem assunto)')}",
                f"   **Data**: {e.get('receivedDateTime','')[:19].replace('T',' ')}",
                f"   **Preview**: {e.get('bodyPreview','')[:100]}",
                "---",
            ]
        return "\n".join(lines)
    except Exception as e:
        return err(e)


@mcp.tool()
async def outlook_read_email(email_id: str) -> str:
    """Lê o conteúdo completo de um e-mail pelo ID."""
    try:
        e = await graph(
            "GET",
            f"me/messages/{email_id}"
            "?$select=id,subject,from,toRecipients,ccRecipients,receivedDateTime,body,isRead",
        )
        s = e.get("from", {}).get("emailAddress", {})
        to = [r["emailAddress"]["address"] for r in e.get("toRecipients", [])]
        cc = [r["emailAddress"]["address"] for r in e.get("ccRecipients", [])]
        body = e.get("body", {})
        text = strip_html(body.get("content", "")) if body.get("contentType", "").lower() == "html" else body.get("content", "")

        lines = [
            f"## {e.get('subject','(sem assunto)')}",
            f"**De**: {s.get('name','')} <{s.get('address','')}>",
            f"**Para**: {', '.join(to)}",
        ]
        if cc: lines.append(f"**CC**: {', '.join(cc)}")
        lines += [
            f"**Data**: {e.get('receivedDateTime','')[:19].replace('T',' ')}",
            f"**Status**: {'🔵 Não lido' if not e.get('isRead') else '✅ Lido'}",
            "", "### Corpo", "", text[:4000],
        ]
        return "\n".join(lines)
    except Exception as e:
        return err(e)


@mcp.tool()
async def outlook_mark_as_read(email_id: str, is_read: bool = True) -> str:
    """Marca um e-mail como lido (is_read=True) ou não lido (is_read=False)."""
    try:
        await graph("PATCH", f"me/messages/{email_id}", json={"isRead": is_read})
        return f"E-mail marcado como {'lido ✅' if is_read else 'não lido 🔵'}."
    except Exception as e:
        return err(e)


@mcp.tool()
async def outlook_create_draft(
    to: str,
    subject: str,
    body: str,
    body_type: str = "HTML",
    cc: str = "",
    reply_to_id: str = "",
) -> str:
    """Cria um rascunho de e-mail no Outlook.
    - to: endereços separados por vírgula
    - reply_to_id: ID do e-mail original (para criar como resposta)
    """
    try:
        to_list = [a.strip() for a in to.split(",") if a.strip()]
        message: dict = {
            "subject": subject,
            "body": {"contentType": body_type, "content": body},
            "toRecipients": [{"emailAddress": {"address": a}} for a in to_list],
        }
        if cc:
            cc_list = [a.strip() for a in cc.split(",") if a.strip()]
            message["ccRecipients"] = [{"emailAddress": {"address": a}} for a in cc_list]

        if reply_to_id:
            draft = await graph("POST", f"me/messages/{reply_to_id}/createReply", json={"message": message})
        else:
            draft = await graph("POST", "me/messages", json=message)

        return (
            f"✅ Rascunho criado!\n"
            f"**ID**: `{draft.get('id','N/A')}`\n"
            f"**Assunto**: {draft.get('subject','')}\n"
            f"Disponível na pasta Rascunhos do Outlook."
        )
    except Exception as e:
        return err(e)


@mcp.tool()
async def outlook_search_emails(query: str, limit: int = 10) -> str:
    """Busca e-mails no Outlook. Suporta KQL: from:email, subject:texto, etc."""
    try:
        encoded = urllib.parse.quote(query)
        data = await graph(
            "GET",
            f'me/messages?$search="{encoded}"&$top={limit}'
            f"&$select=id,subject,from,receivedDateTime,isRead,bodyPreview",
        )
        emails = data.get("value", [])
        if not emails:
            return f"Nenhum resultado para: '{query}'"

        lines = [f"## {len(emails)} resultado(s) para '{query}'\n"]
        for e in emails:
            s = e.get("from", {}).get("emailAddress", {})
            icon = "🔵" if not e.get("isRead") else "✅"
            lines += [
                f"{icon} **ID**: `{e['id']}`",
                f"   **De**: {s.get('name','')} <{s.get('address','')}>",
                f"   **Assunto**: {e.get('subject','(sem assunto)')}",
                f"   **Data**: {e.get('receivedDateTime','')[:19].replace('T',' ')}",
                "",
            ]
        return "\n".join(lines)
    except Exception as e:
        return err(e)


# ── Entrada ───────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    if not CLIENT_ID:
        print("❌ OUTLOOK_CLIENT_ID não definido.", file=sys.stderr)
        sys.exit(1)
    mcp.run()
