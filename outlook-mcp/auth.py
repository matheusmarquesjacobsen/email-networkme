#!/usr/bin/env python3
"""
Script de autenticação do Outlook MCP.
Execute UMA VEZ para salvar o token localmente.
Depois o servidor MCP usa o token automaticamente.
"""

import os
import sys
import msal

TOKEN_CACHE_FILE = os.path.expanduser("~/.outlook_mcp_token_cache.json")
SCOPES = ["Mail.Read", "Mail.ReadWrite", "Mail.Send"]

CLIENT_ID = os.environ.get("OUTLOOK_CLIENT_ID", "")
TENANT_ID = os.environ.get("OUTLOOK_TENANT_ID", "common")

if not CLIENT_ID:
    print("❌ ERRO: OUTLOOK_CLIENT_ID não definido.")
    sys.exit(1)

print("\n========================================")
print("  Autenticação do Outlook MCP")
print("========================================\n")

cache = msal.SerializableTokenCache()
if os.path.exists(TOKEN_CACHE_FILE):
    with open(TOKEN_CACHE_FILE, "r") as f:
        cache.deserialize(f.read())

app = msal.PublicClientApplication(
    client_id=CLIENT_ID,
    authority=f"https://login.microsoftonline.com/{TENANT_ID}",
    token_cache=cache,
)

# Verificar se já tem token válido
accounts = app.get_accounts()
if accounts:
    result = app.acquire_token_silent(SCOPES, account=accounts[0])
    if result and "access_token" in result:
        print("✅ Já autenticado! Token válido encontrado.")
        print(f"   Conta: {accounts[0].get('username', 'desconhecida')}")
        sys.exit(0)

# Iniciar Device Code Flow
flow = app.initiate_device_flow(scopes=SCOPES)
if "user_code" not in flow:
    print(f"❌ Falha ao iniciar autenticação: {flow}")
    sys.exit(1)

print("Para autenticar, siga os passos:")
print(f"\n  1. Acesse: https://microsoft.com/devicelogin")
print(f"  2. Digite o código: {flow['user_code']}")
print(f"\n  (O código expira em alguns minutos)\n")

result = app.acquire_token_by_device_flow(flow)

if "access_token" in result:
    with open(TOKEN_CACHE_FILE, "w") as f:
        f.write(cache.serialize())
    print("\n✅ Autenticação concluída com sucesso!")
    print("   O token foi salvo. O MCP do Outlook já pode ser usado.")
else:
    print(f"\n❌ Falha na autenticação: {result.get('error_description', 'Erro desconhecido')}")
    sys.exit(1)
