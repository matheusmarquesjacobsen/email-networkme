#!/usr/bin/env python3
"""
Script de configuração do Outlook MCP no Claude Desktop.
Execute uma vez: python3 configure_mcp.py
"""

import json
import os
import subprocess
import sys
import time

CONFIG_PATH = os.path.expanduser(
    "~/Library/Application Support/Claude/claude_desktop_config.json"
)

MCP_CONFIG = {
    "command": os.path.expanduser(
        "~/Documents/Claude/Projects/email-networkme/outlook-mcp/.venv/bin/python"
    ),
    "args": [
        os.path.expanduser(
            "~/Documents/Claude/Projects/email-networkme/outlook-mcp/server.py"
        )
    ],
    "env": {
        "OUTLOOK_CLIENT_ID": "b9d9f23b-8fa2-4dd3-af35-9bfc8adc9eca",
        "OUTLOOK_TENANT_ID": "b497d323-1d7c-4172-a05c-aa3ea2353076",
    },
}


def update_config():
    with open(CONFIG_PATH, "r") as f:
        config = json.load(f)

    config.setdefault("mcpServers", {})
    config["mcpServers"]["outlook"] = MCP_CONFIG

    with open(CONFIG_PATH, "w") as f:
        json.dump(config, f, indent=2)

    print("✅ MCP adicionado ao claude_desktop_config.json")


def restart_claude():
    print("🔄 Encerrando o Claude...")
    subprocess.run(["osascript", "-e", 'quit app "Claude"'], capture_output=True)
    time.sleep(3)
    print("🚀 Reabrindo o Claude...")
    subprocess.run(["open", "-a", "Claude"])
    print("✅ Claude reiniciado! Aguarde alguns segundos e verifique o MCP.")


if __name__ == "__main__":
    print("\n========================================")
    print("  Configurando Outlook MCP")
    print("========================================\n")

    if not os.path.exists(CONFIG_PATH):
        print(f"❌ Arquivo não encontrado: {CONFIG_PATH}")
        sys.exit(1)

    update_config()
    restart_claude()

    print("\n✅ Tudo pronto! O Claude foi reiniciado com o MCP do Outlook.")
    print("   Abra uma nova conversa e o conector estará disponível.\n")
