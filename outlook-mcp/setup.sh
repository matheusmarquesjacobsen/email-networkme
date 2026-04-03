#!/bin/bash
# Script de instalação do Outlook MCP
# Execute uma vez: bash setup.sh

set -e

echo ""
echo "========================================="
echo "  Instalando Outlook MCP"
echo "========================================="
echo ""

# Verificar Python 3
if ! command -v python3 &>/dev/null; then
    echo "❌ Python 3 não encontrado. Instale em: https://www.python.org/downloads/"
    exit 1
fi

PYTHON_VERSION=$(python3 --version | awk '{print $2}')
echo "✅ Python $PYTHON_VERSION encontrado"

# Criar ambiente virtual
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
VENV_DIR="$SCRIPT_DIR/.venv"

if [ ! -d "$VENV_DIR" ]; then
    echo "📦 Criando ambiente virtual em $VENV_DIR ..."
    python3 -m venv "$VENV_DIR"
fi

# Instalar dependências
echo "📥 Instalando dependências..."
"$VENV_DIR/bin/pip" install --quiet --upgrade pip
"$VENV_DIR/bin/pip" install --quiet -r "$SCRIPT_DIR/requirements.txt"

echo ""
echo "✅ Instalação concluída!"
echo ""
echo "========================================="
echo "  PRÓXIMO PASSO: Configure as variáveis"
echo "========================================="
echo ""
echo "Adicione ao seu ~/.zshrc (ou ~/.bashrc):"
echo ""
echo "  export OUTLOOK_CLIENT_ID='cole-seu-client-id-aqui'"
echo "  export OUTLOOK_TENANT_ID='common'"
echo ""
echo "Depois execute: source ~/.zshrc"
echo ""
echo "Caminho do Python para configurar no Claude:"
echo "  $VENV_DIR/bin/python"
echo ""
