# 📬 Email Networkme — AI Agent

Agente de IA para gerenciamento autônomo de e-mails do Outlook da Networkme, construído com [Claude Cowork](https://claude.ai).

## Visão Geral

Este agente monitora automaticamente a caixa de entrada do Outlook (pasta Focused), classifica os e-mails não lidos, cria rascunhos de resposta para os que precisam de atenção, e aguarda a aprovação do usuário antes de enviar qualquer mensagem.

O objetivo é reduzir o esforço operacional com o e-mail, mantendo o controle total nas mãos do usuário.

---

## Como Funciona

O fluxo opera em duas fases:

### Fase 1 — Processamento Autônomo
Roda automaticamente nos horários agendados (sem interação do usuário):

1. Acessa o Outlook e verifica todos os e-mails **não lidos** na pasta **Focused**
2. Classifica cada e-mail:
   - **Não precisa de resposta** → marca como lido automaticamente
   - **Precisa de resposta** → cria rascunho no Outlook
   - **Dúvida** → deixa não lido e registra para perguntar ao usuário
3. Fecha o Outlook ao terminar

### Fase 2 — Revisão com o Usuário
Quando o usuário abre o Claude:

1. Recebe um resumo do processamento
2. Revisa os rascunhos **um por um**
3. Para cada rascunho pode: **aprovar**, **editar** ou **cancelar**
4. Após aprovação, o agente envia o e-mail e marca o original como lido
5. Se o e-mail envolver agendamento, o agente sugere um convite de calendário

---

## Agendamento

| Horário | Descrição |
|---------|-----------|
| **07:00** | Verificação matinal — antes do início do expediente |
| **12:30** | Verificação do meio-dia — durante o almoço |

> Roda apenas de **segunda a sexta-feira**.

---

## Regras do Agente

- ❌ Nunca envia e-mails sem aprovação explícita do usuário
- ❌ Nunca envia convites de calendário sem aprovação explícita
- ❌ Nunca processa múltiplos e-mails ao mesmo tempo na fase de revisão
- ✅ Marca o e-mail original como lido após o envio da resposta
- ✅ Fecha o Outlook ao final de cada fase de automação
- ✅ Usa sempre o fuso horário **(UTC-03:00) Brasília**

---

## Classificação de E-mails

**Precisa de resposta:**
- Pergunta direta
- Solicitação de ação (call, proposta, informação)
- Continuidade de conversa
- Relevância comercial ou operacional

**Não precisa de resposta:**
- Newsletter / email marketing
- Notificações automáticas
- E-mail em cópia sem ação clara
- Conteúdo irrelevante

---

## Fluxo de Calendário

Quando um e-mail envolver agendamento, após o envio da resposta o agente:

1. Verifica disponibilidade no calendário do Outlook
2. Sugere um convite com título, participantes e duração (padrão: 1 hora)
3. Aguarda aprovação antes de criar e enviar o convite
4. Usa Teams meeting automaticamente para participantes externos

---

## Estrutura do Projeto

```
email-networkme/
├── README.md                  # Este arquivo
└── instrucoes-projeto.md      # Prompt completo do agente
```

---

## Tecnologias

- [Claude Cowork](https://claude.ai) — plataforma de agentes de IA
- Microsoft Outlook for Mac — cliente de e-mail
- Claude Computer Use — automação de interface desktop
- Claude Scheduled Tasks — agendamento automático

---

## Configuração

O agente já está configurado e rodando. Para ajustes:

- **Horários**: editar as tasks agendadas na seção "Scheduled" do Claude
- **Regras de classificação**: editar `instrucoes-projeto.md`
- **Prompt completo**: disponível em `instrucoes-projeto.md`
