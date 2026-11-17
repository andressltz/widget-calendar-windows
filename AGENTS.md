# AGENTS.md — Diretrizes para Agentes de IA

Este documento contém o contexto essencial, restrições arquiteturais e protocolos operacionais para agentes de IA que trabalham no projeto **UnifiedCalendarWidget**.

---

## 1. Visão Geral do Projeto

- **Nome:** UnifiedCalendarWidget (`widget-calendar-win`)
- **Tipo de Aplicação:** Windows 11 Widget Provider (WinUI 3 / Windows App SDK 1.5+)
- **Runtime:** .NET 8.0 (`net8.0-windows10.0.22621.0`)
- **Arquitetura de Ativação:** Servidor COM Out-of-Process (`IWidgetProvider` / MTA)
- **Frontend / Apresentação:** Adaptive Cards v1.5 renderizados pelo painel do Windows 11 (`Widgets.exe`)

---

## 2. Regras Operacionais para o Agente

### 2.1. Integridade COM e Manifesto
- **NUNCA** altere o GUID `3F173B08-8C37-4D9A-B23B-D57B4A346C8E` em `Program.cs`, `CalendarWidgetProvider.cs` ou `Package.appxmanifest` a menos que solicitado explicitamente.
- O modelo de threading no `Program.cs` **deve** permanecer `COINIT_MULTITHREADED` (MTA).
- Qualquer novo tamanho de widget (`small`, `medium`, `large`) adicionado deve ser registrado no `Package.appxmanifest` sob `<Capabilities>`.

### 2.2. Adaptive Cards
- Todos os templates em `Templates/` devem ser compatíveis com o schema **Adaptive Cards 1.5**.
- Sempre valide propriedades condicionais `$when` com expressões compatíveis com a Adaptive Cards Templating Engine.
- Não introduza ações do tipo `Action.Submit` (o painel de widgets do Windows 11 requer `Action.Execute` com verbo para disparar `OnActionInvoked`).

### 2.3. Autenticação e APIs Externas
- **Nunca insira segredos ou tokens reais no código ou em commits.**
- Os fluxos interativos de autenticação devem sempre utilizar `http://localhost` (Loopback) e navegador do sistema (`WithUseEmbeddedWebView(false)`), pois widgets rodam como processos em segundo plano sem janela WinUI ativa.
- Tratamento de exceções com fallback gracioso: se o Outlook ou o Google falharem (ex: sem internet ou token expirado), o widget deve exibir os eventos do outro provedor ou uma mensagem amigável no card, sem crashar o processo COM.

---

## 3. Comandos Permitidos e Fluxo de Verificação

| Etapa | Comando |
| :--- | :--- |
| **Compilar** | `dotnet build UnifiedCalendarWidget.csproj -c Debug` |
| **Restaurar** | `dotnet restore UnifiedCalendarWidget.csproj` |
| **Limpeza** | `dotnet clean UnifiedCalendarWidget.csproj` |

---

## 4. Estrutura de Pastas e Responsabilidades

- `Models/`: Modelos de domínio puros (ex: `CalendarEvent.cs`).
- `Services/`: Camada de comunicação HTTP, MSAL, Google Auth e agregação.
- `Widgets/`: Implementação de `IWidgetProvider` e controle do ciclo de vida dos widgets.
- `Templates/`: Templates JSON de Adaptive Cards.
