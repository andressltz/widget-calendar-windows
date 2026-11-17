# HARNESS.md — Especificação do Harness de Teste e Avaliação de Agentes

O objetivo deste harness é permitir que agentes de IA desenvolvam, refatorem e testem funcionalidades do **UnifiedCalendarWidget** de forma autônoma e determinística, sem depender de credenciais OAuth ativas ou intervenção humana na tela.

---

## 1. Arquitetura do Harness

```
┌────────────────────────────────────────────────────────┐
│                   Harness Runner                      │
│                                                        │
│  ┌────────────────────┐      ┌──────────────────────┐  │
│  │   Mock Graph API   │      │ Mock Google Cal API  │  │
│  │   (Local Server)   │      │   (Local Server)     │  │
│  └─────────┬──────────┘      └──────────┬───────────┘  │
│            │                            │              │
│            ▼                            ▼              │
│  ┌──────────────────────────────────────────────────┐  │
│  │       UnifiedCalendarWidget (Em Execução)         │  │
│  │             - CalendarAggregator                 │  │
│  │             - CalendarWidgetProvider             │  │
│  └──────────────────────────┬───────────────────────┘  │
│                             │                          │
│                             ▼                          │
│             ┌───────────────────────────────┐          │
│             │   Adaptive Card Output Val.   │          │
│             │   - JSON Schema 1.5           │          │
│             │   - Data Binding Assertions   │          │
│             └───────────────────────────────┘          │
└────────────────────────────────────────────────────────┘
```

---

## 2. Injeção de Mocks para Execução Autônoma

Para testes automatizados operados por agentes de IA, o harness deve injetar serviços mockados implementando uma interface comum `ICalendarService`:

```csharp
public interface ICalendarService
{
    Task<List<CalendarEvent>> GetUpcomingEventsAsync(DateTime start, DateTime end);
}
```

O harness fornece fixtures pré-carregadas contendo:
- Eventos simultâneos (conflitos de agenda entre Google e Outlook).
- Eventos com dias inteiros (*all-day events*).
- Eventos sem local ou sem título.
- Respostas com erro HTTP 401 (Unauthorized) e 429 (Rate Limit).

---

## 3. Critérios de Avaliação (Grading Rubrics)

Cada modificação realizada por um agente de IA é avaliada automaticamente segundo os seguintes pilares:

### 3.1. Compilação e Sintaxe (Peso: 25%)
- O projeto compila com `dotnet build` sem erros (`Exit Code: 0`).
- Sem warnings de *Nullable Reference Types* não tratados em novos códigos.

### 3.2. Conformidade do Adaptive Card (Peso: 25%)
- O payload gerado em `WidgetUpdateRequestOptions.Template` é um JSON sintaticamente válido.
- O campo `WidgetUpdateRequestOptions.Data` possui todas as variáveis esperadas pelo template (`widgetSize`, `lastUpdated`, `events`).
- A contagem de eventos respeita a limitação por tamanho:
  - `small`: $\le 2$ eventos.
  - `medium`: $\le 4$ eventos.
  - `large`: $\le 8$ eventos.

### 3.3. Resiliência do Provedor de Widget (Peso: 25%)
- Métodos do `IWidgetProvider` (`Activate`, `Deactivate`, `OnWidgetContextChanged`, `OnActionInvoked`) completam sem lançar exceções não tratadas.
- O `Timer` periódico é liberado (`Dispose`) corretamente quando todos os widgets são desativados (`ActiveWidgets.IsEmpty`).

### 3.4. Preservação da Configuração COM (Peso: 25%)
- Os IDs declarados no `Package.appxmanifest` continuam sincronizados com o atributo `[Guid(...)]` da classe `CalendarWidgetProvider`.
