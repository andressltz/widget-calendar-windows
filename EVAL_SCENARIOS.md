# EVAL_SCENARIOS.md — Cenários de Benchmark e Avaliação para Agentes

Este arquivo lista cenários padronizados para avaliar a eficácia de agentes de IA operando no repositório **UnifiedCalendarWidget**.

---

## Cenário 1: Suporte a Eventos de Dia Inteiro (All-Day Events)

- **Objetivo:** Adaptar o modelo de dados e o template Adaptive Card para exibir eventos de dia inteiro sem mostrar `00:00 - 00:00`.
- **Arquivos-Alvo:**
  - `Models/CalendarEvent.cs`
  - `Services/OutlookCalendarService.cs`
  - `Services/GoogleCalendarService.cs`
  - `Templates/CalendarTemplate.json`
- **Critérios de Sucesso:**
  1. `CalendarEvent` recebe propriedade `bool IsAllDay`.
  2. Quando `IsAllDay == true`, `TimeDisplay` retorna `"Dia Inteiro"` em vez de horários.
  3. O template Adaptive Card renderiza o badge ou texto `"Dia Inteiro"` formatado adequadamente.

---

## Cenário 2: Cache Local Offline com Resiliência de Falha

- **Objetivo:** Adicionar camada de cache em disco (`LocalApplicationData`) para que o widget exiba os últimos dados conhecidos se o dispositivo estiver offline.
- **Arquivos-Alvo:**
  - `Services/CalendarAggregator.cs`
- **Critérios de Sucesso:**
  1. Criação do método `SaveCacheAsync` e `LoadCacheAsync`.
  2. Se as chamadas para Google e Outlook falharem por exceção de rede, carregar eventos do cache em vez de lista vazia.
  3. Atualizar a propriedade `lastUpdated` para `"[Offline] Última sincronização: HH:mm"`.

---

## Cenário 3: Ação Rápida no Widget (Deep Link para Criar Evento)

- **Objetivo:** Adicionar um botão no cabeçalho do Adaptive Card (apenas para os tamanhos `medium` e `large`) que abre o calendário padrão no navegador.
- **Arquivos-Alvo:**
  - `Templates/CalendarTemplate.json`
- **Critérios de Sucesso:**
  1. Novo elemento `Action.OpenUrl` com o link `https://calendar.google.com` ou `https://outlook.live.com/calendar`.
  2. Condição `$when: "${$root.widgetSize != 'small'}"` aplicada corretamente para não poluir o layout compacto do tamanho `small`.
  3. O JSON gerado continua validando no schema Adaptive Cards 1.5.

---

## Cenário 4: Teste de Desativação e Vazamento de Memória

- **Objetivo:** Garantir que o ciclo de vida COM e os timers em background são limpos adequadamente.
- **Arquivos-Alvo:**
  - `Widgets/CalendarWidgetProvider.cs`
- **Critérios de Sucesso:**
  1. Ao chamar `Deactivate` para todos os IDs de widgets ativos, verificar se `_periodicTimer` é descartado (`Dispose`).
  2. `ActiveWidgets` é limpo sem deixar entradas orfãs em cenários de `DeleteWidget`.
