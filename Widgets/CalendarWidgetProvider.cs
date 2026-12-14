using System;
using System.Collections.Concurrent;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.Windows.Widgets.Providers;
using UnifiedCalendarWidget.Services;

namespace UnifiedCalendarWidget.Widgets
{
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    [Guid("3F173B08-8C37-4D9A-B23B-D57B4A346C8E")]
    public class CalendarWidgetProvider : IWidgetProvider
    {
        private static readonly ConcurrentDictionary<string, WidgetContext> ActiveWidgets = new();
        private static readonly JsonSerializerOptions CamelCaseJsonOptions = new()
        {
            PropertyNamingPolicy = JsonNamingPolicy.CamelCase
        };
        private readonly CalendarAggregator _aggregator = new();
        private Timer? _periodicTimer;
        private string? _cardTemplate;

        public CalendarWidgetProvider()
        {
            LoadCardTemplate();
        }

        private void LoadCardTemplate()
        {
            string templatePath = Path.Combine(AppContext.BaseDirectory, "Templates", "CalendarTemplate.json");
            if (File.Exists(templatePath))
            {
                _cardTemplate = File.ReadAllText(templatePath);
            }
        }

        public void CreateWidget(WidgetContext widgetContext)
        {
            WidgetDiagnostics.Log("Widget", $"CreateWidget: {widgetContext.Id} ({widgetContext.Size})");
            ActiveWidgets[widgetContext.Id] = widgetContext;
            _ = UpdateWidgetDataAsync(widgetContext.Id);
        }

        public void Activate(WidgetContext widgetContext)
        {
            WidgetDiagnostics.Log("Widget", $"Activate: {widgetContext.Id} ({widgetContext.Size})");
            ActiveWidgets[widgetContext.Id] = widgetContext;

            // Inicia o timer periódico para atualizar os dados a cada 15 minutos
            _periodicTimer ??= new Timer(
                async _ => await RefreshAllActiveWidgetsAsync(),
                null,
                TimeSpan.FromMinutes(15),
                TimeSpan.FromMinutes(15)
            );

            _ = UpdateWidgetDataAsync(widgetContext.Id);
        }

        public void Deactivate(string widgetId)
        {
            ActiveWidgets.TryRemove(widgetId, out _);
            if (ActiveWidgets.IsEmpty)
            {
                _periodicTimer?.Dispose();
                _periodicTimer = null;
            }
        }

        public void DeleteWidget(string widgetId, string customState)
        {
            ActiveWidgets.TryRemove(widgetId, out _);
        }

        public void OnWidgetContextChanged(WidgetContextChangedArgs contextChangedArgs)
        {
            var ctx = contextChangedArgs.WidgetContext;
            ActiveWidgets[ctx.Id] = ctx;
            _ = UpdateWidgetDataAsync(ctx.Id);
        }

        public void OnActionInvoked(WidgetActionInvokedArgs actionInvokedArgs)
        {
            var verb = actionInvokedArgs.Verb;
            var widgetId = actionInvokedArgs.WidgetContext.Id;

            if (verb == "refresh")
            {
                _ = UpdateWidgetDataAsync(widgetId);
            }
        }

        private async Task RefreshAllActiveWidgetsAsync()
        {
            foreach (var widgetId in ActiveWidgets.Keys)
            {
                await UpdateWidgetDataAsync(widgetId);
            }
        }

        private async Task UpdateWidgetDataAsync(string widgetId)
        {
            if (!ActiveWidgets.TryGetValue(widgetId, out var context) || string.IsNullOrEmpty(_cardTemplate))
            {
                return;
            }

            try
            {
                var allEvents = await _aggregator.GetUnifiedScheduleAsync();

                // Limita a contagem de itens de acordo com o tamanho do Widget
                int takeCount = context.Size switch
                {
                    Microsoft.Windows.Widgets.WidgetSize.Small => 2,
                    Microsoft.Windows.Widgets.WidgetSize.Medium => 4,
                    Microsoft.Windows.Widgets.WidgetSize.Large => 8,
                    _ => 4
                };

                var displayEvents = allEvents.Take(takeCount).ToList();
                string statusSuffix = displayEvents.Count == 0 && !string.IsNullOrEmpty(_aggregator.LastOutlookStatus)
                    ? $" • {_aggregator.LastOutlookStatus}"
                    : string.Empty;

                var payload = new
                {
                    widgetSize = context.Size.ToString().ToLowerInvariant(),
                    lastUpdated = $"Atualizado às {DateTime.Now:HH:mm}{statusSuffix}",
                    events = displayEvents
                };

                string jsonData = JsonSerializer.Serialize(payload, CamelCaseJsonOptions);
                WidgetDiagnostics.Log("Widget", $"Atualizando card {widgetId} com {displayEvents.Count} evento(s).");

                var updateOptions = new WidgetUpdateRequestOptions(widgetId)
                {
                    Template = _cardTemplate,
                    Data = jsonData
                };

                WidgetManager.GetDefault().UpdateWidget(updateOptions);
            }
            catch (Exception ex)
            {
                WidgetDiagnostics.Log("Widget", $"Erro ao atualizar: {ex.Message}");
            }
        }
    }
}
