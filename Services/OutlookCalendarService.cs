using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using UnifiedCalendarWidget.Models;

namespace UnifiedCalendarWidget.Services
{
    /// <summary>
    /// Serviço de leitura de eventos do Outlook utilizando sessão WebView2 autenticada
    /// via SSO do Windows/Edge (sem necessidade de registro de aplicativo no Microsoft Entra ID).
    /// </summary>
    public class OutlookCalendarService
    {
        private const string OutlookColorHex = "#0078D4";
        private static readonly Lazy<OutlookWebViewSession> SharedSession = new(() => new OutlookWebViewSession());
        private static readonly HttpClient Http = new();

        // Token em memória (nunca persistido em disco) caso o Outlook Web utilize chamadas Graph
        private string? _graphAccessToken;
        private DateTime _graphTokenAcquiredUtc = DateTime.MinValue;

        public string LastStatusNote { get; private set; } = string.Empty;

        public async Task<List<CalendarEvent>> GetUpcomingEventsAsync(DateTime start, DateTime end)
        {
            try
            {
                // Se já capturamos um token Graph recente em memória, consulta diretamente sem recarregar o WebView2
                if (!string.IsNullOrEmpty(_graphAccessToken) &&
                    DateTime.UtcNow - _graphTokenAcquiredUtc < TimeSpan.FromMinutes(40))
                {
                    var graphEvents = await QueryMicrosoftGraphAsync(_graphAccessToken, start, end).ConfigureAwait(false);
                    if (graphEvents.Count > 0)
                    {
                        LastStatusNote = $"Outlook: {graphEvents.Count} evento(s)";
                        return graphEvents;
                    }

                    // Token pode ter expirado ou não cobrir os eventos; renova via WebView2
                    _graphAccessToken = null;
                }

                using var cts = new CancellationTokenSource(TimeSpan.FromSeconds(140));
                var fetchResult = await SharedSession.Value.FetchCalendarPayloadAsync(cts.Token).ConfigureAwait(false);
                LastStatusNote = string.IsNullOrEmpty(fetchResult.StatusNote)
                    ? string.Empty
                    : $"Outlook: {fetchResult.StatusNote}";

                if (!string.IsNullOrEmpty(fetchResult.GraphAccessToken))
                {
                    _graphAccessToken = fetchResult.GraphAccessToken;
                    _graphTokenAcquiredUtc = DateTime.UtcNow;

                    var graphEvents = await QueryMicrosoftGraphAsync(_graphAccessToken, start, end).ConfigureAwait(false);
                    if (graphEvents.Count > 0)
                    {
                        LastStatusNote = $"Outlook: {graphEvents.Count} evento(s)";
                        WidgetDiagnostics.Log("Outlook", $"Retornando {graphEvents.Count} eventos via Graph.");
                        return graphEvents;
                    }
                }

                var parsed = ParseCapturedPayloads(fetchResult.CapturedJsonPayloads, start, end);
                if (parsed.Count > 0)
                {
                    LastStatusNote = $"Outlook: {parsed.Count} evento(s)";
                }

                WidgetDiagnostics.Log("Outlook", $"Retornando {parsed.Count} eventos via payload Web ({LastStatusNote}).");
                return parsed;
            }
            catch (Exception ex)
            {
                LastStatusNote = "Outlook: erro";
                WidgetDiagnostics.Log("Outlook", $"Erro ao obter eventos via WebView2: {ex.Message}");
                return new List<CalendarEvent>();
            }
        }

        private static async Task<List<CalendarEvent>> QueryMicrosoftGraphAsync(
            string accessToken,
            DateTime start,
            DateTime end)
        {
            var events = new List<CalendarEvent>();
            try
            {
                string url =
                    $"https://graph.microsoft.com/v1.0/me/calendarView?startDateTime={start.ToUniversalTime():s}Z&endDateTime={end.ToUniversalTime():s}Z&$orderby=start/dateTime&$top=15";

                using var request = new HttpRequestMessage(HttpMethod.Get, url);
                request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);

                using var response = await Http.SendAsync(request).ConfigureAwait(false);
                if (!response.IsSuccessStatusCode)
                {
                    WidgetDiagnostics.Log("Outlook", $"Graph retornou HTTP {(int)response.StatusCode}.");
                    return events;
                }

                string json = await response.Content.ReadAsStringAsync().ConfigureAwait(false);
                using var doc = JsonDocument.Parse(json);
                ExtractRecursiveEvents(doc.RootElement, events);
            }
            catch (Exception ex)
            {
                WidgetDiagnostics.Log("Outlook", $"Falha ao consultar Graph: {ex.Message}");
            }

            return FilterAndDeduplicate(events, start, end);
        }

        private static List<CalendarEvent> ParseCapturedPayloads(
            IReadOnlyList<string> payloads,
            DateTime start,
            DateTime end)
        {
            var events = new List<CalendarEvent>();
            foreach (var json in payloads)
            {
                try
                {
                    using var doc = JsonDocument.Parse(json);
                    ExtractRecursiveEvents(doc.RootElement, events);
                }
                catch
                {
                    // Ignora payloads não compatíveis
                }
            }

            return FilterAndDeduplicate(events, start, end);
        }

        private static void ExtractRecursiveEvents(JsonElement node, List<CalendarEvent> output)
        {
            if (node.ValueKind == JsonValueKind.Object)
            {
                if (IsGraphEvent(node))
                {
                    AddGraphEvent(node, output);
                    return;
                }

                if (IsOwaCalendarItem(node))
                {
                    AddOwaCalendarItem(node, output);
                    return;
                }

                foreach (var prop in node.EnumerateObject())
                {
                    if (prop.Value.ValueKind is JsonValueKind.Object or JsonValueKind.Array)
                    {
                        ExtractRecursiveEvents(prop.Value, output);
                    }
                }
            }
            else if (node.ValueKind == JsonValueKind.Array)
            {
                foreach (var element in node.EnumerateArray())
                {
                    if (element.ValueKind is JsonValueKind.Object or JsonValueKind.Array)
                    {
                        ExtractRecursiveEvents(element, output);
                    }
                }
            }
        }

        private static bool IsGraphEvent(JsonElement element) =>
            element.ValueKind == JsonValueKind.Object &&
            element.TryGetProperty("subject", out _) &&
            element.TryGetProperty("start", out var startProp) &&
            (startProp.ValueKind == JsonValueKind.Object || startProp.ValueKind == JsonValueKind.String);

        private static void AddGraphEvent(JsonElement item, List<CalendarEvent> output)
        {
            string subject = TryGetString(item, "subject") ?? "Sem Título";
            if (!TryParseFlexibleDateTime(item, "start", out var startLocal) ||
                !TryParseFlexibleDateTime(item, "end", out var endLocal))
            {
                return;
            }

            string id = TryGetString(item, "id") ?? Guid.NewGuid().ToString();
            string location = ExtractLocation(item, "location");
            string webLink = TryGetString(item, "webLink") ?? "https://outlook.office.com/calendar/";

            output.Add(new CalendarEvent(
                id,
                subject,
                startLocal,
                endLocal,
                "Outlook",
                OutlookColorHex,
                location,
                webLink));
        }

        private static bool IsOwaCalendarItem(JsonElement element) =>
            element.ValueKind == JsonValueKind.Object &&
            element.TryGetProperty("Subject", out _) &&
            element.TryGetProperty("Start", out var startProp) && startProp.ValueKind == JsonValueKind.String &&
            element.TryGetProperty("End", out var endProp) && endProp.ValueKind == JsonValueKind.String;

        private static void AddOwaCalendarItem(JsonElement item, List<CalendarEvent> output)
        {
            string subject = TryGetString(item, "Subject") ?? "Sem Título";
            string? startRaw = TryGetString(item, "Start");
            string? endRaw = TryGetString(item, "End");

            if (!TryParseIsoToLocal(startRaw, out var startLocal) ||
                !TryParseIsoToLocal(endRaw, out var endLocal))
            {
                return;
            }

            string id = Guid.NewGuid().ToString();
            if (item.TryGetProperty("ItemId", out var itemIdObj) && itemIdObj.ValueKind == JsonValueKind.Object)
            {
                id = TryGetString(itemIdObj, "Id") ?? id;
            }

            string location = ExtractLocation(item, "Location");
            string webLink =
                TryGetString(item, "OnlineMeetingConfLink") ??
                TryGetString(item, "WebLink") ??
                "https://outlook.office.com/calendar/";

            output.Add(new CalendarEvent(
                id,
                subject,
                startLocal,
                endLocal,
                "Outlook",
                OutlookColorHex,
                location,
                webLink));
        }

        private static bool TryParseFlexibleDateTime(JsonElement item, string propertyName, out DateTime localTime)
        {
            localTime = default;
            if (!item.TryGetProperty(propertyName, out var dtProp))
            {
                return false;
            }

            if (dtProp.ValueKind == JsonValueKind.String)
            {
                return TryParseIsoToLocal(dtProp.GetString(), out localTime);
            }

            if (dtProp.ValueKind != JsonValueKind.Object)
            {
                return false;
            }

            string? raw = TryGetString(dtProp, "dateTime");
            string? tz = TryGetString(dtProp, "timeZone");

            if (string.IsNullOrWhiteSpace(raw))
            {
                return false;
            }

            if (string.Equals(tz, "UTC", StringComparison.OrdinalIgnoreCase) &&
                !raw.EndsWith("Z", StringComparison.OrdinalIgnoreCase))
            {
                raw += "Z";
            }

            return TryParseIsoToLocal(raw, out localTime);
        }

        private static bool TryParseIsoToLocal(string? raw, out DateTime localTime)
        {
            localTime = default;
            if (string.IsNullOrWhiteSpace(raw))
            {
                return false;
            }

            if (DateTimeOffset.TryParse(
                raw,
                CultureInfo.InvariantCulture,
                DateTimeStyles.RoundtripKind,
                out var dto))
            {
                localTime = dto.LocalDateTime;
                return true;
            }

            if (DateTime.TryParse(raw, CultureInfo.InvariantCulture, DateTimeStyles.AssumeLocal, out var dt))
            {
                localTime = dt;
                return true;
            }

            return false;
        }

        private static string ExtractLocation(JsonElement item, string propertyName)
        {
            if (!item.TryGetProperty(propertyName, out var locProp))
            {
                return string.Empty;
            }

            if (locProp.ValueKind == JsonValueKind.String)
            {
                return locProp.GetString() ?? string.Empty;
            }

            if (locProp.ValueKind == JsonValueKind.Object)
            {
                return TryGetString(locProp, "displayName") ??
                       TryGetString(locProp, "DisplayName") ??
                       string.Empty;
            }

            return string.Empty;
        }

        private static string? TryGetString(JsonElement obj, string propertyName)
        {
            if (obj.TryGetProperty(propertyName, out var prop) && prop.ValueKind == JsonValueKind.String)
            {
                return prop.GetString();
            }
            return null;
        }

        private static List<CalendarEvent> FilterAndDeduplicate(
            List<CalendarEvent> rawEvents,
            DateTime startUtc,
            DateTime endUtc)
        {
            DateTime startLocal = startUtc.ToLocalTime();
            DateTime endLocal = endUtc.ToLocalTime();

            return rawEvents
                .Where(e => e.EndTime >= startLocal && e.StartTime <= endLocal)
                .GroupBy(e => (e.Title, e.StartTime))
                .Select(g => g.First())
                .OrderBy(e => e.StartTime)
                .ToList();
        }
    }
}
