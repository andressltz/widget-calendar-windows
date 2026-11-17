using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text.Json;
using System.Threading.Tasks;
using Microsoft.Identity.Client;
using UnifiedCalendarWidget.Models;

namespace UnifiedCalendarWidget.Services
{
    public class OutlookCalendarService
    {
        // Substitua pelo Client ID do seu aplicativo registrado no Microsoft Entra ID
        private const string ClientId = "SEU_AZURE_CLIENT_ID";
        private const string TenantId = "common";
        private static readonly string[] Scopes = { "Calendars.Read" };
        private readonly IPublicClientApplication _pca;

        public OutlookCalendarService()
        {
            _pca = PublicClientApplicationBuilder.Create(ClientId)
                .WithAuthority(AzureCloudInstance.AzurePublic, TenantId)
                .WithRedirectUri("http://localhost") // Loopback no navegador padrão
                .Build();
        }

        public async Task<string?> GetAccessTokenAsync()
        {
            var accounts = await _pca.GetAccountsAsync();
            try
            {
                var silentResult = await _pca.AcquireTokenSilent(Scopes, accounts.FirstOrDefault())
                    .ExecuteAsync();
                return silentResult.AccessToken;
            }
            catch (MsalUiRequiredException)
            {
                // Se falhar a aquisição silenciosa, autentica pelo navegador padrão
                var authResult = await _pca.AcquireTokenInteractive(Scopes)
                    .WithUseEmbeddedWebView(false)
                    .ExecuteAsync();
                return authResult.AccessToken;
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[OutlookCalendarService] Erro ao autenticar: {ex.Message}");
                return null;
            }
        }

        public async Task<List<CalendarEvent>> GetUpcomingEventsAsync(DateTime start, DateTime end)
        {
            var events = new List<CalendarEvent>();
            var token = await GetAccessTokenAsync();
            if (string.IsNullOrEmpty(token)) return events;

            using var client = new HttpClient();
            client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", token);

            string url = $"https://graph.microsoft.com/v1.0/me/calendarView?startDateTime={start:s}Z&endDateTime={end:s}Z&$orderby=start/dateTime&$top=15";
            var response = await client.GetAsync(url);

            if (!response.IsSuccessStatusCode) return events;

            var json = await response.Content.ReadAsStringAsync();
            using var doc = JsonDocument.Parse(json);
            if (doc.RootElement.TryGetProperty("value", out var items))
            {
                foreach (var item in items.EnumerateArray())
                {
                    var subject = item.GetProperty("subject").GetString() ?? "Sem Título";
                    var startUtc = item.GetProperty("start").GetProperty("dateTime").GetDateTime();
                    var endUtc = item.GetProperty("end").GetProperty("dateTime").GetDateTime();
                    var location = item.GetProperty("location").GetProperty("displayName").GetString() ?? "";
                    var webLink = item.GetProperty("webLink").GetString() ?? "";

                    events.Add(new CalendarEvent(
                        Guid.NewGuid().ToString(),
                        subject,
                        startUtc.ToLocalTime(),
                        endUtc.ToLocalTime(),
                        "Outlook",
                        "#0078D4",
                        location,
                        webLink
                    ));
                }
            }

            return events;
        }
    }
}
