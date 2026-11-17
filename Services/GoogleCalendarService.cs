using System;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using Google.Apis.Auth.OAuth2;
using Google.Apis.Calendar.v3;
using Google.Apis.Services;
using Google.Apis.Util.Store;
using UnifiedCalendarWidget.Models;

namespace UnifiedCalendarWidget.Services
{
    public class GoogleCalendarService
    {
        // Substitua pelas credenciais de aplicativo desktop do Google Cloud Console
        private const string ClientId = "SEU_GOOGLE_CLIENT_ID.apps.googleusercontent.com";
        private const string ClientSecret = "SEU_GOOGLE_CLIENT_SECRET";
        private static readonly string[] Scopes = { CalendarService.Scope.CalendarReadonly };

        public async Task<List<CalendarEvent>> GetUpcomingEventsAsync(DateTime start, DateTime end)
        {
            var events = new List<CalendarEvent>();
            try
            {
                string credPath = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "UnifiedCalendarWidget",
                    "google_token.json"
                );

                var credential = await GoogleWebAuthorizationBroker.AuthorizeAsync(
                    new ClientSecrets { ClientId = ClientId, ClientSecret = ClientSecret },
                    Scopes,
                    "user",
                    CancellationToken.None,
                    new FileDataStore(credPath, true));

                var service = new CalendarService(new BaseClientService.Initializer()
                {
                    HttpClientInitializer = credential,
                    ApplicationName = "Unified Calendar Widget"
                });

                var request = service.Events.List("primary");
                request.TimeMin = start;
                request.TimeMax = end;
                request.ShowDeleted = false;
                request.SingleEvents = true;
                request.OrderBy = EventsResource.ListRequest.OrderByEnum.StartTime;
                request.MaxResults = 15;

                var result = await request.ExecuteAsync();
                if (result.Items != null)
                {
                    foreach (var item in result.Items)
                    {
                        var startTime = item.Start.DateTimeDateTimeOffset?.LocalDateTime ?? DateTime.Today;
                        var endTime = item.End.DateTimeDateTimeOffset?.LocalDateTime ?? DateTime.Today.AddHours(1);

                        events.Add(new CalendarEvent(
                            item.Id ?? Guid.NewGuid().ToString(),
                            item.Summary ?? "Sem Título",
                            startTime,
                            endTime,
                            "Google",
                            "#EA4335",
                            item.Location ?? "",
                            item.HtmlLink ?? ""
                        ));
                    }
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[GoogleCalendarService] Erro ao obter eventos: {ex.Message}");
            }

            return events;
        }
    }
}
