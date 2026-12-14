using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using UnifiedCalendarWidget.Models;

namespace UnifiedCalendarWidget.Services
{
    public class CalendarAggregator
    {
        private readonly OutlookCalendarService _outlookService = new();
        private readonly GoogleCalendarService _googleService = new();

        public string LastOutlookStatus => _outlookService.LastStatusNote;

        public async Task<List<CalendarEvent>> GetUnifiedScheduleAsync()
        {
            var start = DateTime.UtcNow;
            var end = DateTime.UtcNow.AddDays(7);

            var outlookTask = _outlookService.GetUpcomingEventsAsync(start, end);
            var googleTask = _googleService.GetUpcomingEventsAsync(start, end);

            await Task.WhenAll(outlookTask, googleTask);

            var unified = new List<CalendarEvent>();
            unified.AddRange(outlookTask.Result);
            unified.AddRange(googleTask.Result);

            // Ordena cronologicamente todos os eventos mesclados
            return unified.OrderBy(e => e.StartTime).ToList();
        }
    }
}
