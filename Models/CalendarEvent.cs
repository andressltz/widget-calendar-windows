using System;

namespace UnifiedCalendarWidget.Models
{
    public record CalendarEvent(
        string Id,
        string Title,
        DateTime StartTime,
        DateTime EndTime,
        string Source,        // "Outlook" ou "Google"
        string ColorHex,      // Ex: "#0078D4" (Outlook) ou "#4285F4" (Google)
        string Location,
        string WebLink
    )
    {
        public string TimeDisplay => $"{StartTime:HH:mm} - {EndTime:HH:mm}";
        public string DateDisplay => StartTime.Date == DateTime.Today ? "Hoje" : StartTime.ToString("dd/MM");
    }
}
