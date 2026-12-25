namespace System.Diagnostics;

/// <summary>The log of Windows: Windows Presentation Foundation would complain there about switches for accessibility that contradict each other; this program sets none.</summary>
public class EventLog
{
    public static bool SourceExists(string source) => false;

    public static void WriteEntry(string source, string? message, EventLogEntryType type, int eventID, short category)
    {
    }
}

public enum EventLogEntryType { Error = 1, Warning = 2, Information = 4, SuccessAudit = 8, FailureAudit = 16 }
