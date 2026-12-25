using System.Collections.Specialized;

namespace System.Configuration;

/// <summary>Settings of a .config file beside the exe, which this program never has: Windows Presentation Foundation looks for some switches there at every start.</summary>
public static class ConfigurationManager
{
    public static NameValueCollection AppSettings { get; } = [];
}

/// <summary>Never thrown here; Windows Presentation Foundation catches it.</summary>
public class ConfigurationErrorsException : Exception;
