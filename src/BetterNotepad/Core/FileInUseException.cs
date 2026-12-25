using System.IO;

namespace BetterNotepad.Core;

/// <summary>A file could not be written because another program has it open. <see cref="Program"/> names it when it is known ("Word").</summary>
public sealed class FileInUseException(string path, string? program, Exception inner) : IOException(inner.Message, inner)
{
    public string Path { get; } = path;

    public string? Program { get; } = program;
}
