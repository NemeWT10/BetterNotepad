namespace BetterNotepad.Sheet;

/// <summary>The XML an item came from. Two items are equal whatever their XML looks like.</summary>
internal readonly struct ItemSource(string xml, object owner) : IEquatable<ItemSource>
{
    public string Xml { get; } = xml;
    public object Owner { get; } = owner;

    public bool Equals(ItemSource other) => true;
    public override bool Equals(object? obj) => obj is ItemSource;
    public override int GetHashCode() => 0;
}

/// <summary>
/// Something a sheet has besides cells (a hyperlink, a rule, a table…): immutable, an edit makes a changed copy. The item read from a
/// file knows its XML and is written back as it was; a changed copy no longer matches the owner of that XML and is written anew.
/// </summary>
public abstract record SheetItem
{
    private ItemSource _source;

    /// <summary>The XML in the file, null for new and changed items.</summary>
    internal string? SourceXml => ReferenceEquals(_source.Owner, this) ? _source.Xml : null;

    /// <summary>The XML this item or the one it was copied from had: unknown parts can be taken over from it.</summary>
    internal string? OriginXml => _source.Xml;

    internal void SetSource(string xml) => _source = new ItemSource(xml, this);
}
