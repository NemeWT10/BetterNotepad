using System.Text;

namespace BetterNotepad.Office.Protection;

/// <summary>The fixed description of the protection that Office expects next to an encrypted package.</summary>
internal static class DataSpaces
{
    private const string Root = "\u0006DataSpaces/";
    private const string Transform = "StrongEncryptionTransform";
    private const string Space = "StrongEncryptionDataSpace";

    public static void Add(CompoundWriter file)
    {
        file.Add(Root + "Version", Bytes(w =>
        {
            Unicode(w, "Microsoft.Container.DataSpaces");
            Versions(w);
        }));
        file.Add(Root + "DataSpaceMap", Bytes(w =>
        {
            var entry = Bytes(e =>
            {
                e.Write(1); // one reference
                e.Write(0); // it is a stream
                Unicode(e, "EncryptedPackage");
                Unicode(e, Space);
            });
            w.Write(8);
            w.Write(1);
            w.Write(entry.Length + 4);
            w.Write(entry);
        }));
        file.Add(Root + "DataSpaceInfo/" + Space, Bytes(w =>
        {
            w.Write(8);
            w.Write(1);
            Unicode(w, Transform);
        }));
        file.Add(Root + "TransformInfo/" + Transform + "/\u0006Primary", Bytes(w =>
        {
            var id = Bytes(e =>
            {
                e.Write(1); // transform type
                Unicode(e, "{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}");
            });
            w.Write(id.Length + 4);
            w.Write(id);
            Unicode(w, "Microsoft.Container.EncryptionTransform");
            Versions(w);
            w.Write(0);  // the cipher is described by EncryptionInfo
            w.Write(0);
            w.Write(0);
            w.Write(4);
        }));
    }

    private static byte[] Bytes(Action<BinaryWriter> write)
    {
        var to = new MemoryStream();
        using (var w = new BinaryWriter(to)) write(w);
        return to.ToArray();
    }

    /// <summary>Length in bytes, UTF-16 text, zeros up to a multiple of four.</summary>
    private static void Unicode(BinaryWriter w, string text)
    {
        var b = Encoding.Unicode.GetBytes(text);
        w.Write(b.Length);
        w.Write(b);
        if (b.Length % 4 != 0) w.Write(new byte[4 - b.Length % 4]);
    }

    /// <summary>Reader, updater and writer version 1.0.</summary>
    private static void Versions(BinaryWriter w)
    {
        for (var i = 0; i < 3; i++)
        {
            w.Write((ushort)1);
            w.Write((ushort)0);
        }
    }
}
