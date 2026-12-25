using System.IO.Compression;
using System.Text;

namespace BundleCheck;

/// <summary>The files inside a published single-file exe, read from its bundle manifest; nothing is started or written.</summary>
internal static class Bundle
{
    /// <summary>What the .NET host searches itself for; the offset of the manifest stands in front of it.</summary>
    private static readonly byte[] Signature = Convert.FromHexString("8B1202B96A612038727B930214D7A03213F5B9E6EFAE3318EE3B2DCE24B36AAE");

    public static Dictionary<string, byte[]> Read(string exe)
    {
        var data = File.ReadAllBytes(exe);
        var at = data.AsSpan().IndexOf(Signature);
        if (at < 8) throw new InvalidDataException("Not a single-file exe: " + exe);
        using var r = new BinaryReader(new MemoryStream(data), Encoding.UTF8);
        r.BaseStream.Position = BitConverter.ToInt64(data, at - 8);
        var version = r.ReadUInt32();
        if (version < 6) throw new NotSupportedException("Bundle format " + version);
        r.ReadUInt32();
        var count = r.ReadInt32();
        r.ReadString(); // the id of the build
        r.BaseStream.Position += 5 * 8; // places of the two .json files, flags
        var files = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < count; i++)
        {
            long offset = r.ReadInt64(), size = r.ReadInt64(), packed = r.ReadInt64();
            r.ReadByte();
            var name = r.ReadString();
            var content = new byte[size];
            if (packed == 0) data.AsSpan((int)offset, (int)size).CopyTo(content);
            else
            {
                using var z = new DeflateStream(new MemoryStream(data, (int)offset, (int)packed), CompressionMode.Decompress);
                z.ReadExactly(content);
            }
            files[name] = content;
        }
        return files;
    }
}
