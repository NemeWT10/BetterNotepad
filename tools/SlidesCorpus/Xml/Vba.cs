using System.Text;
using BetterNotepad.Office.Protection;

namespace SlidesCorpus.Xml;

/// <summary>The smallest macro project: one module with an empty procedure. Presentations with macros only have to keep it.</summary>
public static class Vba
{
    private const string Source = "Attribute VB_Name = \"Module1\"\r\n' Nothing to run here.\r\nSub Nothing_()\r\nEnd Sub\r\n";

    public static byte[] Empty()
    {
        var file = new CompoundWriter();
        file.Add("PROJECT", Encoding.ASCII.GetBytes("ID=\"{5B1D2C6E-3F1A-4C0B-9A57-0D1E2F3A4B5C}\"\r\nModule=Module1\r\nName=\"VBAProject\"\r\nHelpContextID=\"0\"\r\nVersionCompatible32=\"393222000\"\r\n\r\n[Host Extender Info]\r\n&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000\r\n\r\n[Workspace]\r\nModule1=0, 0, 0, 0, C\r\n"));
        file.Add("PROJECTwm", [.. "Module1\0"u8, .. Encoding.Unicode.GetBytes("Module1\0"), 0, 0]);
        file.Add("VBA/_VBA_PROJECT", [0xCC, 0x61, 0xFF, 0xFF, 0, 0, 0]);
        file.Add("VBA/dir", Pack(Directory()));
        file.Add("VBA/Module1", Pack(Encoding.ASCII.GetBytes(Source)));
        return file.ToArray();
    }

    /// <summary>The list of what the project holds, as records of id, size and content.</summary>
    private static byte[] Directory()
    {
        using var s = new MemoryStream();
        using var w = new BinaryWriter(s);
        void Record(ushort id, params byte[] data) { w.Write(id); w.Write(data.Length); w.Write(data); }
        void Text(ushort id, ushort wide, string text) { Record(id, Encoding.ASCII.GetBytes(text)); Record(wide, Encoding.Unicode.GetBytes(text)); }
        Record(0x01, 3, 0, 0, 0);
        Record(0x02, 9, 4, 0, 0);
        Record(0x14, 9, 4, 0, 0);
        Record(0x03, 0xE4, 0x04);
        Record(0x04, "VBAProject"u8.ToArray());
        Text(0x05, 0x40, "");
        Record(0x06); Record(0x3D);
        Record(0x07, 0, 0, 0, 0);
        Record(0x08, 0, 0, 0, 0);
        w.Write((ushort)0x09); w.Write(4); w.Write(1); w.Write((ushort)1);
        Text(0x0C, 0x3C, "");
        Record(0x0F, 1, 0);
        Record(0x13, 0xFF, 0xFF);
        Text(0x19, 0x47, "Module1");
        Text(0x1A, 0x32, "Module1");
        Text(0x1C, 0x48, "");
        Record(0x31, 0, 0, 0, 0);
        Record(0x1E, 0, 0, 0, 0);
        Record(0x2C, 0xFF, 0xFF);
        Record(0x21);
        Record(0x2B);
        Record(0x10);
        w.Flush();
        return s.ToArray();
    }

    /// <summary>The compression of macro projects, used without ever pointing back: a flag byte of zero before every eight bytes.</summary>
    private static byte[] Pack(byte[] data)
    {
        var body = new List<byte>();
        for (var i = 0; i < data.Length; i += 8) { body.Add(0); body.AddRange(data[i..Math.Min(i + 8, data.Length)]); }
        var head = (ushort)((body.Count + 2 - 3) | 0xB000);
        return [1, (byte)head, (byte)(head >> 8), .. body];
    }
}
