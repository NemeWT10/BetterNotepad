namespace SlidesCorpus
{
    // Saving in the format of PowerPoint 97-2003, without the names PowerPoint signs it with.
    public sealed partial class PowerPoint
    {
        public string[] PrivateNames = new string[0];

        void SaveOld(dynamic deck, string file)
        {
            string extension = Path.GetExtension(file).ToLowerInvariant(), name = Path.GetFileNameWithoutExtension(file);
            // 1 = presentation, 5 = template, 7 = show.
            var format = extension == ".ppsx" ? 7 : extension == ".potx" ? 5 : 1;
            var target = Path.Combine(OldDir, name + (format == 7 ? ".pps" : format == 5 ? ".pot" : ".ppt"));
            deck.SaveCopyAs(target, format);
            var bytes = File.ReadAllBytes(target);
            foreach (var n in PrivateNames) Hide(bytes, n);
            foreach (var n in SignedBy(bytes)) Hide(bytes, n);
            File.WriteAllBytes(target, bytes);
        }

        // The stream "Current User" names who saved the file: once in the code page of the system, once in Unicode.
        static string[] SignedBy(byte[] b)
        {
            for (var i = 0; i + 28 < b.Length; i += 64)
            {
                if (b[i + 2] != 0xF6 || b[i + 3] != 0x0F || BitConverter.ToInt32(b, i + 8) != 20) continue;
                int length = BitConverter.ToUInt16(b, i + 20), unicode = i + 28 + length + 4;
                if (length < 3 || unicode + length * 2 > b.Length) continue;
                return new[] { Encoding.Default.GetString(b, i + 28, length), Encoding.Unicode.GetString(b, unicode, length * 2) };
            }
            return new string[0];
        }

        // Letters are overwritten in their place: nothing in the file moves.
        static void Hide(byte[] all, string name)
        {
            foreach (var letters in new[] { name, name.ToUpperInvariant(), name.ToLowerInvariant() })
                foreach (var encoding in new[] { Encoding.Default, Encoding.Unicode })
                {
                    byte[] find = encoding.GetBytes(letters), instead = encoding.GetBytes("Autor Testowy".PadRight(letters.Length).Substring(0, letters.Length));
                    for (var i = Array.IndexOf(all, find[0]); i >= 0 && i + find.Length <= all.Length; i = Array.IndexOf(all, find[0], i + 1))
                    {
                        var n = 1;
                        while (n < find.Length && all[i + n] == find[n]) n++;
                        if (n == find.Length) Buffer.BlockCopy(instead, 0, all, i, n);
                    }
                }
        }
    }
}
