# Saves what Word and Excel hand over as a data object (the thing the clipboard carries when somebody copies), as raw bytes, one file per
# format, without any clipboard: the open document is asked for its data directly.
#   powershell -File data-object.ps1 -In a.docx -OutDir dir            one file, all formats
#   powershell -File data-object.ps1 -InDir dir -OutDir dir [-Filter 0*]  all .docx and .xlsx of a folder, each into a folder of its own
#   ... -SaveAs htm        workbooks also saved as web page (a hidden Word does not come back from saving, so documents are not)
# The files hold what the program writes about itself and the document: run verify.ps1 over them before one becomes a test file.
param([string]$In, [string]$InDir, [Parameter(Mandatory)][string]$OutDir, [string]$Filter = '*', [string]$SaveAs = '', [int]$TimeoutSeconds = 90)
. (Join-Path $PSScriptRoot 'OfficeCom.ps1')

if (-not ('OfficeCorpus.DataObject' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
namespace OfficeCorpus
{
    public static class DataObject
    {
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClipboardFormatNameW(uint format, StringBuilder name, int max);
        // only the counter, to show that no clipboard was used; the clipboard is never opened
        [DllImport("user32.dll")] public static extern uint GetClipboardSequenceNumber();
        [DllImport("kernel32.dll")] static extern IntPtr GlobalLock(IntPtr h);
        [DllImport("kernel32.dll")] static extern bool GlobalUnlock(IntPtr h);
        [DllImport("kernel32.dll")] static extern UIntPtr GlobalSize(IntPtr h);
        [DllImport("ole32.dll")] static extern void ReleaseStgMedium(ref STGMEDIUM m);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern uint RegisterClipboardFormatW(string name);
        [DllImport("gdi32.dll")] static extern uint GetEnhMetaFileBits(IntPtr h, uint size, byte[] bits);

        static string NameOf(short format)
        {
            switch ((ushort)format) { case 1: return "Text"; case 2: return "Bitmap"; case 3: return "MetafilePict"; case 4: return "Sylk"; case 5: return "Dif"; case 7: return "OemText"; case 8: return "Dib"; case 13: return "UnicodeText"; case 14: return "EnhancedMetafile"; case 16: return "Locale"; case 17: return "DibV5"; }
            var sb = new StringBuilder(200);
            return GetClipboardFormatNameW((ushort)format, sb, 200) > 0 ? sb.ToString() : "#" + (ushort)format;
        }

        // few = only text, HTML and RTF; some of the very old formats can end Excel
        public static string[] Save(object document, string folder, bool few)
        {
            var said = new List<string>();
            var data = document as IDataObject;
            if (data == null) { said.Add("no data object"); return said.ToArray(); }
            IEnumFORMATETC all = data.EnumFormatEtc(DATADIR.DATADIR_GET);
            var one = new FORMATETC[1]; var got = new int[1];
            var asked = new List<FORMATETC>();
            while (all.Next(1, one, got) == 0 && got[0] == 1) if (!few || Array.IndexOf(new[] { "HTML Format", "Rich Text Format", "UnicodeText" }, NameOf(one[0].cfFormat)) >= 0) asked.Add(one[0]);
            // some are given though they are not listed
            var listed = asked.ConvertAll(f => (int)(ushort)f.cfFormat);
            foreach (var extra in few ? new[] { "UnicodeText", "HTML Format" } : new[] { "UnicodeText", "HTML Format", "XML Spreadsheet", "Art::GVML ClipFormat", "PNG", "Rich Text Format" })
            {
                var id = extra == "UnicodeText" ? 13 : (int)RegisterClipboardFormatW(extra);
                if (listed.Contains(id)) continue;
                foreach (var kind in new[] { TYMED.TYMED_HGLOBAL, TYMED.TYMED_ISTREAM })
                    asked.Add(new FORMATETC { cfFormat = unchecked((short)id), dwAspect = DVASPECT.DVASPECT_CONTENT, lindex = -1, tymed = kind });
            }
            foreach (var next in asked)
            {
                one[0] = next;
                var name = NameOf(one[0].cfFormat) + (listed.Contains((int)(ushort)one[0].cfFormat) ? "" : " (not listed)");
                var line = name + " [" + one[0].tymed + ", aspect " + one[0].dwAspect + "]: ";
                try
                {
                    STGMEDIUM m; data.GetData(ref one[0], out m);
                    try
                    {
                        var bytes = Bytes(ref m);
                        if (bytes == null) line += "kind " + m.tymed + " not saved";
                        else
                        {
                            foreach (var c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '_');
                            File.WriteAllBytes(Path.Combine(folder, name + ".bin"), bytes);
                            line += bytes.Length + " bytes";
                        }
                    }
                    finally { ReleaseStgMedium(ref m); }
                }
                catch (Exception e) { line += e.Message.Split('\r', '\n')[0]; }
                said.Add(line);
            }
            return said.ToArray();
        }

        static byte[] Bytes(ref STGMEDIUM m)
        {
            if (m.tymed == TYMED.TYMED_HGLOBAL)
            {
                var bytes = new byte[(int)GlobalSize(m.unionmember)];
                Marshal.Copy(GlobalLock(m.unionmember), bytes, 0, bytes.Length);
                GlobalUnlock(m.unionmember);
                return bytes;
            }
            if (m.tymed == TYMED.TYMED_ENHMF)
            {
                var bytes = new byte[GetEnhMetaFileBits(m.unionmember, 0, null)];
                GetEnhMetaFileBits(m.unionmember, (uint)bytes.Length, bytes);
                return bytes;
            }
            if (m.tymed == TYMED.TYMED_ISTREAM)
            {
                var s = (IStream)Marshal.GetObjectForIUnknown(m.unionmember);
                var to = new MemoryStream(); var part = new byte[65536]; var n = Marshal.AllocCoTaskMem(4);
                s.Seek(0, 0, IntPtr.Zero);
                do { s.Read(part, part.Length, n); to.Write(part, 0, Marshal.ReadInt32(n)); } while (Marshal.ReadInt32(n) > 0);
                Marshal.FreeCoTaskMem(n);
                return to.ToArray();
            }
            return null;
        }
    }
}
'@
}

function Get-InProject([string]$Path) {
    $full = [IO.Path]::GetFullPath($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path))
    if (-not $full.StartsWith($script:ProjectRoot + '\', [StringComparison]::OrdinalIgnoreCase)) { throw "Only files inside $($script:ProjectRoot) are used: $full" }
    $full
}
$OutDir = Get-InProject $OutDir
if ([bool]$In -eq [bool]$InDir) { throw 'Give either -In or -InDir.' }
$files = if ($In) { @(Get-Item -LiteralPath (Get-InProject $In)) } else { @(Get-ChildItem -LiteralPath (Get-InProject $InDir) -File | Where-Object { $_.Extension -in '.docx', '.xlsx' -and $_.BaseName -like $Filter } | Sort-Object Name) }
$before = [OfficeCorpus.DataObject]::GetClipboardSequenceNumber()
foreach ($kind in 'Word', 'Excel') {
    $mine = @($files | Where-Object { ($_.Extension -eq '.xlsx') -eq ($kind -eq 'Excel') })
    if ($mine.Count -eq 0) { continue }
    Invoke-Office $kind {
        param($app)
        foreach ($f in $mine) {
            $to = if ($InDir) { Join-Path $OutDir $f.BaseName } else { $OutDir }
            New-Item -ItemType Directory -Force $to | Out-Null
            if ($InDir) { "== $($f.Name)" }
            try {
                # read-only, not into the list of recent files
                $file = if ($kind -eq 'Word') { $app.Documents.Open($f.FullName, $false, $true, $false) } else { $app.Workbooks.Open($f.FullName, 0, $true) }
            }
            catch { "  not opened: $($_.Exception.Message)"; continue }
            try {
                $said = [OfficeCorpus.DataObject]::Save($file, $to, [bool]$InDir)
                if ($InDir) { $said | Where-Object { $_ -match 'HTML|Rich|Unicode' -and $_ -match 'bytes' } | ForEach-Object { "  $_" } } else { $said }
                if ($SaveAs) {
                    # copies under other names: the file that was opened stays as it is
                    if ($kind -eq 'Excel' -and $SaveAs -match 'htm') { try { $file.SaveAs((Join-Path $to 'page.htm'), 44) } catch { "  not saved as page.htm: $($_.Exception.Message)" } }
                }
            }
            finally {
                if ($kind -eq 'Word') { $file.Saved = $true }
                $file.Close($false)
            }
        }
    } ($TimeoutSeconds + 15 * $mine.Count)
}
"the counter of the clipboard: $(if ($before -eq [OfficeCorpus.DataObject]::GetClipboardSequenceNumber()) { 'not moved' } else { 'MOVED' })"
