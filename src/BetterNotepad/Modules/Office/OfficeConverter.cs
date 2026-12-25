using System.IO;
using BetterNotepad.Documents;
using BetterNotepad.Office.Legacy;
using BetterNotepad.Office.Protection;

namespace BetterNotepad.Modules.Office;

/// <summary>Protected files and old formats through BetterNotepad.Office.Protection and .Legacy (loaded with the first such file).</summary>
internal sealed class OfficeConverter : IOfficeConverter
{
    public OfficeCompound Inspect(OfficeSource source) => FileSniffer.Detect(source.ReadAll()) switch
    {
        OfficeFileKind.Encrypted => OfficeCompound.Encrypted,
        OfficeFileKind.OldWord or OfficeFileKind.OldExcel or OfficeFileKind.OldPowerPoint => OfficeCompound.Old,
        OfficeFileKind.Damaged => throw new OfficeOpenException(OfficeOpenError.Damaged),
        _ => OfficeCompound.Unknown,
    };

    public (byte[] Package, string Password) Unprotect(OfficeSource source, string? password)
    {
        var file = source.ReadAll();
        var r = OfficeCrypto.Decrypt(file, password);
        // a password known from before, but the file is one of those Excel protects with its built-in one
        if (r.Status == DecryptStatus.WrongPassword && OfficeCrypto.Decrypt(file) is { Status: DecryptStatus.Ok } d) r = d;
        return r.Status switch
        {
            DecryptStatus.Ok => (r.Package!, r.DefaultPassword ? OfficeCrypto.ExcelDefaultPassword : password!),
            DecryptStatus.PasswordRequired => throw new OfficePasswordException(wrong: false),
            DecryptStatus.WrongPassword => throw new OfficePasswordException(wrong: true),
            DecryptStatus.Unsupported => throw new OfficeOpenException(OfficeOpenError.Protection, r.Detail),
            _ => throw new OfficeOpenException(OfficeOpenError.Damaged, r.Detail),
        };
    }

    public byte[] Protect(byte[] package, string password) => OfficeCrypto.Encrypt(package, password);

    public byte[] Convert(OfficeSource source, DocumentKind kind, string? password, CancellationToken cancel)
    {
        try
        {
            using var from = new MemoryStream(source.ReadAll(), writable: false);
            // already on a background thread: waiting here blocks nobody
            return (kind switch
            {
                DocumentKind.Word => LegacyConverter.ToDocxAsync(from, password, cancel),
                DocumentKind.Sheet => LegacyConverter.ToXlsxAsync(from, password, cancel),
                _ => LegacyConverter.ToPptxAsync(from, password, cancel),
            }).GetAwaiter().GetResult();
        }
        catch (LegacyException ex)
        {
            throw ex.Problem switch
            {
                LegacyProblem.Encrypted => new OfficePasswordException(wrong: false),
                LegacyProblem.WrongPassword => new OfficePasswordException(wrong: true),
                LegacyProblem.Unsupported => new OfficeOpenException(OfficeOpenError.OldFormat, ex.Message, ex),
                LegacyProblem.Failed => new OfficeOpenException(OfficeOpenError.Converter, ex.Message, ex),
                _ => new OfficeOpenException(OfficeOpenError.Damaged, ex.Message, ex),
            };
        }
    }
}
