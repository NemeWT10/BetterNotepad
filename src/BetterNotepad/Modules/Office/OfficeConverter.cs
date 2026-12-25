using BetterNotepad.Core;
using BetterNotepad.Core.Localization;
using BetterNotepad.Office.Formats;
using BetterNotepad.Office.Legacy;
using BetterNotepad.Office.Protection;

namespace BetterNotepad.Modules.Office;

/// <summary>Protected files and other formats through BetterNotepad.Office.Protection and .Legacy (loaded with the first such file).</summary>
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

    public OfficeConversion Convert(OfficeSource source, OfficeFileType from, string? password, CancellationToken cancel)
    {
        try
        {
            // already on a background thread: waiting here blocks nobody
            return Done(FormatConverter.ReadAsync(Format(from), source.ReadAll(), Options(password), cancel).GetAwaiter().GetResult());
        }
        catch (ForeignException ex)
        {
            throw ex.Problem switch
            {
                ForeignProblem.Encrypted => new OfficePasswordException(wrong: false),
                ForeignProblem.WrongPassword => new OfficePasswordException(wrong: true),
                ForeignProblem.Unsupported => new OfficeOpenException(from.IsReadOnly() && from != OfficeFileType.Xlsb ? OfficeOpenError.OldFormat : OfficeOpenError.Unsupported, ex.Message, ex),
                ForeignProblem.Failed => new OfficeOpenException(OfficeOpenError.Converter, ex.Message, ex),
                ForeignProblem.TooLarge => new OfficeOpenException(OfficeOpenError.TooLarge, ex.Message, ex),
                _ => new OfficeOpenException(OfficeOpenError.Damaged, ex.Message, ex),
            };
        }
    }

    public OfficeConversion Write(byte[] package, OfficeFileType to, string? password, CancellationToken cancel)
    {
        try
        {
            return Done(FormatConverter.WriteAsync(Format(to), package, Options(password), cancel).GetAwaiter().GetResult());
        }
        catch (ForeignException ex)
        {
            Log.Warn($"office: writing {to}: {ex.Problem}: {ex.Message} {ex.InnerException?.GetBaseException().Message}");
            throw new NotSupportedException(Loc.T(ex.Problem == ForeignProblem.TooLarge ? "office.write.tooLarge" : "office.write.failed", to.Extension()), ex);
        }
    }

    private static ForeignOptions Options(string? password) => new() { Password = password, Polish = Loc.I.IsPolish };

    private static OfficeConversion Done(ForeignResult r) => new(r.Bytes, [.. r.Losses.Where(static l => l.Count > 0).Select(static l => l.Kind.ToString()).Distinct()]);

    private static ForeignFormat Format(OfficeFileType t) => t switch
    {
        OfficeFileType.Doc or OfficeFileType.Dot => ForeignFormat.Word,
        OfficeFileType.Xls or OfficeFileType.Xlt => ForeignFormat.Excel,
        OfficeFileType.Ppt or OfficeFileType.Pps or OfficeFileType.Pot => ForeignFormat.PowerPoint,
        _ => Enum.Parse<ForeignFormat>(t.ToString()), // the others have the same names
    };
}
