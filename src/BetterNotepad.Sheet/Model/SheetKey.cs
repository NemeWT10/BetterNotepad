using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;

namespace BetterNotepad.Sheet;

/// <summary>
/// The password of a protected sheet as files keep it: only a value computed from it. It hinders changes by mistake and hides nothing;
/// the cells can be read by any program.
/// </summary>
/// <param name="Algorithm">"SHA-512"…; null = the short value of old files in <paramref name="Hash"/>.</param>
internal sealed record SheetKey(string? Algorithm, string Hash, string? Salt = null, int Spins = 0)
{
    /// <summary>A key as newer versions of Excel make it.</summary>
    public static SheetKey Of(string password)
    {
        var salt = RandomNumberGenerator.GetBytes(16);
        const int spins = 100_000;
        return new SheetKey("SHA-512", Convert.ToBase64String(Spin(HashAlgorithmName.SHA512, salt, password, spins)), Convert.ToBase64String(salt), spins);
    }

    /// <summary>Whether this is the password; null when the file computes it in a way not known here.</summary>
    public bool? Fits(string password)
    {
        if (Algorithm is null) return string.Equals(Old(password).ToString("X4"), Hash.TrimStart('0').PadLeft(4, '0'), StringComparison.OrdinalIgnoreCase);
        HashAlgorithmName? name = Algorithm.ToUpperInvariant() switch { "SHA-512" => HashAlgorithmName.SHA512, "SHA-384" => HashAlgorithmName.SHA384, "SHA-256" => HashAlgorithmName.SHA256, "SHA-1" => HashAlgorithmName.SHA1, "MD5" => HashAlgorithmName.MD5, _ => null };
        if (name is not { } known || Spins is < 0 or > 10_000_000) return null;
        try
        {
            return CryptographicOperations.FixedTimeEquals(Spin(known, Convert.FromBase64String(Salt ?? ""), password, Spins), Convert.FromBase64String(Hash));
        }
        catch (FormatException)
        {
            return null;
        }
    }

    private static byte[] Spin(HashAlgorithmName name, byte[] salt, string password, int spins)
    {
        using var h = IncrementalHash.CreateHash(name);
        h.AppendData(salt);
        h.AppendData(Encoding.Unicode.GetBytes(password));
        var value = h.GetHashAndReset();
        Span<byte> number = stackalloc byte[4];
        for (var i = 0; i < spins; i++)
        {
            BinaryPrimitives.WriteInt32LittleEndian(number, i);
            h.AppendData(value);
            h.AppendData(number);
            h.GetHashAndReset(value);
        }
        return value;
    }

    /// <summary>The 16 bits of old files.</summary>
    private static int Old(string password)
    {
        // letters outside of the old code page counted by their low byte there
        var hash = 0;
        for (var i = password.Length - 1; i >= 0; i--)
        {
            hash ^= (byte)password[i];
            hash = hash << 1 & 0x7FFF | hash >> 14;
        }
        return hash ^ password.Length ^ 0xCE4B;
    }
}
