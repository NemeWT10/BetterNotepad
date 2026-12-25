using System.Buffers.Binary;
using System.Numerics;

namespace BetterNotepad.OpenDocument.Common;

/// <summary>
/// The cipher of protected files from OpenOffice up to 3.3. Its tables are the first 33344 binary places of pi: calculated here (a few
/// milliseconds, only for such a file) instead of listed.
/// </summary>
internal sealed class Blowfish
{
    private static readonly Lazy<uint[]> Pi = new(PlacesOfPi);

    private readonly uint[] _p = new uint[18];
    private readonly uint[] _s = new uint[1024];

    public Blowfish(byte[] key)
    {
        var pi = Pi.Value;
        pi.AsSpan(0, 18).CopyTo(_p);
        pi.AsSpan(18).CopyTo(_s);
        for (int i = 0, k = 0; i < 18; i++)
            for (var b = 0; b < 4; b++, k++) _p[i] ^= (uint)key[k % key.Length] << 24 - b * 8;
        uint left = 0, right = 0;
        for (var i = 0; i < 18; i += 2)
        {
            Encrypt(ref left, ref right);
            (_p[i], _p[i + 1]) = (left, right);
        }
        for (var i = 0; i < 1024; i += 2)
        {
            Encrypt(ref left, ref right);
            (_s[i], _s[i + 1]) = (left, right);
        }
    }

    public void Encrypt(ref uint left, ref uint right)
    {
        for (var i = 0; i < 16; i += 2)
        {
            left ^= _p[i];
            right ^= F(left);
            right ^= _p[i + 1];
            left ^= F(right);
        }
        left ^= _p[16];
        right ^= _p[17];
        (left, right) = (right, left);
    }

    private uint F(uint x) => (_s[x >> 24] + _s[256 + (x >> 16 & 0xFF)] ^ _s[512 + (x >> 8 & 0xFF)]) + _s[768 + (x & 0xFF)];

    /// <summary>Cipher feedback over whole blocks of eight bytes, the last one as long as it is.</summary>
    public byte[] DecryptFeedback(byte[] data, byte[] vector)
    {
        var to = new byte[data.Length];
        Span<byte> stream = stackalloc byte[8];
        uint left = BinaryPrimitives.ReadUInt32BigEndian(vector), right = BinaryPrimitives.ReadUInt32BigEndian(vector.AsSpan(4));
        for (var at = 0; at < data.Length; at += 8)
        {
            Encrypt(ref left, ref right);
            BinaryPrimitives.WriteUInt32BigEndian(stream, left);
            BinaryPrimitives.WriteUInt32BigEndian(stream[4..], right);
            var n = Math.Min(8, data.Length - at);
            for (var i = 0; i < n; i++) to[at + i] = (byte)(data[at + i] ^ stream[i]);
            if (n < 8) break;
            left = BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(at));
            right = BinaryPrimitives.ReadUInt32BigEndian(data.AsSpan(at + 4));
        }
        return to;
    }

    /// <summary>1042 words behind the point, by the formula of Machin.</summary>
    private static uint[] PlacesOfPi()
    {
        const int bits = 1042 * 32, spare = 64;
        var one = BigInteger.One << bits + spare;
        var pi = 4 * (4 * InverseTangent(5) - InverseTangent(239)) - 3 * one >> spare;
        var bytes = pi.ToByteArray(isUnsigned: true, isBigEndian: true);
        var all = new byte[bits / 8];
        bytes.CopyTo(all, all.Length - bytes.Length);
        var words = new uint[1042];
        for (var i = 0; i < words.Length; i++) words[i] = BinaryPrimitives.ReadUInt32BigEndian(all.AsSpan(i * 4));
        return words;

        BigInteger InverseTangent(int x)
        {
            BigInteger term = one / x, sum = term;
            for (var n = 3; !term.IsZero; n += 2)
            {
                term /= -x * x;
                sum += term / n;
            }
            return sum;
        }
    }
}
