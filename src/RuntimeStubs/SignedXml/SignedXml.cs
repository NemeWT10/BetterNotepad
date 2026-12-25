// Signatures in XML. In this program only Windows Presentation Foundation names them: for signed XPS documents, and none are opened or made here.
// Nothing comes there, so the classes are only names.
using System.Collections;
using System.Security.Cryptography.X509Certificates;
using System.Xml;

namespace System.Security.Cryptography.Xml;

internal static class Not
{
    public static Exception Here => new NotSupportedException("This System.Security.Cryptography.Xml is a stand-in without content (src/RuntimeStubs/SignedXml, why: src/RuntimeStubs/Directory.Build.props): signatures in XML are left out of the published BetterNotepad.");
}

public class Signature
{
    public string? Id { get => throw Not.Here; set => throw Not.Here; }
    public IList ObjectList { get => throw Not.Here; set => throw Not.Here; }
    public SignedInfo? SignedInfo { get => throw Not.Here; set => throw Not.Here; }
    public XmlElement GetXml() => throw Not.Here;
    public void LoadXml(XmlElement value) => throw Not.Here;
}

public class SignedInfo
{
    public ArrayList References => throw Not.Here;
    public string? CanonicalizationMethod { get => throw Not.Here; set => throw Not.Here; }
    public string? SignatureMethod { get => throw Not.Here; set => throw Not.Here; }
}

public class SignedXml
{
    protected Signature m_signature = null!;

    public SignedXml() => throw Not.Here;

    public byte[]? SignatureValue => throw Not.Here;
    public Signature Signature => throw Not.Here;
    public SignedInfo? SignedInfo => throw Not.Here;
    public AsymmetricAlgorithm? SigningKey { get => throw Not.Here; set => throw Not.Here; }
    public KeyInfo KeyInfo { get => throw Not.Here; set => throw Not.Here; }
    public void AddObject(DataObject dataObject) => throw Not.Here;
    public void AddReference(Reference reference) => throw Not.Here;
    public bool CheckSignature(AsymmetricAlgorithm key) => throw Not.Here;
    public bool CheckSignature(X509Certificate2 certificate, bool verifySignatureOnly) => throw Not.Here;
    public void ComputeSignature() => throw Not.Here;
    public virtual XmlElement? GetIdElement(XmlDocument? document, string idValue) => throw Not.Here;
    public XmlElement GetXml() => throw Not.Here;
    public void LoadXml(XmlElement value) => throw Not.Here;
}

public class Reference
{
    public Reference() => throw Not.Here;
    public Reference(string? uri) => throw Not.Here;

    public string DigestMethod { get => throw Not.Here; set => throw Not.Here; }
    public byte[]? DigestValue { get => throw Not.Here; set => throw Not.Here; }
    public string? Id { get => throw Not.Here; set => throw Not.Here; }
    public TransformChain TransformChain { get => throw Not.Here; set => throw Not.Here; }
    public string? Type { get => throw Not.Here; set => throw Not.Here; }
    public string? Uri { get => throw Not.Here; set => throw Not.Here; }
    public void AddTransform(Transform transform) => throw Not.Here;
}

public class DataObject
{
    public DataObject() => throw Not.Here;

    public XmlNodeList Data { get => throw Not.Here; set => throw Not.Here; }
    public string? Id { get => throw Not.Here; set => throw Not.Here; }
    public XmlElement GetXml() => throw Not.Here;
}

public class TransformChain
{
    public int Count => throw Not.Here;
    public Transform this[int index] => throw Not.Here;
    public IEnumerator GetEnumerator() => throw Not.Here;
}

public abstract class Transform
{
    public string? Algorithm { get => throw Not.Here; set => throw Not.Here; }
    public virtual void LoadInput(object obj) => throw Not.Here;
    public virtual object GetOutput() => throw Not.Here;
    public virtual object GetOutput(Type type) => throw Not.Here;
}

public class XmlDsigC14NTransform : Transform
{
    public XmlDsigC14NTransform() => throw Not.Here;
}

public class XmlDsigC14NWithCommentsTransform : XmlDsigC14NTransform;

public abstract class KeyInfoClause;

public class KeyInfo : IEnumerable
{
    public KeyInfo() => throw Not.Here;

    public int Count => throw Not.Here;
    public string? Id { get => throw Not.Here; set => throw Not.Here; }
    public void AddClause(KeyInfoClause clause) => throw Not.Here;
    public IEnumerator GetEnumerator() => throw Not.Here;
    public XmlElement GetXml() => throw Not.Here;
    public void LoadXml(XmlElement value) => throw Not.Here;
}

public class KeyInfoName : KeyInfoClause
{
    public KeyInfoName(string? keyName) => throw Not.Here;

    public string? Value { get => throw Not.Here; set => throw Not.Here; }
}

public class KeyInfoX509Data : KeyInfoClause
{
    public KeyInfoX509Data(X509Certificate cert) => throw Not.Here;

    public ArrayList? Certificates => throw Not.Here;
}

public class RSAKeyValue : KeyInfoClause
{
    public RSAKeyValue(RSA key) => throw Not.Here;

    public RSA Key { get => throw Not.Here; set => throw Not.Here; }
}

public class DSAKeyValue : KeyInfoClause
{
    public DSAKeyValue(DSA key) => throw Not.Here;

    public DSA Key { get => throw Not.Here; set => throw Not.Here; }
}
