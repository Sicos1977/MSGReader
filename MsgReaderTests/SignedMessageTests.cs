//
// SignedMessageTests.cs
//
// Author: Kees van Spelde <sicos2002@hotmail.com>
//
// Copyright (c) 2013-2026 Kees van Spelde. (www.magic-sessions.com)
//
// Permission is hereby granted, free of charge, to any person obtaining a copy
// of this software and associated documentation files (the "Software"), to deal
// in the Software without restriction, including without limitation the rights
// to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
// copies of the Software, and to permit persons to whom the Software is
// furnished to do so, subject to the following conditions:
//
// The above copyright notice and this permission notice shall be included in
// all copies or substantial portions of the Software.
//
// THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
// IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
// FITNESS FOR A PARTICULAR PURPOSE AND NON INFRINGEMENT. IN NO EVENT SHALL THE
// AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
// LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
// OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN
// THE SOFTWARE.
//

#if !NET462
using System;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Security.Cryptography.Pkcs;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using OpenMcdf;
using Storage = MsgReader.Outlook.Storage;

namespace MsgReaderTests;

[TestClass]
public class SignedMessageTests
{
    [TestMethod]
    [DataRow(false)]
    [DataRow(true)]
    public void SignedMessageCanSkipCertificateVerification(bool clearSigned)
    {
        var data = CreateMessage(clearSigned, false);

        using (var stream = new MemoryStream(data))
        using (var message = new Storage.Message(stream))
        {
            Assert.AreEqual(false, message.SignatureIsValid);
            AssertContent(message);
        }
        using (var stream = new MemoryStream(data))
        using (var message = new Storage.Message(stream, verifySignature: false, leaveStreamOpen: true))
        {
            Assert.IsNull(message.SignatureIsValid);
            AssertContent(message);
        }

        var path = Path.GetTempFileName();
        try
        {
            File.WriteAllBytes(path, data);
            using var message = new Storage.Message(path, verifySignature: false);
            Assert.IsNull(message.SignatureIsValid);
            AssertContent(message);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [TestMethod]
    public void EmbeddedSignedMessageInheritsVerificationSetting()
    {
        var data = CreateMessage(true, true);
        using (var verifiedStream = new MemoryStream(data))
        using (var verified = new Storage.Message(verifiedStream))
        {
            var verifiedEmbedded = (Storage.Message)verified.Attachments[0];
            Assert.AreEqual(false, verifiedEmbedded.SignatureIsValid);
            AssertContent(verifiedEmbedded);
        }

        using var stream = new MemoryStream(data);
        using var message = new Storage.Message(stream, verifySignature: false);
        Assert.AreEqual(1, message.Attachments.Count);
        var embedded = (Storage.Message)message.Attachments[0];
        Assert.IsNull(embedded.SignatureIsValid);
        AssertContent(embedded);
    }

    private static void AssertContent(Storage.Message message)
    {
        StringAssert.Contains(message.BodyText, "Signed body");
        Assert.AreEqual("Test signer", message.SignedBy);
        Assert.IsNotNull(message.SignedCertificate);
        var attachment = message.Attachments.OfType<Storage.Attachment>().Single(a => a.FileName == "test.txt");
        Assert.AreEqual("Attachment content", Encoding.UTF8.GetString(attachment.Data));
    }

    private static byte[] CreateMessage(bool clearSigned, bool embedded)
    {
        using var rsa = RSA.Create(2048);
        var request = new CertificateRequest("CN=Test signer", rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1);
        using var certificate = request.CreateSelfSigned(DateTimeOffset.UtcNow.AddDays(-1), DateTimeOffset.UtcNow.AddDays(1));
        const string content = "MIME-Version: 1.0\r\nContent-Type: multipart/mixed; boundary=\"inner\"\r\n\r\n" +
                               "--inner\r\nContent-Type: text/plain; charset=utf-8\r\n\r\nSigned body\r\n" +
                               "--inner\r\nContent-Type: application/octet-stream; name=\"test.txt\"\r\n" +
                               "Content-Disposition: attachment; filename=\"test.txt\"\r\n" +
                               "Content-Transfer-Encoding: base64\r\n\r\nQXR0YWNobWVudCBjb250ZW50\r\n--inner--\r\n";
        var cms = new SignedCms(new ContentInfo(Encoding.ASCII.GetBytes(content)));
        cms.ComputeSignature(new CmsSigner(certificate));
        var signedData = cms.Encode();
        if (clearSigned)
        {
            var mime = "MIME-Version: 1.0\r\nContent-Type: multipart/signed; boundary=\"outer\"; protocol=\"application/pkcs7-signature\"\r\n\r\n" +
                       "--outer\r\n" + content +
                       "--outer\r\nContent-Type: application/pkcs7-signature; name=\"smime.p7s\"\r\n" +
                       "Content-Disposition: attachment; filename=\"smime.p7s\"\r\nContent-Transfer-Encoding: base64\r\n\r\n" +
                       Convert.ToBase64String(signedData) + "\r\n--outer--\r\n";
            signedData = Encoding.ASCII.GetBytes(mime);
        }

        using var stream = new MemoryStream();
        using (var root = RootStorage.Create(stream, OpenMcdf.Version.V3, StorageModeFlags.LeaveOpen))
        {
            OpenMcdf.Storage target = root;
            if (embedded)
            {
                WriteString(root, "__substg1.0_001A001F", "IPM.Note");
                var attachment = root.CreateStorage("__attach_version1.0_#00000000");
                var properties = new byte[24];
                properties[8] = 3;
                properties[10] = 5;
                properties[11] = 0x37;
                properties[16] = 5;
                WriteBytes(attachment, "__properties_version1.0", properties);
                target = attachment.CreateStorage("__substg1.0_3701000D");
            }

            WriteString(target, "__substg1.0_001A001F", clearSigned ? "IPM.Note.SMIME.MultipartSigned" : "IPM.Note.SMIME");
            var signedAttachment = target.CreateStorage("__attach_version1.0_#00000000");
            WriteString(signedAttachment, "__substg1.0_3707001F", clearSigned ? "signed.eml" : "smime.p7m");
            WriteBytes(signedAttachment, "__substg1.0_37010102", signedData);
            root.Flush();
        }
        return stream.ToArray();
    }

    private static void WriteString(OpenMcdf.Storage storage, string name, string value)
    {
        WriteBytes(storage, name, Encoding.Unicode.GetBytes(value + "\0"));
    }

    private static void WriteBytes(OpenMcdf.Storage storage, string name, byte[] value)
    {
        using var stream = storage.CreateStream(name);
        stream.Write(value, 0, value.Length);
    }
}
#endif
