using System.IO;
using System.Linq;
using System.Text;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using MsgReader.Mime;

namespace MsgReaderTests
{
    [TestClass]
    public class AttachmentFileNameTests
    {
        [TestMethod]
        [DataRow("filename*=UTF-8''my_report%20%C3%A9.pdf", "my_report é.pdf", DisplayName = "Underscore")]
        [DataRow("filename*=iso-8859-1'fr'%E9t%E9_1.pdf", "été_1.pdf", DisplayName = "Other charset")]
        [DataRow("filename*=UTF-8''l'avis.pdf", "l'avis.pdf", DisplayName = "Quote in the name")]
        [DataRow("filename*=UTF-8''100%.pdf", "100%.pdf", DisplayName = "Percent sign that encodes nothing")]
        [DataRow("filename*0*=UTF-8''caf%C3;\r\n filename*1*=%A9_1.pdf", "café_1.pdf", DisplayName = "Character split over two parts")]
        [DataRow("filename*0*=UTF-8''caf%C3%A9;\r\n filename*1=\"_50%25.pdf\"", "café_50%25.pdf", DisplayName = "Second part not encoded")]
        [DataRow("filename*0=\"my_long%20\";\r\n filename*1=\"name.pdf\"", "my_long%20name.pdf", DisplayName = "No part encoded")]
        public void Rfc2231_FileName_Is_Decoded(string parameter, string expected)
        {
            var eml = "From: a@example.com\r\n" +
                      "MIME-Version: 1.0\r\n" +
                      "Content-Type: multipart/mixed; boundary=\"XX\"\r\n\r\n" +
                      "--XX\r\nContent-Type: text/plain\r\n\r\nBody\r\n" +
                      "--XX\r\nContent-Type: application/pdf\r\n" +
                      $"Content-Disposition: attachment;\r\n {parameter}\r\n" +
                      "Content-Transfer-Encoding: base64\r\n\r\nAAEC\r\n--XX--\r\n";

            var message = Message.Load(new MemoryStream(Encoding.ASCII.GetBytes(eml)));

            Assert.AreEqual(expected, message.Attachments.Single().FileName);
        }
    }
}
