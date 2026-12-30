using System.IO;
using System.Linq;
using System.Text;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using MsgReader.Mime;

namespace MsgReaderTests
{
    [TestClass]
    public class QuotedPrintableTests
    {
        [TestMethod]
        [DataRow("First line\nSecond line", "First line\nSecond line", DisplayName = "Line break")]
        [DataRow("First\n\nSecond", "First\n\nSecond", DisplayName = "Empty line")]
        [DataRow("one long li=\nne", "one long line", DisplayName = "Soft line break")]
        [DataRow("total 10=\n00 euro", "total 1000 euro", DisplayName = "Soft line break before two hex digits")]
        [DataRow("caf=C3=\n=A9 =3D 1", "caf\u00e9 = 1", DisplayName = "Soft line break inside a character")]
        [DataRow("=\n=\nend=\n", "end", DisplayName = "Soft line breaks at the start and end")]
        [DataRow("a=b =zz=", "a=b =zz=", DisplayName = "Equal signs that encode nothing")]
        public void Body_Is_Decoded_With_Both_Line_Endings(string body, string expected)
        {
            Assert.AreEqual(expected, LoadTextBody(body), "LF");
            Assert.AreEqual(expected.Replace("\n", "\r\n"), LoadTextBody(body.Replace("\n", "\r\n")), "CRLF");
        }

        [TestMethod]
        public void Soft_Line_Break_At_The_End_Of_The_Message_Is_Removed()
        {
            var message = Load("Content-Type: text/plain\nContent-Transfer-Encoding: quoted-printable\n\nab=\ncd=\n");
            Assert.AreEqual("abcd", message.TextBody.GetBodyAsText());
        }

        [TestMethod]
        public void Single_Carriage_Return_Is_Still_Removed()
        {
            Assert.AreEqual("ab\r\nc", LoadTextBody("a\rb\r\r\nc"));
        }

        [TestMethod]
        public void Single_Line_Feed_In_A_CrLf_Message_Is_Kept()
        {
            Assert.AreEqual("a\r\nb\nc", LoadTextBody("a\r\nb\nc"));
        }

        [TestMethod]
        public void Attachment_With_Lf_Line_Endings_Is_Decoded()
        {
            var message = Load("MIME-Version: 1.0\nContent-Type: multipart/mixed; boundary=\"XX\"\n\n" +
                               "--XX\nContent-Type: text/plain\n\nBody\n" +
                               "--XX\nContent-Type: text/csv; name=\"a.csv\"\n" +
                               "Content-Disposition: attachment; filename=\"a.csv\"\n" +
                               "Content-Transfer-Encoding: quoted-printable\n\nid;name\n1;long na=\nme\n--XX--\n");

            Assert.AreEqual("id;name\n1;long name", message.Attachments.Single().GetBodyAsText());
        }

        private static string LoadTextBody(string body)
        {
            var eol = body.Contains("\r\n") ? "\r\n" : "\n";
            var headers = "MIME-Version: 1.0\nContent-Type: multipart/mixed; boundary=\"XX\"\n\n" +
                          "--XX\nContent-Type: text/plain; charset=utf-8\n" +
                          "Content-Transfer-Encoding: quoted-printable\n\n";

            return Load(headers.Replace("\n", eol) + body + $"{eol}--XX--{eol}").TextBody.GetBodyAsText();
        }

        private static Message Load(string eml)
        {
            return Message.Load(new MemoryStream(Encoding.ASCII.GetBytes(eml)));
        }
    }
}
