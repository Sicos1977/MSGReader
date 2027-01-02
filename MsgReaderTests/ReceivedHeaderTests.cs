using System;
using System.IO;
using System.Linq;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using MsgReader.Mime;
using MsgReader.Mime.Header;

namespace MsgReaderTests
{
    [TestClass]
    public class ReceivedHeaderTests
    {
        private const string Headers =
            "Received: from relay.example.com by mx.example.com with ESMTPS;\r\n" +
            " Tue, 30 Jan 2024 05:36:22 +0000\r\n" +
            "Received: from client.example.com by relay.example.com with ESMTP;\r\n" +
            " Tue, 30 Jan 2024 05:36:20 +0000\r\n" +
            "To: a@example.com\r\n" +
            "To: b@example.com\r\n" +
            "Received: by client.example.com with SMTP; Mon, 29 Jan 2024 21:36:18 -0800\r\n";

        [TestMethod]
        public void Received_Headers_Are_Kept_Separate()
        {
            var received = HeaderExtractor.GetHeaders(Headers).Received;

            Assert.HasCount(3, received);
            Assert.AreEqual(new DateTimeOffset(2024, 1, 30, 5, 36, 22, TimeSpan.Zero), received[0].Date);
            Assert.AreEqual(new DateTimeOffset(2024, 1, 30, 5, 36, 20, TimeSpan.Zero), received[1].Date);
            Assert.AreEqual(new DateTimeOffset(2024, 1, 30, 5, 36, 18, TimeSpan.Zero), received[2].Date);
            Assert.AreEqual("relay.example.com", received[0].Names["from"]);
            Assert.AreEqual("client.example.com", received[1].Names["from"]);
            Assert.AreEqual("client.example.com", received[2].Names["by"]);
        }

        [TestMethod]
        public void Repeated_To_Headers_Are_Still_Joined()
        {
            var to = HeaderExtractor.GetHeaders(Headers).To;

            CollectionAssert.AreEqual(new[] { "a@example.com", "b@example.com" }, to.Select(m => m.Address).ToArray());
        }

        [TestMethod]
        public void Received_Headers_Of_Eml_File()
        {
            var message = Message.Load(new FileInfo(Path.Combine("SampleFiles", "UTF-8_Test.eml")));

            Assert.HasCount(5, message.Headers.Received);
        }
    }
}
