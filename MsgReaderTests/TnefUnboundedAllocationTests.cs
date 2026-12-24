using System.IO;
using System.Text;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using MsgReader.Tnef;
using MsgReader.Tnef.Enums;

namespace MsgReaderTests
{
    /// <summary>
    ///     Regression tests for the unbounded TNEF allocation hardening: a crafted
    ///     winmail.dat must not be able to declare a huge attribute value length and
    ///     force an oversized up-front allocation (CWE-789 / CWE-400, unauthenticated DoS).
    /// </summary>
    [TestClass]
    public class TnefUnboundedAllocationTests
    {
        // Build a minimal TNEF stream: signature + legacy key + one Message-level
        // "Body" (Text) attribute whose declared raw value length is attacker chosen.
        private static byte[] BuildTnef(int declaredLength, byte[] payload)
        {
            using var ms = new MemoryStream();
            using var w = new BinaryWriter(ms);
            w.Write(0x223E9F78);                 // TNEF signature (Int32 LE)
            w.Write((short)0);                   // legacy key (Int16), ignored
            w.Write((byte)1);                    // AttributeLevel.Message
            w.Write(0x0002800C);                 // AttributeTag.Body (AttributeType.Text | 0x800C)
            w.Write(declaredLength);             // AttributeRawValueLength (attacker-controlled)
            if (payload != null)
                w.Write(payload);
            return ms.ToArray();
        }

        [TestMethod]
        public void OversizedTnefAttributeLength_IsRejectedBeforeAllocation()
        {
            // A ~13-byte winmail.dat that declares a 300 MiB Body value while carrying
            // only two real bytes. Without the fix the parser accepts this length and a
            // later value read allocates new byte[300 MiB]; with the fix the oversized
            // length is rejected before any allocation.
            const int oversized = 300 * 1024 * 1024;
            var data = BuildTnef(oversized, new byte[] { 0x41, 0x42 });

            using var reader = new TnefReader(new MemoryStream(data));
            var read = reader.ReadNextAttribute();

            Assert.IsFalse(read,
                "A TNEF attribute whose declared length far exceeds the stream must be rejected before allocating.");
            Assert.IsTrue((reader.ComplianceStatus & ComplianceStatus.InvalidAttributeLength) != 0,
                "The oversized attribute length should be flagged as InvalidAttributeLength.");
        }

        [TestMethod]
        public void NormalSizedTnefAttributeValue_IsStillReadable()
        {
            // The fix must not break legitimate, reasonably sized attribute values.
            var payload = Encoding.ASCII.GetBytes("hello");
            var data = BuildTnef(payload.Length, payload);

            using var reader = new TnefReader(new MemoryStream(data));
            Assert.IsTrue(reader.ReadNextAttribute(), "A normal-sized attribute must still be read.");

            var value = reader.TnefPropertyReader.ReadValueAsBytes();
            CollectionAssert.AreEqual(payload, value);
        }
    }
}
