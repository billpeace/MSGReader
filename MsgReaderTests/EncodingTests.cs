using Microsoft.VisualStudio.TestTools.UnitTesting;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using MsgReader.Mime.Decode;
#pragma warning disable MSTEST0037

namespace MsgReaderTests
{
    [TestClass]
    public class EncodingTests
    {
        [TestMethod]
        public void Subject_Special_Chars()
        {
            using Stream fileStream = File.OpenRead(Path.Combine("SampleFiles", "EmailWithSpecialCharsInSubject.msg"));
            using var msg = new MsgReader.Outlook.Storage.Message(fileStream);
            Assert.IsTrue(msg.Subject == "Un sujet bien défini Àéroport mañana être ouïe électricité così próxima à Ô");
        }

        [TestMethod]
        public void Subject_Special_Chars_2()
        {
            using Stream fileStream = File.OpenRead(Path.Combine("SampleFiles", "EmailWithSpecialCharsInSubject_2.msg"));
            using var msg = new MsgReader.Outlook.Storage.Message(fileStream);
            Assert.IsTrue(msg.Subject == "Un sujet très bien défini");
        }

        [TestMethod]
        public void From_ISO_8859_1()
        {
            using Stream fileStream = File.OpenRead(Path.Combine("SampleFiles", "EmailWithISO_8859_1_From.eml"));
            var msg = new MsgReader.Mime.Message(fileStream);
            Assert.IsTrue(msg.Headers.From.Address == "some@example.com");
            Assert.IsTrue(msg.Headers.From.DisplayName == "Some ßtring");
        }

        [TestMethod]
        public void Encoded_And_Unencoded()
        {
            var decoded = EncodedWord.Decode("=?iso-8859-1?Q?Some_=DFtring?= <some@example.com>");
            Assert.IsTrue(decoded == "Some ßtring <some@example.com>");
        }

        [TestMethod]
        public void Encoded_And_Unencoded_2()
        {
            var decoded = EncodedWord.Decode("=?iso-8859-1?Q?Some_=DFtring?= <some@example.com> =?iso-8859-1?Q?Some_=DFtring?=");
            Assert.IsTrue(decoded == "Some ßtring <some@example.com> Some ßtring");
        }

        [TestMethod]
        public void Multiline_Subject_With_Leading_Space()
        {
            using Stream fileStream = File.OpenRead(Path.Combine("SampleFiles", "EmailWithMultilineSubject.eml"));
            var msg = new MsgReader.Mime.Message(fileStream);
            // RFC 2822 section 2.2.3: When unfolding headers, leading whitespace should be preserved as a single space
            Assert.AreEqual("One Two Three Four Five Six Seven Eight Nine Ten Eleven Twelve Thirteen Fourteen Fifteen", msg.Headers.Subject);
            // Verify the space between "Twelve" and "Thirteen" is present
            Assert.IsTrue(msg.Headers.Subject.Contains("Twelve Thirteen"));
        }

        [TestMethod]
        public void Subject_GB2312_MultiBlock_Base64()
        {
            // Verifies that multi-block Base64-encoded subjects (e.g. GB2312) are decoded correctly.
            // Each block must be Base64-decoded independently before the results are concatenated.
            var encoded =
                "=?GB2312?B?SVMgUEFUUklDSUEgKERXSCkgqaZSZXBvcnR5IGZlYnJ1qKJyIDIwMjYsIA==?=" +
                "=?GB2312?B?T2Jkb2JpZTogMDEuMDEuMjAyNi0yOC4wMi4yMDI2LCBIaXN0qK5yaWEgaw==?=" +
                "=?GB2312?B?IDAzLjAzLjIwMjY=?=";
            var decoded = EncodedWord.Decode(encoded);
            Assert.AreEqual("IS PATRICIA (DWH) \u2502Reporty febru\u00e1r 2026, Obdobie: 01.01.2026-28.02.2026, Hist\u00f3ria k 03.03.2026", decoded);
        }

        [TestMethod]
        public void Attachment_Inherits_Parent_Codepage()
        {
            // Test that attachments inherit the parent message's codepage for proper decoding
            // of PT_STRING8 properties like attachment filenames with special characters
            using Stream fileStream = File.OpenRead(Path.Combine("SampleFiles", "EmailWith2Attachments.msg"));
            using var msg = new MsgReader.Outlook.Storage.Message(fileStream);
            
            // Verify that the message has attachments
            Assert.IsTrue(msg.Attachments.Count > 0, "Message should have attachments");
            
            // Verify that attachments can access their filenames without encoding errors
            foreach (var attachment in msg.Attachments)
            {
                if (attachment is not MsgReader.Outlook.Storage.Attachment att) continue;
                // Filename should not contain replacement characters (�)
                Assert.IsFalse(att.FileName.Contains('\ufffd'), 
                    $"Attachment filename '{att.FileName}' should not contain Unicode replacement character");
                Assert.IsFalse(string.IsNullOrEmpty(att.FileName), 
                    "Attachment filename should not be empty");
            }
        }

        [TestMethod]
        public void Attachment_FileName_String8_TaggedUtf8_FallsBackToAnsiCodePage()
        {
            // This message declares PR_INTERNET_CPID = 65001 (UTF-8) but the PT_STRING8 attachment long
            // file name actually contains GBK (code page 936) bytes - a real-world inconsistency produced
            // by some mail clients. Strict UTF-8 decoding yields U+FFFD replacement characters; MsgReader
            // should fall back to the current culture's ANSI code page (mirroring Outlook) and read the
            // original name. The culture is forced to zh-CN so the test is deterministic regardless of the
            // host/CI machine's regional settings.
            var originalCulture = Thread.CurrentThread.CurrentCulture;
            try
            {
                Thread.CurrentThread.CurrentCulture = CultureInfo.GetCultureInfo("zh-CN");

                using Stream fileStream = File.OpenRead(Path.Combine("SampleFiles", "EmailWithGbkAttachmentNameTaggedUtf8.msg"));
                using var msg = new MsgReader.Outlook.Storage.Message(fileStream);

                var attachments = msg.Attachments.OfType<MsgReader.Outlook.Storage.Attachment>().ToList();

                // No attachment name should contain the Unicode replacement character.
                var garbled = attachments.FirstOrDefault(a => a.FileName.Contains('�'));
                Assert.IsNull(garbled, $"Attachment filename '{garbled?.FileName}' should not contain the Unicode replacement character");

                // The attachment whose PT_STRING8 long file name holds GBK bytes must be read correctly.
                const string expected = "测试样本中文附件名称占位用例数据内容补齐字段.docx";
                Assert.IsTrue(attachments.Any(a => a.FileName == expected),
                    $"Expected the GBK-named attachment to be decoded as '{expected}'");
            }
            finally
            {
                Thread.CurrentThread.CurrentCulture = originalCulture;
            }
        }

        [TestMethod]
        public void Contains_Ansi_Body_Stream_Returns_True_When_Present()
        {
            var entries = new[]
            {
                "__substg1.0_001A001F",
                "__substg1.0_1000001E"
            };

            Assert.IsTrue(MsgReader.Outlook.Storage.ContainsAnsiBodyStream(entries));
        }

        [TestMethod]
        public void Contains_Ansi_Body_Stream_Is_Case_Insensitive()
        {
            var entries = new[]
            {
                "__substg1.0_001A001F",
                "__SUBSTG1.0_1000001e"
            };

            Assert.IsTrue(MsgReader.Outlook.Storage.ContainsAnsiBodyStream(entries));
        }

        [TestMethod]
        public void Contains_Ansi_Body_Stream_Returns_False_When_Absent()
        {
            var entries = new[]
            {
                "__substg1.0_001A001F",
                "__substg1.0_1000001F"
            };

            Assert.IsFalse(MsgReader.Outlook.Storage.ContainsAnsiBodyStream(entries));
        }
    }
}