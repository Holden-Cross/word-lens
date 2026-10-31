using System;
using System.Linq;
using System.Threading;
using WordLens.Core;

namespace WordLens.Tests {
    internal static partial class Program {
        private static void IndexMetadataTests() {
            string xml = Package(Drawing("1") + Drawing("2", "<a:srcRect l='25000'/>") +
                Drawing("3").Replace("wp:inline", "wp:anchor"));
            var batch = FlatOpcReader.ReadMetadataBatch(xml, 2);
            var package = new FlatOpcPackage(xml);
            Check(package.DrawingIds(true).SequenceEqual(new[] { "1", "2" }) &&
                package.DrawingIds(false).SequenceEqual(new[] { "3" }), "Parsed package preserves instance IDs");
            var metadata = package.Read(Guid.Empty, "2", "2", true, true);
            var snapshot = System.Threading.Tasks.Task.Run(() => package.Read(Guid.Empty, "2", "2", true)).GetAwaiter().GetResult();
            Check(metadata.GetBytes().Length == 0 && snapshot.GetBytes().SequenceEqual(new byte[] { 1, 2, 3 }) &&
                snapshot.Crop.Left == metadata.Crop.Left && metadata.Crop.Left == 25000,
                "Preflight and background read share package and preserve crop");
            var malformed = new FlatOpcPackage(Package(Drawing("1")).Replace(">AQID<", ">invalid base64<"));
            Check(malformed.Read(Guid.Empty, "1", "1", true, true).ContentType == "image/png",
                "Preflight defers binary decoding");
            bool invalidBinary = false;
            try {
                malformed.Read(Guid.Empty, "1", "1", true);
            }
            catch (FormatException) { invalidBinary = true; }
            Check(invalidBinary, "Malformed binary fails in full read");
            Check(batch.Length == 3 && batch.All(m => m.ErrorCode == null), "Batch validates mixed paragraph drawings");
            Check(batch[0].Inline && batch[0].Ordinal == 0 && batch[1].DrawingId == "2" && !batch[2].Inline,
                "Batch preserves inline ordinals and floating identity");
            foreach (var item in batch) {
                Check(FlatOpcReader.Read(xml, Guid.Empty, item.DrawingId, item.DrawingId, item.Inline, true).GetBytes().Length == 0,
                    "Batch agrees with individual metadata validation " + item.DrawingId);
            }

            Check(FlatOpcReader.Read(xml, Guid.Empty, "2", "2", true, true).Crop.Left == 25000,
                "Batch refactor preserves per-instance crop");
            var nonPicture = "<wp:inline><wp:docPr id='9'/></wp:inline>";
            batch = FlatOpcReader.ReadMetadataBatch(Package(nonPicture + Drawing("2")), 2);
            Check(batch[0].ErrorCode == "UnsupportedImage" && batch[1].Ordinal == 1 && batch[1].ErrorCode == null,
                "Non-picture inline drawing retains ordinal without excluding a valid picture");
            Check(FlatOpcReader.ReadMetadataBatch(xml, 3).Where(m => m.Inline).All(m => m.ErrorCode == "AmbiguousInstance"),
                "Inline count mismatch never guesses instances");
            batch = FlatOpcReader.ReadMetadataBatch(Package(Drawing("1") + Drawing("1") + Drawing("2")), 3);
            Check(batch.All(m => m.ErrorCode == "AmbiguousInstance"), "Duplicate inline IDs invalidate ordinal mapping");
            batch = FlatOpcReader.ReadMetadataBatch(Package(Drawing("1").Replace(" id='1'", "") + Drawing("2")), 2);
            Check(batch.All(m => m.ErrorCode == "AmbiguousInstance"), "Missing inline ID invalidates mapping");
            batch = FlatOpcReader.ReadMetadataBatch(Package((Drawing("1") + Drawing("1") + Drawing("2")).Replace("wp:inline", "wp:anchor")), 0);
            Check(batch[0].ErrorCode == "AmbiguousInstance" && batch[1].ErrorCode == "AmbiguousInstance" && batch[2].ErrorCode == null,
                "Duplicate floating IDs do not invalidate an unrelated anchor");
            foreach (var sample in new[] {
                new { Xml = Package(Drawing("1")).Replace("prst='rect'", "prst='ellipse'"), Error = "UnsupportedCrop" },
                new { Xml = Package(Drawing("1")).Replace("image/png", "image/svg+xml"), Error = "UnsupportedImage" },
                new { Xml = Package(Drawing("1"), "https://example.com/image.png", "TargetMode='External'"), Error = "MissingCachedImage" },
                new { Xml = Package(Drawing("1")).Replace("<pkg:binaryData>AQID</pkg:binaryData>", ""), Error = "MissingCachedImage" }
            }) {
                Check(FlatOpcReader.ReadMetadataBatch(sample.Xml, 1).Single().ErrorCode == sample.Error, "Batch reports " + sample.Error);
                Reject(() => FlatOpcReader.Read(sample.Xml, Guid.Empty, "1", "1", true, true), sample.Error);
            }
            Reject(() => FlatOpcReader.ReadMetadataBatch(null, 0), "InvalidPackage");
            using (var cancellation = new CancellationTokenSource()) {
                cancellation.Cancel();
                bool canceled = false;
                try {
                    FlatOpcReader.ReadMetadataBatch(xml, 2, cancellation.Token);
                }
                catch (OperationCanceledException) { canceled = true; }
                Check(canceled, "Canceled batch does not parse or publish metadata");
            }
            bool rejectedDtd = false;
            try {
                FlatOpcReader.ReadMetadataBatch("<!DOCTYPE root [<!ENTITY x 'text'>]><root/>", 0);
            }
            catch (System.Xml.XmlException) { rejectedDtd = true; }
            Check(rejectedDtd, "Batch parsing prohibits DTDs");
        }
    }
}