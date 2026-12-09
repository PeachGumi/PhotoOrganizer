using System.Globalization;
using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.Core;

namespace PhotoOrganizer.Core.Tests;

[TestClass]
public sealed class MediaDateResolverTests
{
    [TestMethod]
    public void ResolveDateSummary_EnumeratesFilesOnceAndReturnsEarliestDistinctKeys()
    {
        using var temp = new TempDirectory();
        var first = AddFile(temp.Path, "first.jpg", new DateTime(2026, 1, 3, 10, 0, 0));
        var second = AddFile(temp.Path, "second.jpg", new DateTime(2026, 1, 2, 10, 0, 0));
        var sameDay = AddFile(temp.Path, "same-day.jpg", new DateTime(2026, 1, 3, 18, 0, 0));
        var paths = new[] { first, second, sameDay };
        var enumerationCount = 0;
        IEnumerable<string> Files()
        {
            enumerationCount++;
            foreach (var path in paths) yield return path;
        }

        var result = new MediaDateResolver().ResolveDateSummary(Files());

        Assert.AreEqual(1, enumerationCount);
        Assert.AreEqual("2026-01-02", result.EarliestDateKey);
        CollectionAssert.AreEqual(
            new[] { "2026-01-02", "2026-01-03" },
            result.DateKeys.ToArray());
    }

    [TestMethod]
    public void ResolveDateSummary_EmptyInputHasNoDistinctKeys()
    {
        var dateBefore = DateTime.Now.ToString("yyyy-MM-dd");
        var result = new MediaDateResolver().ResolveDateSummary(Array.Empty<string>());
        var dateAfter = DateTime.Now.ToString("yyyy-MM-dd");

        Assert.IsTrue(
            result.EarliestDateKey == dateBefore || result.EarliestDateKey == dateAfter,
            $"Unexpected fallback date: {result.EarliestDateKey}");
        Assert.AreEqual(0, result.DateKeys.Count);
    }

    [TestMethod]
    public void DateKeys_UseGregorianCalendarUnderThaiCulture()
    {
        using var temp = new TempDirectory();
        var path = AddFile(temp.Path, "photo.jpg", new DateTime(2026, 5, 6, 10, 0, 0));
        var previousCulture = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("th-TH");
            var resolver = new MediaDateResolver();
            var summary = resolver.ResolveDateSummary([path]);

            Assert.AreEqual("2026-05-06", resolver.ResolveDateKey([path]));
            CollectionAssert.AreEqual(new[] { "2026-05-06" }, resolver.ResolveDateKeys([path]).ToArray());
            Assert.AreEqual("2026-05-06", summary.EarliestDateKey);
            CollectionAssert.AreEqual(new[] { "2026-05-06" }, summary.DateKeys.ToArray());
        }
        finally
        {
            CultureInfo.CurrentCulture = previousCulture;
        }
    }

    // EXIF priority: DateTimeOriginal -> DateTimeDigitized -> file last-write time.
    // The JPEG fixtures are generated in-memory so no binary test assets are needed.

    [TestMethod]
    public void ResolveDate_ExifOriginalWinsOverDigitizedAndFileTimestamp()
    {
        using var temp = new TempDirectory();
        var path = AddExifJpeg(
            temp.Path,
            "both.jpg",
            original: new DateTime(2026, 7, 15, 10, 30, 0),
            digitized: new DateTime(2026, 7, 16, 11, 0, 0),
            fileTimestamp: new DateTime(2026, 1, 1, 0, 0, 0));

        var resolved = new MediaDateResolver().ResolveDate(path);

        Assert.AreEqual(new DateTime(2026, 7, 15, 10, 30, 0), resolved);
    }

    [TestMethod]
    public void ResolveDate_ExifDigitizedUsedWhenOriginalMissing()
    {
        using var temp = new TempDirectory();
        var path = AddExifJpeg(
            temp.Path,
            "digitized-only.jpg",
            original: null,
            digitized: new DateTime(2026, 7, 16, 11, 0, 0),
            fileTimestamp: new DateTime(2026, 1, 1, 0, 0, 0));

        var resolved = new MediaDateResolver().ResolveDate(path);

        Assert.AreEqual(new DateTime(2026, 7, 16, 11, 0, 0), resolved);
    }

    [TestMethod]
    public void ResolveDate_FileTimestampUsedWhenExifHasNoDates()
    {
        using var temp = new TempDirectory();
        // A parseable JPEG whose EXIF segment exists but carries no date tags.
        var path = AddExifJpeg(
            temp.Path,
            "no-exif-dates.jpg",
            original: null,
            digitized: null,
            fileTimestamp: new DateTime(2026, 2, 3, 4, 5, 6));

        var resolved = new MediaDateResolver().ResolveDate(path);

        Assert.AreEqual(new DateTime(2026, 2, 3, 4, 5, 6), resolved);
    }

    [TestMethod]
    public void ResolveDateSummary_ExifDateWinsOverFileTimestampForEventKeys()
    {
        using var temp = new TempDirectory();
        // The file timestamp is on a different day than the EXIF original. If the
        // EXIF path is silently skipped (tag mix-up, parse failure, fallback), the
        // summary keys land on the wrong day and this test catches it.
        var path = AddExifJpeg(
            temp.Path,
            "exif-day.jpg",
            original: new DateTime(2026, 7, 15, 23, 59, 0),
            digitized: null,
            fileTimestamp: new DateTime(2026, 1, 2, 10, 0, 0));

        var result = new MediaDateResolver().ResolveDateSummary(new[] { path });

        Assert.AreEqual("2026-07-15", result.EarliestDateKey);
        CollectionAssert.AreEqual(new[] { "2026-07-15" }, result.DateKeys.ToArray());
    }

    private static string AddFile(string root, string name, DateTime timestamp)
    {
        var path = Path.Combine(root, name);
        File.WriteAllText(path, "not-an-image");
        File.SetLastWriteTime(path, timestamp);
        return path;
    }

    private static string AddExifJpeg(
        string root,
        string name,
        DateTime? original,
        DateTime? digitized,
        DateTime fileTimestamp)
    {
        var path = Path.Combine(root, name);
        File.WriteAllBytes(path, BuildExifJpeg(original, digitized));
        File.SetLastWriteTime(path, fileTimestamp);
        return path;
    }

    /// <summary>
    /// Builds the smallest JPEG MetadataExtractor still parses: SOI, an APP1 EXIF
    /// segment (little-endian TIFF with an Exif SubIFD holding ASCII date tags),
    /// a minimal SOF0 frame header, and EOI. Tag 0x9003 is DateTimeOriginal and
    /// 0x9004 is DateTimeDigitized; EXIF ASCII dates carry no timezone, so the
    /// reader returns a naive DateTime.
    /// </summary>
    private static byte[] BuildExifJpeg(DateTime? original, DateTime? digitized)
    {
        static string FormatExifDate(DateTime value) => value.ToString("yyyy:MM:dd HH:mm:ss");

        var dateTags = new List<(ushort Tag, string Value)>();
        if (original is not null) dateTags.Add((0x9003, FormatExifDate(original.Value)));
        if (digitized is not null) dateTags.Add((0x9004, FormatExifDate(digitized.Value)));

        // TIFF layout: header(8) + ifd0(2 + 12*count + 4) + subifd + pooled strings.
        var hasSubIfd = dateTags.Count > 0;
        var ifd0EntryCount = hasSubIfd ? 1 : 0;
        var subIfdStart = 8 + 2 + 12 * ifd0EntryCount + 4;
        var stringsStart = subIfdStart + (hasSubIfd ? 2 + 12 * dateTags.Count + 4 : 0);

        using var tiff = new MemoryStream();
        using var writer = new BinaryWriter(tiff);
        writer.Write((byte)'I');
        writer.Write((byte)'I');
        writer.Write((ushort)42);
        writer.Write((uint)8);

        writer.Write((ushort)ifd0EntryCount);
        if (hasSubIfd)
        {
            writer.Write((ushort)0x8769); // Exif SubIFD pointer
            writer.Write((ushort)4);      // LONG
            writer.Write((uint)1);
            writer.Write((uint)subIfdStart);
        }
        writer.Write((uint)0); // next IFD

        var pooledStrings = new MemoryStream();
        if (hasSubIfd)
        {
            writer.Write((ushort)dateTags.Count);
            foreach (var (tag, value) in dateTags)
            {
                var bytes = System.Text.Encoding.ASCII.GetBytes(value + "\0");
                writer.Write(tag);
                writer.Write((ushort)2); // ASCII
                writer.Write((uint)bytes.Length);
                writer.Write((uint)(stringsStart + pooledStrings.Position));
                pooledStrings.Write(bytes, 0, bytes.Length);
            }
            writer.Write((uint)0); // next IFD
        }
        writer.Write(pooledStrings.ToArray());

        var app1Payload = new MemoryStream();
        app1Payload.Write(System.Text.Encoding.ASCII.GetBytes("Exif\0\0"));
        app1Payload.Write(tiff.ToArray());

        using var jpeg = new MemoryStream();
        void WriteSegment(byte marker, byte[] payload)
        {
            jpeg.WriteByte(0xFF);
            jpeg.WriteByte(marker);
            var length = (ushort)(payload.Length + 2);
            jpeg.WriteByte((byte)(length >> 8));
            jpeg.WriteByte((byte)(length & 0xFF));
            jpeg.Write(payload, 0, payload.Length);
        }

        jpeg.WriteByte(0xFF);
        jpeg.WriteByte(0xD8); // SOI
        WriteSegment(0xE1, app1Payload.ToArray());
        WriteSegment(0xC0, new byte[] { 8, 0, 1, 0, 1, 1, 1, 0x11, 0 }); // SOF0: 1x1, one component
        jpeg.WriteByte(0xFF);
        jpeg.WriteByte(0xD9); // EOI
        return jpeg.ToArray();
    }

    private sealed class TempDirectory : IDisposable
    {
        public TempDirectory()
        {
            Path = System.IO.Path.Combine(
                System.IO.Path.GetTempPath(),
                $"PhotoOrganizerDateResolverTests-{Guid.NewGuid():N}");
            Directory.CreateDirectory(Path);
        }

        public string Path { get; }

        public void Dispose()
        {
            try { Directory.Delete(Path, recursive: true); } catch { }
        }
    }
}
