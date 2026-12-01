using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace PhotoOrganizer.Core.Tests;

[TestClass]
public sealed class HiddenMediaSafetyTests
{
    [TestMethod]
    public void DotPrefixedDirectorySupportedMedia_IsIncludedInCompleteScan()
    {
        using var temp = new TempDirectory();
        var hidden = Directory.CreateDirectory(Path.Combine(temp.Path, ".camera-hidden"));
        var hiddenPhoto = Path.Combine(hidden.FullName, "recoverable.jpg");
        File.WriteAllText(hiddenPhoto, "hidden-camera-bytes");
        var photo = Path.Combine(temp.Path, "visible.jpg");
        File.WriteAllText(photo, "camera-bytes");

        var result = new MediaScanner(new MediaClassifier()).Scan(temp.Path);

        Assert.IsTrue(result.IsComplete, string.Join(Environment.NewLine, result.Errors));
        CollectionAssert.AreEquivalent(new[] { hiddenPhoto, photo }, result.Files.ToArray());
    }

    [TestMethod]
    public void DotPrefixedSupportedFile_IsIncludedInCompleteScan()
    {
        using var temp = new TempDirectory();
        var hiddenPhoto = Path.Combine(temp.Path, ".hidden-photo.JPG");
        File.WriteAllText(hiddenPhoto, "hidden-camera-bytes");
        var photo = Path.Combine(temp.Path, "DSC_0001.JPG");
        File.WriteAllText(photo, "camera-bytes");

        var result = new MediaScanner(new MediaClassifier()).Scan(temp.Path);

        Assert.IsTrue(result.IsComplete, string.Join(Environment.NewLine, result.Errors));
        CollectionAssert.AreEquivalent(new[] { hiddenPhoto, photo }, result.Files.ToArray());
    }

    [TestMethod]
    public void AppleDoubleSidecar_IsExcludedFromCompleteScan()
    {
        using var temp = new TempDirectory();
        var sidecar = Path.Combine(temp.Path, "._DSC_0001.JPG");
        File.WriteAllText(sidecar, "apple-double");
        var photo = Path.Combine(temp.Path, "DSC_0001.JPG");
        File.WriteAllText(photo, "camera-bytes");

        var result = new MediaScanner(new MediaClassifier()).Scan(temp.Path);

        Assert.IsTrue(result.IsComplete, string.Join(Environment.NewLine, result.Errors));
        CollectionAssert.AreEqual(new[] { photo }, result.Files.ToArray());
    }

    [TestMethod]
    public void DotPrefixedDirectoryZeroByteSupportedMedia_BlocksCompleteScan()
    {
        using var temp = new TempDirectory();
        var hidden = Directory.CreateDirectory(Path.Combine(temp.Path, ".camera-hidden"));
        var photo = Path.Combine(hidden.FullName, "broken.nef");
        File.WriteAllBytes(photo, []);

        var result = new MediaScanner(new MediaClassifier()).Scan(temp.Path);

        Assert.IsFalse(result.IsComplete);
        CollectionAssert.Contains(result.Files.ToList(), photo);
        Assert.IsTrue(result.Errors.Any(error => error.Contains("zero bytes", StringComparison.OrdinalIgnoreCase)));
    }

    [TestMethod]
    public void HiddenUnsupportedSidecar_DoesNotBecomeImportScope()
    {
        using var temp = new TempDirectory();
        var hidden = Directory.CreateDirectory(Path.Combine(temp.Path, ".camera-hidden"));
        File.WriteAllText(Path.Combine(hidden.FullName, "metadata.xmp"), "sidecar");
        var photo = Path.Combine(temp.Path, "visible.jpg");
        File.WriteAllText(photo, "camera-bytes");

        var result = new MediaScanner(new MediaClassifier()).Scan(temp.Path);

        Assert.IsTrue(result.IsComplete, string.Join(Environment.NewLine, result.Errors));
        Assert.AreEqual(1, result.Files.Count);
        Assert.AreEqual(photo, result.Files.Single());
    }

    [TestMethod]
    [DataRow(".Trashes")]
    [DataRow(".Spotlight-V100")]
    [DataRow(".fseventsd")]
    [DataRow(".TemporaryItems")]
    [DataRow(".DocumentRevisions-V100")]
    public void UnreadableMacVolumeMetadataAtRoot_DoesNotBlockCompleteScan(string name)
    {
        if (OperatingSystem.IsWindows())
        {
            Assert.Inconclusive("POSIX permissions required.");
            return;
        }
        using var temp = new TempDirectory();
        var metadata = Directory.CreateDirectory(Path.Combine(temp.Path, name));
        File.WriteAllText(Path.Combine(metadata.FullName, "trashed.jpg"), "os-managed");
        var photo = Path.Combine(temp.Path, "DSC_0001.JPG");
        File.WriteAllText(photo, "camera-bytes");
        File.SetUnixFileMode(metadata.FullName, UnixFileMode.None);
        try
        {
            var result = new MediaScanner(new MediaClassifier()).Scan(temp.Path);

            Assert.IsTrue(result.IsComplete, string.Join(Environment.NewLine, result.Errors));
            CollectionAssert.AreEqual(new[] { photo }, result.Files.ToArray());
        }
        finally
        {
            File.SetUnixFileMode(metadata.FullName, UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute);
        }
    }

    [TestMethod]
    public void MacVolumeMetadataNameBelowRoot_IsStillScanned()
    {
        using var temp = new TempDirectory();
        var nested = Directory.CreateDirectory(Path.Combine(temp.Path, "DCIM", ".Trashes"));
        var photo = Path.Combine(nested.FullName, "DSC_0001.JPG");
        File.WriteAllText(photo, "camera-bytes");

        var result = new MediaScanner(new MediaClassifier()).Scan(temp.Path);

        Assert.IsTrue(result.IsComplete, string.Join(Environment.NewLine, result.Errors));
        CollectionAssert.AreEqual(new[] { photo }, result.Files.ToArray());
    }

    [TestMethod]
    public void UnreadableOrdinaryHiddenDirectory_StillBlocksCompleteScan()
    {
        if (OperatingSystem.IsWindows())
        {
            Assert.Inconclusive("POSIX permissions required.");
            return;
        }
        using var temp = new TempDirectory();
        var hidden = Directory.CreateDirectory(Path.Combine(temp.Path, ".camera-hidden"));
        File.SetUnixFileMode(hidden.FullName, UnixFileMode.None);
        try
        {
            var result = new MediaScanner(new MediaClassifier()).Scan(temp.Path);

            Assert.IsFalse(result.IsComplete);
        }
        finally
        {
            File.SetUnixFileMode(hidden.FullName, UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute);
        }
    }

    private sealed class TempDirectory : IDisposable
    {
        public TempDirectory()
        {
            Path = System.IO.Path.Combine(System.IO.Path.GetTempPath(), $"PhotoOrganizerHiddenMedia-{Guid.NewGuid():N}");
            Directory.CreateDirectory(Path);
        }

        public string Path { get; }

        public void Dispose()
        {
            try { Directory.Delete(Path, recursive: true); } catch { }
        }
    }
}
