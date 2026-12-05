using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.App;

namespace PhotoOrganizer.App.Tests;

[TestClass]
public sealed class LegacyStartupCleanupTests
{
    private static string BuildPlist(string executable, bool withBackgroundFlag) =>
        string.Join('\n',
            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>",
            "<plist version=\"1.0\">",
            "<dict>",
            "  <key>Label</key><string>com.peachgumi.photoorganizer</string>",
            "  <key>ProgramArguments</key>",
            "  <array>",
            $"    <string>{executable}</string>",
            withBackgroundFlag ? "    <string>--background</string>" : string.Empty,
            "  </array>",
            "  <key>RunAtLoad</key><true/>",
            "</dict>",
            "</plist>");

    [TestMethod]
    public void PlistTargetsThisApp_AppExecutableMatches()
    {
        Assert.IsTrue(LegacyStartupCleanup.PlistTargetsThisApp(
            BuildPlist("/Applications/PhotoOrganizer.app/Contents/MacOS/PhotoOrganizer", true)));
        Assert.IsTrue(LegacyStartupCleanup.PlistTargetsThisApp(
            BuildPlist("/Applications/PhotoOrganizer.app/Contents/MacOS/PhotoOrganizer", false)));
    }

    [TestMethod]
    public void PlistTargetsThisApp_ForeignExecutableDoesNotMatch()
    {
        Assert.IsFalse(LegacyStartupCleanup.PlistTargetsThisApp(
            BuildPlist("/usr/local/bin/some-other-tool", false)));
    }

    [TestMethod]
    public void PlistTargetsThisApp_MalformedXmlDoesNotMatch()
    {
        Assert.IsFalse(LegacyStartupCleanup.PlistTargetsThisApp("not xml at all <"));
        Assert.IsFalse(LegacyStartupCleanup.PlistTargetsThisApp(string.Empty));
    }

    [TestMethod]
    public void TryRemoveMacPlistIfOurs_RemovesMatchingPlistOnly()
    {
        var directory = Path.Combine(Path.GetTempPath(), "po-cleanup-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(directory);
        try
        {
            var matching = Path.Combine(directory, "matching.plist");
            File.WriteAllText(matching, BuildPlist(
                "/Applications/PhotoOrganizer.app/Contents/MacOS/PhotoOrganizer", true));

            Assert.IsTrue(LegacyStartupCleanup.TryRemoveMacPlistIfOurs(matching, bootout: false));
            Assert.IsFalse(File.Exists(matching));

            var foreign = Path.Combine(directory, "foreign.plist");
            File.WriteAllText(foreign, BuildPlist("/usr/local/bin/some-other-tool", false));

            Assert.IsFalse(LegacyStartupCleanup.TryRemoveMacPlistIfOurs(foreign, bootout: false));
            Assert.IsTrue(File.Exists(foreign), "A foreign agent plist must not be deleted.");

            var missing = Path.Combine(directory, "missing.plist");
            Assert.IsFalse(LegacyStartupCleanup.TryRemoveMacPlistIfOurs(missing, bootout: false));
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }
}
