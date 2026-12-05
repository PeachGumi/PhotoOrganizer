using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace PhotoOrganizer.App.Tests;

[TestClass]
public sealed class MainWindowMarkupTests
{
    private static string ReadMainWindowAxaml()
    {
        var root = FindRepositoryRoot();
        return File.ReadAllText(Path.Combine(root, "src", "PhotoOrganizer.App", "MainWindow.axaml"));
    }

    [TestMethod]
    public void CancelButton_IsNotKeyboardCancel()
    {
        // Escape must not abort a long-running import: the cancel button fires only
        // from an explicit click, so IsCancel must stay off the markup.
        var axaml = ReadMainWindowAxaml();

        var cancelIndex = axaml.IndexOf("取り込みをキャンセル", StringComparison.Ordinal);
        Assert.IsTrue(cancelIndex >= 0, "The cancel button must keep its automation name.");
        var buttonStart = axaml.LastIndexOf("<Button", cancelIndex, StringComparison.Ordinal);
        Assert.IsTrue(buttonStart >= 0);
        var buttonMarkup = axaml.Substring(buttonStart, cancelIndex - buttonStart);
        Assert.IsFalse(buttonMarkup.Contains("IsCancel", StringComparison.Ordinal),
            "IsCancel makes a bare Escape key cancel the import mid-flight.");
    }

    [TestMethod]
    public void Markup_HasNoTrayOrResidentWording()
    {
        var axaml = ReadMainWindowAxaml();

        foreach (var word in new[] { "トレイ", "常駐", "tray" })
        {
            Assert.IsFalse(axaml.Contains(word, StringComparison.OrdinalIgnoreCase),
                $"The foreground-only app must not mention '{word}' in its main window.");
        }
    }

    [TestMethod]
    public void Assets_DoNotShipUnusedAppIcon()
    {
        var root = FindRepositoryRoot();
        Assert.IsFalse(File.Exists(Path.Combine(root, "src", "PhotoOrganizer.App", "Assets", "app-icon.ico")),
            "app-icon.ico is unreferenced (only photo-organizer-icon.* is used) and must not ship.");
    }

    private static string FindRepositoryRoot()
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory is not null)
        {
            if (File.Exists(Path.Combine(directory.FullName, "PhotoOrganizer.slnx")))
            {
                return directory.FullName;
            }

            directory = directory.Parent;
        }

        Assert.Fail("Repository root with PhotoOrganizer.slnx was not found.");
        return string.Empty;
    }
}
