using System.Diagnostics;
using System.Runtime.Versioning;
using System.Xml.Linq;
using Microsoft.Win32;

namespace PhotoOrganizer.App;

/// <summary>
/// One-way removal of startup registrations created by older releases, which offered
/// login auto-start through a Windows registry Run value or a macOS LaunchAgent.
/// The feature no longer exists; this cleanup only deletes entries that this app
/// itself created so existing users do not keep a stale resident launch.
/// </summary>
internal static class LegacyStartupCleanup
{
    private const string WindowsRunKey = @"Software\Microsoft\Windows\CurrentVersion\Run";
    private const string WindowsValueName = "PhotoOrganizer";
    private const string MacLabel = "com.peachgumi.photoorganizer";

    public static void RemoveLegacyStartupEntries()
    {
        try
        {
            if (OperatingSystem.IsWindows()) RemoveWindowsRunValue();
            if (OperatingSystem.IsMacOS()) RemoveMacLaunchAgent();
        }
        catch (Exception exception)
        {
            // Cleanup must never prevent the application from starting.
            Trace.WriteLine($"Photo Organizer legacy startup cleanup failed: {exception}");
        }
    }

    [SupportedOSPlatform("windows")]
    private static void RemoveWindowsRunValue()
    {
        using var key = Registry.CurrentUser.OpenSubKey(WindowsRunKey, writable: true);
        if (key?.GetValue(WindowsValueName) is not string value
            || !value.Contains("PhotoOrganizer", StringComparison.OrdinalIgnoreCase)) return;
        key.DeleteValue(WindowsValueName, throwOnMissingValue: false);
        Trace.WriteLine("Photo Organizer removed the legacy Windows login startup entry.");
    }

    [SupportedOSPlatform("macos")]
    private static void RemoveMacLaunchAgent()
    {
        var plistPath = GetMacPlistPath();
        if (TryRemoveMacPlistIfOurs(plistPath))
        {
            Trace.WriteLine("Photo Organizer removed the legacy macOS LaunchAgent.");
        }
    }

    private static string GetMacPlistPath() => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
        "Library",
        "LaunchAgents",
        MacLabel + ".plist");

    /// <summary>
    /// Deletes the plist only when its ProgramArguments clearly launch this application.
    /// A plist the user recreated for unrelated reasons, or one pointing elsewhere, is left alone.
    /// </summary>
    internal static bool TryRemoveMacPlistIfOurs(string plistPath)
    {
        if (!File.Exists(plistPath)) return false;
        string contents;
        try
        {
            contents = File.ReadAllText(plistPath);
        }
        catch
        {
            return false;
        }

        if (!PlistTargetsThisApp(contents)) return false;

        // Delete the file only. Do not bootout: when this process was itself started by
        // the legacy agent, bootout would terminate the app that is running the cleanup.
        // Without the file the agent never launches again at the next login.
        File.Delete(plistPath);
        return true;
    }

    internal static bool PlistTargetsThisApp(string plistContents)
    {
        XElement root;
        try
        {
            root = XElement.Parse(plistContents);
        }
        catch
        {
            return false;
        }

        var dict = root.Element("dict");
        if (dict is null) return false;

        var nodes = dict.Elements().ToList();
        for (var index = 0; index < nodes.Count - 1; index++)
        {
            if (nodes[index].Name != "key"
                || !string.Equals(nodes[index].Value.Trim(), "ProgramArguments", StringComparison.Ordinal)
                || nodes[index + 1].Name != "array")
            {
                continue;
            }

            foreach (var entry in nodes[index + 1].Elements("string"))
            {
                var argument = entry.Value;
                // Older releases only ever registered this app's own executable path
                // (optionally followed by --background). Match on the product name so
                // relocations of the same app are still cleaned up, without touching
                // foreign agents that merely share the label file name.
                if (argument.Contains("PhotoOrganizer", StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }
        }

        return false;
    }
}
