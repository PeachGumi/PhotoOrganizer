using System.Text.RegularExpressions;
using Microsoft.VisualStudio.TestTools.UnitTesting;

namespace PhotoOrganizer.Core.Tests;

[TestClass]
public sealed class CameraReadOnlyContractTests
{
    [TestMethod]
    public void HelperUsesOnlyReadOnlyCameraRequestsAndExplicitlyDisablesDeletion()
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory is not null && !File.Exists(Path.Combine(directory.FullName, "PhotoOrganizer.slnx")))
        {
            directory = directory.Parent;
        }

        Assert.IsNotNull(directory, "Could not locate the repository root.");
        var source = File.ReadAllText(Path.Combine(directory.FullName,
            "src", "PhotoOrganizer.CameraHelper.macOS", "main.swift"));
        // The Swift helper is small enough to gate newly introduced request calls for review.
        var calls = Regex.Matches(source, @"\.\s*(request[A-Z]\w*|cancelDownload)\s*\(")
            .Select(match => match.Groups[1].Value).Distinct().ToArray();
        var allowed = new[] { "requestOpenSession", "requestCloseSession", "requestDownloadFile", "cancelDownload" };
        CollectionAssert.Contains(calls, "requestDownloadFile");
        foreach (var call in calls)
        {
            CollectionAssert.Contains(allowed, call, $"Review this new ImageCaptureCore request: {call}");
        }

        foreach (var option in new[] { "deleteAfterSuccessfulDownload", "overwrite" })
        {
            var assignments = Regex.Matches(source, $@"\bICDownloadOption\.{option}\s*:\s*([^,\r\n]+)");
            Assert.AreEqual(1, assignments.Count, $"Expected exactly one explicit {option} assignment.");
            Assert.AreEqual("false", assignments[0].Groups[1].Value.Trim(), $"{option} must be disabled.");
        }
    }
}
