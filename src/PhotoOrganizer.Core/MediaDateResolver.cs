using System.Globalization;
using MetadataExtractor;
using MetadataExtractor.Formats.Exif;

namespace PhotoOrganizer.Core;

public sealed record MediaDateResolutionResult(
    string EarliestDateKey,
    IReadOnlyList<string> DateKeys);

public sealed class MediaDateResolver
{
    public DateTime ResolveDate(string path)
    {
        var exif = TryReadExifDate(path);
        if (exif is not null) return exif.Value;

        try
        {
            return File.GetLastWriteTime(path);
        }
        catch
        {
            return DateTime.Now;
        }
    }

    public string ResolveDateKey(IEnumerable<string> files)
    {
        var dates = files.Select(ResolveDate).OrderBy(date => date).ToArray();
        return (dates.Length == 0 ? DateTime.Now : dates[0]).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
    }

    public IReadOnlyList<string> ResolveDateKeys(IEnumerable<string> files)
    {
        return files
            .Select(path => ResolveDate(path).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture))
            .Distinct(StringComparer.Ordinal)
            .OrderBy(key => key, StringComparer.Ordinal)
            .ToArray();
    }

    public MediaDateResolutionResult ResolveDateSummary(IEnumerable<string> files)
    {
        ArgumentNullException.ThrowIfNull(files);

        DateTime? earliest = null;
        var dateKeys = new HashSet<string>(StringComparer.Ordinal);

        foreach (var path in files)
        {
            var date = ResolveDate(path);
            if (earliest is null || date < earliest.Value)
            {
                earliest = date;
            }

            dateKeys.Add(date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
        }

        var earliestDateKey = (earliest ?? DateTime.Now).ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        return new MediaDateResolutionResult(
            earliestDateKey,
            dateKeys.OrderBy(key => key, StringComparer.Ordinal).ToArray());
    }

    private static DateTime? TryReadExifDate(string path)
    {
        try
        {
            var directories = ImageMetadataReader.ReadMetadata(path);
            var exif = directories.OfType<ExifSubIfdDirectory>().FirstOrDefault();
            if (exif is null) return null;

            if (exif.TryGetDateTime(ExifDirectoryBase.TagDateTimeOriginal, out var original)) return original;
            if (exif.TryGetDateTime(ExifDirectoryBase.TagDateTimeDigitized, out var digitized)) return digitized;
        }
        catch
        {
            // Unsupported RAW/video metadata falls back to the filesystem timestamp.
        }

        return null;
    }
}
