using System.Text.Json;
using System.Text;

namespace PhotoOrganizer.App;

/// <summary>
/// Pure JSON Lines protocol conversion for the photoorganizer-camera-helper child process.
/// One UTF-8 line is one object. The helper answers every command with exactly one
/// catalog / downloaded / error response carrying the request id.
/// </summary>
public static class CameraHelperProtocol
{
    public sealed record DeviceAddedEvent(
        string DeviceId,
        string Name,
        string? Serial,
        string? PersistentId,
        string Transport,
        int? UsbVendorId,
        int? UsbProductId);

    public sealed record CatalogItemEntry(
        string ItemId,
        string Path,
        string Name,
        long Size,
        DateTimeOffset? Created,
        DateTimeOffset? Modified,
        string? StorageHint);

    public sealed record HelperMessage(
        string Type,
        long? RequestId,
        string? DeviceId,
        DeviceAddedEvent? Device,
        IReadOnlyList<CatalogItemEntry>? Items,
        string? ItemId,
        string? File,
        long? Size,
        string? Code,
        string? Message,
        string? Version)
    {
        /// <summary>
        /// True when the catalog response carried the "items" member as a JSON array.
        /// False means the response is incomplete and must not be treated as an empty catalog.
        /// </summary>
        public bool CatalogItemsWerePresent { get; init; }

        /// <summary>
        /// True when any item entry (or the items member itself) violated the required
        /// shape. A malformed catalog must surface as an error, never as an empty success.
        /// </summary>
        public bool CatalogMalformed { get; init; }
    }

    /// <summary>Parses one helper stdout line. Returns null for empty or malformed input.</summary>
    public static HelperMessage? ParseLine(string line)
    {
        if (string.IsNullOrWhiteSpace(line)) return null;

        try
        {
            using var document = JsonDocument.Parse(line);
            var root = document.RootElement;
            if (root.ValueKind != JsonValueKind.Object) return null;
            if (!root.TryGetProperty("type", out var typeElement) || typeElement.ValueKind != JsonValueKind.String)
            {
                return null;
            }

            var type = typeElement.GetString();
            if (string.IsNullOrEmpty(type)) return null;

            var requestId = TryGetInt64(root, "requestId");
            var deviceId = TryGetString(root, "deviceId");
            var itemId = TryGetString(root, "itemId");
            var file = TryGetString(root, "file");
            var size = TryGetInt64(root, "size");
            var code = TryGetString(root, "code");
            var message = TryGetString(root, "message");
            var version = TryGetString(root, "version");

            DeviceAddedEvent? device = null;
            if (type == "deviceAdded")
            {
                if (string.IsNullOrWhiteSpace(deviceId)) return null;
                var name = TryGetString(root, "name") ?? string.Empty;
                device = new DeviceAddedEvent(
                    deviceId,
                    name,
                    TryGetString(root, "serial"),
                    TryGetString(root, "persistentId"),
                    TryGetString(root, "transport") ?? "other",
                    TryGetInt(root, "usbVendorId"),
                    TryGetInt(root, "usbProductId"));
            }

            IReadOnlyList<CatalogItemEntry>? items = null;
            var catalogItemsPresent = false;
            var catalogMalformed = false;
            if (type == "catalog")
            {
                if (requestId is null) return null;
                if (root.TryGetProperty("items", out var itemsElement))
                {
                    if (itemsElement.ValueKind != JsonValueKind.Array)
                    {
                        catalogMalformed = true;
                    }
                    else
                    {
                        catalogItemsPresent = true;
                        var parsed = new List<CatalogItemEntry>();
                        foreach (var entry in itemsElement.EnumerateArray())
                        {
                            if (entry.ValueKind != JsonValueKind.Object)
                            {
                                catalogMalformed = true;
                                continue;
                            }
                            var entryItemId = TryGetString(entry, "itemId");
                            var entryPath = TryGetString(entry, "path");
                            var entrySize = TryGetInt64(entry, "size");
                            // itemId/path/size are load-bearing for import integrity (dedupe keys and
                            // verification). Silently dropping or zero-filling them fabricates an
                            // incomplete catalog that looks like a successful scan, so they are strict.
                            if (string.IsNullOrEmpty(entryItemId) || string.IsNullOrEmpty(entryPath) || entrySize is null)
                            {
                                catalogMalformed = true;
                                continue;
                            }
                            parsed.Add(new CatalogItemEntry(
                                entryItemId,
                                entryPath,
                                TryGetString(entry, "name") ?? string.Empty,
                                entrySize.Value,
                                TryGetTimestamp(entry, "created"),
                                TryGetTimestamp(entry, "modified"),
                                TryGetString(entry, "storageHint")));
                        }
                        items = parsed;
                    }
                }
            }

            if ((type == "downloaded" || type == "error") && requestId is null) return null;

            return new HelperMessage(
                type,
                requestId,
                deviceId,
                device,
                items,
                itemId,
                file,
                size,
                code,
                message,
                version)
            {
                CatalogItemsWerePresent = catalogItemsPresent,
                CatalogMalformed = catalogMalformed
            };
        }
        catch (JsonException)
        {
            return null;
        }
    }

    public static string BuildCatalogCommand(long requestId, string deviceId) =>
        JsonSerializer.Serialize(new { cmd = "catalog", requestId, deviceId });

    public static string BuildDownloadCommand(
        long requestId,
        string deviceId,
        string itemId,
        string directory,
        string fileName) =>
        JsonSerializer.Serialize(new { cmd = "download", requestId, deviceId, itemId, directory, fileName });

    private static string? TryGetString(JsonElement element, string property)
    {
        if (!element.TryGetProperty(property, out var value) || value.ValueKind != JsonValueKind.String) return null;
        return value.GetString();
    }

    private static long? TryGetInt64(JsonElement element, string property)
    {
        if (!element.TryGetProperty(property, out var value) || value.ValueKind != JsonValueKind.Number) return null;
        return value.TryGetInt64(out var number) ? number : null;
    }

    private static int? TryGetInt(JsonElement element, string property)
    {
        if (!element.TryGetProperty(property, out var value) || value.ValueKind != JsonValueKind.Number) return null;
        return value.TryGetInt32(out var number) ? number : null;
    }

    private static DateTimeOffset? TryGetTimestamp(JsonElement element, string property)
    {
        var text = TryGetString(element, property);
        if (text is null) return null;
        return DateTimeOffset.TryParse(text, out var timestamp) ? timestamp : null;
    }
}
