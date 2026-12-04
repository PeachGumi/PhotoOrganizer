using Microsoft.VisualStudio.TestTools.UnitTesting;
using PhotoOrganizer.App;

namespace PhotoOrganizer.App.Tests;

[TestClass]
public sealed class CameraHelperProtocolTests
{
    [TestMethod]
    public void ParseLine_Ready_ReturnsVersion()
    {
        var message = CameraHelperProtocol.ParseLine("{\"type\":\"ready\",\"version\":\"1\"}");
        Assert.IsNotNull(message);
        Assert.AreEqual("ready", message.Type);
        Assert.AreEqual("1", message.Version);
    }

    [TestMethod]
    public void ParseLine_DeviceAdded_CapturesAllFields()
    {
        var message = CameraHelperProtocol.ParseLine(
            "{\"type\":\"deviceAdded\",\"deviceId\":\"dev-1\",\"name\":\"RICOH GR IV\",\"serial\":\"SN42\",\"persistentId\":\"pid-9\",\"transport\":\"usb\",\"usbVendorId\":1234,\"usbProductId\":5678}");
        Assert.IsNotNull(message?.Device);
        Assert.AreEqual("dev-1", message.Device.DeviceId);
        Assert.AreEqual("RICOH GR IV", message.Device.Name);
        Assert.AreEqual("SN42", message.Device.Serial);
        Assert.AreEqual("pid-9", message.Device.PersistentId);
        Assert.AreEqual("usb", message.Device.Transport);
        Assert.AreEqual(1234, message.Device.UsbVendorId);
        Assert.AreEqual(5678, message.Device.UsbProductId);
    }

    [TestMethod]
    public void ParseLine_DeviceAdded_NullSerialAndPersistentId()
    {
        var message = CameraHelperProtocol.ParseLine(
            "{\"type\":\"deviceAdded\",\"deviceId\":\"dev-1\",\"name\":\"Cam\",\"serial\":null,\"persistentId\":null,\"transport\":\"massStorage\"}");
        Assert.IsNotNull(message?.Device);
        Assert.IsNull(message.Device.Serial);
        Assert.IsNull(message.Device.PersistentId);
        Assert.AreEqual("massStorage", message.Device.Transport);
    }

    [TestMethod]
    public void ParseLine_Catalog_ParsesItems()
    {
        var message = CameraHelperProtocol.ParseLine(
            "{\"type\":\"catalog\",\"requestId\":1,\"deviceId\":\"dev-1\",\"items\":[{\"itemId\":\"it-1\",\"path\":\"DCIM/100RICOH/R0000001.JPG\",\"name\":\"R0000001.JPG\",\"size\":123,\"created\":\"2026-12-05T10:00:00Z\",\"modified\":\"2026-12-05T10:01:00Z\",\"storageHint\":null}]}");
        Assert.IsNotNull(message?.Items);
        Assert.AreEqual(1L, message.RequestId);
        Assert.AreEqual(1, message.Items.Count);
        var item = message.Items[0];
        Assert.AreEqual("it-1", item.ItemId);
        Assert.AreEqual("DCIM/100RICOH/R0000001.JPG", item.Path);
        Assert.AreEqual(123, item.Size);
        Assert.IsNotNull(item.Created);
        Assert.AreEqual(new DateTimeOffset(2026, 12, 5, 10, 0, 0, TimeSpan.Zero), item.Created.Value);
    }

    [TestMethod]
    public void ParseLine_Downloaded_CapturesFileAndSize()
    {
        var message = CameraHelperProtocol.ParseLine(
            "{\"type\":\"downloaded\",\"requestId\":2,\"itemId\":\"it-1\",\"file\":\"/abs/path/.camera-partial-xxxx\",\"size\":123}");
        Assert.IsNotNull(message);
        Assert.AreEqual("downloaded", message.Type);
        Assert.AreEqual(2L, message.RequestId);
        Assert.AreEqual("/abs/path/.camera-partial-xxxx", message.File);
        Assert.AreEqual(123L, message.Size);
    }

    [TestMethod]
    public void ParseLine_Error_CapturesCodeAndMessage()
    {
        var message = CameraHelperProtocol.ParseLine(
            "{\"type\":\"error\",\"requestId\":2,\"code\":\"deviceGone\",\"message\":\"gone\"}");
        Assert.IsNotNull(message);
        Assert.AreEqual("error", message.Type);
        Assert.AreEqual("deviceGone", message.Code);
        Assert.AreEqual("gone", message.Message);
    }

    [TestMethod]
    public void ParseLine_DeviceRemoved_Parses()
    {
        var message = CameraHelperProtocol.ParseLine("{\"type\":\"deviceRemoved\",\"deviceId\":\"dev-1\"}");
        Assert.IsNotNull(message);
        Assert.AreEqual("deviceRemoved", message.Type);
        Assert.AreEqual("dev-1", message.DeviceId);
    }

    [TestMethod]
    public void ParseLine_Log_Parses()
    {
        var message = CameraHelperProtocol.ParseLine("{\"type\":\"log\",\"message\":\"hello\"}");
        Assert.IsNotNull(message);
        Assert.AreEqual("log", message.Type);
        Assert.AreEqual("hello", message.Message);
    }

    [TestMethod]
    [DataRow("")]
    [DataRow("   ")]
    [DataRow("not json")]
    [DataRow("[1,2,3]")]
    [DataRow("{\"noType\":1}")]
    [DataRow("{\"type\":123}")]
    [DataRow("{\"type\":\"deviceAdded\"}")]
    [DataRow("{\"type\":\"catalog\"}")]
    [DataRow("{\"type\":\"downloaded\",\"file\":\"x\",\"size\":1}")]
    [DataRow("{\"type\":\"error\",\"code\":\"x\"}")]
    [DataRow("{\"type\":\"ready\"")]
    public void ParseLine_MalformedInput_ReturnsNull(string line)
    {
        Assert.IsNull(CameraHelperProtocol.ParseLine(line));
    }


    [TestMethod]
    public void ParseLine_CatalogWithoutItems_IsPresentFlagFalseAndNotMalformed()
    {
        // A catalog response that omits "items" entirely is incomplete: the client must
        // be able to distinguish it from an honest empty catalog ("items": []).
        var message = CameraHelperProtocol.ParseLine(
            "{\"type\":\"catalog\",\"requestId\":1,\"deviceId\":\"dev-1\"}");
        Assert.IsNotNull(message);
        Assert.IsNull(message.Items);
        Assert.IsFalse(message.CatalogItemsWerePresent);
        Assert.IsFalse(message.CatalogMalformed);
    }

    [TestMethod]
    public void ParseLine_CatalogEmptyItems_IsPresentFlagTrueAndNotMalformed()
    {
        // An empty item list is a valid catalog (no new media), not an error.
        var message = CameraHelperProtocol.ParseLine(
            "{\"type\":\"catalog\",\"requestId\":1,\"deviceId\":\"dev-1\",\"items\":[]}");
        Assert.IsNotNull(message?.Items);
        Assert.AreEqual(0, message.Items.Count);
        Assert.IsTrue(message.CatalogItemsWerePresent);
        Assert.IsFalse(message.CatalogMalformed);
    }

    [TestMethod]
    public void ParseLine_CatalogItemsNotArray_IsMalformed()
    {
        var message = CameraHelperProtocol.ParseLine(
            "{\"type\":\"catalog\",\"requestId\":1,\"deviceId\":\"dev-1\",\"items\":{\"itemId\":\"it-1\"}}");
        Assert.IsNotNull(message);
        Assert.IsTrue(message.CatalogMalformed, "A non-array items value must be flagged malformed, not silently emptied.");
    }

    [TestMethod]
    public void ParseLine_CatalogItemMissingItemId_IsMalformed()
    {
        var message = CameraHelperProtocol.ParseLine(
            "{\"type\":\"catalog\",\"requestId\":1,\"items\":[{\"path\":\"DCIM/100/A.JPG\",\"name\":\"A.JPG\",\"size\":3}]}");
        Assert.IsNotNull(message);
        Assert.IsTrue(message.CatalogMalformed, "An entry without itemId was silently dropped before; it must fail the whole catalog.");
    }

    [TestMethod]
    public void ParseLine_CatalogItemMissingSize_IsMalformed()
    {
        var message = CameraHelperProtocol.ParseLine(
            "{\"type\":\"catalog\",\"requestId\":1,\"items\":[{\"itemId\":\"it-1\",\"path\":\"DCIM/100/A.JPG\",\"name\":\"A.JPG\"}]}");
        Assert.IsNotNull(message);
        Assert.IsTrue(message.CatalogMalformed, "An entry without a numeric size was silently coerced to 0 before.");
    }

    [TestMethod]
    public void ParseLine_CatalogItemMissingPath_IsMalformed()
    {
        var message = CameraHelperProtocol.ParseLine(
            "{\"type\":\"catalog\",\"requestId\":1,\"items\":[{\"itemId\":\"it-1\",\"name\":\"A.JPG\",\"size\":3}]}");
        Assert.IsNotNull(message);
        Assert.IsTrue(message.CatalogMalformed);
    }

    [TestMethod]
    public void ParseLine_CatalogNonObjectEntry_IsMalformed()
    {
        var message = CameraHelperProtocol.ParseLine(
            "{\"type\":\"catalog\",\"requestId\":1,\"items\":[\"not-an-object\"]}");
        Assert.IsNotNull(message);
        Assert.IsTrue(message.CatalogMalformed);
    }

    [TestMethod]
    public void ParseLine_DeviceAddedWithoutDeviceId_ReturnsNull() =>
        Assert.IsNull(CameraHelperProtocol.ParseLine(
            "{\"type\":\"deviceAdded\",\"name\":\"Cam\",\"transport\":\"usb\"}"));

    [TestMethod]
    public void BuildCatalogCommand_RoundTrips()
    {
        var line = CameraHelperProtocol.BuildCatalogCommand(7, "dev-9");
        using var document = System.Text.Json.JsonDocument.Parse(line);
        Assert.AreEqual("catalog", document.RootElement.GetProperty("cmd").GetString());
        Assert.AreEqual(7, document.RootElement.GetProperty("requestId").GetInt64());
        Assert.AreEqual("dev-9", document.RootElement.GetProperty("deviceId").GetString());
        Assert.IsFalse(line.Contains('\n'), "Commands must stay on a single line.");
    }

    [TestMethod]
    public void BuildDownloadCommand_RoundTrips()
    {
        var line = CameraHelperProtocol.BuildDownloadCommand(8, "dev-1", "it-1", "/tmp/dir", ".camera-partial-abc");
        using var document = System.Text.Json.JsonDocument.Parse(line);
        var root = document.RootElement;
        Assert.AreEqual("download", root.GetProperty("cmd").GetString());
        Assert.AreEqual(8, root.GetProperty("requestId").GetInt64());
        Assert.AreEqual("it-1", root.GetProperty("itemId").GetString());
        Assert.AreEqual("/tmp/dir", root.GetProperty("directory").GetString());
        Assert.AreEqual(".camera-partial-abc", root.GetProperty("fileName").GetString());
    }

    [TestMethod]
    public void BuildCommands_EscapeSpecialCharacters()
    {
        var line = CameraHelperProtocol.BuildDownloadCommand(1, "dev\"ice", "it\nem", "/tmp/dir", "name");
        using var document = System.Text.Json.JsonDocument.Parse(line);
        Assert.AreEqual("dev\"ice", document.RootElement.GetProperty("deviceId").GetString());
        Assert.AreEqual("it\nem", document.RootElement.GetProperty("itemId").GetString());
    }
}
