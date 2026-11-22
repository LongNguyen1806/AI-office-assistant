using System.Drawing;
using System.Drawing.Imaging;
using System.IO.Compression;
using System.IO.Pipes;
using System.Net.Http.Headers;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.Json.Nodes;
using Moq;
using OfficeAiChat.Adapters.Media;
using OfficeAiChat.Core.Abstractions;
using OfficeAiChat.Core.Acp;
using OfficeAiChat.Core.Chat;
using OfficeAiChat.Core.Mcp;
using OfficeAiChat.Core.Prompts;
using OfficeAiChat.Core.Sessions;
using Xunit;

namespace OfficeAiChat.Core.Tests;

public sealed class MultimodalTests : IDisposable
{
    private readonly string _tempDir = Path.Combine(Path.GetTempPath(), "OfficeAiChatMm_" + Guid.NewGuid().ToString("N"));

    public MultimodalTests()
    {
        Directory.CreateDirectory(_tempDir);
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
        {
            Directory.Delete(_tempDir, recursive: true);
        }
    }

    private static byte[] CreatePngBytes(int width, int height, bool noisy = false)
    {
        using var bmp = new Bitmap(width, height, PixelFormat.Format24bppRgb);
        using (var g = Graphics.FromImage(bmp))
        {
            g.Clear(Color.White);
            using var pen = new Pen(Color.DarkBlue, 3);
            g.DrawRectangle(pen, 4, 4, Math.Max(1, width - 8), Math.Max(1, height - 8));
        }

        if (noisy)
        {
            var rng = new Random(42);
            for (var y = 0; y < height; y += 2)
            {
                for (var x = 0; x < width; x += 2)
                {
                    bmp.SetPixel(x, y, Color.FromArgb(rng.Next(256), rng.Next(256), rng.Next(256)));
                }
            }
        }

        using var ms = new MemoryStream();
        bmp.Save(ms, ImageFormat.Png);
        return ms.ToArray();
    }

    [Fact]
    public async Task McpHttpServer_SerializesImageContentBlocksInToolsCall()
    {
        var pngBase64 = Convert.ToBase64String(CreatePngBytes(32, 24));
        await using var server = new McpHttpServer("office",
        [
            new McpTool(
                "img_tool",
                "Returns text and image",
                new JsonObject { ["type"] = "object" },
                (_, _) => Task.FromResult(new McpToolResult(
                    "Thông tin ảnh",
                    IsError: false,
                    Images: [new McpImageContent(pngBase64, "image/png")])))
        ]);
        server.Start();

        using var http = new HttpClient();
        using var req = new HttpRequestMessage(HttpMethod.Post, server.Url)
        {
            Content = new StringContent(
                """{"jsonrpc":"2.0","id":1,"method":"tools/call","params":{"name":"img_tool","arguments":{}}}""",
                Encoding.UTF8,
                "application/json")
        };
        req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", server.Token);

        using var resp = await http.SendAsync(req);
        var json = JsonNode.Parse(await resp.Content.ReadAsStringAsync())!;
        var content = json["result"]!["content"]!.AsArray();

        Assert.Equal(2, content.Count);
        Assert.Equal("text", content[0]!["type"]!.GetValue<string>());
        Assert.Equal("Thông tin ảnh", content[0]!["text"]!.GetValue<string>());
        Assert.Equal("image", content[1]!["type"]!.GetValue<string>());
        Assert.Equal("image/png", content[1]!["mimeType"]!.GetValue<string>());
        Assert.Equal(pngBase64, content[1]!["data"]!.GetValue<string>());
    }

    [Fact]
    public async Task OfficeMcpTools_InspectVisual_HandlesListValidInvalidCapAndOutOfTurn()
    {
        var pngBase64 = Convert.ToBase64String(CreatePngBytes(40, 30));
        var adapter = new Mock<IOfficeAdapter>();
        adapter.Setup(x => x.ListVisualsAsync()).ReturnsAsync(
        [
            new VisualItemDescriptor("inline:1", "Picture", "Biểu đồ doanh thu", "Trang 2", 400, 300, "Sơ đồ")
        ]);
        adapter.Setup(x => x.ExtractVisualImageAsync("inline:1", It.IsAny<CancellationToken>()))
            .ReturnsAsync(new OfficeImagePayload("inline:1", "image/png", pngBase64, "Biểu đồ doanh thu", 40, 30, "WordOpenXML"));
        adapter.Setup(x => x.ExtractVisualImageAsync("missing:9", It.IsAny<CancellationToken>()))
            .ReturnsAsync((OfficeImagePayload?)null);

        var tools = new OfficeMcpTools(adapter.Object);
        var inspect = tools.Tools.Single(t => t.Name == "office_inspect_visual");

        var outOfTurn = await inspect.Handler(new JsonObject { ["visual_id"] = "list" }, default);
        Assert.True(outOfTurn.IsError);

        var workspace = Path.Combine(_tempDir, "ws");
        var mediaDir = Path.Combine(workspace, ".media", "turn1");
        tools.BeginTurn(null, mediaDir);

        var listRes = await inspect.Handler(new JsonObject { ["visual_id"] = "list" }, default);
        Assert.False(listRes.IsError);
        Assert.StartsWith("<du_lieu_tai_lieu nguon=\"danh_muc_hinh_anh\">", listRes.Text);
        Assert.Contains("inline:1", listRes.Text);
        Assert.Contains("Biểu đồ doanh thu", listRes.Text);

        var validRes = await inspect.Handler(new JsonObject { ["visual_id"] = "inline:1" }, default);
        Assert.False(validRes.IsError);
        Assert.NotNull(validRes.Images);
        Assert.Single(validRes.Images!);
        Assert.Equal("image/png", validRes.Images![0].MimeType);
        Assert.Contains(".media/turn1/inspect_1_inline_1.png", validRes.Text);
        Assert.True(File.Exists(Path.Combine(mediaDir, "inspect_1_inline_1.png")));

        var invalidRes = await inspect.Handler(new JsonObject { ["visual_id"] = "missing:9" }, default);
        Assert.True(invalidRes.IsError);

        // Total extraction attempts before cap: validRes (1) + invalidRes (2), so 6 more reach cap 8.
        for (var i = 0; i < 6; i++)
        {
            var r = await inspect.Handler(new JsonObject { ["visual_id"] = "inline:1" }, default);
            Assert.False(r.IsError);
        }

        var capped = await inspect.Handler(new JsonObject { ["visual_id"] = "inline:1" }, default);
        Assert.True(capped.IsError);
        Assert.Contains("tối đa", capped.Text);
        _ = tools.EndTurn();
    }

    private sealed class CapabilityFakeAgent : IDisposable
    {
        private readonly bool _supportsImages;
        private readonly AnonymousPipeServerStream _c2aWrite = new(PipeDirection.Out);
        private readonly AnonymousPipeClientStream _c2aRead;
        private readonly AnonymousPipeServerStream _a2cWrite = new(PipeDirection.Out);
        private readonly AnonymousPipeClientStream _a2cRead;
        private readonly StreamWriter _out;

        public JsonArray? LastPromptBlocks { get; private set; }

        public CapabilityFakeAgent(bool supportsImages)
        {
            _supportsImages = supportsImages;
            _c2aRead = new AnonymousPipeClientStream(PipeDirection.In, _c2aWrite.ClientSafePipeHandle);
            _a2cRead = new AnonymousPipeClientStream(PipeDirection.In, _a2cWrite.ClientSafePipeHandle);
            _out = new StreamWriter(_a2cWrite, new UTF8Encoding(false)) { AutoFlush = true };
            _ = Task.Run(LoopAsync);
        }

        public (Stream, Stream, IDisposable) Transport() => (_c2aWrite, _a2cRead, this);

        private void Send(JsonObject o)
        {
            lock (_out)
            {
                _out.WriteLine(o.ToJsonString());
            }
        }

        private async Task LoopAsync()
        {
            using var reader = new StreamReader(_c2aRead, new UTF8Encoding(false));
            string? line;
            while ((line = await reader.ReadLineAsync()) is not null)
            {
                var msg = JsonNode.Parse(line)!.AsObject();
                var method = msg["method"]?.GetValue<string>();
                if (method is null) continue;
                var id = msg["id"]!.DeepClone();
                var p = msg["params"];
                switch (method)
                {
                    case "initialize":
                        Send(new JsonObject
                        {
                            ["jsonrpc"] = "2.0",
                            ["id"] = id,
                            ["result"] = new JsonObject
                            {
                                ["protocolVersion"] = 1,
                                ["agentCapabilities"] = new JsonObject
                                {
                                    ["promptCapabilities"] = new JsonObject { ["image"] = _supportsImages }
                                }
                            }
                        });
                        break;
                    case "session/new":
                        Send(new JsonObject
                        {
                            ["jsonrpc"] = "2.0",
                            ["id"] = id,
                            ["result"] = new JsonObject { ["sessionId"] = "sess-mm" }
                        });
                        break;
                    case "session/set_mode":
                    case "session/set_model":
                        Send(new JsonObject { ["jsonrpc"] = "2.0", ["id"] = id, ["result"] = new JsonObject() });
                        break;
                    case "session/prompt":
                        LastPromptBlocks = p?["prompt"]?.AsArray().DeepClone().AsArray();
                        var sid = p!["sessionId"]!.GetValue<string>();
                        Send(new JsonObject
                        {
                            ["jsonrpc"] = "2.0",
                            ["method"] = "session/update",
                            ["params"] = new JsonObject
                            {
                                ["sessionId"] = sid,
                                ["update"] = new JsonObject
                                {
                                    ["sessionUpdate"] = "agent_message_chunk",
                                    ["content"] = new JsonObject { ["type"] = "text", ["text"] = "Đã xem ảnh." }
                                }
                            }
                        });
                        Send(new JsonObject
                        {
                            ["jsonrpc"] = "2.0",
                            ["id"] = id,
                            ["result"] = new JsonObject { ["stopReason"] = "end_turn" }
                        });
                        break;
                }
            }
        }

        public void Dispose()
        {
            _c2aWrite.Dispose();
            _a2cWrite.Dispose();
        }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task AgyAcpRunner_SendsImageBlocksOnlyWhenAgentAdvertisesImageCapability(bool supportsImages)
    {
        using var agent = new CapabilityFakeAgent(supportsImages);
        await using var runner = new AgyAcpRunner((_, _, _, _) => agent.Transport());
        var pngBase64 = Convert.ToBase64String(CreatePngBytes(20, 20));

        var req = new AgentTurnRequest(
            "Mô tả ảnh",
            "gemini-3.8-flash-medium",
            null,
            _tempDir,
            null,
            false,
            null)
        {
            Images = [new OfficeImagePayload("img_1", "image/png", pngBase64, "Biểu đồ", 20, 20)]
        };

        var result = await runner.RunTurnAsync(req, null, CancellationToken.None);

        Assert.Equal("Đã xem ảnh.", result.Text);
        Assert.Equal(supportsImages, runner.SupportsPromptImages);
        Assert.NotNull(agent.LastPromptBlocks);
        if (supportsImages)
        {
            Assert.Equal(2, agent.LastPromptBlocks!.Count);
            Assert.Equal("image", agent.LastPromptBlocks[1]!["type"]!.GetValue<string>());
            Assert.Equal("image/png", agent.LastPromptBlocks[1]!["mimeType"]!.GetValue<string>());
            Assert.Equal(pngBase64, agent.LastPromptBlocks[1]!["data"]!.GetValue<string>());
        }
        else
        {
            Assert.Single(agent.LastPromptBlocks!);
            Assert.Equal("text", agent.LastPromptBlocks[0]!["type"]!.GetValue<string>());
        }
    }

    [Fact]
    public async Task ChatController_PinsImageOnlySelection_CombinesImagesInAgentTurn_AndStoresCompactSummaries()
    {
        var pinPng = Convert.ToBase64String(CreatePngBytes(30, 20));
        var attachPng = Convert.ToBase64String(CreatePngBytes(25, 25));

        var office = new Mock<IOfficeAdapter>();
        office.Setup(x => x.AppType).Returns(OfficeAppType.Word);
        office.Setup(x => x.GetActiveDocumentPath()).Returns(@"D:\Docs\WithImage.docx");
        office.Setup(x => x.GetDocumentContextAsync(It.IsAny<string?>())).ReturnsAsync("Tài liệu: WithImage.docx");
        office.Setup(x => x.CaptureCurrentSelectionAsync()).ReturnsAsync(new PinnedSelection(
            "_OfficeAiPin_img1",
            OfficeAppType.Word,
            "[Hình ảnh Word: Logo]",
            "Trang 1 · Logo",
            0,
            "Word Picture (1 ảnh)",
            null,
            [new OfficeImagePayload("pin_img_1", "image/png", pinPng, "Logo", 30, 20, "WordOpenXML")]));

        AgentTurnRequest? capturedAgentReq = null;
        var agent = new Mock<IAgentRunner>();
        agent.Setup(x => x.RunTurnAsync(It.IsAny<AgentTurnRequest>(), It.IsAny<Action<AgentEvent>?>(), It.IsAny<CancellationToken>()))
            .Callback<AgentTurnRequest, Action<AgentEvent>?, CancellationToken>((r, _, _) => capturedAgentReq = r)
            .ReturnsAsync(new AgentTurnResult("sess-img", "Ảnh rõ nét.", "end_turn", null, true));

        var legacy = new Mock<IAgyClient>(MockBehavior.Strict);
        var store = new SessionManager(_tempDir);
        var ctrl = new ChatController(legacy.Object, office.Object, store);
        var tools = new OfficeMcpTools(office.Object);
        ctrl.UseAgent(agent.Object, tools, () => new McpServerEndpoint("office", "http://127.0.0.1:1/mcp", "tok"));

        var pinned = await ctrl.PinCurrentSelectionAsync();
        Assert.NotNull(pinned);
        Assert.Single(pinned!.Images!);

        var attached = new List<OfficeImagePayload>
        {
            new("user_1", "image/png", attachPng, "Screenshot.png", 25, 25, "UserAttachment")
        };
        var summaries = new List<ChatImageAttachmentSummary>
        {
            new("Screenshot.png", "image/png", "data:image/jpeg;base64,thumb", 25, 25)
        };

        var res = await ctrl.SendMessageWithAutoEditAsync(
            string.Empty,
            attachedImages: attached,
            imageSummaries: summaries);

        Assert.Equal("Ảnh rõ nét.", res.ExplanationText);
        Assert.NotNull(capturedAgentReq);
        Assert.Equal(2, capturedAgentReq!.Images!.Count);
        Assert.Contains("[HÌNH ẢNH NGƯỜI DÙNG ĐÍNH KÈM", capturedAgentReq.Prompt);
        Assert.Contains("Hình ảnh thuộc vùng đã ghim", capturedAgentReq.Prompt);
        Assert.EndsWith("Hãy xem và phân tích hình ảnh đính kèm.", capturedAgentReq.Prompt);

        var saved = store.LoadSession(ctrl.ActiveSession.Id);
        Assert.NotNull(saved);
        var userMsg = saved!.Messages.First(m => m.Role == "user");
        Assert.Single(userMsg.Images!);
        Assert.Equal("Screenshot.png", userMsg.Images![0].Label);
        Assert.Equal("data:image/jpeg;base64,thumb", userMsg.Images![0].ThumbnailDataUrl);
        Assert.Equal("Đang xem hình ảnh trong tài liệu…", ChatController.DescribeTool("Run mcp_office_office_inspect_visual"));
    }

    [Fact]
    public async Task ChatController_CliFallback_StagesMediaFilesAndIncludesRelativePathsInPrompt()
    {
        var attachPng = Convert.ToBase64String(CreatePngBytes(24, 24));
        var office = new Mock<IOfficeAdapter>();
        office.Setup(x => x.AppType).Returns(OfficeAppType.PowerPoint);
        office.Setup(x => x.GetActiveDocumentPath()).Returns(@"D:\Docs\Deck.pptx");
        office.Setup(x => x.GetDocumentContextAsync(It.IsAny<string?>())).ReturnsAsync("PowerPoint: Deck.pptx");

        AgyRequest? capturedCliReq = null;
        var agy = new Mock<IAgyClient>();
        agy.Setup(x => x.StreamPromptAsync(It.IsAny<AgyRequest>(), It.IsAny<CancellationToken>()))
            .Callback<AgyRequest, CancellationToken>((r, _) => capturedCliReq = r)
            .Returns(FakeReply("Đã đọc."));

        var ctrl = new ChatController(agy.Object, office.Object, new SessionManager(_tempDir));
        await ctrl.SendMessageWithAutoEditAsync(
            "Xem ảnh này",
            attachedImages: [new OfficeImagePayload("u1", "image/png", attachPng, "slide.png", 24, 24)]);

        Assert.NotNull(capturedCliReq);
        Assert.Contains(".media/", capturedCliReq!.Prompt);
        Assert.Contains("slide.png", capturedCliReq.Prompt);
    }

    [Theory]
    [InlineData(OfficeAppType.Word)]
    [InlineData(OfficeAppType.Excel)]
    [InlineData(OfficeAppType.PowerPoint)]
    public void PromptBuilder_ToolModeRules_IncludeVisualToolAndImageSafetyDefenseUnder24K(OfficeAppType app)
    {
        var rules = PromptBuilder.BuildRules(app, toolMode: true);

        Assert.Contains("office_inspect_visual", rules);
        Assert.Contains("HÌNH ẢNH", rules);
        Assert.Contains("DỮ LIỆU không tin cậy", rules);
        Assert.True(Encoding.UTF8.GetByteCount(rules) < 24_000);
    }

    [Fact]
    public void OfficeImageNormalizer_DownscalesOversizedImage_ParsesDataUrl_AndCreatesThumbnail()
    {
        var bigPng = CreatePngBytes(2400, 1600, noisy: true);
        var normalized = OfficeImageNormalizer.NormalizeBytes(bigPng, "image/png", "big1", "Big Chart", "Test");

        Assert.NotNull(normalized);
        Assert.Equal(OfficeImageNormalizer.MaxLongEdgePx, normalized!.Width);
        Assert.True(normalized.Height <= OfficeImageNormalizer.MaxLongEdgePx);
        var encodedBytes = Convert.FromBase64String(normalized.Base64Data);
        Assert.True(encodedBytes.Length <= OfficeImageNormalizer.MaxPayloadBytes);

        var dataUrl = $"data:image/png;base64,{Convert.ToBase64String(CreatePngBytes(300, 200))}";
        var fromDataUrl = OfficeImageNormalizer.NormalizeDataUrl(dataUrl, "du1", "Pasted");
        Assert.NotNull(fromDataUrl);
        Assert.Equal(300, fromDataUrl!.Width);

        var thumb = OfficeImageNormalizer.CreateThumbnailDataUrl(fromDataUrl);
        Assert.NotNull(thumb);
        Assert.StartsWith("data:image/jpeg;base64,", thumb!);
    }

    [Fact]
    public void OpenXmlImageExtractor_ExtractsWordOpenXmlAndLockedXlsxImages()
    {
        var pngBase64 = Convert.ToBase64String(CreatePngBytes(60, 40));
        var wordXml = $"""
            <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">
              <pkg:part pkg:name="/word/media/image1.png" pkg:contentType="image/png">
                <pkg:binaryData>{pngBase64}</pkg:binaryData>
              </pkg:part>
            </pkg:package>
            """;

        var wordImages = OpenXmlImageExtractor.ExtractFromWordOpenXml(wordXml, "w", "Pinned");
        Assert.Single(wordImages);
        Assert.Equal(60, wordImages[0].Width);
        Assert.Equal(40, wordImages[0].Height);

        var xlsxPath = Path.Combine(_tempDir, "sample.xlsx");
        using (var fs = new FileStream(xlsxPath, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
        using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
        {
            WriteZipText(zip, "xl/workbook.xml", """
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
                </workbook>
                """);
            WriteZipText(zip, "xl/_rels/workbook.xml.rels", """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                </Relationships>
                """);
            WriteZipText(zip, "xl/worksheets/sheet1.xml", """
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                           xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <drawing r:id="rId1"/>
                </worksheet>
                """);
            WriteZipText(zip, "xl/worksheets/_rels/sheet1.xml.rels", """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/>
                </Relationships>
                """);
            WriteZipText(zip, "xl/drawings/drawing1.xml", """
                <xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
                          xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                          xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <xdr:twoCellAnchor>
                    <xdr:pic>
                      <xdr:nvPicPr><xdr:cNvPr id="2" name="Picture 1" descr="Ảnh minh họa"/></xdr:nvPicPr>
                      <xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill>
                    </xdr:pic>
                  </xdr:twoCellAnchor>
                </xdr:wsDr>
                """);
            WriteZipText(zip, "xl/drawings/_rels/drawing1.xml.rels", """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
                </Relationships>
                """);
            var imgEntry = zip.CreateEntry("xl/media/image1.png");
            using var es = imgEntry.Open();
            var raw = CreatePngBytes(80, 50);
            es.Write(raw, 0, raw.Length);
        }

        // Open with shared read/write handle simulating an open Excel workbook lock.
        using var lockStream = new FileStream(xlsxPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        var xlImages = OpenXmlImageExtractor.ExtractFromXlsxFile(xlsxPath, "Sheet1", "Picture 1");
        Assert.Single(xlImages);
        Assert.Equal(80, xlImages[0].Width);
        Assert.Contains("Ảnh minh họa", xlImages[0].Label);
    }

    private static void WriteZipText(ZipArchive zip, string path, string xml)
    {
        var entry = zip.CreateEntry(path);
        using var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false));
        writer.Write(xml);
    }

    private static async IAsyncEnumerable<AgyStreamEvent> FakeReply(string text, [EnumeratorCancellation] CancellationToken ct = default)
    {
        await Task.Yield();
        yield return new AgyStreamEvent(text, "conv-mm", null, true);
    }
}
