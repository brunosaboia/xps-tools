using System.Buffers.Binary;
using System.IO.Compression;
using System.Xml.Linq;
using Std.XpsTools;

namespace XpsTools.Tests
{
	public sealed class XpsTests() : XpsEditorTests(XpsNamespace);

	public sealed class OpenXpsTests() : XpsEditorTests("http://schemas.openxps.org/oxps/v1.0");

	/// <summary>
	/// Every test runs against both formats.
	/// </summary>
	public abstract class XpsEditorTests : IDisposable
	{
		protected const string XpsNamespace = "http://schemas.microsoft.com/xps/2005/06";
		private const string Page1 = "Documents/1/Pages/1.fpage";
		private const string Page2 = "Documents/1/Pages/2.fpage";
		private const string WingdingsPart = "Resources/Fonts/font_5.ttf"; //only contains "q"
		private const string ArialPart = "Resources/Fonts/font_3.ttf";
		private const string NameGlyphs =
			"<Glyphs UnicodeString=\"Name\" OriginX=\"10\" OriginY=\"10\" FontUri=\"/fonts/a.ttf\" FontRenderingEmSize=\"10\"/>";

		private readonly XNamespace _format;
		private readonly string _dir = Directory.CreateTempSubdirectory("xps-tools-tests").FullName;
		private string Source => Path.Combine(_dir, "source.xps");
		private string Output => Path.Combine(_dir, "output.xps");

		private string Sample { get; }

		protected XpsEditorTests(string format)
		{
			_format = format;
			Sample = Path.Combine(AppContext.BaseDirectory, "Office2007_EUROTEST.xps");
			if (format != XpsNamespace)
			{
				Sample = ConvertSample(Sample, format);
			}
		}

		public void Dispose() => Directory.Delete(_dir, recursive: true);

		[Fact]
		public void AnnotatesEveryPageOfTheSample()
		{
			Assert.Equal(2, new XpsEditor([Absolute("test")]).ApplyAnnotations(Sample, Output));

			Assert.Equal("test", Assert.Single(Added(Page1)).Attribute("UnicodeString")!.Value);
			Assert.Single(Added(Page2));
		}

		[Fact]
		public void PageNumbersStartAtZero()
		{
			var annotation = Absolute("test");
			annotation.PageNumber = 1;

			Assert.Equal(1, new XpsEditor([annotation]).ApplyAnnotations(Sample, Output));

			Assert.Empty(Added(Page1));
			Assert.Single(Added(Page2));
		}

		[Theory]
		[InlineData("Documents/1/FixedDoc.fdoc", "Pages/1.fpage")]
		[InlineData("/Documents/1/FixedDoc.fdoc", "/Documents/1/Pages/1.fpage")]
		[InlineData("./Documents/1/FixedDoc.fdoc", "../1/Pages/1.fpage")]
		[InlineData("/documents/1/fixeddoc.fdoc", "pages/1.FPAGE")]
		public void ResolvesPartReferences(string document, string page)
		{
			CreatePackage(NameGlyphs, document: document, page: page);

			Assert.Equal(1, new XpsEditor([Absolute("test")]).ApplyAnnotations(Source, Output));
		}

		[Theory]
		[InlineData("/FixedDocumentSequence.fdseq")]
		[InlineData("Main/Sequence.fdseq")]
		public void FindsTheMainPartThroughThePackageRelationships(string sequence)
		{
			CreatePackage(NameGlyphs, sequence: sequence);

			Assert.Equal(1, new XpsEditor([Absolute("test")]).ApplyAnnotations(Source, Output));
		}

		[Theory]
		[InlineData("{total}", "{}{total}")]
		[InlineData("{}", "{}{}")]
		[InlineData("a {b}", "a {b}")]
		public void EscapesLeadingBraces(string text, string expected)
		{
			CreatePackage(NameGlyphs);

			new XpsEditor([Absolute(text)]).ApplyAnnotations(Source, Output);

			Assert.Equal(expected, Assert.Single(Added(Page1)).Attribute("UnicodeString")!.Value);
		}

		[Fact]
		public void MatchesLabelsWithEscapedBraces()
		{
			CreatePackage(NameGlyphs.Replace("Name", "{}{total}"));
			var annotation = new Annotation
			{
				PositionMethod = PositioningMethod.LabelRelative,
				AnchorLabel = "{total}",
				Text = "test"
			};

			Assert.Equal(1, new XpsEditor([annotation]).ApplyAnnotations(Source, Output));
		}

		[Fact]
		public void MissingDocumentIsReportedAndExistingOutputIsKept()
		{
			CreatePackage(NameGlyphs, document: "/missing.fdoc");
			File.WriteAllText(Output, "previous");

			Assert.Throws<InvalidOperationException>(() =>
				new XpsEditor([Absolute("test")]).ApplyAnnotations(Source, Output));

			Assert.Equal("previous", File.ReadAllText(Output));
		}

		[Fact]
		public void RejectsFilesInOtherFormats()
		{
			var editor = new XpsEditor([Absolute("test")]);

			File.WriteAllText(Source, "not a zip");
			AssertRejected();

			File.Delete(Source);
			using (var archive = ZipFile.Open(Source, ZipArchiveMode.Create))
			{
				archive.CreateEntry("word/document.xml");
			}
			AssertRejected();

			void AssertRejected()
			{
				var error = Assert.Throws<InvalidOperationException>(() => editor.ApplyAnnotations(Source, Output));
				Assert.Contains("XPS or OpenXPS document", error.Message);
			}
		}

		[Fact]
		public void CanAnnotateAFileInPlace()
		{
			File.Copy(Sample, Output);

			Assert.Equal(2, new XpsEditor([Absolute("test")]).ApplyAnnotations(Output, Output));

			Assert.Single(Added(Page1));
			Assert.Equal([Output], Directory.GetFiles(_dir));
		}

		[Fact]
		public void AppliesNestedTransformsFromTheInsideOut()
		{
			CreatePackage("<Canvas RenderTransform=\"2,0,0,2,0,0\"><Canvas RenderTransform=\"1,0,0,1,50,0\">" +
				NameGlyphs + "</Canvas></Canvas>");
			var annotation = new Annotation
			{
				PositionMethod = PositioningMethod.LabelRelative,
				AnchorLabel = "Name",
				Text = "test",
				TextSize = 15
			};

			new XpsEditor([annotation]).ApplyAnnotations(Source, Output);

			var glyphs = Assert.Single(Added(Page1));
			Assert.Equal("120", glyphs.Attribute("OriginX")!.Value);
			Assert.Equal("5", glyphs.Attribute("OriginY")!.Value);
		}

		[Fact]
		public void DefaultTextSizeIsTheDisplayedSizeOfThePageText()
		{
			CreatePackage(NameGlyphs
				.Replace("FontRenderingEmSize=\"10\"", "FontRenderingEmSize=\"327.68\" RenderTransform=\"0.0488281,0,0,0.0488281,0,0\""));
			var annotation = Absolute("test");
			annotation.TextSize = 0;

			new XpsEditor([annotation]).ApplyAnnotations(Source, Output);

			Assert.Equal("16", Assert.Single(Added(Page1)).Attribute("FontRenderingEmSize")!.Value);
		}

		[Fact]
		public void AbsoluteAnnotationIgnoresEmptyTextOnThePage()
		{
			CreatePackage(NameGlyphs.Replace("Name", ""));

			new XpsEditor([Absolute("test")]).ApplyAnnotations(Source, Output);

			Assert.Single(Added(Page1));
		}

		[Fact]
		public void FindsObfuscatedFontsByNameInAnyFolder()
		{
			const string name = "0F1E2D3C-4B5A-6978-8796-A5B4C3D2E1F0";
			var font = SampleFont(ArialPart);
			var key = Convert.FromHexString(name.Replace("-", "")).Reverse().ToArray();
			for (var i = 0; i < 32; i++)
			{
				font[i] ^= key[i % 16];
			}
			var part = $"Documents/1/Resources/Fonts/{name}.odttf";
			CreatePackage(NameGlyphs, fonts: new() { ["fonts/a.ttf"] = SampleFont(WingdingsPart), [part] = font });
			var annotation = Absolute("test");
			annotation.FontName = "arial";

			var editor = new XpsEditor([annotation]);
			editor.ApplyAnnotations(Source, Output);

			Assert.Equal("/" + part, Assert.Single(Added(Page1)).Attribute("FontUri")!.Value);
			Assert.Empty(editor.Warnings);
		}

		[Fact]
		public void UsesAnotherEmbeddedFontWhenCharactersAreMissing()
		{
			CreatePackage(NameGlyphs, fonts: new()
			{
				["fonts/a.ttf"] = SampleFont(WingdingsPart),
				["fonts/b.ttf"] = SampleFont(ArialPart)
			});

			var editor = new XpsEditor([Absolute("test")]);
			editor.ApplyAnnotations(Source, Output);

			Assert.Equal("/fonts/b.ttf", Assert.Single(Added(Page1)).Attribute("FontUri")!.Value);
			Assert.Equal(["/fonts/b.ttf"], FontRelationships());
			Assert.Empty(editor.Warnings);
		}

		[Fact]
		public void WarnsWhenNoFontHasTheCharacters()
		{
			CreatePackage(NameGlyphs, fonts: new() { ["fonts/a.ttf"] = SampleFont(WingdingsPart) });

			var editor = new XpsEditor([Absolute("quiz")]);
			editor.ApplyAnnotations(Source, Output);

			Assert.Equal("/fonts/a.ttf", Assert.Single(Added(Page1)).Attribute("FontUri")!.Value);
			Assert.Contains("missing from Wingdings: uiz", Assert.Single(editor.Warnings));
		}

		[Fact]
		public void EmbedsTheFallbackFontOnlyWhenNeeded()
		{
			CreatePackage(NameGlyphs, fonts: new() { ["fonts/a.ttf"] = SampleFont(WingdingsPart) });
			var fallback = Path.Combine(_dir, "fallback.ttf");
			File.WriteAllBytes(fallback, SampleFont(ArialPart));

			var editor = new XpsEditor([Absolute("test")]) { FallbackFontPath = fallback };
			editor.ApplyAnnotations(Source, Output);

			var uri = Assert.Single(Added(Page1)).Attribute("FontUri")!.Value;
			var key = Convert.FromHexString(Path.GetFileNameWithoutExtension(uri).Replace("-", "")).Reverse().ToArray();
			var embedded = Read(Output, uri.TrimStart('/'));
			Assert.NotEqual(SampleFont(ArialPart), embedded);
			Assert.Equal(SampleFont(ArialPart), embedded.Select((b, i) => i < 32 ? (byte)(b ^ key[i % 16]) : b));
			Assert.Equal([uri], FontRelationships());
			Assert.Contains(Load("[Content_Types].xml").Root!.Elements(), e => e.Attribute("PartName")?.Value == uri &&
				e.Attribute("ContentType")!.Value == "application/vnd.ms-package.obfuscated-opentype");
			Assert.Empty(editor.Warnings);

			new XpsEditor([Absolute("q")]) { FallbackFontPath = fallback }.ApplyAnnotations(Source, Output);
			using var archive = ZipFile.OpenRead(Output);
			Assert.Single(archive.Entries, e => e.FullName.EndsWith("ttf"));
		}

		[Theory]
		[InlineData(0x0000, true)]
		[InlineData(0x0002, false)] //restricted
		[InlineData(0x0004, false)] //preview and print
		[InlineData(0x0008, true)] //editable
		[InlineData(0x000C, true)] //the least restrictive applies
		[InlineData(0x0108, true)] //no subsetting
		[InlineData(0x0200, false)] //bitmaps only
		public void RespectsTheEmbeddingRightsOfTheFallbackFont(int rights, bool allowed)
		{
			CreatePackage(NameGlyphs, fonts: new() { ["fonts/a.ttf"] = SampleFont(WingdingsPart) });
			var font = ArialWithRights(rights);
			var fallback = Path.Combine(_dir, "fallback.ttf");
			File.WriteAllBytes(fallback, font);

			var editor = new XpsEditor([Absolute("test")]) { FallbackFontPath = fallback };
			var error = Record.Exception(() => editor.ApplyAnnotations(Source, Output));

			Assert.Equal(allowed, error == null);
			Assert.True(allowed || error!.Message.Contains("does not allow embedding"));
		}

		[Theory]
		[InlineData(0x0000, false)]
		[InlineData(0x0004, true)]
		[InlineData(0x0008, false)]
		[InlineData(0x000C, false)] //the least restrictive applies
		public void WarnsWhenThePageUsesAPreviewAndPrintFont(int rights, bool warns)
		{
			CreatePackage(NameGlyphs,
				fonts: new() { ["fonts/a.ttf"] = ArialWithRights(rights) },
				relationships: new() { [Page1] = ("required-resource", "../../../fonts/a.ttf") });

			AssertRestrictedFontWarning(warns ? "Arial" : null);
		}

		[Fact]
		public void WarnsWhenTheDocumentDeclaresARestrictedFont()
		{
			CreatePackage(NameGlyphs,
				fonts: new() { ["fonts/a.ttf"] = SampleFont(ArialPart), ["fonts/b.odttf"] = [1, 2, 3] },
				relationships: new() { ["Documents/1/FixedDoc.fdoc"] = ("restricted-font", "/fonts/b.odttf") });

			AssertRestrictedFontWarning("fonts/b.odttf");
		}

		[Fact]
		public void DoesNotWarnAboutUnusedFontsOrUnchangedDocuments()
		{
			CreatePackage(NameGlyphs,
				fonts: new() { ["fonts/a.ttf"] = SampleFont(ArialPart), ["fonts/b.ttf"] = ArialWithRights(4) });
			AssertRestrictedFontWarning(null);

			File.Delete(Source);
			CreatePackage(NameGlyphs,
				fonts: new() { ["fonts/a.ttf"] = ArialWithRights(4) },
				relationships: new() { [Page1] = ("required-resource", "/fonts/a.ttf") });
			var annotation = Absolute("test");
			annotation.PageNumber = 5;
			var editor = new XpsEditor([annotation]);

			Assert.Equal(0, editor.ApplyAnnotations(Source, Output));
			Assert.Empty(editor.Warnings);
		}

		private void AssertRestrictedFontWarning(string? font)
		{
			var editor = new XpsEditor([Absolute("test")]);

			Assert.Equal(1, editor.ApplyAnnotations(Source, Output));

			if (font == null)
			{
				Assert.Empty(editor.Warnings);
			}
			else
			{
				Assert.Contains($"preview and print only ({font})", Assert.Single(editor.Warnings));
			}
		}

		[Theory]
		[InlineData("<Override PartName=\"/fonts/b.bin\"")]
		[InlineData("<Default Extension=\"BIN\"")]
		public void FindsFontsByContentType(string declaration)
		{
			CreatePackage(NameGlyphs,
				contentTypes: declaration + " ContentType=\"application/vnd.ms-opentype\"/>",
				fonts: new() { ["fonts/a.ttf"] = SampleFont(WingdingsPart), ["fonts/b.bin"] = SampleFont(ArialPart) });

			new XpsEditor([Absolute("test")]).ApplyAnnotations(Source, Output);

			Assert.Equal("/fonts/b.bin", Assert.Single(Added(Page1)).Attribute("FontUri")!.Value);
		}

		[Theory]
		[InlineData(true, "/Resources/Fonts/font_1.ttf")]
		[InlineData(false, "/Resources/Fonts/font_3.ttf")]
		public void UsesTheRealBoldFaceWithoutSimulatingIt(bool bold, string expectedFont)
		{
			var annotation = Absolute("test");
			annotation.FontName = "Arial";
			annotation.FontWeight = bold ? FontWeight.Bold : null;

			new XpsEditor([annotation]).ApplyAnnotations(Sample, Output);

			var glyphs = Assert.Single(Added(Page1));
			Assert.Equal(expectedFont, glyphs.Attribute("FontUri")!.Value);
			Assert.Null(glyphs.Attribute("StyleSimulations"));
		}

		private static Annotation Absolute(string text) => new()
		{
			PositionMethod = PositioningMethod.Absolute,
			Position = new Point(100, 100),
			Text = text,
			TextSize = 15
		};

		private void CreatePackage(
			string body,
			string document = "/Documents/1/FixedDoc.fdoc",
			string page = "Pages/1.fpage",
			string? sequence = null,
			string contentTypes = "",
			Dictionary<string, byte[]>? fonts = null,
			Dictionary<string, (string Type, string Target)>? relationships = null)
		{
			using var archive = ZipFile.Open(Source, ZipArchiveMode.Create);
			Write("[Content_Types].xml", $"<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">{contentTypes}</Types>");
			if (sequence != null)
			{
				Write("_rels/.rels", "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
					$"<Relationship Id=\"R1\" Type=\"{_format}/fixedrepresentation\" " +
					$"Target=\"{sequence}\"/></Relationships>");
			}
			Write(sequence?.TrimStart('/') ?? "FixedDocSeq.fdseq", $"<FixedDocumentSequence xmlns=\"{_format}\"><DocumentReference Source=\"{document}\"/></FixedDocumentSequence>");
			Write("Documents/1/FixedDoc.fdoc", $"<FixedDocument xmlns=\"{_format}\"><PageContent Source=\"{page}\"/></FixedDocument>");
			Write(Page1, $"<FixedPage xmlns=\"{_format}\">{body}</FixedPage>");
			foreach (var (part, (type, target)) in relationships ?? [])
			{
				var name = part.LastIndexOf('/') + 1;
				Write($"{part[..name]}_rels/{part[name..]}.rels",
					"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
					$"<Relationship Id=\"R1\" Type=\"{_format}/{type}\" Target=\"{target}\"/></Relationships>");
			}
			foreach (var font in fonts ?? [])
			{
				using var stream = archive.CreateEntry(font.Key).Open();
				stream.Write(font.Value);
			}

			void Write(string name, string content)
			{
				using var writer = new StreamWriter(archive.CreateEntry(name).Open());
				writer.Write(content);
			}
		}

		private string ConvertSample(string source, string format)
		{
			var folder = Directory.CreateDirectory(Path.Combine(_dir, "sample")).FullName;
			var converted = Path.Combine(folder, "sample.oxps");
			using var input = ZipFile.OpenRead(source);
			using var output = ZipFile.Open(converted, ZipArchiveMode.Create);
			foreach (var entry in input.Entries)
			{
				using var target = output.CreateEntry(entry.FullName).Open();
				if (Path.GetExtension(entry.FullName) is ".fdseq" or ".fdoc" or ".fpage" or ".rels")
				{
					using var reader = new StreamReader(entry.Open());
					var text = reader.ReadToEnd().Replace(XpsNamespace, format);
					using var writer = new StreamWriter(target, reader.CurrentEncoding);
					writer.Write(text);
				}
				else
				{
					using var stream = entry.Open();
					stream.CopyTo(target);
				}
			}
			return converted;
		}

		private byte[] ArialWithRights(int rights)
		{
			var font = SampleFont(ArialPart);
			var os2Record = font.AsSpan().IndexOf("OS/2"u8);
			var os2 = (int)BinaryPrimitives.ReadUInt32BigEndian(font.AsSpan(os2Record + 8));
			BinaryPrimitives.WriteUInt16BigEndian(font.AsSpan(os2 + 8), (ushort)rights);
			return font;
		}

		private byte[] SampleFont(string part) => Read(Sample, part);

		private static byte[] Read(string package, string part)
		{
			using var archive = ZipFile.OpenRead(package);
			using var stream = archive.GetEntry(part)!.Open();
			using var buffer = new MemoryStream();
			stream.CopyTo(buffer);
			return buffer.ToArray();
		}

		private XDocument Load(string part) => XDocument.Load(new MemoryStream(Read(Output, part)));

		private List<XElement> Added(string page) => Load(page).Root!.Elements(_format + "Canvas")
			.Where(c => c.Attribute("Name")?.Value == "_Annotations_")
			.Elements(_format + "Glyphs")
			.ToList();

		private IEnumerable<string> FontRelationships() => Load("Documents/1/Pages/_rels/1.fpage.rels").Root!.Elements()
			.Where(r => r.Attribute("Type")!.Value == _format.NamespaceName + "/required-resource")
			.Select(r => r.Attribute("Target")!.Value);
	}
}
