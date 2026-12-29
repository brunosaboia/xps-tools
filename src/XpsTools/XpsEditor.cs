using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace Std.XpsTools
{
	public class XpsEditor
	{
		private sealed class AnnotationData
		{
			public Annotation Annotation { get; }
			public Regex? LabelMatcher { get; }
			public string LabelMatchText { get; }

			public AnnotationData(Annotation annotation)
			{
				Annotation = annotation;
				var anchorLabel = annotation.AnchorLabel ?? string.Empty;

				if (annotation.PositionMethod == PositioningMethod.LabelRelative &&
					annotation.MatchMethod == LabelMatchMethod.RegularExpression)
				{
					LabelMatcher = new Regex(anchorLabel,
						RegexOptions.Compiled | RegexOptions.IgnoreCase);
					LabelMatchText = anchorLabel;
				}
				else if (annotation.MatchMethod == null ||
					annotation.MatchMethod == LabelMatchMethod.ExactMatch)
				{
					LabelMatchText = anchorLabel;
				}
				else
				{
					LabelMatchText = anchorLabel.ToLowerInvariant();
				}
			}
		}

		private sealed class PageInfo
		{
			public string PartName { get; }
			public int Index { get; }
			public string DocumentPartName { get; }

			public PageInfo(string partName, int index, string documentPartName)
			{
				DocumentPartName = documentPartName;
				PartName = partName;
				Index = index;
			}
		}

		private sealed class GlyphInfo
		{
			public string Text { get; }
			public string LowerText { get; }
			public Point Origin { get; }
			public string? FontUri { get; }
			public double? FontSize { get; }

			public GlyphInfo(string text, Point origin, string? fontUri, double? fontSize)
			{
				Text = text;
				LowerText = text.ToLowerInvariant();
				Origin = origin;
				FontUri = fontUri;
				FontSize = fontSize;
			}
		}

		private readonly Dictionary<int, AnnotationData[]> _pageAnnotations;
		private readonly AnnotationData[] _commonAnnotations;
		private readonly HashSet<int> _annotatedPages = new HashSet<int>();
		private static readonly AnnotationData[] EmptyAnnotations = Array.Empty<AnnotationData>();
		private const string AnnotationCanvasName = "_Annotations_";
		private const string ContentTypesPartName = "[Content_Types].xml";
		private const string FontContentType = "application/vnd.ms-opentype";
		private const string ObfuscatedFontContentType = "application/vnd.ms-package.obfuscated-opentype";
		private static readonly string[] FontExtensions = { ".ttf", ".otf", ".ttc", ".odttf" };

		//XPS and OpenXPS (ECMA-388) only differ in the namespace used
		//for the markup, which also prefixes the relationship types
		private static readonly XNamespace[] FormatNamespaces =
		{
			"http://schemas.microsoft.com/xps/2005/06",
			"http://schemas.openxps.org/oxps/v1.0"
		};
		private static readonly XNamespace RelationshipsNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
		private static readonly XNamespace ContentTypesNamespace = "http://schemas.openxmlformats.org/package/2006/content-types";
		private readonly List<string> _warnings = new List<string>();

		/// <summary>
		/// Optional path of a .ttf or .otf file to embed in the output when no font
		/// already in the package contains all the characters of an annotation.
		/// Fonts that do not declare the right to be embedded in editable documents are
		/// refused; the font's license must also allow it.
		/// </summary>
		public string? FallbackFontPath { get; set; }

		/// <summary>
		/// Problems found by the last call to <c>ApplyAnnotations</c> that did not
		/// prevent it from completing, such as characters missing from the fonts
		/// or a document whose fonts do not allow editing it.
		/// </summary>
		public IReadOnlyList<string> Warnings => _warnings;

		public XpsEditor(List<Annotation> annotations)
		{
			if (annotations == null)
			{
				throw new ArgumentNullException(nameof(annotations));
			}

			var byPages = annotations.GroupBy(a => a.PageNumber)
				.Select(g => new
				{
					Number = g.Key ?? -1,
					Annotations = g.ToArray()
				})
				.OrderBy(g => g.Number)
				.ToList();

			_commonAnnotations = EmptyAnnotations;
			var commonAnnotations = byPages.FirstOrDefault(p => p.Number == -1);
			if (commonAnnotations != null)
			{
				byPages.Remove(commonAnnotations);
				_commonAnnotations = commonAnnotations.Annotations.Select(a => new AnnotationData(a)).ToArray();
			}

			_pageAnnotations = byPages.ToDictionary(
				p => p.Number,
				p => p.Annotations.Select(a => new AnnotationData(a)).ToArray());
		}

		public int ApplyAnnotations(string sourcePath, string outputPath)
		{
			ValidatePath(sourcePath, nameof(sourcePath), mustExist: true);
			ValidatePath(outputPath, nameof(outputPath));

			//the output is only replaced once everything has been written, so it
			//may be the same file as the source and survives a failure
			var tempPath = outputPath + ".temp";
			if (File.Exists(tempPath))
			{
				File.Delete(tempPath);
			}

			_annotatedPages.Clear();
			_warnings.Clear();

			var succeeded = false;
			try
			{
				using var sourceArchive = OpenPackage(sourcePath);
				var pages = GetPages(sourceArchive, out var format);
				var packageFonts = GetPackageFonts(sourceArchive);
				var fallbackFont = LoadFallbackFont(out var fallbackFontData);

				var updatedParts = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
				foreach (var page in pages.Where(p => HasAnnotationsForPage(p.Index)))
				{
					var entry = FindEntry(sourceArchive, page.PartName) ??
						throw new InvalidOperationException($"Page {page.PartName} was not found in the XPS package.");
					var usedFonts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
					var updated = ApplyAnnotationsToPage(entry, page.Index, format, packageFonts, fallbackFont, usedFonts, out var modified);
					if (!modified)
					{
						continue;
					}

					updatedParts[page.PartName] = updated;
					_annotatedPages.Add(page.Index);
					AddFontRelationships(sourceArchive, format, page.PartName, usedFonts, updatedParts);

					if (fallbackFont != null && usedFonts.Contains(fallbackFont.PartName) &&
						!updatedParts.ContainsKey(fallbackFont.PartName))
					{
						updatedParts[fallbackFont.PartName] = fallbackFontData;
						AddFontContentType(sourceArchive, fallbackFont.PartName, updatedParts);
					}
				}

				AddRestrictedFontWarnings(sourceArchive, format, pages, packageFonts);

				using var outputArchive = ZipFile.Open(tempPath, ZipArchiveMode.Create);
				foreach (var entry in sourceArchive.Entries)
				{
					if (updatedParts.Remove(entry.FullName, out var content))
					{
						WriteEntry(outputArchive, entry.FullName, content, entry.LastWriteTime);
					}
					else
					{
						CopyEntry(entry, outputArchive);
					}
				}
				foreach (var added in updatedParts)
				{
					WriteEntry(outputArchive, added.Key, added.Value, DateTimeOffset.Now);
				}

				succeeded = true;
			}
			finally
			{
				if (succeeded)
				{
					if (File.Exists(tempPath))
					{
						File.Move(tempPath, outputPath, overwrite: true);
					}
				}
				else if (File.Exists(tempPath))
				{
					File.Delete(tempPath);
				}
			}

			return _annotatedPages.Count;
		}

		private bool HasAnnotationsForPage(int pageIndex)
		{
			return _commonAnnotations.Length > 0 || _pageAnnotations.ContainsKey(pageIndex);
		}

		private byte[] ApplyAnnotationsToPage(
			ZipArchiveEntry entry,
			int pageIndex,
			XNamespace format,
			List<PackageFont> packageFonts,
			PackageFont? fallbackFont,
			HashSet<string> usedFonts,
			out bool modified)
		{
			var bytes = ReadEntry(entry);

			var annotations = GetAnnotationsForPage(pageIndex);
			if (annotations.Length == 0)
			{
				modified = false;
				return bytes;
			}

			var doc = LoadXml(bytes);
			var fixedPage = doc.Root;
			if (fixedPage == null)
			{
				modified = false;
				return bytes;
			}

			var glyphs = ExtractGlyphs(fixedPage, format, Matrix.Identity).ToArray();
			var pageFontUri = glyphs.Select(g => g.FontUri).FirstOrDefault(uri => !string.IsNullOrWhiteSpace(uri));
			var defaultFontSize = Math.Round(glyphs.Select(g => g.FontSize).FirstOrDefault(size => size > 0) ?? 12d, 4);

			var addedGlyphs = new List<XElement>();
			foreach (var annotation in annotations)
			{
				var fontSize = annotation.Annotation.TextSize > 0
					? annotation.Annotation.TextSize
					: defaultFontSize;

				var locations = CalculateAnnotationLocations(glyphs, annotation, fontSize).ToArray();
				if (locations.Length == 0)
				{
					continue;
				}

				var fontUri = ChooseFont(annotation.Annotation, entry.FullName, pageIndex, pageFontUri,
					packageFonts, fallbackFont, out var font);
				usedFonts.Add(ResolvePartName(entry.FullName, fontUri));
				foreach (var location in locations)
				{
					addedGlyphs.Add(CreateGlyphElement(format, annotation, location, fontUri, font, fontSize));
				}
			}

			if (addedGlyphs.Count == 0)
			{
				modified = false;
				return bytes;
			}

			var canvas = new XElement(format + "Canvas",
				new XAttribute("Name", AnnotationCanvasName));
			foreach (var glyph in addedGlyphs)
			{
				canvas.Add(glyph);
			}
			fixedPage.Add(canvas);

			modified = true;
			return SaveXml(doc, bytes);
		}

		private AnnotationData[] GetAnnotationsForPage(int pageNumber)
		{
			_pageAnnotations.TryGetValue(pageNumber, out var pageAnnotations);
			if (pageAnnotations == null && _commonAnnotations.Length == 0)
			{
				return EmptyAnnotations;
			}

			return (pageAnnotations ?? EmptyAnnotations)
				.Concat(_commonAnnotations)
				.ToArray();
		}

		private static IEnumerable<GlyphInfo> ExtractGlyphs(XElement element, XNamespace format, Matrix inheritedTransform)
		{
			var currentTransform = Matrix.Multiply(GetRenderTransform(element, format), inheritedTransform);

			if (element.Name == format + "Glyphs")
			{
				var text = UnescapeUnicodeString(element.Attribute("UnicodeString")?.Value ?? string.Empty);
				var originX = ParseDouble(element.Attribute("OriginX")?.Value);
				var originY = ParseDouble(element.Attribute("OriginY")?.Value);
				var origin = currentTransform.Transform(new Point(originX, originY));
				var fontUri = element.Attribute("FontUri")?.Value;
				//producers may store a large size and scale it down, so use the size as displayed
				var verticalScale = Math.Sqrt(
					(currentTransform.M21 * currentTransform.M21) + (currentTransform.M22 * currentTransform.M22));
				var fontSize = ParseOptionalDouble(element.Attribute("FontRenderingEmSize")?.Value) * verticalScale;
				yield return new GlyphInfo(text, origin, fontUri, fontSize);
			}

			foreach (var child in element.Elements())
			{
				if (child.Name.LocalName.EndsWith(".RenderTransform", StringComparison.Ordinal))
				{
					continue;
				}
				foreach (var glyph in ExtractGlyphs(child, format, currentTransform))
				{
					yield return glyph;
				}
			}
		}

		private static Matrix GetRenderTransform(XElement element, XNamespace format)
		{
			var attr = element.Attribute("RenderTransform");
			if (attr != null)
			{
				return ParseMatrix(attr.Value);
			}

			var renderTransform = element.Elements()
				.FirstOrDefault(e => e.Name.LocalName.EndsWith(".RenderTransform", StringComparison.Ordinal));
			if (renderTransform == null)
			{
				return Matrix.Identity;
			}

			var matrixTransform = renderTransform.Element(format + "MatrixTransform");
			var matrixValue = matrixTransform?.Attribute("Matrix")?.Value;
			return ParseMatrix(matrixValue);
		}

		private static Matrix ParseMatrix(string? value)
		{
			if (string.IsNullOrWhiteSpace(value))
			{
				return Matrix.Identity;
			}

			var trimmed = value.Trim();
			if (trimmed.StartsWith("matrix", StringComparison.OrdinalIgnoreCase))
			{
				var start = trimmed.IndexOf('(');
				var end = trimmed.LastIndexOf(')');
				if (start >= 0 && end > start)
				{
					trimmed = trimmed.Substring(start + 1, end - start - 1);
				}
			}

			var parts = trimmed.Split(new[] { ',', ' ' }, StringSplitOptions.RemoveEmptyEntries);
			if (parts.Length != 6)
			{
				return Matrix.Identity;
			}

			return new Matrix(
				ParseDouble(parts[0]),
				ParseDouble(parts[1]),
				ParseDouble(parts[2]),
				ParseDouble(parts[3]),
				ParseDouble(parts[4]),
				ParseDouble(parts[5]));
		}

		private static double ParseDouble(string? value)
		{
			if (string.IsNullOrWhiteSpace(value))
			{
				return 0d;
			}

			if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var result))
			{
				return result;
			}

			return 0d;
		}

		private static double? ParseOptionalDouble(string? value)
		{
			if (string.IsNullOrWhiteSpace(value))
			{
				return null;
			}

			if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var result))
			{
				return result;
			}

			return null;
		}

		private IEnumerable<Point> CalculateAnnotationLocations(GlyphInfo[] pageLabels, AnnotationData annotation, double fontSize)
		{
			if (annotation.Annotation.PositionMethod == PositioningMethod.Absolute)
			{
				yield return annotation.Annotation.Position;
				yield break;
			}

			IEnumerable<GlyphInfo> matches;
			switch (annotation.Annotation.MatchMethod)
			{
				case null:
				case LabelMatchMethod.ExactMatch:
					matches = pageLabels.Where(g => g.Text == annotation.LabelMatchText);
					break;
				case LabelMatchMethod.ExactMatchIgnoreCase:
					matches = pageLabels.Where(g => g.LowerText == annotation.LabelMatchText);
					break;
				case LabelMatchMethod.RegularExpression:
					matches = pageLabels.Where(g => annotation.LabelMatcher != null &&
						annotation.LabelMatcher.IsMatch(g.LowerText));
					break;
				default:
					throw new ArgumentOutOfRangeException(nameof(annotation.Annotation.MatchMethod),
						"Invalid MatchMethod");
			}

			foreach (var match in matches)
			{
				var anchorPos = match.Origin;
				var pos = new Point(
					annotation.Annotation.Position.X + anchorPos.X,
					(annotation.Annotation.Position.Y + anchorPos.Y) - fontSize);
				yield return pos;
			}
		}

		private XElement CreateGlyphElement(
			XNamespace format,
			AnnotationData annotation,
			Point position,
			string fontUri,
			PackageFont? font,
			double fontSize)
		{
			var glyph = new XElement(format + "Glyphs",
				new XAttribute("UnicodeString", EscapeUnicodeString(annotation.Annotation.Text ?? string.Empty)),
				new XAttribute("OriginX", FormatDouble(position.X)),
				new XAttribute("OriginY", FormatDouble(position.Y)),
				new XAttribute("FontRenderingEmSize", FormatDouble(fontSize)),
				new XAttribute("FontUri", fontUri));

			var color = annotation.Annotation.ForegroundColor ?? Colors.Black;
			glyph.SetAttributeValue("Fill", color.ToXpsHex());

			var style = GetStyleSimulations(annotation.Annotation, font);
			if (!string.IsNullOrEmpty(style))
			{
				glyph.SetAttributeValue("StyleSimulations", style);
			}

			if (annotation.Annotation.CustomTransform != null)
			{
				var renderTransform = new XElement(format + "Glyphs.RenderTransform",
					new XElement(format + "MatrixTransform",
						new XAttribute("Matrix", annotation.Annotation.CustomTransform.Matrix.ToXpsString())));
				glyph.Add(renderTransform);
			}

			return glyph;
		}

		/// <summary>
		/// Picks the font for an annotation: the requested family, then the page's own font,
		/// then any other font in the package, then the fallback font. The first one
		/// containing every character of the text wins.
		/// </summary>
		private string ChooseFont(
			Annotation annotation,
			string pagePartName,
			int pageIndex,
			string? pageFontUri,
			List<PackageFont> packageFonts,
			PackageFont? fallbackFont,
			out PackageFont? font)
		{
			var text = annotation.Text ?? string.Empty;
			var byStyle = packageFonts.OrderBy(f => GetStyleMismatch(annotation, f)).ToList();
			var requested = string.IsNullOrWhiteSpace(annotation.FontName)
				? new List<PackageFont>()
				: byStyle.Where(f => string.Equals(f.FamilyName, annotation.FontName, StringComparison.OrdinalIgnoreCase)).ToList();

			PackageFont? pageFont = null;
			if (pageFontUri != null)
			{
				var pageFontPart = ResolvePartName(pagePartName, pageFontUri);
				pageFont = packageFonts.FirstOrDefault(f =>
					string.Equals(f.PartName, pageFontPart, StringComparison.OrdinalIgnoreCase));
			}

			var candidates = new List<PackageFont>(requested);
			if (pageFont != null)
			{
				candidates.Add(pageFont);
			}
			candidates.AddRange(byStyle);
			if (fallbackFont != null)
			{
				candidates.Add(fallbackFont);
			}

			font = candidates.FirstOrDefault(f => f.Covers(text));
			if (font == null)
			{
				font = requested.FirstOrDefault() ?? pageFont;
				if (font == null && pageFontUri == null)
				{
					font = packageFonts.FirstOrDefault() ?? fallbackFont ??
						throw new InvalidOperationException("No font resources were found in the XPS package.");
				}
				AddFontWarning(text, pageIndex, font);
			}

			return font == null || font == pageFont ? pageFontUri! : font.Uri;
		}

		private void AddFontWarning(string text, int pageIndex, PackageFont? font)
		{
			var problem = "its font could not be read to check which characters it contains";
			if (font != null && font.IsReadable)
			{
				var missing = text.EnumerateRunes().Where(r => !font.HasCharacter(r)).Distinct();
				problem = $"no available font contains all its characters (missing from {font.FamilyName}: {string.Concat(missing)})";
			}
			_warnings.Add($"Page {pageIndex}: annotation \"{text}\" may not display correctly; {problem}.");
		}

		/// <summary>
		/// Missing bold or italic can be simulated, but unwanted
		/// bold or italic cannot be removed, so it ranks worse.
		/// </summary>
		private static int GetStyleMismatch(Annotation annotation, PackageFont font)
		{
			return Compare(annotation.FontWeight == FontWeight.Bold, font.IsBold) +
				Compare(annotation.IsItalic, font.IsItalic);

			static int Compare(bool wanted, bool actual) => wanted == actual ? 0 : actual ? 3 : 1;
		}

		private static string? GetStyleSimulations(Annotation annotation, PackageFont? font)
		{
			var bold = annotation.FontWeight == FontWeight.Bold && font?.IsBold != true;
			var isItalic = annotation.IsItalic && font?.IsItalic != true;
			if (bold && isItalic)
			{
				return "BoldItalicSimulation";
			}
			if (bold)
			{
				return "BoldSimulation";
			}
			if (isItalic)
			{
				return "ItalicSimulation";
			}
			return null;
		}

		private static List<PackageFont> GetPackageFonts(ZipArchive archive)
		{
			var contentTypesEntry = FindEntry(archive, ContentTypesPartName);
			var contentTypes = contentTypesEntry == null
				? new List<XElement>()
				: LoadXml(ReadEntry(contentTypesEntry)).Root!.Elements()
					.Where(e => e.Attribute("ContentType")?.Value is FontContentType or ObfuscatedFontContentType)
					.ToList();
			var fontParts = GetValues("Override", "PartName");
			var fontExtensions = GetValues("Default", "Extension");

			//fonts may have any extension when their content type is declared
			return archive.Entries
				.Where(e => fontParts.Contains("/" + e.FullName) ||
					fontExtensions.Contains(Path.GetExtension(e.FullName).TrimStart('.')) ||
					FontExtensions.Contains(Path.GetExtension(e.FullName), StringComparer.OrdinalIgnoreCase))
				.Select(e => new PackageFont(e.FullName, ReadEntry(e)))
				.ToList();

			HashSet<string> GetValues(string element, string attribute) => contentTypes
				.Where(e => e.Name == ContentTypesNamespace + element)
				.Select(e => e.Attribute(attribute)?.Value ?? string.Empty)
				.ToHashSet(StringComparer.OrdinalIgnoreCase);
		}

		private PackageFont? LoadFallbackFont(out byte[] data)
		{
			data = Array.Empty<byte>();
			if (string.IsNullOrWhiteSpace(FallbackFontPath))
			{
				return null;
			}

			var fontData = File.ReadAllBytes(FallbackFontPath);
			var extension = Path.GetExtension(FallbackFontPath).ToLowerInvariant();
			var guid = Guid.NewGuid();
			var font = new PackageFont($"Resources/Fonts/{guid.ToString().ToUpperInvariant()}.odttf", fontData);
			if ((extension != ".ttf" && extension != ".otf") || !font.IsReadable)
			{
				throw new InvalidOperationException($"{FallbackFontPath} is not a usable .ttf or .otf font.");
			}
			if (!PackageFont.AllowsEmbedding(fontData))
			{
				throw new InvalidOperationException($"{FallbackFontPath} does not allow embedding in editable documents.");
			}

			//most fonts must be obfuscated when embedded, and it is recommended for the others
			data = PackageFont.ApplyObfuscation(guid, fontData);
			return font;
		}

		/// <summary>
		/// XPS requires each page to declare the fonts it uses as relationships.
		/// </summary>
		private static void AddFontRelationships(
			ZipArchive archive,
			XNamespace format,
			string pagePartName,
			IEnumerable<string> fontPartNames,
			Dictionary<string, byte[]> updatedParts)
		{
			var requiredResourceType = format.NamespaceName + "/required-resource";
			var relsPartName = GetRelationshipsPartName(pagePartName);
			var entry = FindEntry(archive, relsPartName);
			var original = entry == null ? Array.Empty<byte>() : ReadEntry(entry);
			var doc = entry == null
				? new XDocument(new XDeclaration("1.0", "utf-8", null), new XElement(RelationshipsNamespace + "Relationships"))
				: LoadXml(original);

			var declared = GetRelationshipTargets(doc, pagePartName, requiredResourceType);

			var missing = fontPartNames.Where(f => !declared.Contains(f)).ToList();
			if (missing.Count == 0)
			{
				return;
			}

			foreach (var font in missing)
			{
				doc.Root!.Add(new XElement(RelationshipsNamespace + "Relationship",
					new XAttribute("Id", $"R{Guid.NewGuid():N}"),
					new XAttribute("Type", requiredResourceType),
					new XAttribute("Target", "/" + font)));
			}
			updatedParts[entry?.FullName ?? relsPartName] = SaveXml(doc, original);
		}

		private static string GetRelationshipsPartName(string partName)
		{
			var nameStart = partName.LastIndexOf('/') + 1;
			return $"{partName.Substring(0, nameStart)}_rels/{partName.Substring(nameStart)}.rels";
		}

		private static HashSet<string> GetRelationshipTargets(XDocument relationships, string sourcePartName, string type)
		{
			return relationships.Root!.Elements(RelationshipsNamespace + "Relationship")
				.Where(r => r.Attribute("Type")?.Value == type)
				.Select(r => ResolvePartName(sourcePartName, r.Attribute("Target")?.Value ?? string.Empty))
				.ToHashSet(StringComparer.OrdinalIgnoreCase);
		}

		/// <summary>
		/// Documents using fonts licensed for preview and print only must not be edited. Such
		/// documents should declare these fonts, but the rights in the fonts are checked as well.
		/// </summary>
		private void AddRestrictedFontWarnings(
			ZipArchive archive,
			XNamespace format,
			List<PageInfo> pages,
			List<PackageFont> packageFonts)
		{
			foreach (var document in pages.GroupBy(p => p.DocumentPartName)
				.Where(d => d.Any(p => _annotatedPages.Contains(p.Index))))
			{
				var restricted = GetTargets(document.Key, "/restricted-font");
				var used = document.SelectMany(p => GetTargets(p.PartName, "/required-resource"))
					.ToHashSet(StringComparer.OrdinalIgnoreCase);
				restricted.UnionWith(packageFonts
					.Where(f => f.IsPreviewAndPrintOnly && used.Contains(f.PartName))
					.Select(f => f.PartName));
				if (restricted.Count == 0)
				{
					continue;
				}

				var names = restricted
					.Select(part => packageFonts.FirstOrDefault(f =>
						string.Equals(f.PartName, part, StringComparison.OrdinalIgnoreCase))?.FamilyName ?? part)
					.Distinct()
					.OrderBy(name => name, StringComparer.Ordinal);
				_warnings.Add($"Document {document.Key} should not be edited; it uses fonts licensed " +
					$"for preview and print only ({string.Join(", ", names)}).");
			}

			HashSet<string> GetTargets(string partName, string type)
			{
				var entry = FindEntry(archive, GetRelationshipsPartName(partName));
				return entry == null
					? new HashSet<string>(StringComparer.OrdinalIgnoreCase)
					: GetRelationshipTargets(LoadXml(ReadEntry(entry)), partName, format.NamespaceName + type);
			}
		}

		private static void AddFontContentType(ZipArchive archive, string fontPartName, Dictionary<string, byte[]> updatedParts)
		{
			var entry = FindEntry(archive, ContentTypesPartName) ??
				throw new InvalidOperationException($"{ContentTypesPartName} was not found in the XPS package.");
			var original = ReadEntry(entry);
			var doc = LoadXml(original);
			doc.Root!.Add(new XElement(ContentTypesNamespace + "Override",
				new XAttribute("PartName", "/" + fontPartName),
				new XAttribute("ContentType", ObfuscatedFontContentType)));
			updatedParts[entry.FullName] = SaveXml(doc, original);
		}

		private static ZipArchive OpenPackage(string path)
		{
			try
			{
				return ZipFile.OpenRead(path);
			}
			catch (InvalidDataException ex)
			{
				throw new InvalidOperationException($"{path} is not an XPS or OpenXPS document.", ex);
			}
		}

		/// <summary>
		/// The package relationships identify the main part, whose name is up to the producer.
		/// </summary>
		private static string GetFixedDocumentSequencePath(ZipArchive archive)
		{
			var relsEntry = FindEntry(archive, "_rels/.rels");
			var target = relsEntry == null
				? null
				: LoadXml(ReadEntry(relsEntry)).Root!.Elements(RelationshipsNamespace + "Relationship")
					.FirstOrDefault(r => FormatNamespaces.Any(ns =>
						r.Attribute("Type")?.Value == ns.NamespaceName + "/fixedrepresentation"))
					?.Attribute("Target")?.Value;

			return string.IsNullOrWhiteSpace(target) ? "FixedDocSeq.fdseq" : ResolvePartName(string.Empty, target);
		}

		private static List<PageInfo> GetPages(ZipArchive archive, out XNamespace format)
		{
			var fixedDocSeqPath = GetFixedDocumentSequencePath(archive);
			var fixedDocSeqEntry = FindEntry(archive, fixedDocSeqPath) ??
				throw new InvalidOperationException(
					$"The file is not a valid XPS or OpenXPS document: {fixedDocSeqPath} was not found.");

			using var seqStream = fixedDocSeqEntry.Open();
			var seqDoc = XDocument.Load(seqStream, LoadOptions.PreserveWhitespace);
			var rootName = seqDoc.Root!.Name;
			if (rootName.LocalName != "FixedDocumentSequence" || !FormatNamespaces.Contains(rootName.Namespace))
			{
				throw new InvalidOperationException(
					$"The file is not a valid XPS or OpenXPS document: {fixedDocSeqPath} contains {rootName}.");
			}
			format = rootName.Namespace;
			var documentRefs = seqDoc.Root.Elements(format + "DocumentReference");

			var pages = new List<PageInfo>();
			var index = 0;
			foreach (var docRef in documentRefs)
			{
				var docSource = docRef.Attribute("Source")?.Value;
				if (string.IsNullOrWhiteSpace(docSource))
				{
					continue;
				}

				var docPath = ResolvePartName(fixedDocSeqEntry.FullName, docSource);
				var docEntry = FindEntry(archive, docPath) ??
					throw new InvalidOperationException($"Document {docPath} was not found in the XPS package.");

				using var docStream = docEntry.Open();
				var doc = XDocument.Load(docStream, LoadOptions.PreserveWhitespace);
				var pageContents = doc.Root?.Elements(format + "PageContent") ?? Enumerable.Empty<XElement>();

				foreach (var pageContent in pageContents)
				{
					var pageSource = pageContent.Attribute("Source")?.Value;
					if (string.IsNullOrWhiteSpace(pageSource))
					{
						continue;
					}

					var pagePath = ResolvePartName(docPath, pageSource);
					pages.Add(new PageInfo(pagePath, index, docEntry.FullName));
					index++;
				}
			}

			return pages;
		}

		private static string GetDirectoryName(string path)
		{
			var lastSlash = path.LastIndexOf('/');
			if (lastSlash <= 0)
			{
				return string.Empty;
			}
			return path.Substring(0, lastSlash);
		}

		/// <summary>
		/// Resolves a reference found in a part to the name of the zip entry it refers to.
		/// References starting with '/' are relative to the package root, others to the part.
		/// </summary>
		private static string ResolvePartName(string sourcePartName, string reference)
		{
			var path = reference.Split('#')[0];
			var segments = new List<string>();
			if (!path.StartsWith('/'))
			{
				segments.AddRange(GetDirectoryName(sourcePartName).Split('/', StringSplitOptions.RemoveEmptyEntries));
			}

			foreach (var segment in path.Split('/', StringSplitOptions.RemoveEmptyEntries))
			{
				if (segment == "..")
				{
					if (segments.Count > 0)
					{
						segments.RemoveAt(segments.Count - 1);
					}
				}
				else if (segment != ".")
				{
					segments.Add(segment);
				}
			}

			return string.Join('/', segments);
		}

		//part names are case-insensitive
		private static ZipArchiveEntry? FindEntry(ZipArchive archive, string partName)
		{
			return archive.GetEntry(partName) ?? archive.Entries.FirstOrDefault(e =>
				string.Equals(e.FullName, partName, StringComparison.OrdinalIgnoreCase));
		}

		private static byte[] ReadEntry(ZipArchiveEntry entry)
		{
			using var stream = entry.Open();
			using var buffer = new MemoryStream();
			stream.CopyTo(buffer);
			return buffer.ToArray();
		}

		private static XDocument LoadXml(byte[] bytes)
		{
			using var stream = new MemoryStream(bytes);
			return XDocument.Load(stream, LoadOptions.PreserveWhitespace);
		}

		private static byte[] SaveXml(XDocument doc, byte[] originalBytes)
		{
			using var stream = new MemoryStream();
			var settings = new XmlWriterSettings
			{
				Encoding = DetectEncoding(originalBytes).Encoding,
				Indent = false,
				OmitXmlDeclaration = doc.Declaration == null
			};
			using (var writer = XmlWriter.Create(stream, settings))
			{
				doc.Save(writer);
			}
			return stream.ToArray();
		}

		//a leading '{' would start a markup extension, so XPS requires a "{}" prefix before it
		private static string EscapeUnicodeString(string text)
		{
			return text.StartsWith('{') ? "{}" + text : text;
		}

		private static string UnescapeUnicodeString(string value)
		{
			return value.StartsWith("{}", StringComparison.Ordinal) ? value.Substring(2) : value;
		}

		private static string FormatDouble(double value)
		{
			return value.ToString("G", CultureInfo.InvariantCulture);
		}

		private static void CopyEntry(ZipArchiveEntry sourceEntry, ZipArchive outputArchive)
		{
			using var sourceStream = sourceEntry.Open();
			var entry = outputArchive.CreateEntry(sourceEntry.FullName, CompressionLevel.Optimal);
			entry.LastWriteTime = sourceEntry.LastWriteTime;
			using var destStream = entry.Open();
			sourceStream.CopyTo(destStream);
		}

		private static void WriteEntry(ZipArchive outputArchive, string entryName, byte[] content, DateTimeOffset timestamp)
		{
			var entry = outputArchive.CreateEntry(entryName, CompressionLevel.Optimal);
			entry.LastWriteTime = timestamp;
			using var destStream = entry.Open();
			destStream.Write(content, 0, content.Length);
		}

		private static EncodingInfo DetectEncoding(byte[] bytes)
		{
			if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
			{
				return new EncodingInfo(new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
			}
			if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
			{
				return new EncodingInfo(new UnicodeEncoding(bigEndian: false, byteOrderMark: true));
			}
			if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF)
			{
				return new EncodingInfo(new UnicodeEncoding(bigEndian: true, byteOrderMark: true));
			}

			return new EncodingInfo(new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
		}

		private sealed class EncodingInfo
		{
			public Encoding Encoding { get; }

			public EncodingInfo(Encoding encoding)
			{
				Encoding = encoding;
			}
		}

		private void ValidatePath(string path, string argName, bool mustExist = false)
		{
			if (string.IsNullOrWhiteSpace(path))
			{
				throw new ArgumentNullException(argName);
			}

			if (mustExist && !File.Exists(path))
			{
				throw new ArgumentException($"{path} must exist", argName);
			}
		}
	}
}
