using System.Buffers.Binary;
using System.Text;
using SixLabors.Fonts;
using SixLabors.Fonts.Unicode;

namespace Std.XpsTools
{
	/// <summary>
	/// A font stored in (or about to be added to) an XPS package.
	/// </summary>
	internal sealed class PackageFont
	{
		private const int Restricted = 0x0002;
		private const int PreviewAndPrint = 0x0004;
		private const int Editable = 0x0008;
		private const int BitmapOnly = 0x0200;

		private readonly Font? _font;

		public string PartName { get; }
		public string Uri => "/" + PartName;
		public string? FamilyName => _font?.Family.Name;
		public bool IsBold => _font?.IsBold ?? false;
		public bool IsItalic => _font?.IsItalic ?? false;

		/// <summary>
		/// False when the font data could not be parsed, in which case
		/// its name and the characters it contains are unknown.
		/// </summary>
		public bool IsReadable => _font != null;

		/// <summary>
		/// True when documents using the font must not be edited.
		/// </summary>
		public bool IsPreviewAndPrintOnly { get; }

		public PackageFont(string partName, byte[] data)
		{
			PartName = partName;
			var fontData = Deobfuscate(partName, data);
			_font = TryLoad(fontData);

			//when several rights are declared, the least restrictive applies
			var rights = GetEmbeddingRights(fontData);
			IsPreviewAndPrintOnly = (rights & PreviewAndPrint) != 0 && (rights & Editable) == 0;
		}

		/// <summary>
		/// Embedded fonts are usually subsets, so a character may well be absent.
		/// </summary>
		public bool HasCharacter(Rune character)
		{
			return _font != null &&
				_font.TryGetGlyphs(new CodePoint(character.Value), out var glyphs) &&
				glyphs.Count > 0 &&
				glyphs[0].GlyphMetrics.GlyphType != GlyphType.Fallback;
		}

		public bool Covers(string text)
		{
			return IsReadable && text.EnumerateRunes().All(HasCharacter);
		}

		private static Font? TryLoad(byte[] data)
		{
			try
			{
				using var stream = new MemoryStream(data);
				var family = new FontCollection().Add(stream);
				return family.CreateFont(12, family.GetAvailableStyles().First());
			}
			catch
			{
				//best-effort font inspection; the font is reported as not readable
				return null;
			}
		}

		/// <summary>
		/// XPS obfuscates fonts by XORing the first 32 bytes with the
		/// GUID used as the part's file name, in reverse byte order.
		/// </summary>
		private static byte[] Deobfuscate(string partName, byte[] data)
		{
			if (data.Length < 32 || HasFontSignature(data) ||
				!Guid.TryParse(Path.GetFileNameWithoutExtension(partName), out var guid))
			{
				return data;
			}

			return ApplyObfuscation(guid, data);
		}

		/// <summary>
		/// Obfuscates a font, or restores an obfuscated one.
		/// </summary>
		public static byte[] ApplyObfuscation(Guid guid, byte[] data)
		{
			var key = Convert.FromHexString(guid.ToString("N"));
			var result = (byte[])data.Clone();
			for (var i = 0; i < 32; i++)
			{
				result[i] ^= key[15 - (i % 16)];
			}
			return result;
		}

		/// <summary>
		/// Fonts for preview and print only are refused too, because
		/// documents using them must not be edited.
		/// </summary>
		public static bool AllowsEmbedding(byte[] data)
		{
			var rights = GetEmbeddingRights(data);
			return (rights & BitmapOnly) == 0 &&
				((rights & (Restricted | PreviewAndPrint)) == 0 || (rights & Editable) != 0);
		}

		/// <summary>
		/// Reads the embedding rights declared by the font (fsType in its OS/2 table).
		/// Zero, which means no restrictions, is also returned when there are none declared.
		/// </summary>
		private static int GetEmbeddingRights(byte[] data)
		{
			if (data.Length < 12)
			{
				return 0;
			}

			var tableCount = BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan(4));
			for (var i = 0; i < tableCount && 28 + (i * 16) <= data.Length; i++)
			{
				var record = data.AsSpan(12 + (i * 16), 16);
				if (record[..4].SequenceEqual("OS/2"u8))
				{
					var position = BinaryPrimitives.ReadUInt32BigEndian(record[8..]) + 8L;
					return position + 2 <= data.Length
						? BinaryPrimitives.ReadUInt16BigEndian(data.AsSpan((int)position))
						: 0;
				}
			}
			return 0;
		}

		private static bool HasFontSignature(byte[] data)
		{
			ReadOnlySpan<byte> signature = data.AsSpan(0, 4);
			return signature.SequenceEqual(new byte[] { 0, 1, 0, 0 }) ||
				signature.SequenceEqual("OTTO"u8) ||
				signature.SequenceEqual("true"u8) ||
				signature.SequenceEqual("ttcf"u8);
		}
	}
}
