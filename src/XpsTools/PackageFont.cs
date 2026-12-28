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

		public PackageFont(string partName, byte[] data)
		{
			PartName = partName;
			_font = TryLoad(Deobfuscate(partName, data));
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

			var key = Convert.FromHexString(guid.ToString("N"));
			var result = (byte[])data.Clone();
			for (var i = 0; i < 32; i++)
			{
				result[i] ^= key[15 - (i % 16)];
			}
			return result;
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
