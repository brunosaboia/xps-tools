using Std.XpsTools;

namespace Annotator
{
	static class Program
	{
		/// <summary>
		/// Writes sample annotations to an XPS file.
		/// Usage: Annotator [source.xps output.xps [fallback-font.ttf]]
		/// Without arguments, the file in TestFiles is used.
		/// </summary>
		static int Main(string[] args)
		{
			if (args.Length == 1 || args.Length > 3)
			{
				Console.Error.WriteLine("Usage: Annotator [source.xps output.xps [fallback-font.ttf]]");
				return 1;
			}

			var editor = new XpsEditor(new List<Annotation>
			{
				//create a single annotation on the first page in blue, bold and italics
				//at fixed position 37, 240
				new Annotation
				{
					ForegroundColor = Colors.Blue,
					PositionMethod = PositioningMethod.Absolute,
					Position = new Point(37, 240),
					Text = "TestXpsTools",
					TextSize = 15,
					IsItalic = true,
					FontWeight = FontWeights.Bold,
					PageNumber = 0
				},

                //create annotation in each page
				new Annotation
				{
					ForegroundColor = Colors.Brown,
					PositionMethod = PositioningMethod.Absolute,
					Position = new Point(150, 170),
					Text = "Writing XPS files is fun",
					TextSize = 25
				}
			});

			try
			{
				if (args.Length == 3)
				{
					editor.FallbackFontPath = args[2];
				}

				var source = args.Length > 0 ? args[0] : Path.Combine(FindTestFiles(), "Office2007_EUROTEST.xps");
				var output = args.Length > 0 ? args[1] : Path.Combine(FindTestFiles(), "Office2007_EUROTEST-modified.xps");

				var count = editor.ApplyAnnotations(source, output);
				foreach (var warning in editor.Warnings)
				{
					Console.Error.WriteLine($"Warning: {warning}");
				}
				Console.WriteLine($"Annotated {count} page(s): {output}");
				return 0;
			}
			catch (Exception ex)
			{
				Console.Error.WriteLine($"Error saving {ex.Message}");
				return 1;
			}
		}

		private static string FindTestFiles()
		{
			for (var dir = new DirectoryInfo(AppContext.BaseDirectory); dir != null; dir = dir.Parent)
			{
				var candidate = Path.Combine(dir.FullName, "TestFiles");
				if (Directory.Exists(candidate))
				{
					return candidate;
				}
			}
			throw new DirectoryNotFoundException("The TestFiles folder was not found.");
		}
	}
}
