# xps-tools
[![CI](https://github.com/brunosaboia/xps-tools/actions/workflows/ci.yml/badge.svg?branch=master)](https://github.com/brunosaboia/xps-tools/actions/workflows/ci.yml?query=branch%3Amaster)

A tool written in C# for writing annotations on XPS documents

This tool tries to make it easy to write annotations to an existing [XPS file](https://en.wikipedia.org/wiki/Open_XML_Paper_Specification).
Both the original XPS format (`.xps`) and OpenXPS (`.oxps`, ECMA-388) are supported. The
format is detected from the content, and the output keeps it.

## Usage
```csharp
using Std.XpsTools;

var editor = new XpsEditor(new List<Annotation>
{
    new Annotation
    {
        Text = "Approved",
        PositionMethod = PositioningMethod.Absolute,
        Position = new Point(100, 100), // in 1/96 inch from the top left corner
        PageNumber = 0                  // the first page; leave it out for every page
    }
});

editor.ApplyAnnotations("source.xps", "output.xps");
```

## .NET 10
This version targets .NET 10 and runs cross-platform by updating XPS page markup directly.

```
dotnet run --project src/Annotator -- source.xps output.xps [fallback-font.ttf]
dotnet test
```

## Fonts
Annotations use fonts already embedded in the XPS package, including obfuscated
ones (`.odttf`). `FontName` is matched against them, and the first font used on the
page is the default.

Embedded fonts often contain only the characters the document already uses. If the
chosen font lacks some of an annotation's characters, another embedded font that has
them all is used instead. If there is none, `XpsEditor.FallbackFontPath` can name a
font file to embed, obfuscated as the format requires. Fonts marked as restricted or for
preview and print only are refused (check that the license allows embedding, too). Otherwise the annotation is
still written, and the problem is listed in `XpsEditor.Warnings`.

Documents using fonts licensed for preview and print only should not be edited. They are
still annotated, but `XpsEditor.Warnings` says so.

# License
This project is licensed under the [MIT License](https://github.com/brunosaboia/xps-tools/blob/master/LICENSE).
