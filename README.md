# xps-tools
[![CI](https://github.com/brunosaboia/xps-tools/actions/workflows/ci.yml/badge.svg?branch=master)](https://github.com/brunosaboia/xps-tools/actions/workflows/ci.yml?query=branch%3Amaster)

> [!IMPORTANT]
> This project is no longer maintained. For .NET, use
> [OfficeIMO.Xps](https://www.nuget.org/packages/OfficeIMO.Xps) instead: it reads, edits and
> writes both XPS and OpenXPS, and is also MIT licensed and cross-platform.
>
> Two things xps-tools does are not built into it: placing text relative to text already on
> the page, and choosing an embedded font that contains the characters needed. The code here
> stays available for that. Unpublished NuGet packaging work is on the `feat/nuget-package` branch.

A tool written in C# for writing annotations on XPS documents

This tool tries to make it easy to write annotations to an existing [XPS file](https://en.wikipedia.org/wiki/Open_XML_Paper_Specification).
Both the original XPS format (`.xps`) and OpenXPS (`.oxps`, ECMA-388) are supported. The
format is detected from the content, and the output keeps it.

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
This project is licensed under the [MIT License](LICENSE).
