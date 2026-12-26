# Morph.Blazor.Pdf

PDF output for [Morph.Blazor](/src/Morph.Blazor/readme.md): adds **PDF** to the formats its converter and its
editor write, entirely in the browser.

It is a package of its own because PDFs are written by [Krilla](https://www.nuget.org/packages/Krilla/), a
native library, and a WebAssembly app can only use one that is linked into its own `.wasm`. That makes the
app a native build, which needs the `wasm-tools` workload and adds about 4.7 MB to the runtime the browser
downloads (1.7 MB gzipped). An app that only views or edits documents references Morph.Blazor alone and has
none of it. Printing and the viewer's pages are not PDF, and need nothing from this package.

## Install

```
dotnet add package Morph.Blazor.Pdf
```

## Set up

Two things, in an app already [set up for Morph.Blazor](/src/Morph.Blazor/readme.md#set-up):

1. Add PDF to what Morph writes:

    ```csharp
    builder.Services.AddMorph();
    builder.Services.AddMorphPdf();
    ```

2. Make the app a native build, in its project file:

    ```xml
    <PropertyGroup>
      <WasmBuildNative>true</WasmBuildNative>
    </PropertyGroup>
    ```

    with the workload installed, on CI too:

    ```
    dotnet workload install wasm-tools
    ```

    Set, a missing workload is a build error. Left unset, an app built without the workload builds with a
    warning, runs, and fails on its first PDF with "krilla_capi could not be loaded". With `WasmBuildNative`
    set to `false` it fails the same way, with no warning.

`MorphConverter`'s picker and `MorphEditor`'s File menu then offer PDF. In code, `ConversionService.ToPdf` and
`BuildDownload` write one, and `ConversionService.WritableFormats` has it. `AddMorphPdf` holds for the whole
process, as `ConversionService` does.

## Coming from Morph.Blazor 1.33 and earlier

PDF was part of Morph.Blazor. Nothing has been renamed, so an app that writes PDFs takes the two steps above
and changes no other code. An app that does not add this package:

- is not offered PDF by `MorphConverter` and `MorphEditor`, and `ConversionService.WritableFormats` has no PDF
  in it. `OutputFormat.Pdf` is still there, and `ConversionService.Find` still describes it;
- gets an `InvalidOperationException` naming this package from `ConversionService.ToPdf`, and from
  `BuildDownload` with `OutputFormat.Pdf`. `MorphConverter` shows it as an error when `InitialTarget` or
  `Formats` asks for PDF;
- has no `Morph.Pdf` through Morph.Blazor. Code calling `PdfDocumentConverter` or `ExportToPdf` itself
  references [`Morph.Pdf`](https://www.nuget.org/packages/Morph.Pdf/);
- needs no `wasm-tools` workload on Morph's account, and can drop a `WasmBuildNative` of `false` that was
  there to keep Krilla out. Dropped, and with the workload installed, the SDK relinks a trimmed Release
  publish as it does any Blazor app's, which without Krilla makes the runtime smaller rather than larger; left
  in, the runtime is the SDK's own, 3.15 MB.
