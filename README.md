# PptxView

WinUI 3 / Windows App SDK library for viewing and editing PowerPoint presentations (PPTX now, PPT planned).

## Layout

- `src/PptxView` - the library
  - `Model/` framework-independent presentation model (EMU units)
  - `IO/PptxReader.cs` own OOXML reader (no third-party packages)
  - `Rendering/SlideRenderer.cs` Win2D slide drawing
  - `PptxViewControl.cs` the control: load, navigate, select, drag shapes
- `src/PptxView.Sample` - small app to open a .pptx and flip through slides

## Build

Windows only. Open `PptxView.sln` in Visual Studio 2022 with the Windows App SDK workload, or run `dotnet build`.
Package versions in the csproj files (Windows App SDK, Win2D) may need bumping to current releases.

## Status

Implemented: slide size and order, theme colours and fonts, placeholder geometry inheritance (slide, layout, master),
groups, pictures (PNG/JPEG/GIF/BMP/TIFF), rectangles/rounded rectangles/ellipses/lines, text runs with size/bold/italic/colour,
paragraph alignment, vertical anchor, shape selection and dragging.

Saving (`PptxWriter`, `PptxViewControl.SaveAsync`): copies the original package and rewrites only slide parts that changed,
editing only the affected shape elements, so unknown parts (themes, masters, charts, notes, media, extensions) survive
unchanged. Supported edits: move/resize/rotate, text changes (`Shape.SetText`, `PptxViewControl.SetSelectedText`), delete shape.
Not yet written back: new shapes, slide add/remove/reorder, geometry changes to shapes inside groups.

Not yet: interactive text editing, resize/rotate handles, undo/redo, bullets and indents, tables, charts, SmartArt,
gradients (first stop only), EMF/WMF images, custom geometry, shape styles (`p:style`), flips, PPT (binary) reader.
