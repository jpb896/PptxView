# PptxView

WinUI 3 / Windows App SDK library for viewing and editing PowerPoint presentations (PPTX now, PPT planned).

## Layout

- `src/PptxView.Core` - plain `net8.0`, no UI dependencies (builds and tests on any OS)
  - `Model/` presentation model (EMU units)
  - `IO/PptxReader.cs` own OOXML reader (no third-party packages)
  - `IO/PptxWriter.cs` writer that preserves everything it does not edit
- `src/PptxView` - the WinUI 3 library (references Core)
  - `Rendering/SlideRenderer.cs` Win2D slide drawing
  - `PptxViewControl.cs` the control: load, save, navigate, select, move, resize, edit text
- `src/PptxView.Sample` - small app to open a .pptx, edit it and save it
- `src/PptxView.Tests` - xUnit tests for the reader and writer; they build a PPTX in memory, no fixtures needed
  (`dotnet test src/PptxView.Tests` works on Windows, Linux and macOS)

## Using the control

Click to select, drag to move, drag the eight grips to resize, arrow keys to nudge (Shift = 10x),
Delete to remove, double-click / F2 / Enter to edit text in place (Ctrl+Enter or clicking away commits, Esc cancels).
Rotated shapes can be moved and edited but not resized yet.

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

Not yet: rotate handle, per-run formatting while editing, undo/redo, bullets and indents, tables, charts, SmartArt,
gradients (first stop only), EMF/WMF images, custom geometry, shape styles (`p:style`), flips, PPT (binary) reader.
