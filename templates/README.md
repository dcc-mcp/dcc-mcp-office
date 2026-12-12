# Brand template packages

`deck.compile` resolves `brand://` URIs to validated, materialized packages.
The Host advertises exactly those packages in
`capability_manifest.template_packages`; an advertised URI is therefore
executable, not just a catalog entry.

## Install and select

Folder packages are discovered recursively from:

1. each repeatable `--template-dir=<path>` argument;
2. the release bundle's `templates/` directory;
3. `%LOCALAPPDATA%\dcc-mcp\office-templates`.

The process working directory is never searched. To use the repository's
example during development:

```powershell
dcc-office-host.exe --app=powerpoint --openxml-only --template-dir=templates
```

Then pass `"template":"brand://dcc-mcp/studio-light"` to `deck.compile`, or
set `template.uri` in the Deck IR. An unknown or invalid package is refused.

## Package contract

Each package directory contains `package.json` conforming to
[`package.schema.json`](./package.schema.json). It pins a semantic version,
maps public semantic layout names to built-in renderers, and may override the
inherited master, layout, theme, slide, notes, style, and logo files. Paths
must remain inside the package; absolute paths, traversal, and escaping
symlinks are refused.

The complete renderer set is:

```text
title_cover section_cover two_columns comparison timeline kpi_dashboard
technical_architecture image_left_text_right image_grid closing bullets
```

`presentations/studio-light` is a working external package. It inherits the
default skeleton and media while replacing the palette, fonts, semantic
layout map, and brand name. Copy it outside the release bundle to create a
package that can be updated without rebuilding the Host.

## Catalog

`registry.json` is the release catalog used by documentation and packaging.
Runtime discovery is package-driven and the handshake is the authoritative
materialized capability surface, preventing a stale catalog from promising an
unavailable template.

The `documents/`, `workbooks/`, and `diagrams/` directories are reserved for
future package kinds; they are not current runtime capabilities.

## Studio presentation assets

DCC-MCP artwork, Studio `0.2.0-rc.1` (candidate, 2026-12-12, sRGB).
The source snapshot is identified by SHA-256 because the Studio files were
local at export time. No artwork checkout is required at runtime.

Studio filenames identify the **background**. Packaged filenames identify
the **foreground**. The light master produces `logo-dark.png`,
and the dark master produces `logo-light.png`.

The Open XML project embeds both PNGs through `Templates/*`. The default dark
canvas uses light ink. Inherited packages select the foreground from the
background's relative luminance. An explicit `media.logo` takes precedence.
The cover and closing keep their original picture frames, IDs and relationship
target `ppt/media/logo-light.png` for either foreground. The built-in masters
are letterboxed within those frames. Custom artwork retains its own fill behavior.

The default and `studio-light` packages use the corresponding Studio themes.
Background, soft background, panel, accents, text, muted and ghost use
`canvas`, `inset`, `panel`, `action`, `success`, `text`, `secondary` and `line`.
Column labels select Studio ink or white against each accent independently.
Momentum Cobalt uses light `focus` for its secondary accent to keep small
numbers and reversed labels legible. The named gallery themes retain their
individual palettes. Historical showcase artifacts are frozen captures.

### Reproduce the export

Use the artwork checkout's `@resvg/resvg-js` 2.6.2. Keep the original
`0 0 361 96` viewBox, paths and colors. Center the whole design on a
transparent 900 × 400 canvas. Run from this repository's root in PowerShell
with `$artwork` set to the source checkout.

```powershell
@'
const fs = require('node:fs');
const path = require('node:path');
const root = path.resolve(process.argv[2]);
const { Resvg } = require('node:module').createRequire(path.join(root, 'package.json'))('@resvg/resvg-js');
for (const [canvas, ink] of [['light', 'dark'], ['dark', 'light']]) {
  const source = path.join(root, 'studio/brand/family/dcc-mcp-wordmark-' + canvas + '.svg');
  const svg = fs.readFileSync(source, 'utf8').replace('width="361" height="96"',
    'width="900" height="400" preserveAspectRatio="xMidYMid meet"');
  const png = new Resvg(svg, {font: {loadSystemFonts: false}}).render();
  if (png.width !== 900 || png.height !== 400) throw Error('Check master registration');
  fs.writeFileSync('dotnet/Office.Automation.OpenXml/Templates/logo-' + ink + '.png', png.asPng());
}
'@ | node - $artwork
```

### Source and export checksums

| File | SHA-256 |
| --- | --- |
| `studio/system.json` | `4eabbf54ad9cc758b91e0524cc709a6cc261ec1eef07ad50be9ffad635d2aa5d` |
| `studio/brand/family/dcc-mcp-wordmark-light.svg` | `2723442c48e3275de73e3fcbfd59103cc1592cddebe963fe47af4d95b0ea7fd1` |
| `studio/brand/family/dcc-mcp-wordmark-dark.svg` | `d21dd3e0d2a85cd50b347a368309bffb54909a38f5a6fe6b83d1979cc473bea1` |
| `dotnet/Office.Automation.OpenXml/Templates/logo-dark.png` | `ddf673a1f2bfb0a7c9969f18d73b0a06675ea2e7135ecc845e7c8dadb0b959b5` |
| `dotnet/Office.Automation.OpenXml/Templates/logo-light.png` | `afbc488f1710e8f2b68830ede2fa5bffa263ed5a0f8ff47ae47dd17fd344de43` |
