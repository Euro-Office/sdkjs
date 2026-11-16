## Third-party

Each entry names the licence, its text in `LICENSES/` (taken from the library's source at the version the build uses) and that source.

Vendored copies in `vendor/`, built into the editors. Not tracked by Renovate, update by hand:

- delta.js ([MIT](LICENSES/LicenseRef-delta.txt), [8511c61](https://github.com/znerol/node-delta/blob/8511c614787d/LICENSE), Myers LCS from node-delta, version unknown; the licence file is unchanged since that commit)
- easysax.js ([MIT](LICENSES/LicenseRef-easysax.txt), [0aad5dd](https://github.com/vflash/easysax/blob/0aad5dd15e1f/LICENSE), EasySAX, version unknown, vendored in 2017 and heavily extended (StaxParser, XML reader/writer contexts); the licence file as it stood from 2014 to 2025)
- iscroll.js ([MIT](LICENSES/LicenseRef-iscroll.txt), [v5.2.0](https://github.com/cubiq/iscroll/blob/v5.2.0/LICENSE), iScroll)
- gifuct-js/ ([MIT](LICENSES/LicenseRef-gifuct-js.txt), [1e2d583](https://github.com/matt-way/gifuct-js/blob/1e2d583c3430/LICENSE), gifuct-js, version unknown, modified (IIFE, `GIFUCT` namespace); the only version of the licence file)

Derived code outside `vendor/`, shipped with the editors (`sha256.js` is bundled, `path-boolean-min.js` is copied to the deploy and loaded at runtime). The files carry only the Ascensio header, so the MIT notice lives here:

- sha256.js ([MIT](LICENSES/LicenseRef-js-sha256.txt), [v0.9.0](https://github.com/emn178/js-sha256/blob/v0.9.0/LICENSE.txt), `common/digest/sha256.js`: SHA-256 from js-sha256, origin verified by code match, 0.9.0 by code markers, trimmed (no module wrapper, `getResult()` added))
- path-boolean.js ([MIT](LICENSES/LicenseRef-paperjs.txt), [v0.12.17](https://github.com/paperjs/paper.js/blob/v0.12.17/LICENSE.txt), `common/Drawings/Format/path-boolean.js` and its Closure output `path-boolean-min.js`: path boolean operations ported from paper.js, origin verified by code match, 0.12.x (0.12.4 or later, exact version unknown), restructured into prototypes)

### WebAssembly engines

Compiled from [Euro-Office/core](https://github.com/Euro-Office/core) with Emscripten and committed as `.wasm` plus JS glue. The libraries below are the third-party sources compiled in according to the build config named for each engine. They were not verified against the committed binaries, which may come from an older core build. Licences: [core 3DPARTY.md](https://github.com/Euro-Office/core/blob/main/3DPARTY.md); entries marked (\*) are not listed there yet (core lists zlib-ng and minizip-ng, not zlib 1.2.11).

| Engine | Build config in core | Third-party code |
| :----- | :------------------- | :--------------- |
| `pdf/src/engine/` (drawingfile, PDF/XPS/DjVu viewer) | `DesktopEditor/graphics/pro/js/drawingfile.json` | FreeType 2.10.4, ICU, Crypto++, OpenJPEG, CxImage with its own libjpeg copy (core lists libjpeg-turbo), libpng, libtiff, JasPer (\*), libmng (\*), libpsd (\*) and libdcr (\*), jbig2enc with Leptonica, xpdf-derived PDF reader (\*), DjVuLibre, Anti-Grain Geometry 2.4 (\*), zlib 1.2.11 with minizip (\*), libxml2 |
| `common/libfont/engine/` (fonts) | `DesktopEditor/fontengine/js/libfont.json` | FreeType 2.10.4, HarfBuzz, hyphen, Brotli (decoder), CxImage with libjpeg, libpng and libtiff, Anti-Grain Geometry 2.4 (\*), zlib 1.2.11 with minizip (\*) |
| `common/zlib/engine/` (zlib) | `OfficeUtils/js/zlib_image.json` (the committed binary contains libpng, libjpeg and libtiff strings, so not the plain `zlib.json`) | zlib 1.2.11 with minizip (\*), CxImage with libjpeg, libpng and libtiff |
| `common/spell/spell/` (spell) | `Common/3dParty/hunspell/hunspell.json` | Hunspell |
| `common/hash/hash/` (engine) | `DesktopEditor/xmlsec/src/wasm/hash/hash.json` | OpenSSL (SHA, MD2, MD4, MD5, RIPEMD, Whirlpool) |
