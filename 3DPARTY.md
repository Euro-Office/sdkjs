## Third-party

Each entry names the licence, its text in `LICENSES/` (taken from the library's source at the version the build uses) and that source.

Vendored copies in `vendor/`, built into the editors. Not tracked by Renovate, update by hand:

- delta.js ([MIT](LICENSES/LicenseRef-delta.txt), [8511c61](https://github.com/znerol/node-delta/blob/8511c614787d/LICENSE), Myers LCS from node-delta, version unknown; the licence file is unchanged since that commit)
- easysax.js ([MIT](LICENSES/LicenseRef-easysax.txt), [0aad5dd](https://github.com/vflash/easysax/blob/0aad5dd15e1f/LICENSE), EasySAX, version unknown, vendored in 2017 and heavily extended (StaxParser, XML reader/writer contexts); the licence file as it stood from 2014 to 2025)
- iscroll.js ([MIT](LICENSES/LicenseRef-iscroll.txt), [v5.2.0](https://github.com/cubiq/iscroll/blob/v5.2.0/LICENSE), iScroll)
- gifuct-js/ ([MIT](LICENSES/LicenseRef-gifuct-js.txt), [1e2d583](https://github.com/matt-way/gifuct-js/blob/1e2d583c3430/LICENSE), gifuct-js, version unknown, modified (IIFE, `GIFUCT` namespace); the only version of the licence file)

Derived code outside `vendor/`, shipped with the editors:

- path-boolean.js ([MIT](LICENSES/LicenseRef-paperjs.txt), [v0.12.17](https://github.com/paperjs/paper.js/blob/v0.12.17/LICENSE.txt), paper.js 0.12.17, boolean path operations adapted in `common/Drawings/Format/path-boolean.js`)
