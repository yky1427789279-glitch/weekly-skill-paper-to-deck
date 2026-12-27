# Licenses and attribution

## This package

`weekly-skill` (SKILL.md, scripts/ppt.py, scripts/local_baseline.py, scripts/sslib/*.py except
`static_qa.py`, references/*, examples/*, README.md, SUBMISSION.md, CHANGELOG.md) is released
under the MIT License:

```
MIT License

Copyright (c) 2026 weekly-skill authors

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
```

## Adapted material

`scripts/sslib/static_qa.py` is adapted from `scripts/qa_pptx.py` of the reference skill
`academic-ppt-cn` (supplied with the sibling task `ppt-6ad93034`). Issue codes, QA profiles and
static checks are kept; adaptations: package-relative import and `Path` coercion. None of the
reference's binary assets, Node scripts or design-studio workflows are included. The reference
package ships no license file; if a different license applies to that file, it supersedes the
MIT statement above for `static_qa.py`.

The narrative presets, evidence-asset handling modes, CJK typography and visible-text rules of
`academic-ppt-cn` informed `references/story-and-layout.md`. The runtime contract, evidence
index, numeric audit, deck.json converter, rendering checks and documentation were written for
this package.

## Runtime dependencies (not bundled)

| Dependency | Purpose | License (upstream) |
|---|---|---|
| python-pptx | PPTX read/write | MIT |
| PyMuPDF (`pymupdf`) | PDF text, images, fonts, previews | AGPL-3.0 / commercial (used as an installed runtime tool) |
| Pillow | PNG previews, montage | HPND |
| PyYAML | strict frontmatter validation (`check-package`) | MIT |
| python-docx, openpyxl | DOCX/XLSX sources (optional) | MIT |
| LibreOffice (`soffice`) | PDF export (external process) | MPL-2.0 |

No third-party code is vendored in this package; all dependencies are invoked from the runtime
environment.
