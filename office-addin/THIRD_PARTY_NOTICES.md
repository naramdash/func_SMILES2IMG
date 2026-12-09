# Third-Party Open Source Components & Notices

**func_SMILES2IMG (Excel · Word · PowerPoint)**  
Author: **KimJuho ([@naramdash](https://github.com/naramdash))**  
Repository: [https://github.com/naramdash/func_SMILES2IMG](https://github.com/naramdash/func_SMILES2IMG)  
Documentation: [https://naramdash.github.io/func_SMILES2IMG/](https://naramdash.github.io/func_SMILES2IMG/)  
Primary License: [MIT License](../LICENSE)

---

This software incorporates or connects with the following open-source and third-party software components. We gratefully acknowledge the authors and contributors of these projects. Their respective license terms, copyrights, and notices apply:

## Component Summary

| Component | Version | License | Authors / Organization | Website / Repository |
| :--- | :--- | :--- | :--- | :--- |
| **RDKit** *(Native Clang Build)* | 2026.09.3 | [BSD-3-Clause](https://opensource.org/licenses/BSD-3-Clause) | Greg Landrum & RDKit Contributors | [github.com/rdkit/rdkit](https://github.com/rdkit/rdkit) |
| **EPAM Ketcher** | 3.21.0 | [Apache-2.0](https://www.apache.org/licenses/LICENSE-2.0) | EPAM Systems, Inc. | [github.com/epam/ketcher](https://github.com/epam/ketcher) |
| **EPAM Indigo & Indigo.Net** | 1.49.0 | [Apache-2.0](https://www.apache.org/licenses/LICENSE-2.0) | EPAM Systems, Inc. | [github.com/epam/Indigo](https://github.com/epam/Indigo) |
| **Mol\* 3D Viewer** | 5.13.1 | [Apache-2.0](https://www.apache.org/licenses/LICENSE-2.0) / MIT | Mol\* Contributors | [github.com/molstar/molstar](https://github.com/molstar/molstar) |
| **IUPAC InChI Toolkit** | 1.07.3 | [IUPAC/InChI-Trust #1.0](https://www.inchi-trust.org/download/104/LICENCE.pdf) | IUPAC & InChI Trust Limited | [inchi-trust.org](https://www.inchi-trust.org) |
| **Boost C++ Headers** | 1.87.0 | [BSL-1.0](https://www.boost.org/LICENSE_1_0.txt) | Boost Contributors | [boost.org](https://www.boost.org) |
| **RingDecomposerLib** | 1.1.3 | [BSD-3-Clause](https://opensource.org/licenses/BSD-3-Clause) | Matthias Rarey / University of Hamburg | [github.com/rareylab/RingDecomposerLib](https://github.com/rareylab/RingDecomposerLib) |
| **Excel-DNA & IntelliSense**| 1.9.0 | [zlib](https://licenses.nuget.org/Zlib) / [MIT](https://licenses.nuget.org/MIT) | Govert van Drimmelen | [github.com/Excel-DNA/ExcelDna](https://github.com/Excel-DNA/ExcelDna) |
| **Microsoft.Web.WebView2** | 1.0.4370.26 | [Microsoft Software License](https://developer.microsoft.com/en-us/microsoft-edge/webview2/) | Microsoft Corporation | [developer.microsoft.com/webview2](https://developer.microsoft.com/en-us/microsoft-edge/webview2/) |
| **System.Drawing.Common** | 4.7.2 | [MIT](https://licenses.nuget.org/MIT) | .NET Foundation and Contributors | [github.com/dotnet/runtime](https://github.com/dotnet/runtime) |

---

## Detailed Component Notices & Licenses

### 0. RDKit (Native Clang Build — `smiles2img_rdkit.dll`)
* **Project:** Open-source cheminformatics toolkit for physicochemical descriptors, SMARTS substructure matching, canonical SMILES, and InChI integration
* **Copyright:** Copyright (c) 2006-2026 Greg Landrum and other RDKit contributors
* **License:** BSD 3-Clause License (statically linked with Boost 1.87.0 header-only templates under BSL-1.0, RingDecomposerLib v1.1.3 under BSD 3-Clause, and IUPAC InChI v1.07.3)
* **Repository:** https://github.com/rdkit/rdkit

```
Redistribution and use in source and binary forms, with or without modification,
are permitted provided that the following conditions are met:

  * Redistributions of source code must retain the above copyright notice,
    this list of conditions and the following disclaimer.
  * Redistributions in binary form must reproduce the above copyright notice,
    this list of conditions and the following disclaimer in the documentation
    and/or other materials provided with the distribution.
  * Neither the name of the copyright holder nor the names of its contributors
    may be used to endorse or promote products derived from this software
    without specific prior written permission.

THIS SOFTWARE IS PROVIDED BY THE COPYRIGHT HOLDERS AND CONTRIBUTORS "AS IS"
AND ANY EXPRESS OR IMPLIED WARRANTIES, INCLUDING, BUT NOT LIMITED TO, THE
IMPLIED WARRANTIES OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR PURPOSE ARE
DISCLAIMED.
```

---

### 1. EPAM Ketcher
* **Project:** Standalone 2D Chemical Structure Editor & KET format serializer
* **Copyright:** Copyright (c) 2011-2024 EPAM Systems, Inc.
* **License:** Apache License, Version 2.0
* **Repository:** https://github.com/epam/ketcher

```
Licensed under the Apache License, Version 2.0 (the "License");
you may not use this file except in compliance with the License.
You may obtain a copy of the License at

    http://www.apache.org/licenses/LICENSE-2.0

Unless required by applicable law or agreed to in writing, software
distributed under the License is distributed on an "AS IS" BASIS,
WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
See the License for the specific language governing permissions and
limitations under the License.
```

---

### 2. EPAM Indigo & Indigo.Net
* **Project:** 2D molecular layout generator, PNG/SVG structure rasterizer, and Ketcher KET JSON bridge
* **Copyright:** Copyright (c) 2009-2024 EPAM Systems, Inc.
* **License:** Apache License, Version 2.0
* **Repository:** https://github.com/epam/Indigo
* **Notice regarding Microsoft Visual C++ Runtime:**
  Indigo.Net bundles Microsoft Visual C++ runtime DLLs (`vcruntime140.dll`, `msvcp140.dll`). Their respective Microsoft license terms apply and they are not relicensed under Apache-2.0.

---

### 3. Mol* (Molstar)
* **Project:** Macromolecular 3D Visualization library for PDB, mmCIF, and AlphaFold structures
* **Copyright:** Copyright (c) 2018-2024 Mol* contributors
* **License:** Apache License, Version 2.0
* **Repository:** https://github.com/molstar/molstar

---

### 4. IUPAC InChI Toolkit
* **Project:** International Chemical Identifier (InChI) library and InChIKey generator
* **Copyright:** Copyright (c) IUPAC and InChI Trust Limited
* **License:** IUPAC/InChI-Trust Licence #1.0
* **Website:** https://www.inchi-trust.org

```
IUPAC/InChI-Trust Licence No. 1.0 for the International Chemical Identifier (InChI)
Software ("the Software")

The Software is distributed by the IUPAC and InChI Trust on an "AS IS" basis,
WITHOUT WARRANTY OF ANY KIND, either express or implied, including, without
limitation, warranties that the Software is free of defects, merchantable, fit for
a particular purpose or non-infringing. The entire risk as to the quality and
performance of the Software is with you.
```

---

### 5. Excel-DNA & Excel-DNA IntelliSense
* **Project:** .NET integration framework for Microsoft Excel C-API Add-ins
* **Copyright:** Copyright (c) 2005-2024 Govert van Drimmelen
* **License:** zlib License / MIT License
* **Repository:** https://github.com/Excel-DNA/ExcelDna

```
This software is provided 'as-is', without any express or implied
warranty. In no event will the authors be held liable for any damages
arising from the use of this software.

Permission is granted to anyone to use this software for any purpose,
including commercial applications, and to alter it and redistribute it
freely, subject to the following restrictions:

1. The origin of this software must not be misrepresented; you must not
   claim that you wrote the original software. If you use this software
   in a product, an acknowledgment in the product documentation would be
   appreciated but is not required.
2. Altered source versions must be plainly marked as such, and must not be
   misrepresented as being the original software.
3. This notice may not be removed or altered from any source distribution.
```

---

### 6. Microsoft.Web.WebView2
* **Project:** Chromium-based native webview runtime control
* **Copyright:** Copyright (c) Microsoft Corporation
* **License:** Microsoft Software License Terms
* **Website:** https://developer.microsoft.com/en-us/microsoft-edge/webview2/

---

### 7. System.Drawing.Common
* **Project:** GDI+ graphics primitives for .NET
* **Copyright:** Copyright (c) .NET Foundation and Contributors
* **License:** MIT License
* **Repository:** https://github.com/dotnet/runtime
