# Third-party notices

XLibur includes code from the projects listed below. Each is used under the licence shown.

## dotnet/runtime

The zip package that a save of a loaded workbook edits is ported from `System.IO.Packaging` in
[dotnet/runtime](https://github.com/dotnet/runtime) v10.0.0, and changed for XLibur:

- `src/XLibur/Excel/IO/Packaging/XLZipPackage.cs`, from `ZipPackage.cs`
- `src/XLibur/Excel/IO/Packaging/OpcContentTypes.cs`, from `ZipPackage.cs`
- `src/XLibur/Excel/IO/Packaging/XLZipPackagePart.cs`, from `ZipPackagePart.cs`, `ZipStreamManager.cs`
  and `ZipWrappingStream.cs`

```
The MIT License (MIT)

Copyright (c) .NET Foundation and Contributors

All rights reserved.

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

## zlib

`ZipCrc32.Combine` in `src/XLibur/Excel/IO/Packaging/ZipCrc32.cs` follows the method of
`crc32_combine` in [zlib](https://zlib.net), written again in C#.

```
Copyright (C) 1995-2024 Jean-loup Gailly and Mark Adler

This software is provided 'as-is', without any express or implied
warranty.  In no event will the authors be held liable for any damages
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
