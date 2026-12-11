#!/bin/bash
# 以 Mono mcs 編譯為 Windows .NET Framework 4.x 的單一 exe
set -e
mkdir -p release
mcs -nologo -target:winexe -platform:anycpu -optimize+ -win32icon:src/app.ico -codepage:utf8 \
 -r:System.Windows.Forms -r:System.Drawing -r:System.IO.Compression -r:System.IO.Compression.FileSystem -r:System.Xml -r:System.Xml.Linq \
 -out:release/ChecklistFiller.exe src/App.cs src/Core.cs src/Pdf.cs src/GasTable.cs src/Updater.cs
mv release/ChecklistFiller.exe "release/Checklist填表工具.exe"
echo "OK -> release/Checklist填表工具.exe"
