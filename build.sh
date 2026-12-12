#!/bin/bash
# 以 Mono mcs 編譯為 Windows .NET Framework 4.x 的單一 exe
# 一定要對 .NET Framework 4.8 的參考組件編譯，否則會用到 Windows 上不存在的 API
set -e
A=/usr/lib/mono/4.8-api
mkdir -p release
mcs -nologo -target:winexe -platform:anycpu -optimize+ -win32icon:src/app.ico -codepage:utf8 -nostdlib \
 -r:$A/mscorlib.dll -r:$A/System.dll -r:$A/System.Core.dll -r:$A/System.Windows.Forms.dll -r:$A/System.Drawing.dll \
 -r:$A/System.IO.Compression.dll -r:$A/System.IO.Compression.FileSystem.dll -r:$A/System.Xml.dll -r:$A/System.Xml.Linq.dll \
 -resource:templates/Checklist_master.xlsx,Checklist_master.xlsx \
 -out:release/ChecklistFiller.exe src/*.cs
mv release/ChecklistFiller.exe "release/Checklist填表工具.exe"
echo "OK -> release/Checklist填表工具.exe"
