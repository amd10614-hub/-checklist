#!/bin/bash
# 以 Mono mcs 編譯為 Windows .NET Framework 4.x 的單一 exe
# 一定要對 .NET Framework 4.8 的參考組件編譯，否則會用到 Windows 上不存在的 API
set -e
# 母版打包 (templates/*.xlsx → templates/templates.pack)
python3 tools/pack_templates.py
# 防呆：程式版本號必須與 version.txt 第一行一致，否則自動更新會一直重複
V_SRC=$(grep -oP 'public const string Version = "\K[0-9.]+' src/App.cs)
V_TXT=$(head -1 version.txt | tr -d '\r ')
if [ "$V_SRC" != "$V_TXT" ]; then echo "版本號不一致：src/App.cs=$V_SRC, version.txt=$V_TXT"; exit 1; fi
grep -q "AssemblyVersion(\"$V_SRC.0.0\")" src/App.cs || { echo "AssemblyVersion 不是 $V_SRC.0.0"; exit 1; }
A=/usr/lib/mono/4.8-api
mkdir -p release
mcs -nologo -target:winexe -platform:anycpu -optimize+ -win32icon:src/app.ico -codepage:utf8 -nostdlib \
 -r:$A/mscorlib.dll -r:$A/System.dll -r:$A/System.Core.dll -r:$A/System.Windows.Forms.dll -r:$A/System.Drawing.dll \
 -r:$A/System.IO.Compression.dll -r:$A/System.IO.Compression.FileSystem.dll -r:$A/System.Xml.dll -r:$A/System.Xml.Linq.dll \
 -resource:templates/templates.pack,templates.pack -resource:version.txt,version.txt -resource:contacts.tsv,contacts.tsv \
 -out:release/ChecklistFiller.exe src/*.cs
mv release/ChecklistFiller.exe "release/Checklist填表工具.exe"
echo "OK -> release/Checklist填表工具.exe"
