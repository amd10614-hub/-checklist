@echo off
rem 母版需先打包：python tools\pack_templates.py (templates.pack 已在 repo 中，未改母版可略過)
rem 在 Windows 用內建 .NET Framework 的 csc 編譯
set CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe
if not exist release mkdir release
"%CSC%" /nologo /target:winexe /optimize+ /win32icon:src\app.ico /codepage:65001 ^
 /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll /r:System.Xml.dll /r:System.Xml.Linq.dll /r:System.Core.dll /r:System.dll ^
 /resource:templates\templates.pack,templates.pack /resource:version.txt,version.txt /resource:contacts.tsv,contacts.tsv /out:release\Checklist填表工具.exe src\*.cs
