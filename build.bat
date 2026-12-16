@echo off
rem 在 Windows 用內建 .NET Framework 的 csc 編譯
set CSC=%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe
if not exist release mkdir release
"%CSC%" /nologo /target:winexe /optimize+ /win32icon:src\app.ico /codepage:65001 ^
 /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll /r:System.Xml.dll /r:System.Xml.Linq.dll /r:System.Core.dll /r:System.dll ^
 /resource:templates\Checklist_master.xlsx,Checklist_master.xlsx /resource:templates\Checklist_master_BG.xlsx,Checklist_master_BG.xlsx /resource:templates\Checklist_master_NG.xlsx,Checklist_master_NG.xlsx /out:release\Checklist填表工具.exe src\*.cs
