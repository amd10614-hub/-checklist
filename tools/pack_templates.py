#!/usr/bin/env python3
"""把 templates/*.xlsx 打包成 templates/templates.pack
各版本母版有大量相同的圖片，打包時相同內容只存一份 (約 85 MB → 30 MB)。
pack 是 zip：manifest.txt 每行「範本代號<TAB>檔內路徑<TAB>內容雜湊」，blobs/<雜湊> 是實際內容。
程式執行時依 manifest 依原順序重組出 xlsx。"""
import zipfile, hashlib, glob, os, sys
root = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
out = os.path.join(root, 'templates', 'templates.pack')
lines, blobs = [], {}
for f in sorted(glob.glob(os.path.join(root, 'templates', '*.xlsx'))):
    key = os.path.splitext(os.path.basename(f))[0]
    with zipfile.ZipFile(f) as z:
        for info in z.infolist():
            data = z.read(info)
            h = hashlib.sha1(data).hexdigest()
            blobs.setdefault(h, data)
            lines.append(f"{key}\t{info.filename}\t{h}")
with zipfile.ZipFile(out + '.tmp', 'w', zipfile.ZIP_DEFLATED, compresslevel=9) as z:
    z.writestr('manifest.txt', '\n'.join(lines))
    for h, data in sorted(blobs.items()):
        z.writestr('blobs/' + h, data)
os.replace(out + '.tmp', out)
print('templates.pack', round(os.path.getsize(out) / 1e6, 1), 'MB,', len(blobs), 'blobs')
