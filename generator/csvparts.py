# -*- coding: utf-8 -*-
"""
CSV ni gzip qilib, har biri ~CSV_PART_BYTES dan oshmaydigan MUSTAQIL bo'laklarga bo'lib yozish.
Har bir bo'lak o'z-o'zicha to'liq gzip fayl: birinchi qatori sarlavha, qatorlar bo'lak orasida bo'linmaydi.
Shu sababli har bir bo'lakni serverga alohida yuklash, xato bo'lsa faqat o'shani qayta yuklash mumkin.
Oxirida manifest (.json) yoziladi: bo'laklar tartibi, qatorlar soni, hajmi va SHA-256 (server yaxlitlikni tekshirishi uchun).
"""
import csv
import gzip
import hashlib
import io
import json
import os
from pathlib import Path


class PartedGzipCsv:
    CHECK_EVERY = 100   # shuncha qatordan keyin hajm tekshiriladi

    def __init__(self, base_path, header, part_bytes, level=6, meta=None):
        """base_path: '...HETK-25-11-2026.csv.gz' (bo'lak nomlari shundan yasaladi)."""
        name = Path(base_path).name
        if name.endswith(".csv.gz"):
            name = name[:-len(".csv.gz")]
        self.dir = Path(base_path).parent
        self.stem = name
        self.header = list(header)
        self.limit = int(part_bytes)
        self.level = level
        self.meta = meta or {}
        self._parts = []          # [{tmp, rows, bytes, sha256}]
        self._raw = self._gz = None
        self._buf = io.StringIO(newline="")
        self._w = csv.writer(self._buf)
        self._rows = 0
        self._since_check = 0
        self._open_part()

    def _open_part(self):
        tmp = self.dir / ("%s.part%03d.tmp" % (self.stem, len(self._parts) + 1))
        self._raw = open(tmp, "wb")
        self._gz = gzip.GzipFile(fileobj=self._raw, mode="wb", compresslevel=self.level, mtime=0)
        self._cur_tmp = tmp
        self._rows = 0
        self._since_check = 0
        self._emit(self.header)

    def _emit(self, row):
        self._buf.seek(0)
        self._buf.truncate()
        self._w.writerow(row)
        self._gz.write(self._buf.getvalue().encode("utf-8"))

    def writerow(self, row):
        self._emit(row)
        self._rows += 1
        self._since_check += 1
        if self._since_check >= self.CHECK_EVERY:
            self._since_check = 0
            if self._raw.tell() >= self.limit:
                self._close_part()
                self._open_part()

    def _close_part(self):
        self._gz.close()
        self._raw.close()
        self._parts.append({"tmp": self._cur_tmp, "rows": self._rows})
        self._gz = self._raw = None

    def abort(self):
        try:
            if self._gz is not None:
                self._gz.close()
            if self._raw is not None:
                self._raw.close()
        except Exception:
            pass
        for p in self._parts:
            try:
                os.remove(p["tmp"])
            except OSError:
                pass
        try:
            os.remove(self._cur_tmp)
        except OSError:
            pass

    def finish(self):
        """Oxirgi bo'lakni yopadi, nomlarni yakuniy ko'rinishga keltiradi, manifest yozadi. Ro'yxat qaytaradi."""
        self._close_part()
        if self._parts[-1]["rows"] == 0 and len(self._parts) > 1:      # bo'sh oxirgi bo'lak kerak emas
            os.remove(self._parts.pop()["tmp"])
        total = len(self._parts)
        out = []
        for i, p in enumerate(self._parts, 1):
            final = self.dir / ("%s.part%03d-of-%03d.csv.gz" % (self.stem, i, total))
            os.replace(p["tmp"], final)
            h = hashlib.sha256()
            with open(final, "rb") as f:
                for chunk in iter(lambda: f.read(1 << 20), b""):
                    h.update(chunk)
            out.append({"part": i, "file": final.name, "rows": p["rows"],
                        "bytes": final.stat().st_size, "sha256": h.hexdigest()})
        manifest = dict(self.meta)
        manifest.update({"parts_total": total, "rows_total": sum(x["rows"] for x in out),
                         "columns": self.header, "parts": out})
        mpath = self.dir / (self.stem + ".manifest.json")
        tmp = str(mpath) + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(manifest, f, ensure_ascii=False, indent=1)
        os.replace(tmp, mpath)
        return out, mpath
