# -*- coding: utf-8 -*-
"""CAS hisobot fayllaridan kerakli ma'lumotlarni yuklash (ustunlar tilga bog'liq emas - schema.py)."""
import config
import specs
from progress import files_fraction
from schema import open_table, to_datetime, norm
from xlsx_reader import meter_key, col_to_index, iter_rows


def load_direct_meters(path, log=print):
    """DirectMeter fayldagi hisoblagich raqamlari to'plami."""
    wanted = set()
    tbl = open_table(path, specs.DIRECT, wanted)
    if tbl.note:
        log("   %s: %s" % (path.name, tbl.note))
    col = tbl.cols["meter"]
    wanted.add(col)
    result = set()
    for _rnum, cells in tbl.rows:
        key = meter_key(cells.get(col))
        if key:
            result.add(key)
    return result


def _to_days(v):
    """M ustunidagi qiymat -> butun kunlar soni; son bo'lmasa None (sarlavha va bo'sh qatorlar shunday o'tkazib yuboriladi)."""
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        f = float(v)
    elif isinstance(v, str):
        try:
            f = float(v.strip().replace(",", "."))
        except ValueError:
            return None
    else:
        return None
    if f != f or f < 0 or f != int(f):
        return None
    return int(f)


def load_no_meter_days(path, log=print):
    """
    NoMeterData fayli: ({hisoblagich raqami: oxirgi obxoddan beri o'tgan kunlar}, ma'lumot).
    Ustunlar SARLAVHA bo'yicha emas, JOYLASHUV bo'yicha olinadi: hisoblagich raqami - config.NOMETER_METER_COL (I),
    kunlar - config.NOMETER_DAYS_COL (M). Sarlavha / sarlavhadan oldingi qatorlar M ustunida son bo'lmagani
    uchun o'zi o'tkazib yuboriladi. Ustunlar siljib ketgan bo'lsa (M da son yo'q) aniq xato bilan to'xtaydi.
    Bir hisoblagich ikki marta uchrasa, kichigi (eng yangi obxod) olinadi.
    """
    mcol, dcol = config.NOMETER_METER_COL, config.NOMETER_DAYS_COL
    result = {}
    good = bad = dup = too_big = 0
    first_row = None
    for rnum, cells in iter_rows(path, {mcol, dcol}):
        key = meter_key(cells.get(mcol))
        if not key:
            continue
        days = _to_days(cells.get(dcol))
        if days is None:
            bad += 1                      # sarlavha qatori yoki M da son yo'q
            continue
        if days > config.NOMETER_MAX_DAYS:
            too_big += 1
            continue
        good += 1
        if first_row is None:
            first_row = rnum
        old = result.get(key)
        if old is not None:
            dup += 1
            if old <= days:
                continue
        result[key] = days
    if good == 0 or bad > 5 + good // 100:
        raise ValueError(
            "%s: NoMeterData hisoboti kutilgandek emas: %s ustunda hisoblagich raqami va %s ustunda kunlar soni "
            "topilmadi (mos qator: %d, mos emas: %d). Hisobot ustunlari tartibi o'zgargan bo'lishi mumkin."
            % (path.name, mcol, dcol, good, bad))
    info = {"rows": good, "unique": len(result), "duplicates": dup, "too_big": too_big,
            "skipped": bad, "first_row": first_row,
            "min": min(result.values()), "max": max(result.values())}
    return result, info


def _value_after_label(preface, labels):
    """
    Sarlavha qatorlarida 'Count:' / 'Date:' / 'Total:' kabi yozuvdan keyingi qiymatni topadi.
    labels - bir nechta tildagi variantlar (kichik harfda, boshlanishi bo'yicha solishtiriladi).
    """
    if isinstance(labels, str):
        labels = (labels,)
    labels = tuple(l.lower() for l in labels)
    for _rnum, cells in preface:
        for col in sorted(cells, key=col_to_index):
            v = cells[col]
            if isinstance(v, str) and v.strip().lower().startswith(labels):
                for c2 in sorted(cells, key=col_to_index):
                    if col_to_index(c2) > col_to_index(col) and not isinstance(cells[c2], str):
                        return cells[c2]
    return None


COUNT_LABELS = ("count", "количество", "кол-во", "soni", "miqdori")
DATE_LABELS = ("date", "дата", "sana")
TOTAL_LABELS = ("total", "всего", "итого", "jami", "umumiy")

_METER_HEADER_NAMES = specs.METERING.by_key["meter"].aliases | specs.ARCHIVE.by_key["meter"].aliases


def load_poll_file(path, progress=None):
    """
    Bitta MeteringDevicesReport fayli: ({raqam: obxod vaqti}, ma'lumot).
    ma'lumot: declared (faylning o'zidagi 'Count'), rows (haqiqiy qatorlar), date (hisobot sanasi), note.
    """
    wanted = set()
    tbl = open_table(path, specs.METERING, wanted)
    mcol, pcol = tbl.cols["meter"], tbl.cols["poll"]
    wanted.update([mcol, pcol])
    result = {}
    count = 0
    duplicates = 0
    for _rnum, cells in tbl.rows:
        key = meter_key(cells.get(mcol))
        if not key or norm(key) in _METER_HEADER_NAMES:
            continue
        count += 1
        dt = to_datetime(cells.get(pcol))
        if key in result:
            duplicates += 1
        if dt is not None:
            old = result.get(key)
            if old is None or dt > old:
                result[key] = dt
        if progress and count % 50000 == 0:
            progress(count)
    declared = _value_after_label(tbl.preface, COUNT_LABELS)
    info = {
        "declared": int(declared) if isinstance(declared, (int, float)) else None,
        "rows": count,
        "with_poll": len(result),
        "duplicates": duplicates,
        "date": to_datetime(_value_after_label(tbl.preface, DATE_LABELS)),
        "note": tbl.note,
    }
    return result, info


def load_poll_times(paths, log=print, span=None):
    """
    Bir nechta MeteringDevicesReport bo'laklarini o'qiydi, tekshiradi va birlashtiradi.
    Qaytaradi: ({raqam: obxod vaqti}, [ogohlantirishlar]).
    """
    merged = {}
    warnings = []
    seen_rows = 0
    prev_rows = []
    total = len(paths)
    for idx, p in enumerate(paths):
        log("   %s o'qilmoqda..." % p.name)
        if span:
            span.at(files_fraction(idx, total, 0, prev_rows), "Metering o'qilmoqda (%d/%d)" % (idx + 1, total))

        def _progress(n, idx=idx):
            if n % 200000 == 0:
                log("      o'qildi: %d qator" % n)
            if span:
                span.at(files_fraction(idx, total, n, prev_rows), "Metering o'qilmoqda (%d/%d)" % (idx + 1, total))

        polls, info = load_poll_file(p, progress=_progress)
        prev_rows.append(info["rows"])
        if info["note"]:
            log("      " + info["note"])
        decl = info["declared"]
        mark = "OK"
        if decl is not None and decl != info["rows"]:
            mark = "MOS EMAS"
            warnings.append("%s: faylda Count=%d, lekin %d qator o'qildi (fayl to'liq yuklanmagan bo'lishi mumkin)"
                            % (p.name, decl, info["rows"]))
        log("      qatorlar: %d, Count: %s [%s], hisobot vaqti: %s"
            % (info["rows"], decl if decl is not None else "?", mark,
               info["date"].strftime("%d.%m.%Y %H:%M") if info["date"] else "?"))
        if info["duplicates"]:
            warnings.append("%s: ichida %d ta takroriy hisoblagich" % (p.name, info["duplicates"]))
        overlap = 0
        for k, dt in polls.items():
            if k in merged:
                overlap += 1
                if dt <= merged[k]:
                    continue
            merged[k] = dt
        if overlap:
            warnings.append("%s: oldingi bo'laklar bilan %d ta hisoblagich takrorlangan (yangisi olindi)"
                            % (p.name, overlap))
        seen_rows += info["rows"]
    if span:
        span.at(1.0, "Metering o'qildi (%d/%d)" % (total, total))
    return merged, warnings


class ArchiveFile(object):
    """
    Bitta Meter Archive Details fayli: tanlangan ustunlar va qatorlar.
    Ustun nomlari chiqishda KANONIK (rus tilidagi) nomlarga keltiriladi, shuning uchun CAS tili o'zgarsa
    ham natijadagi sarlavhalar bir xil bo'ladi. Tanilmagan qo'shimcha ustunlar o'z nomi bilan saqlanadi.
    """

    def __init__(self, path):
        self.path = path
        tbl = open_table(path, specs.ARCHIVE)
        self.note = tbl.note
        self._rows = tbl.rows
        self.meter_col = tbl.cols["meter"]
        self.all_columns = []
        self.columns = []
        for name, letter in tbl.header:
            f = tbl.letter_field.get(letter)
            out_name = f.name if f else name
            self.all_columns.append(out_name)
            if f is not None and f.drop:
                continue
            self.columns.append((out_name, letter))

    def rows(self):
        """Har bir qator uchun ({ustun nomi: qiymat}, hisoblagich_kaliti) qaytaradi."""
        for _rnum, cells in self._rows:
            key = meter_key(cells.get(self.meter_col))
            if not key or norm(key) in _METER_HEADER_NAMES:
                continue
            yield {n: cells.get(c) for n, c in self.columns}, key
