# -*- coding: utf-8 -*-
"""
Details_Qashqadaryo HETK generatori.

1) Meter Archive Details_*.xlsx (ESP bo'yicha 17 ta fayl) birlashtiriladi,
   keraksiz 6 ustun olib tashlanadi (1-qoida).
2) MeteringDevicesReport*.xlsx (bo'laklar) dan "Oxirgi obxod vaqti", "Obxod kuni" va 5 ta oraliq ustuni,
   DirectMeter.xlsx dan DirectMeter ustuni qo'shiladi (2-qoida).
3) Koordinatalar Qashqadaryo hududiga tekshiriladi (o'rni almashganlari to'g'rilanadi, noto'g'rilari bo'sh).
4) upload\\ ga ikkita fayl yoziladi: Details_Qashqadaryo HETK-<sana>.xlsx (ko'rish uchun)
   va Details_Qashqadaryo HETK-<sana>.partNNN-of-MMM.csv.gz bo'laklari (har biri ~5 MB gacha) + .manifest.json.

Test uchun:  python main.py --limit 5000
"""
import argparse
import os
import sys
import time
import traceback
import zipfile
from datetime import datetime, timedelta

import area
import config
import builder
import progress
from fsutil import list_xlsx, latest_report, clear_upload
from sources import load_direct_meters, load_poll_times, load_no_meter_days


DATE_FORMATS = ("%d.%m.%Y", "%d-%m-%Y", "%d/%m/%Y", "%d.%m.%y", "%d-%m-%y", "%d/%m/%y", "%Y-%m-%d", "%Y.%m.%d", "%Y/%m/%d")


def parse_date(text):
    """Sanani matndan o'qiydi (KK.OO.YYYY, KK-OO-YYYY, YYYY-MM-DD va h.k.). Bo'lmasa ValueError."""
    t = (text or "").strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(t, fmt)
        except ValueError:
            continue
    raise ValueError("sana tushunarsiz: '%s'  (masalan: %s)" % (text, datetime.now().strftime("%d.%m.%Y")))


def reference_time(day):
    """
    Generatsiya sanasidan hisoblash vaqtini yasaydi (Area dagi offline soatlari uchun).
    Bugun bo'lsa - hozirgi vaqt; o'tgan kun bo'lsa - o'sha kunning oxiri (23:59:59).
    Obxod kunlari (Details) faqat sanaga qarab hisoblanadi, soat ahamiyatsiz.
    """
    now = datetime.now()
    if day.date() == now.date():
        return now
    return day.replace(hour=23, minute=59, second=59)


def ask_date():
    """Sanani foydalanuvchidan so'raydi. Noto'g'ri yoki kelajak sanada qayta so'raydi."""
    now = datetime.now()
    print()
    print("  Qaysi sana bo'yicha generatsiya qilinsin?")
    print("  Format: KK.OO.YYYY  (masalan: %s). Enter - bugun (%s)."
          % ((now - timedelta(days=1)).strftime("%d.%m.%Y"), now.strftime("%d.%m.%Y")))
    while True:
        try:
            text = input("  Sanani kiriting: ")
        except EOFError:
            raise SystemExit("  Sana kiritilmadi.")
        if not text.strip():
            day = now.replace(hour=0, minute=0, second=0, microsecond=0)
        else:
            try:
                day = parse_date(text)
            except ValueError as e:
                print("  XATO: %s" % e)
                continue
        if day.date() > now.date():
            print("  XATO: kelajak sanasi bo'lmaydi (%s). Qaytadan kiriting." % day.strftime("%d.%m.%Y"))
            continue
        print("  Tanlandi: %s" % day.strftime("%d.%m.%Y"))
        return day


def log(msg):
    print("[%s] %s" % (datetime.now().strftime("%H:%M:%S"), msg), flush=True)


def run_details(args, today, out_dir, span=None):
    span = span or progress.Span()
    ref = today   # generatsiya vaqti: obxod kunlari sana bo'yicha hisoblanadi
    date_s = today.strftime(config.OUTPUT_DATE_FORMAT)
    out_path = out_dir / config.OUTPUT_NAME.format(date=date_s)
    csv_path = out_dir / config.CSV_NAME.format(date=date_s)

    archives = list_xlsx(config.ARCHIVE_DIR)
    meterings = list_xlsx(config.METERING_DIR)
    direct, direct_others = latest_report(config.FILE_DIR, config.DIRECT_PREFIXES)
    nometer, nometer_others = latest_report(config.FILE_DIR, config.NOMETER_PREFIXES)

    missing = []
    if not archives:
        missing.append("%s  (papkada .xlsx fayl yo'q)" % config.ARCHIVE_DIR)
    if not meterings:
        missing.append("%s  (papkada .xlsx fayl yo'q)" % config.METERING_DIR)
    if direct is None:
        missing.append("%s  (%s*.xlsx topilmadi)" % (config.FILE_DIR, config.DIRECT_PREFIXES[0]))
    if nometer is None:
        missing.append("%s  (%s*.xlsx topilmadi)" % (config.FILE_DIR, config.NOMETER_PREFIXES[0]))
    if missing:
        log("XATO: quyidagi papka/fayllar topilmadi yoki bo'sh:")
        for m in missing:
            log("   " + m)
        return 1

    t0 = time.time()
    log("Hisoblash sanasi: %s" % ref.strftime("%d.%m.%Y"))
    log("Meter Archive Details fayllari (%d ta): %s" % (len(archives), config.ARCHIVE_DIR))
    for p in archives:
        log("   " + p.name)

    span.at(0.0, "DirectMeter o'qilmoqda")
    log("DirectMeter o'qilmoqda: %s" % direct.name)
    if direct_others:
        log("   DIQQAT: bir nechta DirectMeter fayli bor, eng yangisi olindi (olinmadi: %s)"
            % ", ".join(o.name for o in direct_others))
    direct_set = load_direct_meters(direct, log=log)
    log("   DirectMeter: %d ta hisoblagich" % len(direct_set))

    span.at(0.03, "NoMeterData o'qilmoqda")
    log("NoMeterData o'qilmoqda: %s" % nometer.name)
    if nometer_others:
        log("   DIQQAT: bir nechta NoMeterData fayli bor, eng yangisi olindi (olinmadi: %s)"
            % ", ".join(o.name for o in nometer_others))
    nometer_days, nm = load_no_meter_days(nometer, log=log)
    log("   NoMeterData: %d ta hisoblagich (obxodsiz kunlar: %d dan %d gacha; ustunlar: %s - hisoblagich, %s - kunlar)"
        % (nm["unique"], nm["min"], nm["max"], config.NOMETER_METER_COL, config.NOMETER_DAYS_COL))
    if nm["duplicates"]:
        log("   DIQQAT: NoMeterData da %d ta takroriy hisoblagich (kichik kun olindi)" % nm["duplicates"])
    if nm["too_big"]:
        log("   DIQQAT: NoMeterData da %d ta qatorda kun soni %d dan katta (o'tkazib yuborildi)"
            % (nm["too_big"], config.NOMETER_MAX_DAYS))
    span.at(0.08, "Metering o'qilmoqda")
    log("MeteringDevicesReport fayllari (%d ta) o'qilmoqda: %s" % (len(meterings), config.METERING_DIR))
    log("   (bir necha daqiqa ketishi mumkin)")
    poll_times, warns = load_poll_times(meterings, log=log, span=span.sub(0.08, 0.42))
    log("   Metering jami: %d ta hisoblagich" % len(poll_times))
    for w in warns:
        log("   DIQQAT: " + w)

    log("Birlashgan fayl yig'ilmoqda -> %s va %s" % (out_path.name, csv_path.name))
    try:
        stats = builder.build(archives, poll_times, direct_set, out_path, ref,
                              limit=args.limit or None, log=log, csv_path=csv_path,
                              span=span.sub(0.42, 1.0), nometer_days=nometer_days)
    except PermissionError:
        log("XATO: faylni yozib bo'lmadi. Excel da ochiq bo'lsa yoping: %s" % out_path)
        return 1

    log("TAYYOR (Excel): %s" % out_path)
    log("TAYYOR (CSV+gzip): %d ta bo'lak, jami %.1f MB  (papka: %s)"
        % (len(stats["csv_parts"]), stats["csv_size"] / 1e6, csv_path.parent))
    log("   Web ilovaga yuklang: *.part*-of-*.csv.gz fayllari va *.manifest.json")
    log("   Qatorlar: %d  (takroriy tashlab yuborilgan: %d)" % (stats["rows"], stats["duplicates"]))
    log("   Obxod vaqti topildi: %d, topilmadi ('-'): %d" % (stats["poll_found"], stats["poll_missing"]))
    for name, cnt in stats["buckets"].items():
        log("   %-10s: %d" % (name, cnt))
    log("   NoMeterData bilan mos hisoblagichlar: %d (2-7 / 7-30 / 30-90 / 90+ kun ustunlari shundan)"
        % stats["nometer_matched"])
    if stats["nometer_not_in_archive"] and not args.limit:
        log("   DIQQAT: NoMeterData da bor, lekin Archive da yo'q hisoblagichlar: %d" % stats["nometer_not_in_archive"])
    log("   DirectMeter = 1: %d" % stats["direct"])
    for col, cnt in stats["unmapped"].items():
        if cnt:
            log("   DIQQAT: '%s' ustunida ro'yxatda yo'q qiymatlar o'zgarishsiz qoldi: %s"
                % (col, ", ".join("%s (%d)" % (k, v) for k, v in cnt.most_common())))
    esps = set(e for _n, _r, es in stats["files"] for e in es)
    log("   ESP (tuman) soni: %d - %s" % (len(esps), ", ".join(sorted(esps))))
    if args.limit:
        log("   (test rejimi: to'liqlik tekshiruvlari o'tkazilmadi)")
    if stats["metering_not_in_archive"] and not args.limit:
        log("   DIQQAT: Metering da bor, lekin Archive da yo'q hisoblagichlar: %d (Archive to'liq emas bo'lishi mumkin)"
            % stats["metering_not_in_archive"])
    g = stats["geo"]
    log("   Koordinata: to'g'ri %d, o'rni almashtirib to'g'rilandi %d, noto'g'ri (bo'shatildi) %d, yo'q edi %d"
        % (g["ok"], g["fixed"], g["blank"], g["none"]))
    log("   Ustunlar: %s" % ", ".join(stats["columns"]))
    log("Jami vaqt: %.0f soniya" % (time.time() - t0))
    return 0




def precheck(only):
    """Kerakli kiruvchi fayllar bormi? Yo'q bo'lsa upload papkasi o'chirilmasdan oldin xabar beriladi."""
    problems = []
    if only in (None, "details"):
        if not list_xlsx(config.ARCHIVE_DIR):
            problems.append("%s  (papkada .xlsx fayl yo'q)" % config.ARCHIVE_DIR)
        if not list_xlsx(config.METERING_DIR):
            problems.append("%s  (papkada .xlsx fayl yo'q)" % config.METERING_DIR)
        if latest_report(config.FILE_DIR, config.DIRECT_PREFIXES)[0] is None:
            problems.append("%s  (%s*.xlsx)" % (config.FILE_DIR, config.DIRECT_PREFIXES[0]))
        if latest_report(config.FILE_DIR, config.NOMETER_PREFIXES)[0] is None:
            problems.append("%s  (%s*.xlsx)" % (config.FILE_DIR, config.NOMETER_PREFIXES[0]))
    if only in (None, "area"):
        for prefixes in (config.AREA_PREFIXES, config.COMMISSIONING_PREFIXES, config.ONLINE_PREFIXES):
            if latest_report(config.FILE_DIR, prefixes)[0] is None:
                problems.append("%s  (%s*.xlsx)" % (config.FILE_DIR, prefixes[0]))
    return problems


def main(argv=None):
    ap_pre = argparse.ArgumentParser(add_help=False)
    ap_pre.add_argument("--log-file")
    pre, _rest = ap_pre.parse_known_args(argv)
    if pre.log_file:       # oyna ilovasi uchun: jurnal faylga yoziladi (stdout .exe da ishonchsiz)
        f = open(pre.log_file, "a", encoding="utf-8", buffering=1)
        sys.stdout = f
        sys.stderr = f
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass
    ap = argparse.ArgumentParser()
    ap.add_argument("--limit", type=int, default=0, help="faqat test: Details da shuncha qator yoziladi")
    ap.add_argument("--date", help="sana (KK.OO.YYYY yoki YYYY-MM-DD). Berilmasa, ishga tushganda so'raladi")
    ap.add_argument("--out-dir", help="chiqish papkasi (default: upload)")
    ap.add_argument("--log-file", help="jurnalni shu faylga yozish (oyna ilovasi ishlatadi)")
    ap.add_argument("--only", choices=["details", "area"], help="faqat bitta hisobotni tayyorlash")
    args = ap.parse_args(argv)

    if args.date:
        try:
            day = parse_date(args.date)
        except ValueError as e:
            ap.error(str(e))
        if day.date() > datetime.now().date():
            ap.error("kelajak sanasi bo'lmaydi: %s" % args.date)
    elif sys.stdin is not None and sys.stdin.isatty():
        day = ask_date()
    else:
        day = datetime.now()      # interaktiv bo'lmagan ishga tushirish (planlovchi va h.k.)
    today = reference_time(day)
    out_dir = type(config.UPLOAD_DIR)(args.out_dir) if args.out_dir else config.UPLOAD_DIR
    out_dir.mkdir(parents=True, exist_ok=True)

    mode = os.environ.get("GEN_NETWORK")
    if mode:
        log("Tarmoq rejimi: %s" % mode)

    progress.emit(0.5, "Fayllar tekshirilmoqda")
    problems = precheck(args.only)
    if problems:
        log("XATO: quyidagi fayl/papkalar topilmadi (upload papkasi tegilmadi):")
        for m in problems:
            log("   " + m)
        return 1
    if args.out_dir:
        log("Eslatma: --out-dir berilgan, shuning uchun chiqish papkasi avtomatik tozalanmadi: %s" % out_dir)
    else:
        failed = clear_upload(out_dir, args.only, log=log)
        if failed:
            log("XATO: quyidagi fayllarni o'chirib bo'lmadi (Excel yoki boshqa dasturda ochiq bo'lishi mumkin):")
            for p in failed:
                log("   " + str(p))
            log("Ularni yoping va qayta ishga tushiring.")
            return 1
    progress.emit(3, "Tayyorlanmoqda")

    both = args.only is None
    rc = 0
    jobs = []
    if args.only in (None, "area"):
        a_span = progress.Span(3, 20) if both else progress.Span(3, 100)
        jobs.append(lambda: area.run(today, out_dir, log=log, span=a_span))
    if args.only in (None, "details"):
        d_span = progress.Span(20, 100) if both else progress.Span(3, 100)
        jobs.append(lambda: run_details(args, today, out_dir, span=d_span))
    for job in jobs:
        try:
            rc |= job()
        except (ValueError, zipfile.BadZipFile) as e:
            log("XATO: %s" % e)
            rc |= 1
        except Exception as e:
            log("XATO: kutilmagan xato: %s: %s" % (type(e).__name__, e))
            traceback.print_exc()
            rc |= 1
    if rc == 0:
        progress.emit(100, "Tayyor")
        progress.done()
    return rc


if __name__ == "__main__":
    sys.exit(main())
