#!/usr/bin/env python3
"""26 Des 2026 — CEK SAJA (READ-ONLY): email Bookandlink "Modification/Amend" N hari terakhir di semua folder mailbox 1 unit.
Log publik hanya: waktu email (WIB), OTA, jenis terbaca, Booking ID, check-in, check-out, jumlah kamar. TANPA nama tamu.
Dipakai untuk mengecek apakah perubahan booking lewat Bookandlink ikut tercatat di Log Voucher."""
import datetime as dt, email, email.policy, email.utils, imaplib, os, re

os.environ.setdefault("LOG_PUBLIK", "1")
import collector as C  # noqa: E402

WIB = dt.timezone(dt.timedelta(hours=7))
HARI = int(os.environ.get("HARI") or "30")
UNIT = os.environ.get("UNIT_NAME") or "?"


def main():
    M = imaplib.IMAP4_SSL(os.environ["IMAP_HOST"], int(os.environ.get("IMAP_PORT") or "993"), timeout=90)
    M.login(os.environ["IMAP_USER"], os.environ["IMAP_PASS"])
    fl = []
    for ln in (M.list()[1] or []):
        s = ln.decode("utf-8", "replace") if isinstance(ln, bytes) else str(ln)
        m = re.match(r'\((.*?)\)\s+(?:"[^"]*"|NIL)\s+(.+)$', s)
        if not m or "\\Noselect" in m.group(1):
            continue
        n = m.group(2).strip().strip('"')
        if re.search(r"sent|draft|trash|junk|spam", n, re.I):
            continue
        fl.append(n)
    since = (dt.date.today() - dt.timedelta(days=HARI)).strftime("%d-%b-%Y")
    print(f"== {UNIT} | sejak {since} | {len(fl)} folder", flush=True)
    n = 0
    for fo in fl:
        try:
            if M.select(f'"{fo}"', readonly=True)[0] != "OK":
                continue
        except Exception:
            continue
        uids = set()
        for kata in ("Modification", "Modify", "Amend"):
            typ, d = M.uid("search", None, f'(SINCE "{since}" FROM "bookandlink" SUBJECT "{kata}")')
            if typ == "OK" and d and d[0]:
                uids.update(d[0].split())
        for u in sorted(uids, key=int):
            typ, data = M.uid("fetch", u, "(BODY.PEEK[])")
            raw = next((x[1] for x in data if isinstance(x, tuple)), None)
            if not raw:
                continue
            msg = email.message_from_bytes(raw, policy=email.policy.default)
            try:
                t = email.utils.parsedate_to_datetime(msg.get("Date")).astimezone(WIB).strftime("%Y-%m-%d %H:%M")
            except Exception:
                t = "?"
            try:
                rec, _, info = C.process_message(raw, UNIT, render_pdf=False)
            except Exception as e:
                rec, info = None, type(e).__name__
            if rec is None:
                print(f"MODIF|{t}|-|-|-|-|-|-|tidak terbaca: {str(info)[:60]}", flush=True)
            else:
                print(f"MODIF|{t}|{rec.get('ota')}|{rec.get('jenis')}|{rec.get('booking_id')}|{rec.get('checkin')}|{rec.get('checkout')}|{rec.get('kamar')}|", flush=True)
            n += 1
    M.logout()
    print(f"== {UNIT}: {n} email modifikasi Bookandlink", flush=True)


if __name__ == "__main__":
    main()
