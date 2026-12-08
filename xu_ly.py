"""Chuyển file Excel ReportBillOfUser -> data.json cho trang "Báo cáo chứng từ kho Bình Dương".
Cột dùng: A Mã bill, C Tình trạng, E Người đang giữ, F Thời gian nhận, G Nơi gửi.
Cách dùng: python xu_ly.py bill_dang_giu_BD_xxx.xlsx data.json
"""
import sys, json, time, datetime
import openpyxl

def to_iso(v):
    if v is None or v == "":
        return ""
    if isinstance(v, datetime.datetime):
        return v.strftime("%Y-%m-%d %H:%M")
    s = str(v).strip()
    for fmt in ("%d/%m/%Y %H:%M", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y"):
        try:
            return datetime.datetime.strptime(s, fmt).strftime("%Y-%m-%d %H:%M")
        except ValueError:
            pass
    return ""

def main(src, dst):
    ws = openpyxl.load_workbook(src, read_only=True).active
    rows, seen = [], set()
    for i, r in enumerate(ws.iter_rows(values_only=True)):
        if i == 0 or not r or not r[0]:
            continue
        bill = str(r[0]).strip()
        if bill in seen:
            continue
        seen.add(bill)
        g = lambda k: str(r[k]).strip() if len(r) > k and r[k] is not None else ""
        rows.append([bill, g(2), g(4), to_iso(r[5] if len(r) > 5 else None), g(6)])
    now = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=7)))
    out = {"ts": int(time.time() * 1000), "updatedAt": now.strftime("%d/%m/%Y %H:%M"),
           "file": src.replace("\\", "/").split("/")[-1], "rows": rows}
    with open(dst, "w", encoding="utf-8") as f:
        json.dump(out, f, ensure_ascii=False, separators=(",", ":"))
    print(f"{len(rows)} bill -> {dst}")

if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else "data.json")
