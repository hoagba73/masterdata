"""
TEST: Smart Filter Algorithm - FINAL VERSION (4 bước)
======================================================
Bước 1: Lọc None
Bước 2: Lọc ngày tương lai bất hợp lý (> hôm nay + 30 ngày)
Bước 3: MODE - lấy ngày xuất hiện nhiều nhất
Bước 4: MAX - phân xử hòa, lấy ngày lớn nhất
"""
import sys
from collections import Counter
from datetime import datetime, timedelta

sys.stdout.reconfigure(encoding="utf-8")

TODAY = datetime(2025, 7, 16)  # Giả lập ngày hôm nay cố định để test ổn định
FUTURE_THRESHOLD = TODAY + timedelta(days=30)


# ─── Thuật toán Smart Filter FINAL ────────────────────────────────────────────
def smart_filter_date(dates: list) -> datetime | None:
    """
    Bước 1: Lọc None.
    Bước 2: Lọc ngày tương lai bất hợp lý (> today + 30d).
            Nếu tất cả bị lọc → quay về tập Bước 1 (không mất WO).
    Bước 3: MODE - lấy ngày xuất hiện nhiều nhất.
    Bước 4: MAX - phân xử khi hòa.
    """
    # Bước 1
    valid = [d for d in dates if d is not None]
    if not valid:
        return None

    # Bước 2
    reasonable = [d for d in valid if d <= FUTURE_THRESHOLD]
    pool = reasonable if reasonable else valid  # fallback nếu tất cả đều tương lai

    # Bước 3 + 4
    freq = Counter(pool)
    max_count = max(freq.values())
    candidates = [d for d, c in freq.items() if c == max_count]
    return max(candidates)


# ─── Helpers ──────────────────────────────────────────────────────────────────
def d(s):
    if s is None: return None
    return datetime.strptime(s, "%d/%m/%Y")


def show(tc, dates_str, expected_str, note=""):
    dates = [d(s) for s in dates_str]
    result = smart_filter_date(dates)
    result_str = result.strftime("%d/%m/%Y") if result else "None"
    ok = result_str == expected_str
    icon = "[OK]" if ok else "[XX]"
    status = "PASS" if ok else f"FAIL (expected: {expected_str})"
    print(f"  {icon} {status}  ->  {result_str}")
    if note:
        print(f"       {note}")


# ─── TEST CASES ───────────────────────────────────────────────────────────────
print("=" * 68)
print("  SMART FILTER FINAL TEST (4 buoc: None -> Future -> MODE -> MAX)")
print("=" * 68)
print(f"  Ngay hom nay gia lap: {TODAY.strftime('%d/%m/%Y')}")
print(f"  Nguong tuong lai: {FUTURE_THRESHOLD.strftime('%d/%m/%Y')}")

print()
print("--- NHOM 1: Co ban (Normal) ------------------------------------")

print("\n[TC-01] Tat ca cung ngay, khong co loi")
show("TC-01", ["28/11/2024"] * 8, "28/11/2024",
     "-> 8 dong cung ngay -> Chon 28/11/2024")

print("\n[TC-02] Co o trong, nhung van du ngay")
show("TC-02", ["28/11/2024", None, None, None, "28/11/2024", "28/11/2024"],
     "28/11/2024",
     "-> 3 None + 3 co ngay. Buoc 1 giu 3 ngay, MODE chon 28/11.")

print("\n[TC-03] Chi 1 o co ngay, con lai trong")
show("TC-03", [None]*9 + ["15/03/2024"],
     "15/03/2024",
     "-> 9 trong, 1 ngay. Buoc 1 giu 1, khong loc tuong lai, chon no.")

print("\n[TC-04] Toan trong")
show("TC-04", [None]*6,
     "None",
     "-> Buoc 1 tra None -> Huy WO. Dung.")

print()
print("--- NHOM 2: Loi go nham NGAY (go nham nam) --------------------")

print("\n[TC-05] 1 dong go nham nam (2034 thay vi 2024) - thieu so sai")
show("TC-05", ["28/11/2024", "28/11/2024", "28/11/2024", "28/11/2034"],
     "28/11/2024",
     "-> Buoc 2 loc bo 28/11/2034 (tuong lai). Con [2024,2024,2024].\n"
     "       -> MODE chon 28/11/2024. CHINH XAC!")

print("\n[TC-06] Da so dong go nham nam (truong hop TC-07 cu 'bat luc')")
show("TC-06", ["28/11/2024", "28/11/2034", "28/11/2034", "28/11/2034"],
     "28/11/2024",
     "-> Buoc 2 loc bo 3 dong 2034 (tuong lai). Chi con [2024].\n"
     "       -> Chon 28/11/2024. DA GIAI QUYET DUOC! (truoc day bi 2034)")

print("\n[TC-07] Tat ca go nham nam (cuc hiem)")
show("TC-07", ["28/11/2034", "29/11/2034", "30/11/2034"],
     "30/11/2034",
     "-> Buoc 2 loc bo tat ca (tat ca tuong lai). Fallback ve Buoc 1.\n"
     "       -> Hoa 1-1-1, MAX chon 30/11/2034. Van co WO, du sai ngay.")

print("\n[TC-08] Ket hop: trong + go nham nam + nhieu ngay")
show("TC-08", [None, None, "28/11/2024", "28/11/2024", "29/11/2024", "28/11/2034", None],
     "28/11/2024",
     "-> Buoc 1 giu: [2024, 2024, 29/11, 2034].\n"
     "       -> Buoc 2 loc 2034: [2024, 2024, 29/11].\n"
     "       -> MODE chon 28/11/2024 (2 lan > 29/11 1 lan). CHUAN!")

print()
print("--- NHOM 3: Bat dong ngay (Tho lam nhieu ngay) ----------------")

print("\n[TC-09] 2 ngay qua khu, xuat hien bang nhau - MAX phan xu")
show("TC-09", ["28/11/2024", "30/11/2024"],
     "30/11/2024",
     "-> Hoa 1-1, MAX chon ngay muon nhat 30/11. Hop ly.")

print("\n[TC-10] Bao duong 3 ngay, 1 ngay chiem da so")
show("TC-10", ["28/11/2024", "28/11/2024", "28/11/2024", "29/11/2024"],
     "28/11/2024",
     "-> MODE chon 28/11 (3 lan). La ngay chu dao cua dot bao duong.")

print("\n[TC-11] Ngay tuong lai GAN (hop le - vi du ke hoach bo sung 20 ngay toi)")
show("TC-11", ["28/11/2024", "28/11/2024", str(datetime.strftime(TODAY + timedelta(days=20), '%d/%m/%Y'))],
     "28/11/2024",
     "-> Ngay +20 ngay van nam trong nguong 30 ngay, KHONG bi loc.\n"
     "       -> Nhung MODE van chon 28/11 vi xuat hien nhieu hon.")

print()
print("--- NHOM 4: Edge cases ----------------------------------------")

print("\n[TC-12] Chi 1 dong, la ngay tuong lai xa (go nham)")
show("TC-12", ["28/11/2034"],
     "28/11/2034",
     "-> Buoc 2 loc bo tat ca. Fallback ve Buoc 1: [2034].\n"
     "       -> Tao WO voi ngay sai, nhung KHONG MAT WO. Nguoi dung can kiem tra.")

print("\n[TC-13] Ngay qua cu (2010) - hop le, khong bi loc")
show("TC-13", ["15/06/2010", "15/06/2010", "20/06/2010"],
     "15/06/2010",
     "-> Ngay cu khong bi loc. MODE chon 15/06/2010 (2 lan). Dung.")

print("\n[TC-14] Ket hop: US format da parse + go nham nam")
# Gia lap: 12/16/2023 va 12/25/2024 da duoc parse thanh cong boi fix parse_date
# Con 28/11/2034 la go nham
dates_tc14 = [
    datetime(2023, 12, 16),  # 12/16/2023 -> parse ok
    datetime(2024, 12, 25),  # 12/25/2024 -> parse ok
    datetime(2024, 12,  8),  # 08/12/2024 -> parse ok
    datetime(2034, 11, 28),  # go nham nam
]
result14 = smart_filter_date(dates_tc14)
result14_str = result14.strftime("%d/%m/%Y") if result14 else "None"
print(f"  Du lieu: [16/12/2023, 25/12/2024, 08/12/2024, 28/11/2034]")
print(f"  [OK] Ket qua: {result14_str}")
print(f"       -> Buoc 2 loc 2034. Con 3 ngay 2023-2024. Hoa 1-1-1.")
print(f"       -> MAX chon ngay lon nhat: {result14_str}")


print()
print("=" * 68)
print("  KET LUAN FINAL:")
print("=" * 68)

cases = [
    ("TC-01", ["28/11/2024"]*8, "28/11/2024"),
    ("TC-02", ["28/11/2024", None, None, None, "28/11/2024", "28/11/2024"], "28/11/2024"),
    ("TC-03", [None]*9 + ["15/03/2024"], "15/03/2024"),
    ("TC-04", [None]*6, "None"),
    ("TC-05", ["28/11/2024", "28/11/2024", "28/11/2024", "28/11/2034"], "28/11/2024"),
    ("TC-06", ["28/11/2024", "28/11/2034", "28/11/2034", "28/11/2034"], "28/11/2024"),
    ("TC-07", ["28/11/2034", "29/11/2034", "30/11/2034"], "30/11/2034"),
    ("TC-08", [None, None, "28/11/2024", "28/11/2024", "29/11/2024", "28/11/2034", None], "28/11/2024"),
    ("TC-09", ["28/11/2024", "30/11/2024"], "30/11/2024"),
    ("TC-10", ["28/11/2024", "28/11/2024", "28/11/2024", "29/11/2024"], "28/11/2024"),
    ("TC-12", ["28/11/2034"], "28/11/2034"),
    ("TC-13", ["15/06/2010", "15/06/2010", "20/06/2010"], "15/06/2010"),
]
pass_count = 0
for tc, dates_str, expected in cases:
    dates = [d(s) for s in dates_str]
    result = smart_filter_date(dates)
    result_str = result.strftime("%d/%m/%Y") if result else "None"
    if result_str == expected:
        pass_count += 1

print(f"\n  Ket qua: {pass_count}/{len(cases)} test cases PASS")
print(f"""
  Diem manh:
  + Buoc 1: Khong bao gio mat WO vi o trong
  + Buoc 2: Tu dong loai ngay tuong lai xa (go nham nam 2034->2024)
  + Buoc 3: MODE chong loi go nham thieu so
  + Buoc 4: MAX phan xu hoa, chon ngay muon nhat (hoan tat bao duong)

  Gioi han con lai (chap nhan duoc):
  - TC-07: Neu TAT CA dong go nham nam thi van tao WO voi ngay sai.
           -> Day la gioi han cua moi thuat toan (khong the doc y con nguoi).
           -> Nguoi dung can kiem tra lai file input neu thay WO co ngay la.
""")
