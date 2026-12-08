// Tải file "Kiểm tra bill đang giữ" (ReportBillOfUser) cho 8 kho Bình Dương, 6 tháng gần nhất.
// Chạy trong tab https://logistic.thegioididong.com/TranportVoucher/ReportBillOfUser khi đã đăng nhập.
// Kết quả: trình duyệt tải về file bill_dang_giu_BD_YYYYMMDD_HHMM.xlsx
(async () => {
  const STORES = ["8658", "13339", "13322", "2393", "6978", "50423", "50439", "50720"];
  const MONTHS = 6;
  const p = n => String(n).padStart(2, "0");
  const f = d => `${p(d.getDate())}/${p(d.getMonth() + 1)}/${d.getFullYear()}`;
  const to = new Date(), from = new Date(); from.setMonth(from.getMonth() - MONTHS);
  const obj = { strUserList: "", strDepartment: "", strKeySearch: "", dateFrom: f(from), dateto: f(to),
    strUserName: "", iPageIndex: 0, iPageSize: 0, storeID: STORES };
  const r = await fetch("/TranportVoucher/TransportVoucherReportBillExcel", {
    method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: "strJsonData=" + encodeURIComponent(JSON.stringify(obj))
  });
  const type = r.headers.get("content-type") || "";
  if (!r.ok || !type.includes("spreadsheet")) return { ok: false, status: r.status, type, hint: "Phiên đăng nhập logistic có thể đã hết hạn" };
  const b = await r.blob();
  const name = `bill_dang_giu_BD_${to.getFullYear()}${p(to.getMonth() + 1)}${p(to.getDate())}_${p(to.getHours())}${p(to.getMinutes())}.xlsx`;
  const a = document.createElement("a"); a.href = URL.createObjectURL(b); a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  return { ok: true, name, size: b.size, from: obj.dateFrom, to: obj.dateto };
})();
