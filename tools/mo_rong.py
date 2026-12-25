# -*- coding: utf-8 -*-
"""Phần mở rộng OCARCARE Monitor (12/2026):
  - chỉ tiêu theo đơn vị  (DuLieu/chi_tieu/*.xlsx)
  - phiếu tuần từng đơn vị (hiện trên trang + file nháp email cho TuDong, KHÔNG đẩy lên GitHub)
  - bồi thường KM218       (DuLieu/input_boithuong/*.xlsx, mã hoá bằng mật khẩu riêng)
"""
import datetime as dt, glob, html, os, re, unicodedata
from collections import defaultdict

import openpyxl


def _norm(s):
    return re.sub(r"\s+", " ", str(s or "")).strip().lower()


def _fold(s):
    s = unicodedata.normalize("NFD", str(s or "")).replace("đ", "d").replace("Đ", "D")
    return re.sub(r"[^a-z0-9]", "", "".join(c for c in s if unicodedata.category(c) != "Mn").lower())


def unit_key(s):
    """'BH PVI TP. Hồ Chí Minh' / 'PVI TP.HCM' → khoá so khớp"""
    k = _fold(s)
    for p in ("baohiempvi", "bhpvi", "pvi"):
        if k.startswith(p):
            k = k[len(p):]
            break
    return {"tphcm": "tphochiminh", "hcm": "tphochiminh", "hochiminh": "tphochiminh"}.get(k, k)


def _num(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("%", "").replace(".", "").replace(",", ".").strip()
    try:
        return float(s)
    except ValueError:
        return None


# ------------------------------------------------------------------ chỉ tiêu
TEMPLATE_HEAD = ["Đơn vị BH PVI", "Tháng (yyyy-mm)", "Chỉ tiêu phí (100%, chưa VAT, đồng)", "Chỉ tiêu tỷ trọng BH PVI (%)", "Ghi chú"]


def load_targets(folder, units, steps):
    """Trả về {đơn vị: {tháng: {"p": phí|None, "s": tỷ lệ|None}}}. Chưa có file → tạo file mẫu (để trống = dùng lộ trình chung)."""
    os.makedirs(folder, exist_ok=True)
    fs = [f for f in glob.glob(os.path.join(folder, "*.xlsx")) if not os.path.basename(f).startswith("~$")]
    if not fs:
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Chi_tieu"
        ws.append(TEMPLATE_HEAD)
        for m in sorted(steps):
            for u in sorted(units):
                ws.append([u, m, None, None, "Để trống = theo lộ trình chung %d%%" % round(steps[m] * 100)])
        for col, w in zip("ABCDE", (30, 16, 34, 30, 36)):
            ws.column_dimensions[col].width = w
        try:
            wb.save(os.path.join(folder, "chi_tieu_don_vi.xlsx"))
            print(f"  ℹ Đã tạo file mẫu chỉ tiêu: {os.path.join(folder, 'chi_tieu_don_vi.xlsx')} (nhập số giao vào đây)")
        except OSError:
            pass
        return {}
    f = max(fs, key=os.path.getmtime)
    ukey = {unit_key(u): u for u in units}
    out = defaultdict(dict)
    for r in list(openpyxl.load_workbook(f, read_only=True, data_only=True).worksheets[0].iter_rows(values_only=True))[1:]:
        if not r or not r[0] or not r[1]:
            continue
        u = ukey.get(unit_key(r[0]))
        m = r[1].strftime("%Y-%m") if isinstance(r[1], (dt.date, dt.datetime)) else str(r[1]).strip()[:7].replace("/", "-")
        if not u or not re.fullmatch(r"\d{4}-\d{2}", m):
            continue
        p = _num(r[2] if len(r) > 2 else None)
        s = _num(r[3] if len(r) > 3 else None)
        if s is not None and s > 1:
            s = s / 100
        if p or s:
            out[u][m] = dict(p=round(p) if p else None, s=s)
    n = sum(len(v) for v in out.values())
    print(f"• Chỉ tiêu đơn vị: {os.path.basename(f)} — {n} dòng có số giao" + ("" if n else " (đang để trống → dùng lộ trình chung)"))
    return dict(out)


# ------------------------------------------------------------------ phiếu tuần
def _money(v):
    v = v or 0
    if abs(v) >= 1e9:
        return f"{v / 1e9:,.2f} tỷ".replace(",", "X").replace(".", ",").replace("X", ".")
    if abs(v) >= 1e6:
        return f"{v / 1e6:,.1f} tr".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"{v:,.0f} đ".replace(",", ".")


def _pct(v, d=1):
    return "—" if v is None else (f"{v * 100:.{d}f}%").replace(".", ",")


def make_phieu(data, rdate, stale_days, share_goal, targets):
    P = data["points"]; nd = data.get("nhadong") or {}
    steps = (share_goal or {}).get("steps") or {}
    d1 = rdate - dt.timedelta(days=1); d7 = rdate - dt.timedelta(days=7)
    cur_m = rdate.strftime("%Y-%m")
    U = defaultdict(lambda: dict(n7=0, p7=0, n0=0, p0=0, pm=0, nm=0, t=0, am=0, stale=[], zero=[], new=[]))
    for z in P:
        o = U[z["v"]]
        wk = z.get("wk") or [[0, 0], [0, 0]]
        o["n7"] += wk[0][0]; o["p7"] += wk[0][1]; o["n0"] += wk[1][0]; o["p0"] += wk[1][1]
        mm = (z.get("m") or {}).get(cur_m) or [0, 0]
        o["nm"] += mm[0]; o["pm"] += mm[1]
        if z.get("hist"):
            continue
        o["t"] += 1; o["am"] += 1 if mm[0] else 0
        if z["pn"] and z.get("last"):
            days = (rdate - dt.date.fromisoformat(z["last"])).days
            if days > stale_days:
                o["stale"].append(dict(n=z["n"], c=z["c"], last=z["last"], d=days))
        elif not z["pn"] and z["k"] != "HHB":
            o["zero"].append(dict(n=z["n"], c=z["c"]))
        if z.get("first") and (rdate - dt.date.fromisoformat(z["first"])).days <= 7:
            o["new"].append(z["n"])
    units = sorted(U, key=lambda u: (-U[u]["p7"], u))
    rank = {u: i + 1 for i, u in enumerate(units) if U[u]["p7"] > 0}
    rank0 = {u: i + 1 for i, u in enumerate(sorted(U, key=lambda u: -U[u]["p0"])) if U[u]["p0"] > 0}
    # tỷ trọng theo file OPES: tháng mới nhất có số + tháng trước
    det = nd.get("detail") or {}
    sm = [m for m in sorted(det) if any((o["s"].get("BH PVI") or 0) for o in det[m].get("by_unit", []))]
    s_m = sm[-1] if sm else None; s_pm = sm[-2] if len(sm) > 1 else None
    def share(m, u):
        if not m:
            return None
        o = next((x for x in det[m].get("by_unit", []) if x["k"] == u), None)
        return (o["s"].get("BH PVI", 0) / o["t"]) if o and o["t"] else None
    asof = nd.get("asof")
    out = []
    for u in units:
        o = U[u]
        tg = (targets.get(u) or {}).get(s_m or cur_m) or {}
        mstep = tg.get("s") if tg.get("s") is not None else steps.get(s_m or cur_m)
        tp = ((targets.get(u) or {}).get(cur_m) or {}).get("p")
        ph = dict(v=u, d7=d7.isoformat(), d1=d1.isoformat(), rd=rdate.isoformat(),
                  n7=o["n7"], p7=round(o["p7"]), n0=o["n0"], p0=round(o["p0"]), r=rank.get(u), r0=rank0.get(u), nu=len(units),
                  nm=o["nm"], pm=round(o["pm"]), tp=tp, t=o["t"], am=o["am"],
                  sm=s_m, s=share(s_m, u), spm=s_pm, sp=share(s_pm, u), step=mstep, asof=asof,
                  stale=sorted(o["stale"], key=lambda x: -x["d"]), zero=o["zero"], new=o["new"])
        ph["text"] = phieu_text(ph, stale_days)
        out.append(ph)
    return out


def _ml(m):
    return f"T{int(m[5:])}/{m[:4]}" if m else ""


def phieu_text(ph, sd):
    f = lambda s: dt.date.fromisoformat(s).strftime("%d/%m")
    L = [f"[OCARCARE] {ph['v']} – phiếu tuần (số liệu đến {dt.date.fromisoformat(ph['rd']):%d/%m/%Y})", ""]
    ch = (ph["p7"] / ph["p0"] - 1) if ph["p0"] else None
    L.append(f"1. Doanh thu 7 ngày {f(ph['d7'])}–{f(ph['d1'])}: {ph['n7']} HĐ, {_money(ph['p7'])}"
             + (f" ({'tăng' if ch >= 0 else 'giảm'} {abs(ch) * 100:.0f}% so với 7 ngày trước)" if ch is not None else "")
             + (f"; xếp hạng {ph['r']}/{ph['nu']} đơn vị" + (f" (tuần trước {ph['r0']})" if ph['r0'] else "") if ph["r"] else "; chưa có đơn trong 7 ngày"))
    m = ph["rd"][:7]
    L.append(f"2. Luỹ kế {_ml(m)}: {ph['nm']} HĐ, {_money(ph['pm'])}" + (f" – đạt {ph['pm'] / ph['tp'] * 100:.0f}% chỉ tiêu {_money(ph['tp'])}" if ph.get("tp") else "")
             + f"; {ph['am']}/{ph['t']} điểm bán có đơn trong tháng.")
    if ph["s"] is not None:
        gap = (ph["step"] - ph["s"]) if ph["step"] is not None else None
        L.append(f"3. Tỷ trọng BH PVI so với nhà đồng {_ml(ph['sm'])}" + (f" (theo OPES đến {f(ph['asof'])})" if ph.get("asof") else "") + f": {_pct(ph['s'])}"
                 + (f" (tháng trước {_pct(ph['sp'])})" if ph["sp"] is not None else "")
                 + (f"; mốc {_pct(ph['step'], 0)}: " + ("ĐẠT" if gap <= 0 else f"còn thiếu {gap * 100:.1f} điểm %".replace(".", ",")) if gap is not None else "") + ".")
    if ph["stale"]:
        L += ["", f"Điểm bán quá {sd} ngày chưa ra đơn mới ({len(ph['stale'])} điểm):"]
        L += [f"- {x['n']} ({x['c']}) – đơn gần nhất {f(x['last'])}, {x['d']} ngày" for x in ph["stale"]]
    if ph["zero"]:
        L += ["", f"Điểm bán chưa có đơn nào ({len(ph['zero'])} điểm): " + ", ".join(x["n"] for x in ph["zero"])]
    if ph["new"]:
        L += ["", "Điểm bán có đơn đầu tiên trong tuần: " + ", ".join(ph["new"])]
    L += ["", "Đề nghị đơn vị liên hệ, hỗ trợ các điểm bán trên ra đơn và tăng tỷ trọng BH PVI trong tuần này."]
    return "\n".join(L)


def phieu_html(ph, sd):
    """Nội dung thư (Arial 14pt) cho bản nháp Outlook."""
    e = html.escape
    lines = ph["text"].split("\n")
    body = []
    for l in lines[2:]:
        if l.startswith("- "):
            body.append(f"<li>{e(l[2:])}</li>")
        else:
            body.append(f"<p style='margin:6px 0'>{e(l)}</p>" if l else "")
    h = "".join(body).replace("</p><li>", "</p><ul><li>").replace("</li><p", "</li></ul><p").replace("</li>", "</li>")
    if h.count("<ul>") > h.count("</ul>"):
        h += "</ul>"
    return ("<div style='font-family:Arial;font-size:14pt'><p>Kính gửi Lãnh đạo và cán bộ đầu mối " + e(ph["v"]) + ",</p>"
            "<p>Gửi đơn vị phiếu theo dõi tuần chương trình O.CarCare (VPBank × OPES × BH PVI):</p>" + h +
            "<p>Chi tiết: <a href='https://pvi-aviationdivision.github.io/OCARCARE_MONITOR/'>OCARCARE Monitor</a></p></div>")


# ------------------------------------------------------------------ bồi thường
def _hdr(rows, must):
    for i, r in enumerate(rows[:15]):
        n = [_norm(v) for v in r]
        if all(any(m in x for x in n) for m in must):
            return i, n
    return None, None


def _col(n, *keys, start=0):
    for j, v in enumerate(n):
        if j >= start and all(k in v for k in keys):
            return j
    return None


def load_boithuong(path, km, recs, M, unit_at):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    sh = {_norm(s.title): s for s in wb.worksheets}
    wbt = next((s for k, s in sh.items() if "bồi thường" == k), None)
    wdt = next((s for k, s in sh.items() if k.startswith("doanh thu vcx")), None)
    if not wbt or not wdt:
        raise ValueError("thiếu sheet 'Bồi thường' / 'Doanh thu VCX'")
    pol2 = {}
    for x in recs:                                    # số đơn → (mã điểm bán, ngày cấp)
        if not x["sdbs"]:
            pol2.setdefault(x["pol"], (x["bank"], x["issued"]))
    # doanh thu (phí net phần BH PVI, chưa VAT) theo đơn vị
    R = list(wdt.iter_rows(values_only=True))
    hi, n = _hdr(R, ["đơn vị", "danh mục km"])
    c_u, c_km = _col(n, "đơn vị"), _col(n, "danh mục km")
    n2 = [_norm(v) for v in R[hi + 1]]; n3 = [_norm(v) for v in R[hi + 2]]
    c_pol = _col(n2, "số đơn bh"); c_from = _col(n3, "từ"); c_fee = _col(n3, "phí net")
    U = defaultdict(lambda: dict(fee=0.0, pol=0, cl=0, est=0.0, paid=0.0, gd=0.0, done=0, early=0))
    start = {}
    uname = {unit_key(m["v"]): m["v"] for m in M.values() if m.get("v")}
    def unit_of(pol, raw):
        b = pol2.get(pol)
        if b and M.get(b[0]):
            return unit_at(b[0], b[1]) or M[b[0]]["v"]
        return uname.get(unit_key(raw), raw)        # 'BH PVI TP.HCM' → tên đơn vị trên Monitor
    for r in R[hi + 3:]:
        if not r or str(r[c_km] or "").strip().upper() != km:
            continue
        pol = str(r[c_pol] or "").strip()
        u = unit_of(pol, "BH " + str(r[c_u] or "").strip())
        o = U[u]; o["fee"] += float(r[c_fee] or 0); o["pol"] += 1
        if isinstance(r[c_from], (dt.date, dt.datetime)):
            start[pol] = r[c_from].date() if isinstance(r[c_from], dt.datetime) else r[c_from]
    # hồ sơ bồi thường
    R = list(wbt.iter_rows(values_only=True))
    hi, n = _hdr(R, ["đơn vị", "danh mục khuyến mại"])
    c_u, c_km, c_pol = _col(n, "đơn vị"), _col(n, "danh mục khuyến mại"), _col(n, "số đơn bh")
    c_g = _col(n, "gara/showroom sửa chữa"); c_dt = _col(n, "ngày tổn thất"); c_est = _col(n, "ước bt"); c_paid = _col(n, "btpt")
    c_gd = _col(n, "phí giám định"); c_gdn = _col(n, "phí giám định nội bộ"); c_ok = _col(n, "ngày duyệt bt")
    by_m = defaultdict(lambda: [0, 0.0]); by_g = defaultdict(lambda: [0, 0.0]); by_pt = defaultdict(lambda: [0, 0.0]); size = [0] * 5
    top = []
    for r in R[hi + 3:]:
        if not r or str(r[c_km] or "").strip().upper() != km:
            continue
        pol = str(r[c_pol] or "").strip()
        u = unit_of(pol, "BH " + str(r[c_u] or "").strip())
        est, paid = float(r[c_est] or 0), float(r[c_paid] or 0)
        gd = sum(float(r[j] or 0) for j in (c_gd, c_gd + 1) if j is not None and j < (c_gdn or 99) and isinstance(r[j], (int, float)))
        amt = est + paid
        o = U[u]; o["cl"] += 1; o["est"] += est; o["paid"] += paid; o["gd"] += gd
        done = bool(c_ok is not None and r[c_ok])
        o["done"] += done
        d = r[c_dt]; d = d.date() if isinstance(d, dt.datetime) else d
        early = None
        if isinstance(d, dt.date):
            by_m[d.strftime("%Y-%m")][0] += 1; by_m[d.strftime("%Y-%m")][1] += amt
            if pol in start:
                early = (d - start[pol]).days
                if 0 <= early <= 30:
                    o["early"] += 1
        g = re.sub(r"\s+", " ", str(r[c_g] or "")).strip() or "(chưa ghi)"
        by_g[g][0] += 1; by_g[g][1] += amt
        b = pol2.get(pol)
        if b:
            by_pt[b[0]][0] += 1; by_pt[b[0]][1] += amt
        size[0 if amt < 5e6 else 1 if amt < 2e7 else 2 if amt < 5e7 else 3 if amt < 1e8 else 4] += 1
        top.append(dict(u=u, c=b[0] if b else "", n=(M.get(b[0]) or {}).get("n", "") if b else "", d=d.isoformat() if isinstance(d, dt.date) else None,
                        a=round(amt), g=g, ok=done, e=early))
    top.sort(key=lambda x: -x["a"])
    fd = re.search(r"(\d{2})(\d{2})(\d{4})", os.path.basename(path))
    asof = f"{fd.group(3)}-{fd.group(2)}-{fd.group(1)}" if fd else None
    res = dict(file=os.path.basename(path), asof=asof, km=km,
               units=[dict(v=k, **{kk: (round(vv) if isinstance(vv, float) else vv) for kk, vv in o.items()}) for k, o in U.items()],
               months=sorted([[k, v[0], round(v[1])] for k, v in by_m.items()]),
               garas=sorted([[k, v[0], round(v[1])] for k, v in by_g.items()], key=lambda x: -x[2])[:15],
               points=sorted([[k, (M.get(k) or {}).get("n", k), (M.get(k) or {}).get("v", ""), v[0], round(v[1])] for k, v in by_pt.items()], key=lambda x: -x[4])[:20],
               size=size, top=top[:15], matched=sum(1 for t in top if t["c"]), total=len(top))
    return res
