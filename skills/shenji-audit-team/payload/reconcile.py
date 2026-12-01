# -*- coding: utf-8 -*-
"""对量差异分析：两份清单/结算表逐项比对，拆出量差、价差、漏项、增项。

用法：
  python reconcile.py --left 送审结算.xlsx --right 审定结算.xlsx
  python reconcile.py --left a.csv --right b.csv --key 项目名称 --qty 工程量 --price 综合单价
  python reconcile.py --left a.xlsx --right b.xlsx --key 编码 --amount 合价 --top 15

产出（默认 ./_reconcile_out）：
  · 对量差异明细.xlsx  逐项差异（含量差/价差归因、按差额降序）
  · 对量差异分析.md    汇总 + 大额差异 TopN + 漏项/增项 + 需核实事项（自动过门禁）

退出码：0 = 完成（交付物过门禁）；1 = 完成但交付物未过门禁；2 = 参数/文件错误。
"""
import sys, os, csv, json, argparse

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import calc_engine as ce           # noqa: E402
import deliverable as dv           # noqa: E402


# ---------------------------------------------------------------------------
# 读取
# ---------------------------------------------------------------------------
def _read_table(path, sheet=None, max_rows=5000, stats=None, header_rows=1):
    """读 xlsx/xlsm/csv → (列名列表, 记录列表)。失败抛 ValueError。

    stats（可选 dict）：回填 total_rows / truncated，供调用方披露"是否被截断"。
    审计场景下静默截断等于丢数据，故此处必须留下可披露的痕迹。

    header_rows：表头占前几行（默认 1）。真实送审/审定表常见「两行表头」——
    第一行是大类（合并单元格）、第二行才是细目，按单行读会得到一排空列名或重名列而直接失败。
    多行表头按列纵向拼接（非空部分用「/」连接），如「金额」+「送审」→「金额/送审」。
    """
    if not isinstance(header_rows, int) or header_rows < 1:
        raise ValueError("--header-rows 必须是 ≥1 的整数（当前为 %r）" % (header_rows,))
    if not os.path.exists(path):
        raise ValueError("找不到文件：%s" % path)
    if not os.path.isfile(path):
        raise ValueError("不是普通文件（可能是目录）：%s" % path)
    low = path.lower()
    total, truncated = 0, False
    if low.endswith((".xlsx", ".xlsm")):
        try:
            from openpyxl import load_workbook
        except ImportError:
            raise ValueError("缺少 openpyxl，无法读 xlsx；可先转成 csv 再比对（pip install openpyxl）")
        try:
            wb = load_workbook(path, data_only=True, read_only=True)
        except Exception as exc:
            raise ValueError("xlsx 打不开（可能已损坏或被加密）：%s（%s）" % (path, exc))
        try:
            if sheet:
                if sheet not in wb.sheetnames:
                    raise ValueError("工作表「%s」不存在；该文件包含：%s" % (sheet, list(wb.sheetnames)))
                ws = wb[sheet]
            else:
                ws = wb[wb.sheetnames[0]]
            rows = []
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                total += 1
                if i > max_rows:
                    truncated = True
                    break
                rows.append(["" if v is None else v for v in row])
        finally:
            wb.close()
    elif low.endswith((".csv", ".txt")):
        text = None
        for enc in ("utf-8-sig", "utf-8", "gb18030"):
            try:
                with open(path, encoding=enc, newline="") as f:
                    text = list(csv.reader(f))
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            raise ValueError("csv 编码无法识别（试过 utf-8 / gb18030）：%s" % path)
        total = len(text)
        truncated = total > max_rows + 1
        rows = text[:max_rows + 1]
    elif low.endswith((".xls", ".xlsb", ".xlsm.tmp")):
        raise ValueError(
            "这是旧版二进制 Excel（%s），openpyxl 读不了：%s。\n"
            "  → 请用 Excel/WPS 打开后「另存为」.xlsx 或 .csv 再重跑；\n"
            "  → 批量转换可用 : python -c \"import pandas as pd;"
            " pd.read_excel('x.xls').to_excel('x.xlsx',index=False)\"（需 pandas+xlrd）"
            % (os.path.splitext(low)[1], path))
    else:
        raise ValueError("仅支持 xlsx/xlsm/csv：%s" % path)

    if stats is not None:
        stats.update({"路径": path, "总行数": total, "已读行数": len(rows), "是否截断": truncated,
                      "上限": max_rows})
    if not rows:
        raise ValueError("文件为空：%s" % path)
    if len(rows) < header_rows:
        raise ValueError("--header-rows=%d 超过文件实际行数（%d 行）：%s"
                         % (header_rows, len(rows), path))
    # —— 表头拼装：支持 1..N 行表头 ——
    ncol = max((len(r) for r in rows[:header_rows]), default=0)
    header, used_idx = [], []
    for c in range(ncol):
        parts = []
        for hr in range(header_rows):
            v = rows[hr][c] if c < len(rows[hr]) else ""
            s = str(v).strip()
            if s and s not in parts:      # 合并单元格只有左上角有值，重复值不叠写
                parts.append(s)
        name = "/".join(parts)
        if not name:
            # 空列名保留为「未命名列N」而不是丢弃：丢列等于悄悄少一个字段，
            # 用户拿它当键比对时会得到"全表漏项"的假结论。
            name = "未命名列%d" % (c + 1)
        header.append(name)
        used_idx.append(c)
    dup = [h for h in set(header) if header.count(h) > 1]
    if dup:
        hint = "" if header_rows > 1 else ("（若源表是两行表头/含合并单元格，"
                                           "请加 --header-rows 2 后重试）")
        raise ValueError("表头有重名列，无法定位字段：%s%s；完整表头为：%s"
                         % (dup, hint, header))
    if all(h.startswith("未命名列") for h in header):
        raise ValueError("表头为空（前 %d 行没有列名）：%s" % (header_rows, path))
    records = []
    for r in rows[header_rows:]:
        if not any(str(x).strip() for x in r):
            continue
        d = {}
        for i, col in zip(used_idx, header):
            d[col] = r[i] if i < len(r) else ""
        records.append(d)
    if not records:
        raise ValueError("除表头外没有数据行：%s" % path)
    return header, records


def _pick(columns, candidates, override=None, required=True, what="字段"):
    if override:
        if override not in columns:
            raise ValueError("指定的%s列「%s」不在表头中：%s" % (what, override, columns))
        return override
    for c in candidates:
        if c in columns:
            return c
    if required:
        raise ValueError("无法自动识别%s列，请用参数显式指定；表头为：%s" % (what, columns))
    return None


def _num(v):
    """把单元格转成数字：空/非数字 → 0.0（并记录是否有非数字内容由调用方判断）。

    支持：千分位（1,200.00）、全角逗号、会计负数括号（(1,200) → -1200）、尾部百分号。
    **带量级单位（万/亿/k/w）一律报错**：审计对量的金额单位必须全表统一（--unit），
    单元格里混入「1.5万」时静默取 1.5 会造成 1 万倍的量级错误，宁可 fail-closed。
    """
    s = str(v).strip().replace(",", "").replace("，", "").replace(" ", "")
    if not s or s in ("-", "—", "/", "无", "待填", "（待填）"):
        return 0.0
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg, s = True, s[1:-1]
    s = s.replace("¥", "").replace("￥", "").rstrip("%")
    import re
    if re.search(r"[万亿kKwW]", s):
        raise ValueError("单元格含量级单位（万/亿/k/w），无法确定真实数值：%r。"
                         "请先在源表内统一为同一单位（元或万元），再用 --unit 声明后重跑" % v)
    try:
        out = float(s)
    except ValueError:
        m = re.search(r"-?\d+(?:\.\d+)?", s)
        if not m:
            raise ValueError("无法解析为数字：%r" % v)
        out = float(m.group(0))
    return -out if neg else out


def _nz(x):
    """浮点残差归零：|x| < 1e-9 视为 0，避免报告里出现「-0.00 元」这种不专业显示。"""
    try:
        return 0.0 if abs(x) < 1e-9 else x
    except TypeError:
        return x


def _key(v):
    return str(v).strip().replace(" ", "").replace("\u3000", "")


# ---------------------------------------------------------------------------
# 差异计算
# ---------------------------------------------------------------------------
def build_diff(left_rows, right_rows, key_col, qty_col=None, price_col=None, amount_col=None,
               name_col=None, left_label="送审", right_label="审定"):
    """逐项比对，返回 (差异明细列表, 汇总 dict)。"""
    def index(rows, label):
        out = {}
        for r in rows:
            k = _key(r.get(key_col, ""))
            if not k:
                continue
            if k in out:
                raise ValueError("%s表存在重复的「%s」：%s，请先归并再比对" % (label, key_col, k))
            out[k] = r
        return out

    L, R = index(left_rows, left_label), index(right_rows, right_label)
    # 金额预计算并缓存：排序与逐项输出复用同一结果，避免重复解析 + 让报错能带上具体匹配键
    _amt_cache = {}

    def amt_of(side, k):
        ck = (side, k)
        if ck not in _amt_cache:
            try:
                _amt_cache[ck] = _amt((L if side == "L" else R).get(k),
                                      qty_col, price_col, amount_col)
            except ValueError as exc:
                raise ValueError("匹配键「%s」在%s表中：%s" % (k, left_label if side == "L" else right_label, exc))
        return _amt_cache[ck]

    keys = sorted(set(L) | set(R), key=lambda k: -(amt_of("L", k) - amt_of("R", k)))
    rows, qty_sum, price_sum, miss_sum, add_sum = [], 0.0, 0.0, 0.0, 0.0
    for k in keys:
        l, r = L.get(k), R.get(k)
        src_row = l or r
        name = src_row.get(name_col or "", "") or src_row.get(key_col, "") or k
        if l is None:
            amt = amt_of("R", k)
            add_sum -= amt
            rows.append({"项目": name, "类型": "增项（%s有、%s无）" % (right_label, left_label),
                         "%s金额" % right_label: ce._f(amt, 2), "%s金额" % left_label: 0.0,
                         "差额": ce._f(-amt, 2), "量差影响": 0.0, "价差影响": 0.0,
                         "差异率(%)": None, "说明": "对方新增项，须核实依据与签认"})
            continue
        if r is None:
            amt = amt_of("L", k)
            miss_sum += amt
            rows.append({"项目": name, "类型": "漏项（%s有、%s无）" % (left_label, right_label),
                         "%s金额" % left_label: ce._f(amt, 2), "%s金额" % right_label: 0.0,
                         "差额": ce._f(amt, 2), "量差影响": 0.0, "价差影响": 0.0,
                         "差异率(%)": None, "说明": "被全额核减，须核实是漏计还是不予认可"})
            continue

        amt_l, amt_r = amt_of("L", k), amt_of("R", k)
        diff = _nz(amt_l - amt_r)
        if qty_col and price_col:
            ql, qr = _num(l.get(qty_col, 0)), _num(r.get(qty_col, 0))
            pl, pr = _num(l.get(price_col, 0)), _num(r.get(price_col, 0))
            qty_part = (ql - qr) * pl
            price_part = (pl - pr) * qr
            if abs(diff) < 0.005:
                kind = "无差异"
            elif abs(qty_part) > abs(price_part):
                kind = "量差为主"
            elif abs(price_part) > abs(qty_part):
                kind = "价差为主"
            else:
                kind = "量价各半"
            row = {"项目": name, "类型": "双方均有（%s）" % kind,
                   "%s工程量" % left_label: ql, "%s工程量" % right_label: qr,
                   "%s综合单价" % left_label: pl, "%s综合单价" % right_label: pr,
                   "量差影响": ce._f(qty_part, 2), "价差影响": ce._f(price_part, 2)}
            qty_sum += qty_part
            price_sum += price_part
            if abs((qty_part + price_part) - diff) > 0.01:
                row["说明"] = "⚠ 量价拆分与差额不一致，请检查表内单价口径"
        else:
            row = {"项目": name, "类型": "双方均有（仅有金额，未给量价列）",
                   "量差影响": None, "价差影响": None}
        row.update({"%s金额" % left_label: ce._f(amt_l, 2), "%s金额" % right_label: ce._f(amt_r, 2),
                    "差额": ce._f(diff, 2),
                    "差异率(%)": (ce._f(diff / amt_l * 100, 2) if abs(amt_l) > 1e-12 else None)})
        rows.append(row)

    # 合计与比对同口径：只累计已建立匹配键的行（无键行无法比对，前面已在 index 阶段排除）
    total_l = sum(amt_of("L", k) for k in L)
    total_r = sum(amt_of("R", k) for k in R)
    summary = {"left_rows": len(left_rows), "right_rows": len(right_rows),
               "%s合计" % left_label: ce._f(_nz(total_l), 2),
               "%s合计" % right_label: ce._f(_nz(total_r), 2),
               "差额": ce._f(_nz(total_l - total_r), 2),
               "量差合计": ce._f(qty_sum, 2), "价差合计": ce._f(price_sum, 2),
               "漏项合计": ce._f(miss_sum, 2), "增项影响": ce._f(add_sum, 2),
               "匹配项数": len([r for r in rows if "双方均有" in r["类型"]]),
               "漏项数": len([r for r in rows if r["类型"].startswith("漏项")]),
               "增项数": len([r for r in rows if r["类型"].startswith("增项")])}
    if qty_col and price_col:
        gap = (total_l - total_r) - (qty_sum + price_sum + miss_sum + add_sum)
        summary["拆分闭合校验"] = ("OK（量差+价差+漏项+增项 = 总差额）" if abs(gap) < 0.05
                              else "⚠ 不闭合，差 %.2f，须检查两表口径是否一致" % gap)
    return rows, summary


def _amt(row, qty_col, price_col, amount_col):
    if row is None:
        return 0.0
    if amount_col and str(row.get(amount_col, "")).strip() != "":
        return _num(row.get(amount_col))
    if qty_col and price_col and (str(row.get(qty_col, "")).strip() != ""
                                  or str(row.get(price_col, "")).strip() != ""):
        return _num(row.get(qty_col, 0)) * _num(row.get(price_col, 0))
    for c in ("金额", "合价", "合计", "小计", "金额(元)", "合价(元)"):
        if c in row and str(row.get(c, "")).strip() != "":
            return _num(row.get(c))
    raise ValueError("无法确定该行金额：既没给 --qty/--price，也没找到金额列（表头：%s）" % list(row.keys()))


# ---------------------------------------------------------------------------
# 交付物
# ---------------------------------------------------------------------------
def reconcile_report(rows, summary, meta, out_dir, standard=dv.DEFAULT_STANDARD, top=10, unit="元"):
    """生成对量交付物（明细 xlsx + 分析 md）。每句数值都自带数据来源，确保过门禁。"""
    src = meta.get("数据来源", "用户提供的送审与审定（审核）清单/结算表")
    L, R = meta.get("left_label", "送审"), meta.get("right_label", "审定")
    cols = ["序号", "项目", "类型", "%s工程量" % L, "%s工程量" % R, "%s综合单价" % L,
            "%s综合单价" % R, "%s金额(%s)" % (L, unit), "%s金额(%s)" % (R, unit),
            "差额(%s)" % unit, "量差影响", "价差影响", "差异率(%)", "说明"]
    table_rows = []
    for i, r in enumerate(rows, 1):
        table_rows.append([i] + [r.get(c, "") for c in cols[1:]])
    xlsx = dv.build_table("对量差异明细", cols, table_rows,
                          os.path.join(out_dir, "对量差异明细.xlsx"))

    tops = sorted([r for r in rows if isinstance(r.get("差额"), (int, float))],
                  key=lambda r: -abs(r.get("差额") or 0))[:top]
    top_lines = "\n".join(
        "| %d | %s | %s | %.2f | %.2f | %.2f |" % (
            i, str(r.get("项目", ""))[:28], r.get("类型", ""),
            r.get("%s金额" % L, 0) or 0, r.get("%s金额" % R, 0) or 0, r.get("差额", 0) or 0)
        for i, r in enumerate(tops, 1)) or "（无差异项；数据来源：本次对量结果）"

    def _lines(items, is_add=False):
        out = []
        for r in items[:20]:
            v = r.get("差额", 0) or 0
            nm = str(r.get("项目", ""))[:40]
            if is_add:
                out.append("- %s：新增 %s %s，使差额减少 %s %s（数据来源：%s）"
                           % (nm, abs(v), unit, abs(v), unit, src))
            else:
                out.append("- %s：%s %s（数据来源：%s）" % (nm, v, unit, src))
        return "\n".join(out) or "无（数据来源：本次对量结果）"

    csum = (summary["量差合计"] + summary["价差合计"] + summary["漏项合计"] + summary["增项影响"])
    _trunc = str(meta.get("截断提示") or "").strip()
    _trunc_line = ("\n⚠ 数据完整性提示：%s；本报告结论仅覆盖已读取部分，须补全后重跑"
                   "（数据来源：本次对量的读取统计）。" % _trunc) if _trunc else ""
    secs = [
        ("一、对量概况",
         "金额单位：%s（须与输入表一致；不一致请用 --unit 指定后重跑）。\n"
         "送审表 %d 行、合计 %.2f %s（数据来源：%s的逐行加总）。\n"
         "审定表 %d 行、合计 %.2f %s（数据来源：%s的逐行加总）。\n"
         "差额 %.2f %s（= %.2f − %.2f，数据来源：calc_engine.py 实算）。\n"
         "其中匹配项 %d 项、漏项 %d 项、增项 %d 项（数据来源：本次对量结果）。%s"
         % (unit, summary["left_rows"], summary["%s合计" % L], unit, src,
            summary["right_rows"], summary["%s合计" % R], unit, src,
            summary["差额"], unit, summary["%s合计" % L], summary["%s合计" % R],
            summary["匹配项数"], summary["漏项数"], summary["增项数"], _trunc_line)),
        ("二、差额构成（可反向验算）",
         "量差影响 %.2f、价差影响 %.2f、漏项 %.2f、增项 %.2f，单位均为 %s"
         "（数据来源：本次对量结果与 calc_engine.py 实算）。\n"
         "四者合计 %.2f %s，应与总差额 %.2f %s 一致（%.2f + %.2f + %.2f + %.2f = %.2f）。"
         "校验结果：%s。"
         % (summary["量差合计"], summary["价差合计"], summary["漏项合计"], summary["增项影响"], unit,
            csum, unit, summary["差额"], unit, summary["量差合计"], summary["价差合计"],
            summary["漏项合计"], summary["增项影响"], csum,
            summary.get("拆分闭合校验", "未做量价拆分（未提供量/价列），无法归因到量差与价差"))),
        ("三、大额差异 Top%d" % len(tops),
         "| # | 项目 | 差异类型 | %s金额 | %s金额 | 差额 |\n|---|---|---|---|---|---|\n%s\n\n"
         "金额单位：%s（按绝对差额降序；数据来源：%s）。" % (L, R, top_lines, unit, src)),
        ("四、漏项清单（送审有、审定无）", _lines([r for r in rows if str(r.get("类型", "")).startswith("漏项")])),
        ("五、增项清单（审定有、送审无）",
         _lines([r for r in rows if str(r.get("类型", "")).startswith("增项")], is_add=True)),
        ("六、需核实事项与口径提示",
         "1）差异率超 ±10%% 的清单项应逐项说明原因（数据来源：本次对量结果）。\n"
         "2）漏项须区分「真漏计」与「不予认可」：前者应补计，后者须写明不予认可的依据（数据来源：%s）。\n"
         "3）增项须核实是否有设计变更、签证或指令支撑；无有效签认的增项不得计入（数据来源：%s）。\n"
         "4）两表口径须一致（含税/除税、面积与体积口径、计量单位、取费类别）；口径不一致时本表仅作定位线索，"
         "须先统一口径再重新比对（数据来源：%s）。\n"
         "5）本表是**对量定位工具**，不构成审定结论；审减的最终认定须结合合同约定、规范依据与证据链复核"
         "（数据来源：%s）。"
         % (src, src, src, src)),
        ("七、依据", dv._provenance(standard, src)),
    ]
    md = dv.build_report("%s · 对量差异分析" % meta.get("项目名", "项目"), secs,
                         os.path.join(out_dir, "对量差异分析.md"))
    return {"xlsx": xlsx, "md": md, "gate": dv.gate_check(md)}


def _selftest():
    """对量模块自检：覆盖解析容错、fail-closed 分支与四项闭合校验。"""
    import tempfile, shutil
    checks = []

    def chk(name, cond, info=""):
        checks.append((name, bool(cond), info))

    def expect_err(name, fn):
        try:
            fn()
            chk(name, False, "未报错")
        except ValueError:
            chk(name, True)
        except Exception as exc:
            chk(name, False, "%s: %s" % (type(exc).__name__, exc))

    tmp = tempfile.mkdtemp(prefix="rec_selftest_")
    try:
        # 1 数字解析容错
        chk("_num 千分位", _num("1,200.50") == 1200.5, _num("1,200.50"))
        chk("_num 全角逗号", _num("1，200") == 1200.0, _num("1，200"))
        chk("_num 会计负数括号", _num("(1,200)") == -1200.0, _num("(1,200)"))
        chk("_num 空值", _num("") == 0.0, _num(""))
        # 2 带量级单位必须 fail-closed（静默取 1.5 会造成 1 万倍误差）
        expect_err("_num 含「万」拒绝解析", lambda: _num("1.5万"))
        expect_err("_num 含「亿」拒绝解析", lambda: _num("2亿"))

        csv_p = os.path.join(tmp, "a.csv")
        with open(csv_p, "w", encoding="utf-8-sig") as f:
            f.write("项目名称,工程量,综合单价\n土方,1000,50\n混凝土,200,500\n")

        # 3 正常读取 + 重复键拦截
        h, recs = _read_table(csv_p)
        chk("_read_table 读 csv", len(recs) == 2 and h == ["项目名称", "工程量", "综合单价"], recs)
        dup = os.path.join(tmp, "dup.csv")
        with open(dup, "w", encoding="utf-8-sig") as f:
            f.write("项目名称,金额\nA,10\nA,20\n")
        hd, rd = _read_table(dup)
        expect_err("重复匹配键拦截", lambda: build_diff(rd, rd, "项目名称", None, None, "金额"))
        # 4 空表 / 只有表头
        empty = os.path.join(tmp, "empty.csv")
        with open(empty, "w", encoding="utf-8-sig") as f:
            f.write("项目名称,金额\n")
        expect_err("只有表头拦截", lambda: _read_table(empty))
        # 5 截断必须被记录（不静默丢数据）
        st = {}
        _read_table(csv_p, None, 1, st)
        chk("截断被记录", st.get("是否截断") is True and st.get("总行数") == 3, st)

        # 5b 两行表头：真实送审表常见（首行大类合并、次行细目），单行读会空列名/重名列而失败
        two = os.path.join(tmp, "two_header.csv")
        with open(two, "w", encoding="utf-8-sig") as f:
            f.write(",工程量,综合单价\n项目名称,送审量,送审价\n土方,1000,50\n")
        h2, r2 = _read_table(two, header_rows=2)
        chk("两行表头纵向拼装", h2 == ["项目名称", "工程量/送审量", "综合单价/送审价"] and len(r2) == 1, h2)
        expect_err("--header-rows 超行数拦截", lambda: _read_table(two, header_rows=99))
        expect_err("--header-rows 非法值拦截", lambda: _read_table(two, header_rows=0))
        # 5c 重名列要能给出可操作提示（提示加 --header-rows）
        dup_h = os.path.join(tmp, "dup_header.csv")
        with open(dup_h, "w", encoding="utf-8-sig") as f:
            f.write("金额,金额,项目名称\n1,2,A\n")
        try:
            _read_table(dup_h)
            chk("重名列提示 --header-rows", False, "未报错")
        except ValueError as exc:
            chk("重名列提示 --header-rows", "--header-rows" in str(exc), exc)
        # 5d 空列名保留为「未命名列N」：丢列等于悄悄少字段
        gap = os.path.join(tmp, "gap.csv")
        with open(gap, "w", encoding="utf-8-sig") as f:
            f.write("项目名称,,金额\n土方,备注,100\n")
        hg, rg = _read_table(gap)
        chk("空列名保留不丢列", "未命名列2" in hg and rg[0].get("未命名列2") == "备注", hg)
        chk("浮点残差归零", _nz(-1e-12) == 0.0 and _nz(3.5) == 3.5, _nz(-1e-12))
        # 6 四项闭合校验
        left = [{"项目名称": "土方", "工程量": 1000, "综合单价": 50},
                {"项目名称": "混凝土", "工程量": 200, "综合单价": 500}]
        right = [{"项目名称": "土方", "工程量": 900, "综合单价": 50},
                 {"项目名称": "混凝土", "工程量": 200, "综合单价": 470},
                 {"项目名称": "防水", "工程量": 100, "综合单价": 80}]
        rws, summ = build_diff(left, right, "项目名称", "工程量", "综合单价", None, "项目名称")
        chk("四项闭合校验", str(summ.get("拆分闭合校验", "")).startswith("OK"), summ.get("拆分闭合校验"))
        chk("增项精确计为 -8000", summ["增项影响"] == -8000.0, summ["增项影响"])
        chk("漏项为 0", summ["漏项合计"] == 0.0, summ["漏项合计"])
        # 7 交付物可生成（含目录自动创建）
        outd = os.path.join(tmp, "out", "deep")
        res = reconcile_report(rws, summ, {"项目名": "自检", "数据来源": "自检构造数据"}, outd, top=5)
        chk("对量交付物生成", os.path.isfile(res["md"]) and os.path.isfile(res["xlsx"]), res)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    ok = sum(1 for _, c, _ in checks if c)
    for name, cond, info in checks:
        print("  [%s] %s%s" % ("PASS" if cond else "FAIL", name,
                               (" ← %s" % info) if (info and not cond) else ""))
    print("SELFTEST: %s（%d/%d）" % ("ALL PASS" if ok == len(checks) else "FAILED", ok, len(checks)))
    return ok == len(checks)


# ---------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="对量差异分析（量差/价差/漏项/增项）")
    ap.add_argument("--left", default=None, help="送审（基准）表：xlsx/xlsm/csv")
    ap.add_argument("--right", default=None, help="审定（对比）表：xlsx/xlsm/csv")
    ap.add_argument("--key", default=None, help="匹配键列名（如 项目编码/项目名称）")
    ap.add_argument("--qty", default=None, help="工程量列名")
    ap.add_argument("--price", default=None, help="综合单价列名")
    ap.add_argument("--amount", default=None, help="金额/合价列名（不做量价拆分时使用）")
    ap.add_argument("--name", default=None, help="输出显示名称列（默认同 --key）")
    ap.add_argument("--sheet_left", default=None)
    ap.add_argument("--sheet_right", default=None)
    ap.add_argument("--left_label", default="送审")
    ap.add_argument("--right_label", default="审定")
    ap.add_argument("--project", default="项目")
    ap.add_argument("--source", default="用户提供的送审与审定（审核）清单/结算表")
    ap.add_argument("--out", default="./_reconcile_out")
    ap.add_argument("--top", type=int, default=10)
    ap.add_argument("--unit", default="元", help="金额单位（元/万元），须与输入表一致")
    ap.add_argument("--max-rows", dest="max_rows", type=int, default=5000,
                    help="单表最多读取行数（默认 5000；超限会显式披露「已截断」，不静默丢数据）")
    ap.add_argument("--header-rows", dest="header_rows", type=int, default=1,
                    help="表头占前几行（默认 1）。两行表头/含合并单元格的送审表请设 2 或 3")
    ap.add_argument("--json", action="store_true", help="以 JSON 输出结构化结果（便于编排调用）")
    ap.add_argument("--selftest", action="store_true", help="运行对量模块自检断言")
    args = ap.parse_args()

    if args.selftest:
        return 0 if _selftest() else 1
    if not args.left or not args.right:
        print("用法：python reconcile.py --left 送审表 --right 审定表 [--key 列名] [--qty 列名] "
              "[--price 列名] [--amount 列名] [--header-rows 2] [--out 输出目录] [--json]\n"
              "自检：python reconcile.py --selftest", file=sys.stderr)
        return 2
    if args.max_rows <= 0:
        print(json.dumps({"错误": "--max-rows 须为正整数"}, ensure_ascii=False, indent=2))
        return 2
    if args.top <= 0:
        print(json.dumps({"错误": "--top 须为正整数"}, ensure_ascii=False, indent=2))
        return 2
    if args.header_rows < 1:
        print(json.dumps({"错误": "--header-rows 须为 ≥1 的整数（1 表示单行表头）"},
                         ensure_ascii=False, indent=2))
        return 2

    st_l, st_r = {}, {}
    try:
        lh, lrows = _read_table(args.left, args.sheet_left, args.max_rows, st_l, args.header_rows)
        rh, rrows = _read_table(args.right, args.sheet_right, args.max_rows, st_r, args.header_rows)
        key = _pick(lh, ["项目编码", "编码", "清单编码", "项目名称", "名称", "项目", "分部分项"], args.key, True, "匹配键")
        if key not in rh:
            key = _pick(rh, [key] + ["项目编码", "编码", "清单编码", "项目名称", "名称", "项目", "分部分项"],
                        args.key, True, "匹配键")
        qty = _pick(lh, ["工程量", "数量", "工程数量", "实际工程量"], args.qty, False, "工程量") or \
            _pick(rh, ["工程量", "数量", "工程数量", "实际工程量"], None, False, "工程量")
        price = _pick(lh, ["综合单价", "单价", "审定单价", "送审单价"], args.price, False, "单价") or \
            _pick(rh, ["综合单价", "单价"], None, False, "单价")
        amount = args.amount or _pick(lh, ["金额", "合价", "合计", "小计", "金额(元)"], None, False, "金额")
        if qty and price:
            if qty not in rh:
                qty2 = _pick(rh, ["工程量", "数量", "工程数量", "实际工程量"], None, False, "工程量")
                qty = qty2 or qty
            if price not in rh:
                price2 = _pick(rh, ["综合单价", "单价"], None, False, "单价")
                price = price2 or price
        name_col = args.name or _pick(lh, ["项目名称", "名称", "项目", "分部分项", "分部工程"],
                                      None, False, "名称") or key
        rows, summary = build_diff(lrows, rrows, key, qty, price, amount, name_col,
                                   args.left_label, args.right_label)
        os.makedirs(args.out, exist_ok=True)
        trunc = []
        for _lab, _st in ((args.left_label, st_l), (args.right_label, st_r)):
            if _st.get("是否截断"):
                trunc.append("%s表共 %d 行，仅读取前 %d 行" % (_lab, _st["总行数"], _st["上限"] + 1))
        res = reconcile_report(rows, summary,
                               {"项目名": args.project, "数据来源": args.source,
                                "left_label": args.left_label, "right_label": args.right_label,
                                "截断提示": "；".join(trunc)},
                               args.out, top=args.top, unit=args.unit)
    except ValueError as e:
        print(json.dumps({"错误": str(e)}, ensure_ascii=False, indent=2))
        return 2
    except Exception as e:                     # 兜底：任何未预期异常都要给出可读结论，不裸抛栈
        print(json.dumps({"错误": "对量过程异常（%s）：%s" % (type(e).__name__, e)},
                         ensure_ascii=False, indent=2))
        return 2

    lvl = (res.get("gate") or {}).get("level", "?")
    if args.json:
        out = {"项目": args.project, "匹配键": key, "量价列": [qty, price] if (qty and price) else None,
               "金额单位": args.unit, "表头行数": args.header_rows,
               "送审合计": summary["%s合计" % args.left_label],
               "审定合计": summary["%s合计" % args.right_label],
               "差额": summary["差额"], "量差合计": summary["量差合计"],
               "价差合计": summary["价差合计"], "漏项合计": summary["漏项合计"],
               "增项影响": summary["增项影响"],
               "匹配项数": summary["匹配项数"], "漏项数": summary["漏项数"],
               "增项数": summary["增项数"],
               "拆分闭合校验": summary.get("拆分闭合校验", "未做量价拆分"),
               "已截断": [t for t in trunc],
               "明细文件": res["xlsx"], "报告文件": res["md"],
               "门禁": lvl, "备份上一版": res.get("备份", [])}
        print(json.dumps(out, ensure_ascii=False, indent=2))
        return 0 if lvl in ("PASS", "WARN") else 1

    print("[对量] 匹配键：%s%s｜金额单位：%s" % (
        key, ("，量价列：%s / %s" % (qty, price)) if (qty and price) else "（仅按金额比对）", args.unit))
    print("[对量] %s合计 %.2f %s；%s合计 %.2f %s；差额 %.2f %s" % (
        args.left_label, summary["%s合计" % args.left_label], args.unit,
        args.right_label, summary["%s合计" % args.right_label], args.unit,
        summary["差额"], args.unit))
    print("[对量] 量差 %.2f / 价差 %.2f / 漏项 %.2f / 增项 %.2f（%s）" % (
        summary["量差合计"], summary["价差合计"], summary["漏项合计"], summary["增项影响"],
        summary.get("拆分闭合校验", "未做量价拆分")))
    print("[对量] 明细：%s" % res["xlsx"])
    print("[对量] 报告：%s" % res["md"])
    print("[对量] 门禁自校验：%s%s" % (lvl, " ⚠ 须修正后再交付" if lvl not in ("PASS", "WARN") else ""))
    return 0 if lvl in ("PASS", "WARN") else 1


if __name__ == "__main__":
    sys.exit(main())