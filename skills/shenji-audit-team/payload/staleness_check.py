# -*- coding: utf-8 -*-
"""法规时效巡检：解析 references/regulatory_register.md 与规范数据库的核校日，超期告警。

用法：
  python staleness_check.py [--days 365] [--register references/regulatory_register.md] [--json]
  python staleness_check.py --selftest

退出码：0 = 无超期；1 = 有超期 / 注册表异常（有表格行却一条都没解析出来）/ 注册表不存在；2 = 参数或内部错误。

设计要点（审计级）：
  - **解析失败不得等于"全部合格"**：注册表里存在表格行但 ROW 正则一条都没匹配上时，
    说明格式已漂移，本工具判为异常（退出码 1），而不是输出"全部在有效期内"。
  - 解析不了的行单独列出（未解析行），供人工核对，不静默丢弃。
"""
import os, re, sys, json, argparse, datetime

HERE = os.path.dirname(os.path.abspath(__file__))
DEFAULT_REGISTER = os.path.join(HERE, "references", "regulatory_register.md")
DEFAULT_DB = os.path.join(HERE, "references", "standards", "规范数据库.json")

ROW = re.compile(r"^\|\s*(.+?)\s*\|\s*(.+?)\s*\|\s*(.+?)\s*\|\s*(.+?)\s*\|\s*(\d{4}-\d{2}-\d{2})\s*\|\s*$")
CHECK_DATE = re.compile(r"核校日[:：]\s*(\d{4}-\d{2}-\d{2})")
# 表格数据行（含至少 2 个竖线、不是分隔行 |---|---|、不是表头）
TABLE_ROW = re.compile(r"^\s*\|.*\|\s*$")
SEP_ROW = re.compile(r"^\s*\|[\s:|-]+\|\s*$")


def _setup_io():
    for _name in ("stdin", "stdout", "stderr"):
        try:
            getattr(sys, _name).reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass


_setup_io()


def scan_register(text, days, today=None):
    """扫描注册表文本 → (rows, unparsed, report_date)。纯函数，便于自检。"""
    today = today or datetime.date.today()
    m = CHECK_DATE.search(text)
    report_date = m.group(1) if m else None
    rows, unparsed, table_rows = [], [], 0
    for line in text.splitlines():
        if not TABLE_ROW.match(line) or SEP_ROW.match(line):
            continue
        mm = ROW.match(line)
        if mm:
            name, _code, _clause, status, date = mm.groups()
            rows.append((name.strip(), date.strip(), status.strip()))
        else:
            table_rows += 1
            unparsed.append(line.strip()[:120])
    # 表头行不计入未解析（第一行通常是「| 名称 | 标准号 | ... |」）
    if unparsed and ("核校日" in unparsed[0] or "标准" in unparsed[0] or "名称" in unparsed[0]):
        unparsed = unparsed[1:]
    return rows, unparsed, report_date, table_rows


def main(argv=None):
    ap = argparse.ArgumentParser(description="法规/条款库时效巡检")
    ap.add_argument("--days", type=int, default=365)
    ap.add_argument("--register", default=DEFAULT_REGISTER)
    ap.add_argument("--db", default=DEFAULT_DB)
    ap.add_argument("--json", action="store_true")
    ap.add_argument("--selftest", action="store_true", help="运行巡检逻辑自检")
    args = ap.parse_args(argv)

    if args.selftest:
        return 0 if selftest() else 1
    if args.days < 0:
        sys.stderr.write("--days 不得为负\n")
        return 2
    if args.days > 36500:
        sys.stderr.write("--days 过大（>36500，即 100 年），请确认参数\n")
        return 2
    if not os.path.isfile(args.register):
        sys.stderr.write("ERROR: 找不到注册表 %s\n" % args.register)
        return 1

    try:
        with open(args.register, encoding="utf-8", errors="replace") as f:
            text = f.read()
    except Exception as exc:
        sys.stderr.write("ERROR: 注册表读取失败（%s）：%s\n" % (exc, args.register))
        return 2

    rows, unparsed, report_date, table_rows = scan_register(text, args.days)

    today = datetime.date.today()
    overdue = []
    for name, date_s, status in rows:
        try:
            d = datetime.date.fromisoformat(date_s)
        except ValueError:
            unparsed.append("核校日格式非法：%s（%r）" % (name, date_s))
            continue
        age = (today - d).days
        if age > args.days:
            overdue.append({"条目": name, "核校日": date_s, "已过天数": age, "状态": status})

    # 规范数据库整体核校日
    db_info = {}
    if os.path.isfile(args.db):
        try:
            with open(args.db, encoding="utf-8") as f:
                data = json.load(f)
            meta = data.get("_metadata", {}) if isinstance(data, dict) else {}
            lu = meta.get("last_updated") or meta.get("until_date")
            if lu:
                age = (today - datetime.date.fromisoformat(lu)).days
                db_info = {"规范数据库核校日": lu, "已过天数": age,
                           "是否超期": age > args.days}
                if db_info["是否超期"]:
                    overdue.append({"条目": "规范数据库.json", "核校日": lu,
                                    "已过天数": age, "状态": "超期"})
        except Exception as e:
            db_info = {"规范数据库解析失败": str(e)}

    # 解析健康度：有表格行却 0 条解析成功 = 格式漂移，必须判异常（否则会假报"全部有效"）
    parse_broken = (table_rows > 0 and not rows)
    result = {"注册表条目数": len(rows), "阈值(天)": args.days,
              "报告核校日": report_date, "超期条目数": len(overdue),
              "超期明细": overdue, "规范数据库": db_info,
              "未解析行数": len(unparsed), "未解析行": unparsed[:20],
              "解析状态": "格式漂移（有表格行但未解析出任何条目）" if parse_broken else "OK"}
    if args.json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print("法规注册表条目: %d  超期(>%d天): %d" % (len(rows), args.days, len(overdue)))
        if report_date:
            print("报告核校日: %s" % report_date)
        if db_info:
            print("规范数据库核校日: %s（已 %s 天）" % (db_info.get("规范数据库核校日", "?"),
                                                 db_info.get("已过天数", "?")))
        if unparsed:
            print("⚠ 未解析行 %d 条（格式可能已变，请人工核对）：" % len(unparsed))
            for line in unparsed[:5]:
                print("    %s" % line)
        for o in overdue:
            print("  [超期] %s  核校日 %s  已 %d 天" % (o["条目"], o["核校日"], o["已过天数"]))
        if parse_broken:
            print("结论：注册表格式漂移，未能解析出任何条目 ❌（禁止当作『全部有效』）")
            return 1
        print("结论：%s" % ("存在超期条目，引用前须重新核验 ⚠" if overdue else "全部在有效期内 ✅"))
    if parse_broken:
        return 1
    return 1 if overdue else 0


def selftest():
    """时效巡检自检：解析、超期判定、格式漂移不得假报合格。"""
    checks = []

    def chk(name, cond, info=""):
        checks.append((name, bool(cond), info))

    today = datetime.date(2026, 10, 20)
    good = (
        "# 法规注册表\n\n核校日: 2026-09-01\n\n"
        "| 名称 | 标准号 | 关键条款 | 效力 | 核校日 |\n|---|---|---|---|---|\n"
        "| 计价标准 | GB/T 50500-2024 | 全部 | 现行 | 2026-09-01 |\n"
        "| 计价规范 | GB 50500-2013 | 全部 | 废止 | 2020-01-01 |\n"
    )
    rows, unparsed, rd, _tr = scan_register(good, 365, today)
    chk("解析出 2 条", len(rows) == 2, rows)
    chk("报告核校日", rd == "2026-09-01", rd)
    chk("表头不计未解析", unparsed == [], unparsed)

    # 超期判定：2020-01-01 在 today 下必然超期
    overdue = [r for r in rows if (today - datetime.date.fromisoformat(r[1])).days > 365]
    chk("超期条目识别", len(overdue) == 1 and overdue[0][0] == "计价规范", overdue)

    # 格式漂移：日期列换成「长期有效」→ 一条都解析不出，必须标记
    broken = ("| 名称 | 标准号 | 条款 | 效力 | 核校日 |\n|---|---|---|---|---|\n"
              "| A | GB 1 | x | 现行 | 长期有效 |\n")
    rows2, unparsed2, _rd2, tr2 = scan_register(broken, 365, today)
    chk("格式漂移被识别", len(rows2) == 0 and tr2 > 0 and len(unparsed2) >= 1, unparsed2)

    # 空注册表不得误判为异常
    rows3, unparsed3, _rd3, tr3 = scan_register("# 空\n", 365, today)
    chk("空注册表不算漂移", len(rows3) == 0 and tr3 == 0, tr3)

    ok = sum(1 for _, c, _ in checks if c)
    for name, cond, info in checks:
        print("  [%s] %s%s" % ("PASS" if cond else "FAIL", name,
                               (" ← %s" % info) if (info and not cond) else ""))
    print("SELFTEST: %s（%d/%d）" % ("ALL PASS" if ok == len(checks) else "FAILED", ok, len(checks)))
    return ok == len(checks)


if __name__ == "__main__":
    sys.exit(main())
