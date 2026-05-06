"""
dual_store.py —— 单文件双写存储
同时包含 MySQL (pymysql) 和 Excel (openpyxl) 的全部逻辑
- 写入：同时写 MySQL + Excel
- 读取：优先 MySQL，失败则 Excel 兜底
- 首次启动：MySQL 为空时自动从 Excel 迁移历史数据

依赖：pip install pymysql openpyxl
"""

import os
import json
import traceback
from datetime import datetime

import pymysql
import pymysql.cursors
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ═══════════════════════════════════════════════════════════════════
# 配置
# ═══════════════════════════════════════════════════════════════════

# ── MySQL 配置 ────────────────────────────────────────────────────
DB_CONFIG = {
    "host":        "127.0.0.1",
    "port":        3306,
    "user":        "root",
    "password":    "123456",  # ← 改成你的密码
    "database":    "agentic_db",
    "charset":     "utf8mb4",
    "cursorclass": pymysql.cursors.DictCursor,
}

# ── Excel 配置 ────────────────────────────────────────────────────
EXCEL_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
FILES = {
    "merchants":    os.path.join(EXCEL_DIR, "01_merchants.xlsx"),
    "rules":        os.path.join(EXCEL_DIR, "02_rules.xlsx"),
    "transactions": os.path.join(EXCEL_DIR, "03_transactions.xlsx"),
    "rejected":     os.path.join(EXCEL_DIR, "04_rejected.xlsx"),
    "calendar":     os.path.join(EXCEL_DIR, "05_calendar.xlsx"),
}

# ── Excel 样式 ────────────────────────────────────────────────────
HDR_FILL  = PatternFill("solid", start_color="1F4E79", end_color="1F4E79")
HDR_FONT  = Font(bold=True, color="FFFFFF", name="Arial", size=10)
ROW_FILL1 = PatternFill("solid", start_color="DEEAF1", end_color="DEEAF1")
ROW_FILL2 = PatternFill("solid", start_color="FFFFFF", end_color="FFFFFF")
THIN = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)


# ═══════════════════════════════════════════════════════════════════
# 内部工具
# ═══════════════════════════════════════════════════════════════════

def _get_conn():
    return pymysql.connect(**DB_CONFIG)


def _excel_style_sheet(ws, col_widths):
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for cell in ws[1]:
        cell.font = HDR_FONT
        cell.fill = HDR_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN
    ws.row_dimensions[1].height = 22
    for row_idx, row in enumerate(ws.iter_rows(min_row=2), 2):
        fill = ROW_FILL1 if row_idx % 2 == 0 else ROW_FILL2
        for cell in row:
            cell.fill = fill
            cell.border = THIN
            cell.alignment = Alignment(vertical="center", wrap_text=True)


def _excel_restyle(ws, max_row):
    for row_idx in range(2, max_row):
        fill = ROW_FILL1 if row_idx % 2 == 0 else ROW_FILL2
        for cell in ws[row_idx]:
            cell.fill = fill
            cell.border = THIN
            cell.alignment = Alignment(vertical="center", wrap_text=True)


def _dual_write(op_name, mysql_fn, excel_fn):
    """先写 MySQL，再写 Excel，任一失败只警告"""
    try:
        mysql_fn()
    except Exception as e:
        print(f"[双写警告] MySQL {op_name} 失败: {e}")
        traceback.print_exc()
    try:
        excel_fn()
    except Exception as e:
        print(f"[双写警告] Excel {op_name} 失败: {e}")
        traceback.print_exc()


def _dual_read(op_name, mysql_fn, excel_fn):
    """优先读 MySQL，空或失败则 Excel 兜底"""
    try:
        result = mysql_fn()
        if result is not None and result != []:
            return result
        print(f"[双写] MySQL {op_name} 返回空，尝试 Excel 兜底")
    except Exception as e:
        print(f"[双写警告] MySQL {op_name} 失败，尝试 Excel 兜底: {e}")
        traceback.print_exc()
    try:
        return excel_fn()
    except Exception as e:
        print(f"[双写警告] Excel {op_name} 也失败: {e}")
        traceback.print_exc()
        return None


# ═══════════════════════════════════════════════════════════════════
# 初始化
# ═══════════════════════════════════════════════════════════════════

def init_all():
    _init_mysql()
    _init_excel()


# ── MySQL 建库建表 ─────────────────────────────────────────────────
def _init_mysql():
    try:
        cfg = {k: v for k, v in DB_CONFIG.items() if k not in ("database", "cursorclass")}
        conn = pymysql.connect(**cfg)
        with conn.cursor() as cur:
            cur.execute(
                f"CREATE DATABASE IF NOT EXISTS `{DB_CONFIG['database']}` "
                f"CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci"
            )
        conn.commit()
        conn.close()

        conn = _get_conn()
        with conn.cursor() as cur:
            cur.execute("""
                CREATE TABLE IF NOT EXISTS merchants (
                    id         INT AUTO_INCREMENT PRIMARY KEY,
                    name       VARCHAR(100) NOT NULL UNIQUE,
                    category   VARCHAR(100) DEFAULT '',
                    created_at DATETIME DEFAULT CURRENT_TIMESTAMP
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
            """)
            cur.execute("""
                CREATE TABLE IF NOT EXISTS inventory (
                    id          INT AUTO_INCREMENT PRIMARY KEY,
                    merchant_id INT NOT NULL,
                    name        VARCHAR(100) NOT NULL,
                    price       INT NOT NULL DEFAULT 0,
                    stock       INT NOT NULL DEFAULT 0,
                    FOREIGN KEY (merchant_id) REFERENCES merchants(id) ON DELETE CASCADE
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
            """)
            cur.execute("""
                CREATE TABLE IF NOT EXISTS rules (
                    id                INT AUTO_INCREMENT PRIMARY KEY,
                    user_input        TEXT,
                    frequency         VARCHAR(20)   DEFAULT 'monthly',
                    day               VARCHAR(20)   DEFAULT NULL,
                    merchant          VARCHAR(100)  DEFAULT '',
                    product           VARCHAR(100)  DEFAULT '',
                    quantity          VARCHAR(50)   DEFAULT '1',
                    qty_number        INT           DEFAULT 1,
                    amount_limit      INT           DEFAULT NULL,
                    session_max       INT           DEFAULT NULL,
                    start_date        DATE          DEFAULT NULL,
                    end_date          DATE          DEFAULT NULL,
                    price_preference  VARCHAR(20)   DEFAULT 'lowest',
                    active            TINYINT(1)    DEFAULT 1,
                    created_at        DATETIME      DEFAULT CURRENT_TIMESTAMP,
                    cancelled_at      DATETIME      DEFAULT NULL,
                    execution_history JSON          DEFAULT NULL
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
            """)
            cur.execute("""
                CREATE TABLE IF NOT EXISTS transactions (
                    id            INT AUTO_INCREMENT PRIMARY KEY,
                    rule_id       INT           DEFAULT NULL,
                    user_input    TEXT,
                    product       VARCHAR(100)  DEFAULT '',
                    quantity      VARCHAR(50)   DEFAULT '1',
                    qty_number    INT           DEFAULT 1,
                    unit_price    DECIMAL(10,2) DEFAULT 0,
                    amount        DECIMAL(10,2) DEFAULT 0,
                    merchant_name VARCHAR(100)  DEFAULT '',
                    token         VARCHAR(100)  DEFAULT '',
                    status        VARCHAR(20)   DEFAULT '成功',
                    created_at    DATETIME      DEFAULT CURRENT_TIMESTAMP
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
            """)
            cur.execute("""
                CREATE TABLE IF NOT EXISTS rejected (
                    id            INT AUTO_INCREMENT PRIMARY KEY,
                    rule_id       INT           DEFAULT NULL,
                    user_input    TEXT,
                    product       VARCHAR(100)  DEFAULT '',
                    quantity      VARCHAR(50)   DEFAULT '',
                    session_max   INT           DEFAULT NULL,
                    merchant_name VARCHAR(100)  DEFAULT '',
                    reason        TEXT,
                    created_at    DATETIME      DEFAULT CURRENT_TIMESTAMP
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
            """)
            cur.execute("""
                CREATE TABLE IF NOT EXISTS calendar_events (
                    id            INT AUTO_INCREMENT PRIMARY KEY,
                    date          DATE          NOT NULL,
                    rule_id       INT           DEFAULT NULL,
                    rule_desc     VARCHAR(200)  DEFAULT '',
                    exec_status   VARCHAR(20)   DEFAULT '',
                    product       VARCHAR(100)  DEFAULT '',
                    amount        DECIMAL(10,2) DEFAULT 0,
                    merchant_name VARCHAR(100)  DEFAULT '',
                    created_at    DATETIME      DEFAULT CURRENT_TIMESTAMP
                ) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4
            """)
        conn.commit()
        conn.close()
        print("[初始化] MySQL 完成")
    except Exception as e:
        print(f"[初始化警告] MySQL 失败: {e}")
        traceback.print_exc()


# ── Excel 建文件 ───────────────────────────────────────────────────
def _init_excel():
    try:
        os.makedirs(EXCEL_DIR, exist_ok=True)

        if not os.path.exists(FILES["merchants"]):
            wb = Workbook(); wb.remove(wb.active)
            ws = wb.create_sheet("商家白名单")
            ws.append(["商家ID", "商家名称", "分类", "商品名称", "单价(元)", "库存"])
            _excel_style_sheet(ws, [10, 18, 12, 16, 12, 10])
            ws2 = wb.create_sheet("库存汇总")
            ws2.append(["商家名称", "商品数量", "总库存"])
            _excel_style_sheet(ws2, [18, 14, 12])
            wb.save(FILES["merchants"])

        if not os.path.exists(FILES["rules"]):
            wb = Workbook(); wb.remove(wb.active)
            ws = wb.create_sheet("采购规则")
            ws.append(["规则ID","需求描述","频率","日期/星期","商家","商品",
                        "数量","数量(件)","金额上限","有效上限","开始日期","结束日期",
                        "创建时间","状态","取消时间","最近执行","最近执行结果","执行历史JSON"])
            _excel_style_sheet(ws, [8,40,10,12,14,14,10,10,10,10,12,12,18,10,18,18,12,60])
            wb.save(FILES["rules"])

        if not os.path.exists(FILES["transactions"]):
            wb = Workbook(); wb.remove(wb.active)
            ws = wb.create_sheet("交易记录")
            ws.append(["交易ID","规则ID","商品","数量描述","件数","单价(元)","总价(元)","商家","一次性Token","交易时间","状态"])
            _excel_style_sheet(ws, [10,8,14,12,8,10,10,14,38,18,8])
            wb.save(FILES["transactions"])

        if not os.path.exists(FILES["rejected"]):
            wb = Workbook(); wb.remove(wb.active)
            ws = wb.create_sheet("拒绝记录")
            ws.append(["记录ID","规则ID","需求描述","商品","数量","有效上限","商家","拒绝原因","时间"])
            _excel_style_sheet(ws, [8,8,40,14,10,10,14,50,18])
            wb.save(FILES["rejected"])

        if not os.path.exists(FILES["calendar"]):
            wb = Workbook(); wb.remove(wb.active)
            ws = wb.create_sheet("日历记录")
            ws.append(["日期","规则ID","规则描述","执行状态","商品","金额","商家","记录时间"])
            _excel_style_sheet(ws, [14,8,40,10,14,10,16,18])
            wb.save(FILES["calendar"])

        print("[初始化] Excel 完成")
    except Exception as e:
        print(f"[初始化警告] Excel 失败: {e}")
        traceback.print_exc()


# ═══════════════════════════════════════════════════════════════════
# 商家
# ═══════════════════════════════════════════════════════════════════

def save_merchants(merchant_whitelist):
    _dual_write("save_merchants",
        lambda: _mysql_save_merchants(merchant_whitelist),
        lambda: _excel_save_merchants(merchant_whitelist),
    )


def load_merchants():
    return _dual_read("load_merchants",
        _mysql_load_merchants,
        _excel_load_merchants,
    )


def _mysql_save_merchants(merchant_whitelist):
    # ── 安全保护：空列表时拒绝写入，打印调用栈帮助排查 ──────────
    if not merchant_whitelist:
        print("[警告] save_merchants 收到空列表，跳过写入，调用栈：")
        traceback.print_stack()
        return

    conn = _get_conn()
    try:
        with conn.cursor() as cur:
            ids = [m["id"] for m in merchant_whitelist]
            # 只删除已不在列表里的商家，不会全表清空
            cur.execute(
                f"DELETE FROM merchants WHERE id NOT IN ({','.join(['%s']*len(ids))})",
                ids
            )
            for m in merchant_whitelist:
                cur.execute("""
                    INSERT INTO merchants (id, name, category) VALUES (%s, %s, %s)
                    ON DUPLICATE KEY UPDATE name=VALUES(name), category=VALUES(category)
                """, (m["id"], m["name"], m.get("category", "")))
                cur.execute("DELETE FROM inventory WHERE merchant_id=%s", (m["id"],))
                for item in m.get("inventory", []):
                    cur.execute(
                        "INSERT INTO inventory (merchant_id, name, price, stock) VALUES (%s,%s,%s,%s)",
                        (m["id"], item["name"], item["price"], item["stock"])
                    )
        conn.commit()
        print(f"[MySQL] save_merchants 写入 {len(merchant_whitelist)} 个商家")
    finally:
        conn.close()


def _mysql_load_merchants():
    conn = _get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM merchants ORDER BY id")
            rows = cur.fetchall()
            if not rows:
                return None
            result = []
            for m in rows:
                cur.execute("SELECT name, price, stock FROM inventory WHERE merchant_id=%s", (m["id"],))
                result.append({
                    "id": m["id"], "name": m["name"], "category": m["category"],
                    "inventory": list(cur.fetchall()),
                })
            return result
    finally:
        conn.close()


def _excel_save_merchants(merchant_whitelist):
    wb = load_workbook(FILES["merchants"])
    ws = wb["商家白名单"]
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row: cell.value = None
    row_idx = 2
    for m in merchant_whitelist:
        for item in m.get("inventory", []):
            ws.cell(row_idx, 1, m["id"]);   ws.cell(row_idx, 2, m["name"])
            ws.cell(row_idx, 3, m["category"]); ws.cell(row_idx, 4, item["name"])
            ws.cell(row_idx, 5, item["price"]); ws.cell(row_idx, 6, item["stock"])
            row_idx += 1
    _excel_restyle(ws, row_idx)
    ws2 = wb["库存汇总"]
    for row in ws2.iter_rows(min_row=2, max_row=ws2.max_row):
        for cell in row: cell.value = None
    for i, m in enumerate(merchant_whitelist, 2):
        ws2.cell(i, 1, m["name"])
        ws2.cell(i, 2, len(m.get("inventory", [])))
        ws2.cell(i, 3, sum(it["stock"] for it in m.get("inventory", [])))
    _excel_restyle(ws2, len(merchant_whitelist) + 2)
    wb.save(FILES["merchants"])


def _excel_load_merchants():
    if not os.path.exists(FILES["merchants"]):
        return None
    wb = load_workbook(FILES["merchants"], data_only=True)
    ws = wb["商家白名单"]
    merchants = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        mid, mname, mcat, pname, pprice, pstock = row[:6]
        if mid is None: continue
        mid = int(mid)
        if mid not in merchants:
            merchants[mid] = {"id": mid, "name": mname, "category": mcat, "inventory": []}
        if pname:
            merchants[mid]["inventory"].append({
                "name": pname, "price": int(pprice or 0), "stock": int(pstock or 0)
            })
    return list(merchants.values()) if merchants else None


# ═══════════════════════════════════════════════════════════════════
# 规则
# ═══════════════════════════════════════════════════════════════════

def save_rules(user_rules):
    _dual_write("save_rules",
        lambda: _mysql_save_rules(user_rules),
        lambda: _excel_save_rules(user_rules),
    )


def load_rules():
    return _dual_read("load_rules", _mysql_load_rules, _excel_load_rules) or []


def _mysql_save_rules(user_rules):
    conn = _get_conn()
    try:
        with conn.cursor() as cur:
            ids = [r["id"] for r in user_rules]
            if ids:
                cur.execute(f"DELETE FROM rules WHERE id NOT IN ({','.join(['%s']*len(ids))})", ids)
            else:
                cur.execute("DELETE FROM rules")
            for r in user_rules:
                pi = r.get("parsed_info", {})
                cur.execute("""
                    INSERT INTO rules (
                        id, user_input, frequency, day, merchant, product,
                        quantity, qty_number, amount_limit, session_max,
                        start_date, end_date, price_preference,
                        active, created_at, cancelled_at, execution_history
                    ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                    ON DUPLICATE KEY UPDATE
                        user_input=VALUES(user_input), frequency=VALUES(frequency),
                        day=VALUES(day), merchant=VALUES(merchant), product=VALUES(product),
                        quantity=VALUES(quantity), qty_number=VALUES(qty_number),
                        amount_limit=VALUES(amount_limit), session_max=VALUES(session_max),
                        start_date=VALUES(start_date), end_date=VALUES(end_date),
                        price_preference=VALUES(price_preference), active=VALUES(active),
                        cancelled_at=VALUES(cancelled_at), execution_history=VALUES(execution_history)
                """, (
                    r["id"], r.get("user_input", ""),
                    pi.get("frequency", "monthly"), pi.get("day"),
                    pi.get("merchant", ""), pi.get("product", ""),
                    pi.get("quantity", "1"), int(pi.get("qty_number") or 1),
                    pi.get("amount_limit"), pi.get("session_max"),
                    pi.get("start_date") or None, pi.get("end_date") or None,
                    pi.get("price_preference", "lowest"),
                    1 if r.get("active") else 0,
                    r.get("created_at"), r.get("cancelled_at") or None,
                    json.dumps(r.get("execution_history", []), ensure_ascii=False),
                ))
        conn.commit()
    finally:
        conn.close()


def _mysql_load_rules():
    conn = _get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("SELECT * FROM rules ORDER BY id")
            rows = cur.fetchall()
        rules = []
        for row in rows:
            history = []
            if row["execution_history"]:
                try:
                    h = row["execution_history"]
                    history = json.loads(h) if isinstance(h, str) else h
                except Exception:
                    pass
            rules.append({
                "id": row["id"],
                "user_input": row["user_input"] or "",
                "parsed_info": {
                    "frequency":       row["frequency"] or "monthly",
                    "day":             row["day"],
                    "merchant":        row["merchant"] or "",
                    "product":         row["product"] or "",
                    "quantity":        row["quantity"] or "1",
                    "qty_number":      int(row["qty_number"] or 1),
                    "amount_limit":    int(row["amount_limit"]) if row["amount_limit"] is not None else None,
                    "session_max":     int(row["session_max"]) if row["session_max"] is not None else None,
                    "start_date":      str(row["start_date"]) if row["start_date"] else None,
                    "end_date":        str(row["end_date"]) if row["end_date"] else None,
                    "price_preference": row.get("price_preference", "lowest"),
                },
                "created_at":        str(row["created_at"]) if row["created_at"] else "",
                "active":            bool(row["active"]),
                "cancelled_at":      str(row["cancelled_at"]) if row["cancelled_at"] else "",
                "execution_history": history,
            })
        return rules
    finally:
        conn.close()


def _excel_save_rules(user_rules):
    wb = load_workbook(FILES["rules"])
    ws = wb["采购规则"]
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row: cell.value = None
    for i, r in enumerate(user_rules, 2):
        pi      = r.get("parsed_info", {})
        history = r.get("execution_history", [])
        last    = history[-1] if history else {}
        ws.cell(i,  1, r["id"]);                        ws.cell(i,  2, r.get("user_input", ""))
        ws.cell(i,  3, pi.get("frequency", ""));        ws.cell(i,  4, str(pi.get("day", "")))
        ws.cell(i,  5, pi.get("merchant", ""));         ws.cell(i,  6, pi.get("product", ""))
        ws.cell(i,  7, pi.get("quantity", ""));         ws.cell(i,  8, pi.get("qty_number", 1))
        ws.cell(i,  9, pi.get("amount_limit", ""));     ws.cell(i, 10, pi.get("session_max", ""))
        ws.cell(i, 11, pi.get("start_date", ""));       ws.cell(i, 12, pi.get("end_date", ""))
        ws.cell(i, 13, r.get("created_at", ""));        ws.cell(i, 14, "活跃" if r.get("active") else "已取消")
        ws.cell(i, 15, r.get("cancelled_at", ""));      ws.cell(i, 16, last.get("time", ""))
        ws.cell(i, 17, last.get("status", ""));         ws.cell(i, 18, json.dumps(history, ensure_ascii=False))
    _excel_restyle(ws, len(user_rules) + 2)
    wb.save(FILES["rules"])


def _excel_load_rules():
    if not os.path.exists(FILES["rules"]):
        return []
    wb = load_workbook(FILES["rules"], data_only=True)
    ws = wb["采购规则"]
    rules = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is None: continue
        (rule_id, user_input, frequency, day, merchant, product,
         quantity, qty_number, amount_limit, session_max,
         start_date, end_date, created_at, status, cancelled_at,
         last_time, last_status, history_json) = (row + (None,) * 18)[:18]
        history = []
        if history_json:
            try: history = json.loads(history_json)
            except Exception: pass
        rules.append({
            "id": int(rule_id),
            "user_input": user_input or "",
            "parsed_info": {
                "frequency":       frequency or "monthly",
                "day":             day,
                "merchant":        merchant or "",
                "product":         product or "",
                "quantity":        quantity or "1",
                "qty_number":      int(qty_number or 1),
                "amount_limit":    int(amount_limit) if amount_limit not in (None, "") else None,
                "session_max":     int(session_max)  if session_max  not in (None, "") else None,
                "start_date":      str(start_date)   if start_date   else None,
                "end_date":        str(end_date)      if end_date     else None,
                "price_preference": "lowest",
            },
            "created_at":        str(created_at) if created_at else "",
            "active":            (status == "活跃"),
            "cancelled_at":      str(cancelled_at) if cancelled_at else "",
            "execution_history": history,
        })
    return rules


# ═══════════════════════════════════════════════════════════════════
# 交易记录
# ═══════════════════════════════════════════════════════════════════

def save_transactions(transaction_records):
    _dual_write("save_transactions",
        lambda: _mysql_save_transactions(transaction_records),
        lambda: _excel_save_transactions(transaction_records),
    )


def _mysql_save_transactions(transaction_records):
    conn = _get_conn()
    try:
        with conn.cursor() as cur:
            ids = [t["id"] for t in transaction_records]
            if ids:
                cur.execute(f"DELETE FROM transactions WHERE id NOT IN ({','.join(['%s']*len(ids))})", ids)
            else:
                cur.execute("DELETE FROM transactions")
            for t in transaction_records:
                merchant_name = (
                    t["merchant"]["name"] if isinstance(t.get("merchant"), dict)
                    else str(t.get("merchant", ""))
                )
                cur.execute("""
                    INSERT INTO transactions (
                        id, rule_id, user_input, product, quantity, qty_number,
                        unit_price, amount, merchant_name, token, status
                    ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                    ON DUPLICATE KEY UPDATE
                        product=VALUES(product), amount=VALUES(amount),
                        merchant_name=VALUES(merchant_name), status=VALUES(status)
                """, (
                    t["id"], t.get("rule_id"), t.get("user_input", ""),
                    t.get("product", ""), t.get("quantity", "1"),
                    int(t.get("qty_number") or 1),
                    float(t.get("unit_price", t.get("amount", 0))),
                    float(t.get("amount", 0)), merchant_name,
                    t.get("token", ""), t.get("status", "成功"),
                ))
        conn.commit()
    finally:
        conn.close()


def _excel_save_transactions(transaction_records):
    wb = load_workbook(FILES["transactions"])
    ws = wb["交易记录"]
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row: cell.value = None
    for i, t in enumerate(transaction_records, 2):
        merchant_name = (
            t["merchant"]["name"] if isinstance(t.get("merchant"), dict)
            else str(t.get("merchant", ""))
        )
        ws.cell(i,  1, t["id"]);                             ws.cell(i,  2, t["rule_id"])
        ws.cell(i,  3, t["product"]);                        ws.cell(i,  4, t["quantity"])
        ws.cell(i,  5, t.get("qty_number", 1));              ws.cell(i,  6, t.get("unit_price", t["amount"]))
        ws.cell(i,  7, t["amount"]);                         ws.cell(i,  8, merchant_name)
        ws.cell(i,  9, t["token"]);                          ws.cell(i, 10, t["timestamp"])
        ws.cell(i, 11, t["status"])
    _excel_restyle(ws, len(transaction_records) + 2)
    wb.save(FILES["transactions"])


# ═══════════════════════════════════════════════════════════════════
# 拒绝记录
# ═══════════════════════════════════════════════════════════════════

def save_rejected(rejected_records):
    _dual_write("save_rejected",
        lambda: _mysql_save_rejected(rejected_records),
        lambda: _excel_save_rejected(rejected_records),
    )


def _mysql_save_rejected(rejected_records):
    conn = _get_conn()
    try:
        with conn.cursor() as cur:
            ids = [r["id"] for r in rejected_records]
            if ids:
                cur.execute(f"DELETE FROM rejected WHERE id NOT IN ({','.join(['%s']*len(ids))})", ids)
            else:
                cur.execute("DELETE FROM rejected")
            for r in rejected_records:
                cur.execute("""
                    INSERT INTO rejected (
                        id, rule_id, user_input, product, quantity,
                        session_max, merchant_name, reason
                    ) VALUES (%s,%s,%s,%s,%s,%s,%s,%s)
                    ON DUPLICATE KEY UPDATE reason=VALUES(reason)
                """, (
                    r["id"], r.get("rule_id"), r.get("user_input", ""),
                    r.get("product", ""), r.get("quantity", ""),
                    r.get("session_max"), r.get("merchant_name", ""), r.get("reason", ""),
                ))
        conn.commit()
    finally:
        conn.close()


def _excel_save_rejected(rejected_records):
    wb = load_workbook(FILES["rejected"])
    ws = wb["拒绝记录"]
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row: cell.value = None
    for i, r in enumerate(rejected_records, 2):
        ws.cell(i, 1, r["id"]);                    ws.cell(i, 2, r.get("rule_id", ""))
        ws.cell(i, 3, r.get("user_input", ""));    ws.cell(i, 4, r.get("product", ""))
        ws.cell(i, 5, r.get("quantity", ""));      ws.cell(i, 6, r.get("session_max", ""))
        ws.cell(i, 7, r.get("merchant_name", "")); ws.cell(i, 8, r.get("reason", ""))
        ws.cell(i, 9, r.get("timestamp", ""))
    _excel_restyle(ws, len(rejected_records) + 2)
    wb.save(FILES["rejected"])


# ═══════════════════════════════════════════════════════════════════
# 日历事件
# ═══════════════════════════════════════════════════════════════════

def save_calendar_event(date_str, rule_id, rule_desc, exec_status,
                        product="", amount=0, merchant_name=""):
    _dual_write("save_calendar_event",
        lambda: _mysql_save_calendar_event(date_str, rule_id, rule_desc, exec_status, product, amount, merchant_name),
        lambda: _excel_save_calendar_event(date_str, rule_id, rule_desc, exec_status, product, amount, merchant_name),
    )


def load_calendar_events(year=None, month=None):
    return _dual_read("load_calendar_events",
        lambda: _mysql_load_calendar_events(year, month),
        lambda: _excel_load_calendar_events(year, month),
    ) or []


def _mysql_save_calendar_event(date_str, rule_id, rule_desc, exec_status,
                                product, amount, merchant_name):
    conn = _get_conn()
    try:
        with conn.cursor() as cur:
            cur.execute("""
                INSERT INTO calendar_events
                    (date, rule_id, rule_desc, exec_status, product, amount, merchant_name)
                VALUES (%s,%s,%s,%s,%s,%s,%s)
            """, (
                date_str,
                rule_id if rule_id is not None else None,   # 明确传 None
                str(rule_desc or ""),
                str(exec_status or ""),
                str(product or ""),
                float(amount or 0),                          # 强制 float
                str(merchant_name or ""),
            ))
        conn.commit()
        print(f"[MySQL] calendar_events 写入成功: {date_str} rule_id={rule_id} {exec_status}")
    except Exception as e:
        print(f"[MySQL] calendar_events 写入失败: {e}")
        traceback.print_exc()
        raise   # 重新抛出，让 _dual_write 能记录
    finally:
        conn.close()


def _mysql_load_calendar_events(year, month):
    conn = _get_conn()
    try:
        with conn.cursor() as cur:
            if year and month:
                cur.execute("""
                    SELECT date, rule_id, rule_desc, exec_status,
                           product, amount, merchant_name, created_at
                    FROM calendar_events
                    WHERE YEAR(date)=%s AND MONTH(date)=%s ORDER BY date
                """, (year, month))
            else:
                cur.execute("SELECT * FROM calendar_events ORDER BY date")
            rows = cur.fetchall()
        return [{
            "date":          str(r["date"]),
            "rule_id":       r["rule_id"],
            "rule_desc":     r["rule_desc"] or "",
            "exec_status":   r["exec_status"] or "",
            "product":       r["product"] or "",
            "amount":        float(r["amount"] or 0),
            "merchant_name": r["merchant_name"] or "",
            "record_time":   str(r["created_at"]) if r["created_at"] else "",
        } for r in rows]
    finally:
        conn.close()


def _excel_save_calendar_event(date_str, rule_id, rule_desc, exec_status,
                                product, amount, merchant_name):
    wb = load_workbook(FILES["calendar"])
    ws = wb["日历记录"]
    next_row = ws.max_row + 1
    ws.cell(next_row, 1, date_str);      ws.cell(next_row, 2, rule_id)
    ws.cell(next_row, 3, rule_desc);     ws.cell(next_row, 4, exec_status)
    ws.cell(next_row, 5, product);       ws.cell(next_row, 6, amount)
    ws.cell(next_row, 7, merchant_name); ws.cell(next_row, 8, datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    fill = ROW_FILL1 if next_row % 2 == 0 else ROW_FILL2
    for cell in ws[next_row]:
        cell.fill = fill; cell.border = THIN
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    wb.save(FILES["calendar"])


def _excel_load_calendar_events(year, month):
    if not os.path.exists(FILES["calendar"]):
        return []
    wb = load_workbook(FILES["calendar"], data_only=True)
    ws = wb["日历记录"]
    events = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is None: continue
        date_str, rule_id, rule_desc, exec_status, product, amount, merchant_name, record_time = (row + (None,)*8)[:8]
        if year and month:
            if not str(date_str or "").startswith(f"{year:04d}-{month:02d}"):
                continue
        events.append({
            "date":          str(date_str) if date_str else "",
            "rule_id":       rule_id,
            "rule_desc":     rule_desc or "",
            "exec_status":   exec_status or "",
            "product":       product or "",
            "amount":        float(amount or 0),
            "merchant_name": merchant_name or "",
            "record_time":   str(record_time) if record_time else "",
        })
    return events


# ═══════════════════════════════════════════════════════════════════
# 启动恢复
# ═══════════════════════════════════════════════════════════════════

def load_all():
    """
    优先从 MySQL 恢复全部数据（含 merchants + calendar_events）；
    若 MySQL 为空但 Excel 有数据，自动把 Excel 历史数据同步到 MySQL。
    返回 (merchants, rules, transactions, rejected, calendar_events)
    """
    try:
        merchants, rules, transactions, rejected, calendar_events = _mysql_load_all()

        # ── 若 merchants 为空但其他表有数据，单独从 Excel 补充迁移商家 ──
        if not merchants:
            print("[双写] MySQL merchants 为空，尝试从 Excel 单独迁移商家数据...")
            try:
                excel_merchants = _excel_load_merchants() or []
                if excel_merchants:
                    _mysql_save_merchants(excel_merchants)
                    merchants = excel_merchants
                    print(f"[迁移] 商家 {len(merchants)} 条 ✓ (单独补充迁移)")
                else:
                    print("[双写] Excel 中也没有商家数据")
            except Exception as e2:
                print(f"[迁移失败] 单独迁移商家失败: {e2}")
                traceback.print_exc()

        if any([merchants, rules, transactions, rejected, calendar_events]):
            print(f"[双写] 从 MySQL 恢复: 商家={len(merchants)} 规则={len(rules)} "
                  f"交易={len(transactions)} 拒绝={len(rejected)} 日历={len(calendar_events)}")
            return merchants, rules, transactions, rejected, calendar_events
    except Exception as e:
        print(f"[双写警告] MySQL load_all 失败，转用 Excel: {e}")
        traceback.print_exc()

    # Excel 兜底
    merchants, rules, transactions, rejected, calendar_events = _excel_load_all()
    print(f"[双写] 从 Excel 恢复: 商家={len(merchants)} 规则={len(rules)} "
          f"交易={len(transactions)} 拒绝={len(rejected)} 日历={len(calendar_events)}")

    # 自动迁移 Excel → MySQL
    if any([merchants, rules, transactions, rejected, calendar_events]):
        print("[双写] 检测到 Excel 历史数据，自动同步到 MySQL...")
        try: _mysql_save_merchants(merchants);        print(f"[迁移] 商家 {len(merchants)} 条 ✓")
        except Exception as e: print(f"[迁移失败] 商家: {e}")
        try: _mysql_save_rules(rules);                print(f"[迁移] 规则 {len(rules)} 条 ✓")
        except Exception as e: print(f"[迁移失败] 规则: {e}")
        try: _mysql_save_transactions(transactions);  print(f"[迁移] 交易 {len(transactions)} 条 ✓")
        except Exception as e: print(f"[迁移失败] 交易: {e}")
        try: _mysql_save_rejected(rejected);          print(f"[迁移] 拒绝 {len(rejected)} 条 ✓")
        except Exception as e: print(f"[迁移失败] 拒绝记录: {e}")
        try:
            # calendar_events 逐条插入
            for ev in calendar_events:
                _mysql_save_calendar_event(
                    ev["date"], ev["rule_id"], ev["rule_desc"],
                    ev["exec_status"], ev["product"],
                    ev["amount"], ev["merchant_name"],
                )
            print(f"[迁移] 日历 {len(calendar_events)} 条 ✓")
        except Exception as e: print(f"[迁移失败] 日历: {e}")

    return merchants, rules, transactions, rejected, calendar_events


def _mysql_load_all():
    merchants      = _mysql_load_merchants() or []
    rules          = _mysql_load_rules()
    transactions   = []
    rejected       = []
    calendar_events = []
    conn = _get_conn()
    try:
        with conn.cursor() as cur:
            # 交易记录
            cur.execute("SELECT * FROM transactions ORDER BY id")
            for row in cur.fetchall():
                transactions.append({
                    "id": row["id"], "rule_id": row["rule_id"],
                    "user_input": row.get("user_input", ""),
                    "product": row["product"], "quantity": row["quantity"],
                    "qty_number": int(row["qty_number"] or 1),
                    "unit_price": float(row["unit_price"] or 0),
                    "amount": float(row["amount"] or 0),
                    "merchant": {"name": row["merchant_name"]},
                    "token": row["token"],
                    "timestamp": str(row["created_at"]) if row["created_at"] else "",
                    "status": row["status"] or "成功",
                })
            # 拒绝记录
            cur.execute("SELECT * FROM rejected ORDER BY id")
            for row in cur.fetchall():
                rejected.append({
                    "id": row["id"], "rule_id": row["rule_id"],
                    "user_input": row.get("user_input", ""),
                    "product": row["product"], "quantity": row["quantity"],
                    "session_max": row["session_max"],
                    "merchant_name": row["merchant_name"],
                    "reason": row["reason"],
                    "timestamp": str(row["created_at"]) if row["created_at"] else "",
                })
            # 日历记录
            cur.execute("SELECT * FROM calendar_events ORDER BY date, id")
            for row in cur.fetchall():
                calendar_events.append({
                    "date":          str(row["date"]),
                    "rule_id":       row["rule_id"],
                    "rule_desc":     row["rule_desc"] or "",
                    "exec_status":   row["exec_status"] or "",
                    "product":       row["product"] or "",
                    "amount":        float(row["amount"] or 0),
                    "merchant_name": row["merchant_name"] or "",
                    "record_time":   str(row["created_at"]) if row["created_at"] else "",
                })
    finally:
        conn.close()
    return merchants, rules, transactions, rejected, calendar_events


def _excel_load_all():
    merchants       = _excel_load_merchants() or []
    rules           = _excel_load_rules()
    transactions    = []
    rejected        = []
    calendar_events = []

    # 交易记录
    if os.path.exists(FILES["transactions"]):
        wb = load_workbook(FILES["transactions"], data_only=True)
        ws = wb["交易记录"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] is None: continue
            tid, rid, product, qty, qty_num, unit_price, amount, merchant_name, token, ts, status = (row + (None,)*11)[:11]
            transactions.append({
                "id": int(tid), "rule_id": rid, "product": product,
                "quantity": qty, "qty_number": int(qty_num or 1),
                "unit_price": float(unit_price or 0), "amount": float(amount or 0),
                "merchant": {"name": merchant_name}, "token": token,
                "timestamp": str(ts) if ts else "", "status": status or "成功",
            })

    # 拒绝记录
    if os.path.exists(FILES["rejected"]):
        wb = load_workbook(FILES["rejected"], data_only=True)
        ws = wb["拒绝记录"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] is None: continue
            rid, rule_id, user_input, product, qty, session_max, merchant_name, reason, ts = (row + (None,)*9)[:9]
            rejected.append({
                "id": int(rid), "rule_id": rule_id, "user_input": user_input or "",
                "product": product or "", "quantity": qty or "",
                "session_max": session_max, "merchant_name": merchant_name or "",
                "reason": reason or "", "timestamp": str(ts) if ts else "",
            })

    # 日历记录
    if os.path.exists(FILES["calendar"]):
        wb = load_workbook(FILES["calendar"], data_only=True)
        ws = wb["日历记录"]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[0] is None: continue
            date_str, rule_id, rule_desc, exec_status, product, amount, merchant_name, record_time = (row + (None,)*8)[:8]
            calendar_events.append({
                "date":          str(date_str) if date_str else "",
                "rule_id":       rule_id,
                "rule_desc":     rule_desc or "",
                "exec_status":   exec_status or "",
                "product":       product or "",
                "amount":        float(amount or 0),
                "merchant_name": merchant_name or "",
                "record_time":   str(record_time) if record_time else "",
            })

    return merchants, rules, transactions, rejected, calendar_events


# ═══════════════════════════════════════════════════════════════════
# 诊断工具：python dual_store.py 直接运行查看各表行数
# ═══════════════════════════════════════════════════════════════════

def diagnose():
    print("\n===== dual_store 诊断 =====")
    tables = ["merchants", "inventory", "rules", "transactions", "rejected", "calendar_events"]
    try:
        conn = _get_conn()
        with conn.cursor() as cur:
            for t in tables:
                cur.execute(f"SELECT COUNT(*) as cnt FROM `{t}`")
                print(f"  MySQL  {t:<20} : {cur.fetchone()['cnt']} 行")
        conn.close()
    except Exception as e:
        print(f"  MySQL 连接失败: {e}")

    print()
    for key, path in FILES.items():
        if os.path.exists(path):
            try:
                wb = load_workbook(path, data_only=True)
                ws = wb.active
                rows = sum(1 for row in ws.iter_rows(min_row=2, values_only=True) if row[0] is not None)
                print(f"  Excel  {key:<20} : {rows} 行")
            except Exception as e:
                print(f"  Excel  {key:<20} : 读取失败 {e}")
        else:
            print(f"  Excel  {key:<20} : 文件不存在")
    print("===========================\n")


if __name__ == "__main__":
    init_all()
    diagnose()