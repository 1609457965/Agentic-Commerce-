from flask import Flask, render_template, request, jsonify, redirect, url_for
import schedule
import time
import threading
import uuid
import re
from datetime import datetime, timedelta
import calendar
from openai import OpenAI
import json
import os
from dual_store import (
    init_all, save_merchants, load_merchants,
    save_rules, save_transactions, save_rejected, load_all,
    save_calendar_event, load_calendar_events,
)

app = Flask(__name__)

# ── DeepSeek API ──────────────────────────────────────────────
DEEPSEEK_API_KEY = os.environ.get("DEEPSEEK_API_KEY", "sk-27aa0a105f1845949ee1cd82f9b44031")

# ── 数据存储 ──────────────────────────────────────────────────
user_rules          = []
transaction_records = []
rejected_records    = []
merchant_whitelist  = []

# ── 系统配置 ──────────────────────────────────────────────────
SYSTEM_MAX = 500

# ── 启动初始化（只调用一次）──────────────────────────────────
init_all()
_merchants, _rules, _tx, _rej, _cal = load_all()

if _merchants:
    merchant_whitelist.extend(_merchants)
user_rules.extend(_rules)
transaction_records.extend(_tx)
rejected_records.extend(_rej)


# ── 工具函数 ──────────────────────────────────────────────────

def generate_token():
    return str(uuid.uuid4())


def local_parse_fallback(text):
    """AI不可用时的本地兜底解析"""
    now = datetime.now()

    frequency  = "once"
    day        = None
    start_date = None
    end_date   = None

    if any(k in text for k in ["每天", "每日", "daily"]):
        frequency = "daily"
    elif any(k in text for k in ["每周", "每星期"]):
        frequency = "weekly"
        day = "monday"
    elif any(k in text for k in ["每月", "每个月"]):
        frequency = "monthly"
        m = re.search(r"(\d+)\s*号", text)
        day = m.group(1) if m else "15"
    else:
        if "后天" in text:
            d = now + timedelta(days=2)
        elif "明天" in text:
            d = now + timedelta(days=1)
        elif "下个月" in text:
            frequency = "daily"
            d = (now.replace(day=1) + timedelta(days=32)).replace(day=1)
            import calendar as _cal
            last_day = _cal.monthrange(d.year, d.month)[1]
            end_date = f"{d.year:04d}-{d.month:02d}-{last_day:02d}"
        else:
            d = now
        start_date = d.strftime("%Y-%m-%d")
        if frequency == "once":
            end_date = start_date

    amount_limit = None
    m = re.search(r"(\d+)\s*元", text)
    if m:
        amount_limit = int(m.group(1))

    qty_number = 1
    m = re.search(r"(\d+)\s*(份|个|件|盒|箱|杯|袋|瓶)", text)
    if m:
        qty_number = int(m.group(1))
        quantity = m.group(1) + m.group(2)
    else:
        quantity = "1"

    merchant = ""
    for wm in merchant_whitelist:
        if wm["name"] in text:
            merchant = wm["name"]
            break

    product = ""
    for wm in merchant_whitelist:
        for item in wm.get("inventory", []):
            if item["name"] in text:
                product = item["name"]
                break
        if product:
            break
    if not product:
        product = "咖啡豆"

    price_preference = "highest" if any(k in text for k in ["最贵", "最高", "最好"]) else "lowest"

    return {
        "frequency":        frequency,
        "day":              day,
        "product":          product,
        "merchant":         merchant,
        "quantity":         quantity,
        "qty_number":       qty_number,
        "amount_limit":     amount_limit,
        "start_date":       start_date,
        "end_date":         end_date,
        "price_preference": price_preference,
    }


def parse_user_request(request_text):
    """解析自然语言，返回规则列表（支持多条）"""
    client         = OpenAI(api_key=DEEPSEEK_API_KEY, base_url="https://api.deepseek.com")
    today_str      = datetime.now().strftime("%Y-%m-%d")
    tomorrow_str   = (datetime.now() + timedelta(days=1)).strftime("%Y-%m-%d")
    day_after_str  = (datetime.now() + timedelta(days=2)).strftime("%Y-%m-%d")
    next_month_1st = (datetime.now().replace(day=1) + timedelta(days=32)).replace(day=1).strftime("%Y-%m-%d")

    ex = (
        '[{"frequency":"once","day":null,"product":"咖啡豆","merchant":"","quantity":"1",'
        '"amount_limit":null,"start_date":"TOMORROW","end_date":"TOMORROW"},'
        '{"frequency":"once","day":null,"product":"咖啡豆","merchant":"","quantity":"1",'
        '"amount_limit":null,"start_date":"DAYAFTER","end_date":"DAYAFTER"}]'
    ).replace("TOMORROW", tomorrow_str).replace("DAYAFTER", day_after_str)

    lines = [
        "你是一个信用卡支付智能体，解析用户采购需求，返回JSON规则数组。",
        "",
        "今天=" + today_str + "  明天=" + tomorrow_str + "  后天=" + day_after_str + "  下个月1号=" + next_month_1st,
        "",
        "核心规则：用户若提到多个时间点，必须拆分成多条规则，每个时间点单独一条。",
        "比如：明天和后天=2条，每月1号和15号=2条，周一和周三=2条。",
        "",
        "每条规则字段（严格用双引号，null不加引号）：",
        "  frequency: once(单次)|daily(每天)|weekly(每周)|monthly(每月)",
        "  day: monthly填数字字符串如15, weekly填monday, 其他填null",
        "  product: 商品名",
        "  merchant: 商家名，没提到填空字符串",
        "  quantity: 数量字符串，如500g、1箱、10份",
        "  qty_number: 数量纯整数，如10份填10，500g填1，未明确填1",
        "  amount_limit: 金额上限整数，没提到填null",
        "  start_date: once填执行日期, 有延迟时填, 无延迟填null",
        "    明天=" + tomorrow_str + ", 后天=" + day_after_str + ", 下个月=" + next_month_1st,
        "  end_date: once任务=start_date, 下个月每天=下个月最后一天, 无限制填null",
        "  price_preference: 没有指定商家时选价策略: lowest(最低价默认)|highest(最高价)|any(任意)",
        "",
        "示例-明天和后天买咖啡豆:",
        ex,
        "",
        "只返回JSON数组，不含markdown代码块或其他文字。",
    ]
    prompt = "\n".join(lines)

    response = client.chat.completions.create(
        model="deepseek-chat",
        messages=[
            {"role": "system", "content": prompt},
            {"role": "user",   "content": request_text},
        ],
        temperature=0.1,
    )
    raw = response.choices[0].message.content.strip()
    if raw.startswith("```"):
        raw = raw.split("\n", 1)[-1].rsplit("```", 1)[0].strip()
    try:
        j0 = raw.find('[')
        j1 = raw.rfind(']') + 1
        if j0 >= 0 and j1 > j0:
            result = json.loads(raw[j0:j1])
            if isinstance(result, list):
                return result
        j0 = raw.find('{')
        j1 = raw.rfind('}') + 1
        return [json.loads(raw[j0:j1])]
    except Exception as e:
        print(f"parse error: {e}, raw: {raw}")
        return [{"frequency": "monthly", "day": 15, "product": "咖啡豆", "merchant": "",
                 "quantity": "1", "qty_number": 1, "amount_limit": None,
                 "start_date": None, "end_date": None, "price_preference": "lowest"}]


def find_merchant_and_product(parsed_info):
    """返回 (merchant_obj, product_item, reason_if_failed)"""
    merchant_name    = parsed_info.get("merchant", "").strip()
    product_name     = parsed_info.get("product", "").strip()
    price_preference = parsed_info.get("price_preference", "lowest")

    if merchant_name:
        merchant = next((m for m in merchant_whitelist if m["name"] == merchant_name), None)
        if not merchant:
            return None, None, f"商家「{merchant_name}」不在白名单中，拒绝下单"
        product_item = next((i for i in merchant.get("inventory", []) if i["name"] == product_name), None)
        if not product_item:
            return merchant, None, f"商家「{merchant['name']}」没有商品「{product_name}」"
        if product_item["stock"] <= 0:
            return merchant, None, f"商家「{merchant['name']}」的「{product_name}」库存不足"
        return merchant, product_item, None

    candidates = []
    for m in merchant_whitelist:
        item = next((i for i in m.get("inventory", []) if i["name"] == product_name and i["stock"] > 0), None)
        if item:
            candidates.append((m, item))

    if not candidates:
        return None, None, f"所有白名单商家均无「{product_name}」有效库存"

    if price_preference == "highest":
        candidates.sort(key=lambda x: x[1]["price"], reverse=True)
    else:
        candidates.sort(key=lambda x: x[1]["price"])

    merchant, product_item = candidates[0]
    return merchant, product_item, None


def add_rejected_record(rule_id, parsed_info, reason, user_input=""):
    rejected_records.append({
        "id":           len(rejected_records) + 1,
        "rule_id":      rule_id,
        "user_input":   user_input,
        "product":      parsed_info.get("product", ""),
        "quantity":     parsed_info.get("quantity", ""),
        "amount_limit": parsed_info.get("amount_limit"),
        "session_max":  parsed_info.get("session_max", SYSTEM_MAX),
        "reason":       reason,
        "timestamp":    datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    })


# ── 日历计划写入 ──────────────────────────────────────────────

def write_plan_to_calendar(rule_id, user_input, parsed_info):
    """规则创建时立即把计划日期写入日历（今天执行的跳过，由execute_purchase写实际结果）"""
    try:
        freq       = parsed_info.get("frequency", "once")
        start_date = parsed_info.get("start_date")
        product    = parsed_info.get("product", "")
        now        = datetime.now()
        today_str  = now.strftime("%Y-%m-%d")

        if freq == "once":
            plan_date = start_date if start_date else today_str
            if plan_date == today_str:
                print(f"[日历] 规则{rule_id} once今天执行，跳过计划中，等待实际结果")
                return
            save_calendar_event(
                date_str=plan_date,
                rule_id=rule_id,
                rule_desc=user_input[:40],
                exec_status="计划中",
                product=product,
                amount=0,
                merchant_name="",
            )

        elif freq == "daily":
            plan_date = start_date if start_date else today_str
            if plan_date == today_str:
                print(f"[日历] 规则{rule_id} daily今天开始执行，跳过计划中，等待实际结果")
                return
            save_calendar_event(
                date_str=plan_date,
                rule_id=rule_id,
                rule_desc=user_input[:40],
                exec_status="计划中(每日)",
                product=product,
                amount=0,
                merchant_name="",
            )

        elif freq == "monthly":
            day = parsed_info.get("day", 1)
            try:
                plan_date = datetime(now.year, now.month, int(day)).strftime("%Y-%m-%d")
            except ValueError:
                return
            if plan_date == today_str:
                print(f"[日历] 规则{rule_id} monthly今天执行，跳过计划中，等待实际结果")
                return
            save_calendar_event(
                date_str=plan_date,
                rule_id=rule_id,
                rule_desc=user_input[:40],
                exec_status="计划中(每月)",
                product=product,
                amount=0,
                merchant_name="",
            )

        elif freq == "weekly":
            wmap = {"monday": 0, "tuesday": 1, "wednesday": 2, "thursday": 3,
                    "friday": 4, "saturday": 5, "sunday": 6}
            target_wd  = wmap.get(str(parsed_info.get("day", "monday")).lower(), 0)
            days_ahead = (target_wd - now.weekday()) % 7
            plan_date  = (now + timedelta(days=days_ahead)).strftime("%Y-%m-%d")
            if plan_date == today_str:
                print(f"[日历] 规则{rule_id} weekly今天执行，跳过计划中，等待实际结果")
                return
            save_calendar_event(
                date_str=plan_date,
                rule_id=rule_id,
                rule_desc=user_input[:40],
                exec_status="计划中(每周)",
                product=product,
                amount=0,
                merchant_name="",
            )

        print(f"[日历] 规则{rule_id} 计划写入成功: {plan_date} {freq}")

    except Exception as e:
        print(f"[日历写入失败] 规则{rule_id}: {e}")
        import traceback
        traceback.print_exc()


# ── 执行购买 ──────────────────────────────────────────────────

def execute_purchase(rule_id):
    rule = next((r for r in user_rules if r["id"] == rule_id), None)
    if not rule or not rule.get("active", True):
        return False

    parsed_info = rule["parsed_info"]
    user_input  = rule.get("user_input", "")

    def _reject(reason):
        add_rejected_record(rule_id, parsed_info, reason, user_input)
        _log_history(rule, "rejected", reason)
        save_rejected(rejected_records)
        save_rules(user_rules)
        save_calendar_event(
            date_str=datetime.now().strftime("%Y-%m-%d"),
            rule_id=rule_id,
            rule_desc=user_input[:40],
            exec_status="拒绝",
            product=parsed_info.get("product", ""),
            amount=0,
            merchant_name="",
        )
        print(f"[拒绝] 规则{rule_id}: {reason}")

    merchant, product_item, reason = find_merchant_and_product(parsed_info)
    if reason:
        _reject(reason)
        return False

    effective_max = parsed_info.get("session_max", SYSTEM_MAX)
    user_limit    = parsed_info.get("amount_limit")
    product_price = product_item["price"]
    qty_number    = max(int(parsed_info.get("qty_number") or 1), 1)

    unit_amount  = min(product_price, user_limit) if user_limit is not None else product_price
    total_amount = unit_amount * qty_number

    if total_amount > effective_max:
        _reject(f"本次总价 ¥{unit_amount}×{qty_number}=¥{total_amount} 超过上限 ¥{effective_max}")
        return False

    token = generate_token()
    transaction = {
        "id":         len(transaction_records) + 1,
        "rule_id":    rule_id,
        "user_input": user_input,
        "product":    parsed_info.get("product"),
        "quantity":   parsed_info.get("quantity", "1"),
        "qty_number": qty_number,
        "unit_price": unit_amount,
        "amount":     total_amount,
        "merchant":   merchant,
        "token":      token,
        "timestamp":  datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "status":     "成功",
    }
    transaction_records.append(transaction)
    product_item["stock"] -= 1
    _log_history(rule, "success")
    save_transactions(transaction_records)
    save_merchants(merchant_whitelist)
    save_rules(user_rules)
    save_calendar_event(
        date_str=datetime.now().strftime("%Y-%m-%d"),
        rule_id=rule_id,
        rule_desc=user_input[:40],
        exec_status="成功",
        product=parsed_info.get("product", ""),
        amount=total_amount,
        merchant_name=merchant["name"],
    )
    print(f"[成功] 规则{rule_id}: {parsed_info.get('product')} ¥{unit_amount}×{qty_number}=¥{total_amount} @ {merchant['name']}")
    return True


def _log_history(rule, status, reason=None):
    if "execution_history" not in rule:
        rule["execution_history"] = []
    entry = {"time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "status": status}
    if reason:
        entry["reason"] = reason
    rule["execution_history"].append(entry)


# ── 定时任务调度 ──────────────────────────────────────────────

def check_and_execute_monthly(rule_id, target_day):
    now  = datetime.now()
    rule = next((r for r in user_rules if r["id"] == rule_id), None)
    if not rule:
        return
    start_date = rule["parsed_info"].get("start_date")
    if start_date:
        try:
            if now.date() < datetime.strptime(start_date, "%Y-%m-%d").date():
                print(f"[跳过] 规则{rule_id} 尚未到开始日期 {start_date}")
                return
        except Exception:
            pass
    try:
        if now.day == int(target_day):
            execute_purchase(rule_id)
    except Exception as e:
        print(f"月度任务检查出错: {e}")


def check_and_execute_daily(rule_id):
    now  = datetime.now()
    rule = next((r for r in user_rules if r["id"] == rule_id), None)
    if not rule or not rule.get("active", True):
        return
    pi         = rule["parsed_info"]
    start_date = pi.get("start_date")
    end_date   = pi.get("end_date")
    today      = now.date()
    if start_date:
        try:
            if today < datetime.strptime(start_date, "%Y-%m-%d").date():
                print(f"[跳过] 规则{rule_id} 尚未到开始日期 {start_date}")
                return
        except Exception:
            pass
    if end_date:
        try:
            if today > datetime.strptime(end_date, "%Y-%m-%d").date():
                print(f"[自动结束] 规则{rule_id} 已过结束日期 {end_date}，自动取消")
                rule["active"]       = False
                rule["cancelled_at"] = now.strftime("%Y-%m-%d %H:%M:%S")
                save_rules(user_rules)
                return
        except Exception:
            pass
    execute_purchase(rule_id)


def schedule_rule(rule):
    parsed_info = rule["parsed_info"]
    frequency   = parsed_info.get("frequency", "monthly")
    day         = parsed_info.get("day", 15)
    rule_id     = rule["id"]

    if frequency == "once":
        pass
    elif frequency == "daily":
        schedule.every().day.do(check_and_execute_daily, rule_id=rule_id)
    elif frequency == "weekly":
        day_map = {
            "monday":    schedule.every().monday,
            "tuesday":   schedule.every().tuesday,
            "wednesday": schedule.every().wednesday,
            "thursday":  schedule.every().thursday,
            "friday":    schedule.every().friday,
            "saturday":  schedule.every().saturday,
            "sunday":    schedule.every().sunday,
        }
        day_map.get(str(day).lower(), schedule.every().monday).do(
            check_and_execute_daily, rule_id=rule_id
        )
    else:  # monthly
        schedule.every().day.do(check_and_execute_monthly, rule_id=rule_id, target_day=day)


def run_schedule():
    while True:
        schedule.run_pending()
        time.sleep(30)

threading.Thread(target=run_schedule, daemon=True).start()

for _r in user_rules:
    if _r.get("active"):
        schedule_rule(_r)


# ── Flask 路由 ────────────────────────────────────────────────

@app.route('/')
def index():
    return render_template('index.html', system_max=SYSTEM_MAX)


@app.route('/process_request', methods=['POST'])
def process_request():
    import traceback
    user_input = request.form['user_input'].strip()
    amount_str = request.form.get('amount_limit', '').strip()
    print(f'[提交] 用户输入: {user_input}')

    try:
        parsed_list = parse_user_request(user_input)
        print(f'[AI解析] 返回 {len(parsed_list)} 条规则: {parsed_list}')
    except Exception as e:
        print(f'[AI解析失败] {e}')
        traceback.print_exc()
        parsed_list = [local_parse_fallback(user_input)]
        print(f'[兜底解析] {parsed_list}')

    session_max = SYSTEM_MAX
    if amount_str:
        try:
            session_max = int(amount_str)
        except ValueError:
            pass

    for parsed_info in parsed_list:
        parsed_info['session_max'] = session_max

        # ── 商家/商品预检 ──────────────────────────────────────
        merchant_pre, product_pre, pre_reason = find_merchant_and_product(parsed_info)
        if pre_reason:
            rejected_records.append({
                "id":            len(rejected_records) + 1,
                "rule_id":       None,
                "user_input":    user_input,
                "product":       parsed_info.get("product", ""),
                "quantity":      parsed_info.get("quantity", ""),
                "amount_limit":  parsed_info.get("amount_limit"),
                "session_max":   session_max,
                "merchant_name": parsed_info.get("merchant", ""),
                "reason":        pre_reason + "，规则已拒绝",
                "timestamp":     datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            })
            save_rejected(rejected_records)
            continue

        # ── 金额预检 ──────────────────────────────────────────
        pre_price  = product_pre["price"]
        pre_qty    = max(int(parsed_info.get("qty_number") or 1), 1)
        pre_ulimit = parsed_info.get("amount_limit")
        pre_unit   = min(pre_price, pre_ulimit) if pre_ulimit is not None else pre_price
        pre_total  = pre_unit * pre_qty
        if pre_total > session_max:
            rejected_records.append({
                "id":            len(rejected_records) + 1,
                "rule_id":       None,
                "user_input":    user_input,
                "product":       parsed_info.get("product", ""),
                "quantity":      parsed_info.get("quantity", ""),
                "amount_limit":  parsed_info.get("amount_limit"),
                "session_max":   session_max,
                "merchant_name": parsed_info.get("merchant", ""),
                "reason":        f"金额预检不通过：¥{pre_unit}×{pre_qty}=¥{pre_total} 超过上限 ¥{session_max}，规则已拒绝",
                "timestamp":     datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            })
            save_rejected(rejected_records)
            print(f"[金额预检拒绝] ¥{pre_unit}×{pre_qty}=¥{pre_total} 超过上限 ¥{session_max}")
            continue

        # ── 创建规则 ──────────────────────────────────────────
        rule_id = len(user_rules) + 1
        rule = {
            "id":                rule_id,
            "user_input":        user_input,
            "parsed_info":       parsed_info,
            "created_at":        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "active":            True,
            "execution_history": [],
        }
        user_rules.append(rule)
        print(f'[规则创建] ID={rule_id}, 商品={parsed_info.get("product")}, 频率={parsed_info.get("frequency")}')
        try:
            save_rules(user_rules)
        except Exception as _e:
            print(f'[存储失败] {_e}')
            traceback.print_exc()
        schedule_rule(rule)

        # ── 规则创建时立即写入日历计划 ────────────────────────
        write_plan_to_calendar(rule_id, user_input, parsed_info)

        # ── 今天是执行日则立即触发 ────────────────────────────
        now        = datetime.now()
        frequency  = parsed_info.get("frequency", "monthly")
        day        = parsed_info.get("day", 1)
        start_date = parsed_info.get("start_date")
        started    = True
        if start_date:
            try:
                started = (now.date() >= datetime.strptime(start_date, "%Y-%m-%d").date())
            except Exception:
                pass
        should_run_today = False
        if started:
            try:
                if frequency == "once":
                    should_run_today = (start_date == now.strftime("%Y-%m-%d")) if start_date else True
                elif frequency == "monthly":
                    should_run_today = (now.day == int(day))
                elif frequency == "weekly":
                    wmap = {"monday": 0, "tuesday": 1, "wednesday": 2, "thursday": 3,
                            "friday": 4, "saturday": 5, "sunday": 6}
                    should_run_today = (now.weekday() == wmap.get(str(day).lower(), -1))
                elif frequency == "daily":
                    should_run_today = True
            except Exception:
                pass
        if should_run_today:
            threading.Thread(target=execute_purchase, args=(rule_id,), daemon=True).start()

    return redirect(url_for('dashboard'))


@app.route('/dashboard')
def dashboard():
    return render_template(
        'dashboard.html',
        rules=user_rules,
        transactions=transaction_records,
        rejected=rejected_records,
    )


@app.route('/merchants')
def merchants():
    return render_template('merchants.html', merchants=merchant_whitelist)


@app.route('/add_merchant', methods=['POST'])
def add_merchant():
    name     = request.form['name'].strip()
    category = request.form['category'].strip()

    item_names  = request.form.getlist('item_name[]')
    item_prices = request.form.getlist('item_price[]')
    item_stocks = request.form.getlist('item_stock[]')

    inventory = []
    for n, p, s in zip(item_names, item_prices, item_stocks):
        n = n.strip()
        if not n:
            continue
        try:
            price = int(p)
            stock = int(s)
        except (ValueError, TypeError):
            price, stock = 0, 0
        inventory.append({"name": n, "price": price, "stock": stock})

    new_id = max((m["id"] for m in merchant_whitelist), default=0) + 1
    merchant_whitelist.append({
        "id":        new_id,
        "name":      name,
        "category":  category,
        "inventory": inventory,
    })
    save_merchants(merchant_whitelist)
    return redirect(url_for('merchants'))


@app.route('/delete_merchant/<int:merchant_id>')
def delete_merchant(merchant_id):
    global merchant_whitelist
    merchant_whitelist = [m for m in merchant_whitelist if m["id"] != merchant_id]
    save_merchants(merchant_whitelist)
    return redirect(url_for('merchants'))


@app.route('/transaction/<int:transaction_id>')
def transaction_detail(transaction_id):
    t = next((t for t in transaction_records if t["id"] == transaction_id), None)
    if not t:
        return "交易记录不存在", 404
    return render_template('transaction_detail.html', transaction=t)


@app.route('/settings', methods=['GET', 'POST'])
def settings():
    global SYSTEM_MAX
    message = None
    if request.method == 'POST':
        try:
            new_max = int(request.form['system_max'])
            if new_max < 1:
                message = ('danger', '上限必须大于0')
            else:
                SYSTEM_MAX = new_max
                message = ('success', f'系统单次上限已更新为 ¥{SYSTEM_MAX}')
        except ValueError:
            message = ('danger', '请输入有效数字')
    return render_template('settings.html', system_max=SYSTEM_MAX, message=message)


@app.route('/cancel_rule/<int:rule_id>')
def cancel_rule(rule_id):
    rule = next((r for r in user_rules if r["id"] == rule_id), None)
    if rule:
        rule["active"]       = False
        rule["cancelled_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        jobs_to_cancel = [j for j in schedule.jobs if j.job_func.keywords.get("rule_id") == rule_id]
        for j in jobs_to_cancel:
            schedule.cancel_job(j)
        save_rules(user_rules)
        print(f"[取消] 规则{rule_id} 已取消，移除 {len(jobs_to_cancel)} 个定时任务")
    return redirect(url_for('dashboard'))


@app.route('/calendar')
def calendar_page():
    return render_template('calendar.html')


@app.route('/api/calendar')
def api_calendar():
    now   = datetime.now()
    year  = int(request.args.get('year',  now.year))
    month = int(request.args.get('month', now.month))

    _, days_in_month = calendar.monthrange(year, month)
    first_weekday    = calendar.monthrange(year, month)[0]

    cal_events = load_calendar_events(year=year, month=month)

    # ── 修复：过滤掉"计划中"状态，只保留实际执行结果（成功/拒绝）──
    PLAN_STATUSES = {"计划中", "计划中(每日)", "计划中(每月)", "计划中(每周)"}
    event_map = {}
    for ev in cal_events:
        if ev["exec_status"] not in PLAN_STATUSES:
            event_map.setdefault(ev["date"], []).append(ev)

    cells = []
    for _ in range(first_weekday):
        cells.append(None)

    for day_num in range(1, days_in_month + 1):
        date_str  = f"{year:04d}-{month:02d}-{day_num:02d}"
        cell_date = datetime(year, month, day_num).date()
        tasks     = []

        for rule in user_rules:
            if not rule.get("active", True):
                continue
            pi         = rule["parsed_info"]
            freq       = pi.get("frequency", "monthly")
            day        = pi.get("day", 1)
            start_date = pi.get("start_date")
            end_date   = pi.get("end_date")

            if start_date:
                try:
                    if cell_date < datetime.strptime(start_date, "%Y-%m-%d").date():
                        continue
                except Exception:
                    pass
            if end_date:
                try:
                    if cell_date > datetime.strptime(end_date, "%Y-%m-%d").date():
                        continue
                except Exception:
                    pass
            try:
                if freq == "once":
                    if start_date and date_str == start_date:
                        tasks.append({"id": rule["id"], "desc": rule["user_input"][:30]})
                elif freq == "monthly":
                    if day_num == int(day):
                        tasks.append({"id": rule["id"], "desc": rule["user_input"][:30]})
                elif freq == "daily":
                    tasks.append({"id": rule["id"], "desc": rule["user_input"][:30]})
                elif freq == "weekly":
                    wmap = {"monday": 0, "tuesday": 1, "wednesday": 2, "thursday": 3,
                            "friday": 4, "saturday": 5, "sunday": 6}
                    if datetime(year, month, day_num).weekday() == wmap.get(str(day).lower(), -1):
                        tasks.append({"id": rule["id"], "desc": rule["user_input"][:30]})
            except Exception:
                pass

        # ── 修复：已有实际执行结果的日期，从 tasks 中移除对应规则，避免重复显示 ──
        executed_rule_ids = {ev["rule_id"] for ev in event_map.get(date_str, [])}
        tasks = [t for t in tasks if t["id"] not in executed_rule_ids]

        cells.append({
            "day":    day_num,
            "date":   date_str,
            "tasks":  tasks,
            "events": event_map.get(date_str, []),
        })

    return jsonify({
        "year":  year,
        "month": month,
        "today": now.strftime("%Y-%m-%d"),
        "cells": cells,
    })


if __name__ == '__main__':
    print("🚀 启动 Agentic Commerce ...")
    app.run(debug=True, port=5000)