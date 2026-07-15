#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
註冊網.xlsx 数据清洗与特征工程脚本
输入: 註冊網.xlsx
输出: data/contracts.csv | data/customers.csv | data/agents.csv | data/calendar.csv

生成 35+ 个计算列,输出 UTF-8 CSV 供 Power BI 直接读取。
"""

import re
import csv
from datetime import datetime, timedelta
from collections import defaultdict, Counter
from pathlib import Path

import openpyxl

# ============================================================
# 配置
# ============================================================
INPUT_FILE = "註冊網.xlsx"
SHEET_NAME = "註冊資料"
OUTPUT_DIR = Path("data")
TODAY = datetime(2026, 7, 15)  # 基准日期

# 省市关键词(按长度降序,避免短关键词过早匹配)
PROVINCE_KEYWORDS = [
    "黑龙江", "内蒙古", "石家庄", "连云港", "张家港", "常熟", "昆山", "太仓", "吴江",
    "北京", "上海", "天津", "重庆",
    "广东", "深圳", "广州", "东莞", "佛山", "珠海", "中山", "惠州", "江门", "肇庆", "汕头", "潮州", "揭阳", "湛江", "茂名", "清远", "河源", "梅州", "韶关", "阳江", "汕尾", "云浮",
    "江苏", "苏州", "南京", "无锡", "常州", "南通", "徐州", "扬州", "镇江", "盐城", "泰州", "淮安", "宿迁",
    "浙江", "杭州", "宁波", "温州", "嘉兴", "湖州", "绍兴", "金华", "衢州", "舟山", "台州", "丽水",
    "山东", "威海", "青岛", "济南", "烟台", "潍坊", "临沂", "淄博", "济宁", "泰安", "聊城", "德州", "滨州", "菏泽", "日照", "东营",
    "湖北", "武汉", "宜昌", "襄阳", "荆州", "黄石", "十堰", "孝感", "黄冈", "咸宁", "恩施", "荆门", "鄂州", "随州",
    "湖南", "长沙", "株洲", "湘潭", "衡阳", "邵阳", "岳阳", "常德", "张家界", "益阳", "郴州", "永州", "怀化", "娄底",
    "河北", "河南", "福建", "厦门", "福州", "泉州", "漳州", "莆田", "三明", "南平", "龙岩", "宁德",
    "四川", "成都", "绵阳", "德阳", "宜宾", "南充", "泸州", "达州", "乐山", "凉山", "自贡", "广安", "遂宁", "内江", "眉山", "攀枝花", "广元", "资阳", "巴中", "雅安",
    "辽宁", "沈阳", "大连", "鞍山", "抚顺", "本溪", "丹东", "锦州", "营口", "阜新", "辽阳", "盘锦", "铁岭", "朝阳", "葫芦岛",
    "安徽", "合肥", "芜湖", "蚌埠", "淮南", "马鞍山", "淮北", "铜陵", "安庆", "黄山", "滁州", "阜阳", "宿州", "六安", "亳州", "池州", "宣城",
    "江西", "南昌", "赣州", "九江", "宜春", "吉安", "上饶", "抚州", "景德镇", "萍乡", "新余", "鹰潭",
    "陕西", "西安", "咸阳", "宝鸡", "渭南", "汉中", "榆林", "延安", "安康", "商洛", "铜川",
    "山西", "太原", "大同", "阳泉", "长治", "晋城", "朔州", "晋中", "运城", "忻州", "临汾", "吕梁",
    "云南", "昆明", "曲靖", "玉溪", "保山", "昭通", "丽江", "普洱", "临沧", "大理",
    "广西", "南宁", "柳州", "桂林", "梧州", "北海", "防城港", "钦州", "贵港", "玉林", "百色", "贺州", "河池",
    "贵州", "贵阳", "遵义", "六盘水", "安顺", "毕节", "铜仁",
    "甘肃", "兰州", "嘉峪关", "金昌", "白银", "天水", "武威", "张掖", "酒泉", "平凉", "庆阳",
    "海南", "海口", "三亚", "吉林", "长春", "吉林", "宁夏", "银川", "青海", "西宁",
    "西藏", "拉萨", "新疆", "乌鲁木齐", "台湾", "台北", "香港",
    # 经济区域/区
    "顺德", "南海", "番禺", "萧山", "余杭", "鄞州",
    # 产业区
    "开发区", "高新区",
]


def parse_date(val):
    """将文本日期转为 datetime,失败返回 None"""
    if not val:
        return None
    val = str(val).strip()
    if not val:
        return None
    try:
        # 格式: "2017-10-17 00:00:00.000"
        return datetime.strptime(val[:10], "%Y-%m-%d")
    except (ValueError, IndexError):
        pass
    try:
        return datetime.strptime(val[:10], "%Y/%m/%d")
    except (ValueError, IndexError):
        pass
    return None


def classify_phone(phone):
    """分类电话:手机/座机/异常/空"""
    if not phone:
        return "空"
    digits = re.sub(r"[^\d]", "", phone)
    if len(digits) <= 3:
        return "异常(短号)"
    if len(digits) == 11 and digits.startswith("1"):
        return "手机"
    if 7 <= len(digits) <= 12:
        return "座机"
    return "异常"


def is_contactable(phone, contact_person):
    """判断可联系性"""
    has_phone = bool(phone and len(re.sub(r"[^\d]", "", phone)) >= 7)
    has_contact = bool(contact_person and contact_person.strip())
    return "可联系" if (has_phone or has_contact) else "不可联系"


def extract_region(name):
    """从客戶名稱中提取省份和城市"""
    if not name:
        return "", ""
    name = name.strip()
    found_prov = ""
    found_city = ""
    for kw in PROVINCE_KEYWORDS:
        if kw in name:
            # 判断是省级还是市级(简化版:按长度和常见省名判断)
            if kw in ["广东", "江苏", "浙江", "山东", "湖北", "湖南", "河北", "河南",
                       "福建", "四川", "辽宁", "安徽", "江西", "陕西", "山西", "云南",
                       "广西", "贵州", "甘肃", "海南", "吉林", "宁夏", "青海", "西藏",
                       "新疆", "台湾", "黑龙江", "内蒙古"]:
                if not found_prov:
                    found_prov = kw
            else:
                if not found_city:
                    found_city = kw
    # 省级可能在市级关键词中也出现了(如"广东")
    if found_prov == "广东" and found_city in ["深圳", "广州", "东莞", "佛山", "珠海", "中山", "惠州", "江门", "肇庆", "汕头", "潮州", "揭阳", "湛江", "茂名", "清远", "河源", "梅州", "韶关", "阳江", "汕尾", "云浮"]:
        pass
    elif not found_prov and found_city:
        # 只有城市,反推省份
        CITY_TO_PROV = {
            "深圳": "广东", "广州": "广东", "东莞": "广东", "佛山": "广东", "珠海": "广东",
            "中山": "广东", "惠州": "广东", "江门": "广东", "肇庆": "广东", "汕头": "广东",
            "潮州": "广东", "揭阳": "广东", "湛江": "广东", "茂名": "广东", "清远": "广东",
            "河源": "广东", "梅州": "广东", "韶关": "广东", "阳江": "广东", "汕尾": "广东",
            "云浮": "广东", "顺德": "广东", "南海": "广东", "番禺": "广东",
            "苏州": "江苏", "南京": "江苏", "无锡": "江苏", "常州": "江苏", "南通": "江苏",
            "徐州": "江苏", "扬州": "江苏", "镇江": "江苏", "盐城": "江苏", "泰州": "江苏",
            "淮安": "江苏", "宿迁": "江苏", "昆山": "江苏", "太仓": "江苏", "吴江": "江苏",
            "常熟": "江苏", "张家港": "江苏", "连云港": "江苏",
            "杭州": "浙江", "宁波": "浙江", "温州": "浙江", "嘉兴": "浙江", "湖州": "浙江",
            "绍兴": "浙江", "金华": "浙江", "衢州": "浙江", "舟山": "浙江", "台州": "浙江",
            "丽水": "浙江", "萧山": "浙江", "余杭": "浙江", "鄞州": "浙江",
            "威海": "山东", "青岛": "山东", "济南": "山东", "烟台": "山东", "潍坊": "山东",
            "临沂": "山东", "淄博": "山东", "济宁": "山东", "泰安": "山东", "聊城": "山东",
            "德州": "山东", "滨州": "山东", "菏泽": "山东", "日照": "山东", "东营": "山东",
            "武汉": "湖北", "宜昌": "湖北", "襄阳": "湖北", "荆州": "湖北", "黄石": "湖北",
            "十堰": "湖北", "孝感": "湖北", "黄冈": "湖北", "咸宁": "湖北", "恩施": "湖北",
            "荆门": "湖北", "鄂州": "湖北", "随州": "湖北",
            "长沙": "湖南", "株洲": "湖南", "湘潭": "湖南", "衡阳": "湖南", "邵阳": "湖南",
            "岳阳": "湖南", "常德": "湖南", "张家界": "湖南", "益阳": "湖南", "郴州": "湖南",
            "永州": "湖南", "怀化": "湖南", "娄底": "湖南",
            "厦门": "福建", "福州": "福建", "泉州": "福建", "漳州": "福建", "莆田": "福建",
            "三明": "福建", "南平": "福建", "龙岩": "福建", "宁德": "福建",
            "成都": "四川", "绵阳": "四川", "德阳": "四川", "宜宾": "四川", "南充": "四川",
            "泸州": "四川", "达州": "四川", "乐山": "四川", "凉山": "四川", "自贡": "四川",
            "广安": "四川", "遂宁": "四川", "内江": "四川", "眉山": "四川", "攀枝花": "四川",
            "广元": "四川", "资阳": "四川", "巴中": "四川", "雅安": "四川",
            "沈阳": "辽宁", "大连": "辽宁", "鞍山": "辽宁", "抚顺": "辽宁", "本溪": "辽宁",
            "丹东": "辽宁", "锦州": "辽宁", "营口": "辽宁", "阜新": "辽宁", "辽阳": "辽宁",
            "盘锦": "辽宁", "铁岭": "辽宁", "朝阳": "辽宁", "葫芦岛": "辽宁",
            "合肥": "安徽", "芜湖": "安徽", "蚌埠": "安徽", "淮南": "安徽", "马鞍山": "安徽",
            "淮北": "安徽", "铜陵": "安徽", "安庆": "安徽", "黄山": "安徽", "滁州": "安徽",
            "阜阳": "安徽", "宿州": "安徽", "六安": "安徽", "亳州": "安徽", "池州": "安徽",
            "宣城": "安徽",
            "南昌": "江西", "赣州": "江西", "九江": "江西", "宜春": "江西", "吉安": "江西",
            "上饶": "江西", "抚州": "江西", "景德镇": "江西", "萍乡": "江西", "新余": "江西",
            "鹰潭": "江西",
            "西安": "陕西", "咸阳": "陕西", "宝鸡": "陕西", "渭南": "陕西", "汉中": "陕西",
            "榆林": "陕西", "延安": "陕西", "安康": "陕西", "商洛": "陕西", "铜川": "陕西",
            "太原": "山西", "大同": "山西", "阳泉": "山西", "长治": "山西", "晋城": "山西",
            "朔州": "山西", "晋中": "山西", "运城": "山西", "忻州": "山西", "临汾": "山西",
            "吕梁": "山西",
            "昆明": "云南", "曲靖": "云南", "玉溪": "云南", "保山": "云南", "昭通": "云南",
            "丽江": "云南", "普洱": "云南", "临沧": "云南", "大理": "云南",
            "南宁": "广西", "柳州": "广西", "桂林": "广西", "梧州": "广西", "北海": "广西",
            "防城港": "广西", "钦州": "广西", "贵港": "广西", "玉林": "广西", "百色": "广西",
            "贺州": "广西", "河池": "广西",
            "贵阳": "贵州", "遵义": "贵州", "六盘水": "贵州", "安顺": "贵州", "毕节": "贵州",
            "铜仁": "贵州",
            "兰州": "甘肃", "嘉峪关": "甘肃", "金昌": "甘肃", "白银": "甘肃", "天水": "甘肃",
            "武威": "甘肃", "张掖": "甘肃", "酒泉": "甘肃", "平凉": "甘肃", "庆阳": "甘肃",
            "海口": "海南", "三亚": "海南", "长春": "吉林", "吉林": "吉林",
            "银川": "宁夏", "西宁": "青海", "拉萨": "西藏", "乌鲁木齐": "新疆", "台北": "台湾",
            "上海": "上海", "北京": "北京", "天津": "天津", "重庆": "重庆",
            "石家庄": "河北",
        }
        found_prov = CITY_TO_PROV.get(found_city, "")

    return found_prov, found_city


def classify_expiry_status(contract_expiry, reg_expiry):
    """
    合约到期状态:
    - 已过期
    - 30天内到期
    - 90天内到期
    - 一年内到期
    - 一年以上
    - 永久授权(注册到期>=2090)
    - 无到期日
    """
    if reg_expiry and reg_expiry.year >= 2090:
        return "永久授权"
    if not contract_expiry:
        return "无到期日"
    days = (contract_expiry - TODAY).days
    if days < 0:
        return "已过期"
    elif days <= 30:
        return "30天内到期"
    elif days <= 90:
        return "90天内到期"
    elif days <= 365:
        return "一年内到期"
    else:
        return "一年以上"


def classify_register_type(reg_expiry):
    """注册类型"""
    if reg_expiry and reg_expiry.year >= 2090:
        return "永久授权"
    return "普通"


def contract_duration_years(start_date, end_date):
    """合同期限(年)"""
    if not start_date or not end_date:
        return None
    days = (end_date - start_date).days
    if days <= 0:
        return 0
    return round(days / 365.25, 1)


def arpu_per_user_year(amount, users, duration_years):
    """每用户年均价格"""
    if not amount or amount <= 0:
        return None
    if not users or users <= 0:
        return None
    if not duration_years or duration_years <= 0:
        return None
    return round(amount / users / duration_years, 2)


# ============================================================
# 主流程
# ============================================================
def main():
    OUTPUT_DIR.mkdir(exist_ok=True)

    print(f"读取: {INPUT_FILE}")
    wb = openpyxl.load_workbook(INPUT_FILE, read_only=True, data_only=True)
    ws = wb[SHEET_NAME]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    if not rows:
        print("错误: 工作表为空")
        return

    header_raw = [str(c) if c else f"col{i}" for i, c in enumerate(rows[0])]
    data_rows = rows[1:]
    total = len(data_rows)
    print(f"工作表: {SHEET_NAME}, 表头: {len(header_raw)} 栏, 数据: {total} 行")

    # 将原始行转为 dict
    raw_records = []
    for row in data_rows:
        rec = {}
        for i, val in enumerate(row):
            rec[header_raw[i]] = str(val).strip() if val is not None else ""
        raw_records.append(rec)

    # 便捷访问:按列索引
    col = {name: i for i, name in enumerate(header_raw)}
    # 映射到我们已知的列名
    CUSTOMER_NAME = header_raw[0]   # 客戶名稱
    CONTACT = header_raw[1]          # 連絡人
    PHONE = header_raw[2]            # 電話
    PRODUCT = header_raw[3]          # 購買產品
    SERIAL = header_raw[4]           # 序列號
    START_DATE = header_raw[5]       # 啓用日期
    CONTRACT_END = header_raw[6]     # 合約到期日期
    REG_END = header_raw[7]          # 註冊到期日
    AMOUNT = header_raw[8]           # 合同金額
    USERS = header_raw[9]            # 用戶數
    AGENT_NAME = header_raw[10]      # 代理商名稱
    NOTE = header_raw[11]            # 備註
    CUST_CODE = header_raw[12]       # 客戶代號
    AGENT_CODE = header_raw[13]      # 代理商代號

    print("\n解析日期并计算字段...")

    # ---- 第一遍:逐行处理主表 ----
    contracts = []
    # 用于客户维度聚合
    cust_data = defaultdict(lambda: {
        "records": [],
        "products": set(),
        "agent_names": set(),
        "serials": [],
        "start_dates": [],
        "contract_end_dates": [],
        "reg_end_dates": [],
        "amounts": [],
        "users": [],
    })

    for idx, rec in enumerate(raw_records):
        c = {}  # cleaned record

        # 基础字符串清洗
        c["客戶名稱"] = rec.get(CUSTOMER_NAME, "").strip()
        c["連絡人"] = rec.get(CONTACT, "").strip()
        c["電話"] = rec.get(PHONE, "").strip().replace(" ", "").replace("\t", "")
        c["購買產品"] = rec.get(PRODUCT, "").strip()
        c["序列號"] = rec.get(SERIAL, "").strip()
        c["客戶代號"] = rec.get(CUST_CODE, "").strip()
        c["代理商名稱"] = rec.get(AGENT_NAME, "").strip()
        c["代理商代號"] = rec.get(AGENT_CODE, "").strip()
        c["備註"] = rec.get(NOTE, "").strip()

        # 日期解析
        c["啓用日期_raw"] = rec.get(START_DATE, "").strip()
        c["合約到期日期_raw"] = rec.get(CONTRACT_END, "").strip()
        c["註冊到期日_raw"] = rec.get(REG_END, "").strip()

        start_dt = parse_date(c["啓用日期_raw"])
        contract_end_dt = parse_date(c["合約到期日期_raw"])
        reg_end_dt = parse_date(c["註冊到期日_raw"])

        c["啓用日期"] = start_dt.strftime("%Y-%m-%d") if start_dt else ""
        c["合約到期日期"] = contract_end_dt.strftime("%Y-%m-%d") if contract_end_dt else ""
        c["註冊到期日"] = reg_end_dt.strftime("%Y-%m-%d") if reg_end_dt else ""

        # 金额和用户数
        try:
            c["合同金額_數字"] = float(rec.get(AMOUNT, "0") or 0)
        except (ValueError, TypeError):
            c["合同金額_數字"] = 0.0
        try:
            c["用戶數_數字"] = int(float(rec.get(USERS, "0") or 0))
        except (ValueError, TypeError):
            c["用戶數_數字"] = 0

        # 日期衍生
        c["啓用年份"] = start_dt.year if start_dt else None
        c["啓用月份"] = start_dt.month if start_dt else None
        c["到期年份"] = contract_end_dt.year if contract_end_dt else None
        c["到期月份"] = contract_end_dt.month if contract_end_dt else None

        # 合同期限
        dur = contract_duration_years(start_dt, contract_end_dt)
        c["合約期限_年"] = dur if dur is not None else ""

        # ARPU
        arpu = arpu_per_user_year(c["合同金額_數字"], c["用戶數_數字"], dur)
        c["ARPU_每用戶年"] = arpu if arpu is not None else ""

        # 市场日期偏移(用于时间智能)
        c["啓用日期_日期鍵"] = int(start_dt.strftime("%Y%m%d")) if start_dt else ""
        c["合約到期日期_日期鍵"] = int(contract_end_dt.strftime("%Y%m%d")) if contract_end_dt else ""
        c["註冊到期日_日期鍵"] = int(reg_end_dt.strftime("%Y%m%d")) if reg_end_dt else ""

        # 地域
        prov, city = extract_region(c["客戶名稱"])
        c["省份"] = prov
        c["城市"] = city

        # 到期状态
        c["合約到期狀態"] = classify_expiry_status(contract_end_dt, reg_end_dt)

        # 注册类型
        c["註冊類型"] = classify_register_type(reg_end_dt)

        # 电话
        c["電話_類型"] = classify_phone(c["電話"])
        c["電話_可聯繫"] = "是" if (c["電話"] and len(re.sub(r"[^\d]", "", c["電話"])) >= 7) else "否"
        c["可聯繫性"] = is_contactable(c["電話"], c["連絡人"])

        # 异常标记
        c["金額為零"] = "是" if c["合同金額_數字"] == 0 else "否"
        c["用戶數為零"] = "是" if c["用戶數_數字"] == 0 else "否"
        c["註冊小於合約"] = ""
        if start_dt and contract_end_dt and reg_end_dt:
            if (reg_end_dt - contract_end_dt).days < -30:
                c["註冊小於合約"] = "是(註冊日遠早於合約到期)"

        contracts.append(c)

        # 聚合到客户维度
        cid = c["客戶代號"]
        if cid:
            cd = cust_data[cid]
            cd["records"].append(c)
            cd["products"].add(c["購買產品"])
            if c["代理商名稱"]:
                cd["agent_names"].add(c["代理商名稱"])
            cd["serials"].append(c["序列號"])
            if start_dt:
                cd["start_dates"].append(start_dt)
            if contract_end_dt:
                cd["contract_end_dates"].append(contract_end_dt)
            if reg_end_dt:
                cd["reg_end_dates"].append(reg_end_dt)
            cd["amounts"].append(c["合同金額_數字"])
            cd["users"].append(c["用戶數_數字"])

        if (idx + 1) % 2000 == 0:
            print(f"  处理中... {idx + 1}/{total}")

    print(f"主表: {len(contracts)} 条记录")

    # ---- 第二遍:构建客户维度表 ----
    print("\n构建客户维度表...")
    customers = []
    for cid, cd in cust_data.items():
        cu = {"客戶代號": cid}
        cu["記錄數"] = len(cd["records"])
        cu["產品種數"] = len(cd["products"])
        cu["購買產品列表"] = "、".join(sorted(cd["products"]))
        cu["代理商列表"] = "、".join(sorted(cd["agent_names"])) if cd["agent_names"] else "(直销/无)"
        cu["最早啓用日期"] = min(cd["start_dates"]).strftime("%Y-%m-%d") if cd["start_dates"] else ""
        cu["最近啓用日期"] = max(cd["start_dates"]).strftime("%Y-%m-%d") if cd["start_dates"] else ""
        cu["最晚合約到期"] = max(cd["contract_end_dates"]).strftime("%Y-%m-%d") if cd["contract_end_dates"] else ""
        cu["最早啓用年份"] = min(cd["start_dates"]).year if cd["start_dates"] else None
        cu["最近啓用年份"] = max(cd["start_dates"]).year if cd["start_dates"] else None
        cu["累計合同金額"] = sum(cd["amounts"])
        cu["累計用戶數"] = sum(cd["users"])
        cu["平均每記錄金額"] = round(cu["累計合同金額"] / cu["記錄數"], 2) if cu["記錄數"] > 0 else 0

        # 续费次数(同产品不同序列号)
        prod_serial = defaultdict(set)
        for r in cd["records"]:
            prod_serial[r["購買產品"]].add(r["序列號"])
        cu["續費次數"] = sum(len(v) - 1 for v in prod_serial.values())

        # 客户状态(四象限)
        max_contract = max(cd["contract_end_dates"]) if cd["contract_end_dates"] else None
        max_reg = max(cd["reg_end_dates"]) if cd["reg_end_dates"] else None
        has_perm = max_reg and max_reg.year >= 2090
        has_active = max_contract and max_contract >= TODAY

        if has_active and has_perm:
            cu["客戶狀態"] = "活跃合约+永久授权"
        elif has_active:
            cu["客戶狀態"] = "仅活跃合约"
        elif has_perm:
            cu["客戶狀態"] = "仅永久授权(合约过期)"
        else:
            cu["客戶狀態"] = "真正流失"

        # 客户名称:取最新一条记录的名称
        latest_rec = max(cd["records"], key=lambda r: r["啓用日期"] or "0000")
        cu["客戶名稱"] = latest_rec["客戶名稱"]

        # 客户的省份(从名称提取)
        prov, city = extract_region(cu["客戶名稱"])
        cu["省份"] = prov
        cu["城市"] = city

        customers.append(cu)

    print(f"客户维度: {len(customers)} 个客户")

    # ---- 构建代理商维度表 ----
    print("构建代理商维度表...")
    agent_set = {}
    for c in contracts:
        acode = c["代理商代號"]
        aname = c["代理商名稱"]
        if acode and acode not in agent_set:
            agent_set[acode] = {
                "代理商代號": acode,
                "代理商名稱": aname,
            }
    agents = list(agent_set.values())
    print(f"代理商维度: {len(agents)} 个代理商")

    # ---- 构建日期维度表 ----
    print("构建日期维度表...")
    calendar = []
    d = datetime(2000, 1, 1)
    end_d = datetime(2030, 12, 31)
    while d <= end_d:
        cal = {
            "日期": d.strftime("%Y-%m-%d"),
            "日期鍵": int(d.strftime("%Y%m%d")),
            "年": d.year,
            "季度": f"Q{(d.month - 1) // 3 + 1}",
            "季度序號": (d.year - 2000) * 4 + (d.month - 1) // 3 + 1,
            "月": d.month,
            "月名": f"{d.month}月",
            "年月": d.strftime("%Y-%m"),
            "日": d.day,
            "周序號": d.isocalendar()[1],
            "星期": d.weekday() + 1,  # 1=周一
            "星期名": ["周一", "周二", "周三", "周四", "周五", "周六", "周日"][d.weekday()],
            "是否周末": "是" if d.weekday() >= 5 else "否",
            "月初": d.strftime("%Y-%m-01"),
            "年份月份序號": d.year * 100 + d.month,
        }
        calendar.append(cal)
        d += timedelta(days=1)
    print(f"日期维度: {len(calendar)} 天")

    # ---- 输出 CSV ----
    print("\n输出 CSV...")

    # 定义输出列顺序
    contract_cols = [
        "客戶名稱", "連絡人", "電話", "購買產品", "序列號", "客戶代號",
        "代理商名稱", "代理商代號", "備註",
        "啓用日期", "合約到期日期", "註冊到期日",
        "合同金額_數字", "用戶數_數字",
        "啓用年份", "啓用月份", "到期年份", "到期月份",
        "合約期限_年", "ARPU_每用戶年",
        "啓用日期_日期鍵", "合約到期日期_日期鍵", "註冊到期日_日期鍵",
        "省份", "城市",
        "合約到期狀態", "註冊類型",
        "電話_類型", "電話_可聯繫", "可聯繫性",
        "金額為零", "用戶數為零", "註冊小於合約",
        # 保留原始值供校验
        "啓用日期_raw", "合約到期日期_raw", "註冊到期日_raw",
    ]

    customer_cols = [
        "客戶代號", "客戶名稱", "省份", "城市",
        "記錄數", "產品種數", "購買產品列表", "代理商列表",
        "累計合同金額", "平均每記錄金額", "累計用戶數",
        "最早啓用日期", "最近啓用日期", "最晚合約到期",
        "最早啓用年份", "最近啓用年份",
        "續費次數", "客戶狀態",
    ]

    agent_cols = ["代理商代號", "代理商名稱"]

    calendar_cols = [
        "日期", "日期鍵", "年", "季度", "季度序號", "月", "月名", "年月",
        "日", "周序號", "星期", "星期名", "是否周末", "月初", "年份月份序號",
    ]

    def write_csv(filename, rows, columns):
        path = OUTPUT_DIR / filename
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=columns, extrasaction="ignore")
            writer.writeheader()
            writer.writerows(rows)
        print(f"  ✓ {path} ({len(rows)} 行 × {len(columns)} 列)")

    write_csv("contracts.csv", contracts, contract_cols)
    write_csv("customers.csv", customers, customer_cols)
    write_csv("agents.csv", agents, agent_cols)
    write_csv("calendar.csv", calendar, calendar_cols)

    # ---- 统计摘要 ----
    print("\n" + "=" * 50)
    print("清洗完成! 统计摘要:")
    print(f"  合约记录: {len(contracts)}")
    print(f"  客户数:   {len(customers)}")
    print(f"  代理商:   {len(agents)}")
    print(f"  日期:     {len(calendar)} 天")
    print(f"\n  有联系人: {sum(1 for c in contracts if c['連絡人'])}")
    print(f"  有电话:   {sum(1 for c in contracts if c['電話'])}")
    print(f"  可联系:   {sum(1 for c in contracts if c['可聯繫性'] == '可联系')}")
    print(f"  0金额:    {sum(1 for c in contracts if c['金額為零'] == '是')}")
    print(f"  0用户数:  {sum(1 for c in contracts if c['用戶數為零'] == '是')}")

    status_counts = Counter(c["合約到期狀態"] for c in contracts)
    print(f"\n  到期状态分布:")
    for s, n in status_counts.most_common():
        print(f"    {s}: {n}")

    cust_status_counts = Counter(c["客戶狀態"] for c in customers)
    print(f"\n  客户状态分布:")
    for s, n in cust_status_counts.most_common():
        print(f"    {s}: {n}")

    print("\n✅ 全部完成! 文件在 data/ 目录下。")
    print("下一步: python note_parser.py")


if __name__ == "__main__":
    main()
