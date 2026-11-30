from __future__ import annotations

import re
from decimal import Decimal, ROUND_HALF_UP


# Explicit station/airport -> city mappings for standardized naming
STATION_MAP = {
    "新郑机场": "新郑",
    "上海虹桥": "上海",
    "上海南": "上海",
    "上海西": "上海",
    "上海松江": "上海",
    "上海浦东": "上海",
    "北京南": "北京",
    "北京西": "北京",
    "北京北": "北京",
    "北京东": "北京",
    "北京丰台": "北京",
    "北京朝阳": "北京",
    "北京大兴": "北京",
    "北京首都": "北京",
    "郑州东": "郑州",
    "郑州西": "郑州",
    "郑州航空港": "郑州",
    "郑州新郑": "郑州",
    "新乡东": "新乡",
    "新乡南": "新乡",
    "南京南": "南京",
    "南京": "南京",
    "杭州东": "杭州",
    "杭州西": "杭州",
    "杭州南": "杭州",
    "苏州北": "苏州",
    "苏州园区": "苏州",
    "苏州新区": "苏州",
    "无锡东": "无锡",
    "无锡新区": "无锡",
    "徐州东": "徐州",
    "淮安东": "淮安",
    "济南西": "济南",
    "济南东": "济南",
    "大明湖": "济南",
    "濮阳东": "濮阳",
    "许昌北": "许昌",
    "许昌东": "许昌",
    "兰考南": "兰考",
    "鹤壁东": "鹤壁",
    "安阳东": "安阳",
    "洛阳龙门": "洛阳",
    "开封北": "开封",
    "商丘": "商丘",
    "商丘东": "商丘",
    "南阳东": "南阳",
    "周口东": "周口",
    "驻马店西": "驻马店",
    "信阳东": "信阳",
    "漯河西": "漯河",
    "三门峡南": "三门峡",
    "深圳北": "深圳",
    "深圳东": "深圳",
    "深圳坪山": "深圳",
    "福田": "深圳",
    "广州南": "广州",
    "广州东": "广州",
    "广州白云": "广州",
    "汉口": "武汉",
    "武昌": "武汉",
    "武汉": "武汉",
    "长沙南": "长沙",
    "西安北": "西安",
    "成都东": "成都",
    "成都南": "成都",
    "成都西": "成都",
    "重庆北": "重庆",
    "重庆西": "重庆",
    "合肥南": "合肥",
    "天津西": "天津",
    "天津南": "天津",
    "青岛北": "青岛",
    "青岛西": "青岛",
    "厦门北": "厦门",
    "福州南": "福州",
    "南昌西": "南昌",
    "太原南": "太原",
    "沈阳北": "沈阳",
    "大连北": "大连",
    "长春西": "长春",
    "哈尔滨西": "哈尔滨",
    "昆明南": "昆明",
    "贵阳北": "贵阳",
    "南宁东": "南宁",
    "石家庄": "石家庄",
}

PROTECTED_CITIES = {
    "济南", "淮南", "淮北", "海东", "丹东", "海南", "甘南", "黄南",
    "黔南", "湘西", "海西", "延边", "黔东南", "黔西南", "镇江",
}

# 4-digit GB/T 2260 administrative division prefix from 18-digit Unified Social Credit Code [2:6]
TAX_AREA_CITY = {
    "1101": "北京", "1102": "北京",
    "1201": "天津", "1202": "天津",
    "3101": "上海", "3102": "上海",
    "5001": "重庆", "5002": "重庆",
    # 河南
    "4101": "郑州", "4102": "开封", "4103": "洛阳", "4104": "平顶山",
    "4105": "安阳", "4106": "鹤壁", "4107": "新乡", "4108": "焦作",
    "4109": "濮阳", "4110": "许昌", "4111": "漯河", "4112": "三门峡",
    "4113": "南阳", "4114": "商丘", "4115": "信阳", "4116": "周口",
    "4117": "驻马店", "4190": "济源",
    # 江苏
    "3201": "南京", "3202": "无锡", "3203": "徐州", "3204": "常州",
    "3205": "苏州", "3206": "南通", "3207": "连云港", "3208": "淮安",
    "3209": "盐城", "3210": "扬州", "3211": "镇江", "3212": "泰州", "3213": "宿迁",
    # 浙江
    "3301": "杭州", "3302": "宁波", "3303": "温州", "3304": "嘉兴",
    "3305": "湖州", "3306": "绍兴", "3307": "金华", "3308": "衢州",
    "3309": "舟山", "3310": "台州", "3311": "丽水",
    # 广东
    "4401": "广州", "4403": "深圳", "4404": "珠海", "4406": "佛山",
    "4413": "惠州", "4419": "东莞", "4420": "中山",
    # 山东
    "3701": "济南", "3702": "青岛", "3703": "淄博", "3706": "烟台", "3707": "潍坊",
    # 其他主要城市
    "1301": "石家庄", "1401": "太原", "2101": "沈阳", "2102": "大连",
    "2201": "长春", "2301": "哈尔滨", "3401": "合肥", "3501": "福州",
    "3502": "厦门", "3601": "南昌", "4201": "武汉", "4301": "长沙",
    "4501": "南宁", "4601": "海口", "4602": "三亚", "5101": "成都",
    "5201": "贵阳", "5301": "昆明", "6101": "西安", "6201": "兰州",
}

KNOWN_CITIES = sorted(set(TAX_AREA_CITY.values()) | {
    "清丰", "长垣", "辉县", "卫辉", "获嘉", "原阳", "延津", "封丘",
    "兰考", "巩义", "登封", "新密", "新郑", "中牟", "荥阳", "昆山", "义乌",
}, key=len, reverse=True)


def normalize_station_city(station: str, is_flight: bool = False) -> str:
    s = (station or "").strip()
    if not s:
        return ""
    if is_flight:
        # e.g. "上海 虹桥" -> "上海", "郑州 新郑" -> "郑州", "郑州新郑" -> "郑州"
        parts = re.split(r"[\s/]+", s)
        if len(parts) >= 2 and len(parts[0]) >= 2:
            return parts[0].replace("市", "")
        for suffix in ("国际机场", "机场", "虹桥", "浦东", "新郑", "大兴", "首都", "宝安", "白云", "萧山", "禄口", "天府", "双流", "江北", "遥墙", "咸阳", "黄花", "天河", "流亭", "胶东"):
            if s.endswith(suffix) and len(s) > len(suffix):
                s = s[: -len(suffix)]
                break
        return s.strip().replace("市", "")

    s = re.sub(r"\s+", "", s)
    s = re.sub(r"(高铁站|火车站|站)$", "", s)
    if s in STATION_MAP:
        return STATION_MAP[s]
    if s.endswith("机场") and len(s) > 2:
        s = s[:-2]
    if s in STATION_MAP:
        return STATION_MAP[s]
    if len(s) >= 3 and s[-1] in "东西南北" and s not in PROTECTED_CITIES:
        s = s[:-1]
    return s


def extract_city_from_seller(seller_name: str = "", tax_id: str = "", address: str = "") -> str:
    # 1. Check seller_name first (most specific)
    for text in (seller_name, address):
        if not text:
            continue
        m = re.search(r"([\u4e00-\u9fff]{2,4})市", text)
        if m:
            cand = m.group(1)
            # Strip province prefix like 河南省新乡市 -> 新乡
            for prov in ("河南", "江苏", "浙江", "广东", "山东", "河北", "湖北", "湖南", "四川", "安徽", "福建", "陕西", "山西", "江西", "辽宁", "吉林", "黑龙江", "云南", "贵州", "广西", "甘肃", "青海", "海南"):
                if cand.startswith(prov) and len(cand) > len(prov):
                    cand = cand[len(prov):]
            if cand in KNOWN_CITIES:
                return cand
        for city in KNOWN_CITIES:
            if city in text:
                return city

    # 2. Fallback to seller Unified Social Credit Code (chars 3..6 = prefecture code)
    tid = re.sub(r"\s+", "", tax_id or "")
    if len(tid) >= 8 and tid[2:6] in TAX_AREA_CITY:
        return TAX_AREA_CITY[tid[2:6]]
    return ""


def fmt_amount(val: float) -> str:
    d = Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    s = format(d, "f")
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s


def round2(val: float) -> float:
    return float(Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def rmb_uppercase(amount: float) -> str:
    """Convert numeric RMB amount to standard Chinese financial uppercase."""
    d = Decimal(str(amount)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    neg = d < 0
    if neg:
        d = -d

    digits = "零壹贰叁肆伍陆柒捌玖"
    small_units = ["", "拾", "佰", "仟"]
    big_units = ["", "万", "亿", "兆"]

    total_fen = int(d * 100)
    if total_fen == 0:
        return "零元整"

    yuan = total_fen // 100
    jiao = (total_fen % 100) // 10
    fen = total_fen % 10

    def four_digit_to_cn(n: int) -> str:
        res = []
        zero_flag = False
        for i in range(4):
            pow10 = 10 ** (3 - i)
            digit = (n // pow10) % 10
            if digit == 0:
                if res:
                    zero_flag = True
            else:
                if zero_flag:
                    res.append("零")
                    zero_flag = False
                res.append(digits[digit] + small_units[3 - i])
        return "".join(res)

    yuan_str = ""
    if yuan > 0:
        groups = []
        tmp = yuan
        while tmp > 0:
            groups.append(tmp % 10000)
            tmp //= 10000
        parts = []
        need_zero = False
        for idx in range(len(groups) - 1, -1, -1):
            g = groups[idx]
            if g == 0:
                if parts:
                    need_zero = True
            else:
                if need_zero or (parts and g < 1000):
                    parts.append("零")
                parts.append(four_digit_to_cn(g) + big_units[idx])
                need_zero = False
        yuan_str = "".join(parts) + "元"

    tail = ""
    if jiao == 0 and fen == 0:
        tail = "整"
    elif jiao > 0 and fen == 0:
        tail = f"{digits[jiao]}角整"
    elif jiao == 0 and fen > 0:
        tail = f"零{digits[fen]}分" if yuan > 0 else f"{digits[fen]}分"
    else:
        tail = f"{digits[jiao]}角{digits[fen]}分"

    return ("负" if neg else "") + yuan_str + tail


def sanitize_filename(name: str) -> str:
    # Remove Windows-illegal filename chars
    cleaned = re.sub(r'[\\/:*?"<>|]+', "_", name).strip()
    cleaned = re.sub(r"\s{2,}", " ", cleaned)
    return cleaned


def to_mmdd(date_str: str) -> str:
    m = re.match(r"^\d{4}-(\d{2})-(\d{2})$", (date_str or "").strip())
    if m:
        return m.group(1) + m.group(2)
    m2 = re.match(r"^(\d{2})(\d{2})$", (date_str or "").strip())
    if m2:
        return m2.group(1) + m2.group(2)
    return ""
