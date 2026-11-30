# -*- coding: utf-8 -*-
"""
Excel 数据匹配工具
------------------
把两张表按「某一列」对齐后拼成一张表 —— 默认按姓名，也可以按学号、身份证号等任意一列。

用法：
    1) 命令行：  python merge_excel.py 身高表.xlsx 年龄表.xlsx
    2) 拖拽：    把两个 xlsx 文件一起拖到「一键合并.bat」上
    3) 图形界面：双击「合并工具.exe」（可以自己选匹配列和取值列）

特点：
    - 匹配列可自选：默认自动认姓名列，也可以在界面上换成学号/身份证号/工号等
    - 表头不固定也能认：自动在前 15 行里找「姓名 / 名字 / name」这一列
    - 取值列既可以是数字列，也可以是文字列（姓名/出生地/性别/备注…），文字原样带进结果
    - 自动模式数值列按表头关键字找（身高/height、年龄/age），找不到就按「哪列数字最多」推断
    - 姓名做归一化：去空格、全角转半角、去零宽字符，避免「张 三」和「张三」匹配不上
    - 编号类匹配：只去空白、字母统一大写（身份证尾号 x/X 能对上），号里的 - _ 原样保留
    - 身高写成 175cm / 1.75 米 都能识别，米制会自动换算成厘米
    - 重复值、只在一张表里出现的记录，都会在「核对信息」页里列出来，不会被悄悄丢掉
"""

import os
import re
import sys
import unicodedata
from difflib import get_close_matches

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter, column_index_from_string
except ImportError:
    print("缺少 openpyxl，请先在命令行执行：pip install openpyxl")
    sys.exit(1)

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

# ---------------------------------------------------------------- 关键字表

NAME_KEYS = ["姓名", "名字", "名称", "学生姓名", "员工姓名", "人员姓名", "学生", "员工",
             "成员", "职工", "人名", "name"]
# 表头严格等于这些词时，优先级最高（避免「学生身高」被当成姓名列）
EXACT_NAME_KEYS = {"姓名", "名字", "名称", "学生姓名", "员工姓名", "人员姓名", "学生", "员工",
                   "成员", "职工", "人名", "name", "姓 名"}
HEIGHT_KEYS = ["身高", "height"]
AGE_KEYS = ["年龄", "岁数", "age", "年纪"]

# 这些列名一看就是"唯一标识"，可用来当匹配列（学号、身份证号……）
ID_KEYS = ["学号", "工号", "编号", "学籍号", "考号", "准考证", "身份证", "证件", "证号",
           "卡号", "账号", "手机", "电话", "邮箱", "id", "number", "no."]

# 取值列的表头命中这些词时，整列按「编号/文本」原样保留，绝不做数值转换。
# 因为 0123 转数字会变 123、18 位身份证过一遍 float 会丢掉后几位。
# 英文故意不放裸 "id" / "no"：它们会误伤 width、node 这类普通列名。
TEXT_ID_KEYS = ["学号", "学籍号", "工号", "编号", "编码", "代码", "卡号", "账号", "证号",
                "身份证", "证件", "考号", "准考证", "手机号", "手机", "电话", "邮编",
                "条码", "条形码", "单号", "订单号", "流水号", "序列号", "税号", "车牌",
                "门牌", "房号", "发票号", "账号",
                "number", "code", "cardno", "phone", "mobile", "idcard",
                "studentid", "serial", "zipcode", "barcode", "orderno"]

# 这些词出现时，视为合计行 / 表头残留，不当成人名
JUNK_NAMES = {"合计", "总计", "小计", "序号", "编号", "学号", "工号", "id", "姓名", "名字",
              "备注", "平均", "全员", "学生", "员工", "成员", "职工", "人数"}
MAX_SCAN_ROWS = 15  # 表头最多在前 15 行内


# ---------------------------------------------------------------- 工具函数

def norm_name(value):
    """姓名归一化：全角转半角、去掉所有空白和不可见字符、去掉尾部标点。"""
    if value is None:
        return ""
    s = unicodedata.normalize("NFKC", str(value))
    s = re.sub(r"[\s\u3000\u200b\u200e\u200f\ufeff]+", "", s)
    s = s.strip("．.·、,，:：;；-—_()（）")
    return s


def clean_display(value):
    """输出到结果表时用的姓名：只清掉看不见的空白/零宽字符，保留原字宽和括号样式。"""
    if value is None:
        return ""
    s = str(value)
    s = re.sub(r"[\s\u3000\u200b\u200c\u200d\u200e\u200f\ufeff]+", "", s)
    return s.strip()


def cell_to_text(value):
    """
    把单元格值转成"人看得懂的文字"，专门防两个坑：
      1) 学号 / 身份证号被 Excel 存成数字后，str(20210001.0) 会变成 "20210001.0"；
      2) 身份证尾号是 X 的，存成文本才对，存成数字会被记成 5.4e+17（精度已丢，见 key_note）。
    """
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, int):
        return str(value)
    return str(value)


def norm_key(value, mode="key"):
    """
    匹配列的归一化。两种模式：

    mode="name"（按姓名匹配）：全角转半角、去所有空白和零宽字符、去首尾标点。
        「张 三」「张三」「张三．」都会变成 "张三"。

    mode="key"（按学号/身份证号等匹配）：全角转半角、去所有空白和零宽字符、字母统一大写。
        不做其它任何改动 —— 学号里的「-」「_」、身份证尾号的 X/x 都要原样保留/统一。
        字母转大写是为了让 "110105...x" 和 "110105...X" 能对上。
    """
    if value is None:
        return ""
    s = unicodedata.normalize("NFKC", cell_to_text(value))
    s = re.sub(r"[\s\u3000\u200b\u200c\u200d\u200e\u200f\ufeff]+", "", s)
    if mode == "name":
        return s.strip("．.·、,，:：;；-—_()（）")
    return s.upper()


def key_mode_of(col_name, is_detected_name_col):
    """
    这一列该按"人名"还是按"编号"来比较？
    表头本身就是姓名类（或它就是自动识别出来的姓名列）→ name，其余一律 key。
    """
    if is_detected_name_col:
        return "name"
    return "name" if header_hit(col_name, NAME_KEYS) else "key"



def parse_number(value):
    """从单元格里抠出数字：175、"175cm"、'身高175'、"1.75米" 都能出 175.0 / 1.75。"""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    s = unicodedata.normalize("NFKC", str(value))
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group()) if m else None


def parse_value(value, numeric, label=""):
    """
    取值列的单元格 -> 结果里要写进去的值。

    numeric=True  → 这是一列数字（身高/年龄/分数…），沿用 parse_number，
                    "175cm" 也能抠出 175，结果里写成真正的数字，Excel 能求和。
                    个别格子写了「缺考」之类的文字时，也原样带进来，不悄悄丢掉。
    numeric=False → 这是一列文字（姓名/出生地/编号/备注…），原样保留，不去抠数字。
    空白单元格两种都返回 None，后面会被统计为"匹配上但这一列为空"。

    ★ 两类"看着像数字、其实是编号"的值必须原样保留（2026-11-19 修的坑）★
      1) "0123"：转成 float 会变成 123，前导零永久丢失；
      2) 11 位以上长号 / 18 位身份证：float 只有 15 位有效数字，
         过一遍就变成 123456789012345696、甚至被 :g 显示成 1.23457e+11。
    """
    if is_blank(value):
        return None
    t = clean_display(cell_to_text(value))

    # ① 超长的数值型整数：Excel 本身只存 15 位有效数字，值可能已经不准了，
    #    至少别再当数字运算/写成科学计数法；同时会在核对页警告用户改源表格式。
    if isinstance(value, (int, float)) and not isinstance(value, bool) \
            and float(value).is_integer() and len(str(int(value))) >= 15:
        return t
    # ② 文本型纯数字：带前导零、11 位以上长号、或整列本来就是文字 → 一个字符都不改。
    #    普通 "175" 仍走数值列的老逻辑，保留 "175cm / 1.75米" 的识别能力。
    if isinstance(value, str) and re.fullmatch(r"\d+", t) \
            and (t.startswith("0") or len(t) >= 11 or not numeric):
        return t
    if not numeric:
        return t or None

    num = parse_number(value)
    if num is not None:
        return num
    if not t or t in ("-", "—", "–", "/", "\\"):
        return None
    # 数字列里出现和列名一样的文字（如「身高(cm)」列里的「身高」），
    # 多半是表头残留或占位，别当成数据带进结果；「缺考」这类有意义的文字保留。
    if label and (t == label or t in label):
        return None
    return t


def is_blank(value):
    return value is None or (isinstance(value, str) and not value.strip())


def cell_text(value):
    """表头单元格的比对用文本：全角转半角、去空格、小写。"""
    if value is None:
        return ""
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", str(value))).lower()


def find_name_col(rows):
    """
    找姓名列。分两轮：
      1) 表头「严格等于」姓名类关键字 -> 最可靠；
      2) 表头「包含」姓名类关键字 -> 兼容「学生姓名(必填)」这类写法。
    都找不到返回 (None, None)，交给调用方按内容推断。
    """
    for i, row in enumerate(rows[:MAX_SCAN_ROWS]):
        for j, cell in enumerate(row):
            if cell_text(cell) in EXACT_NAME_KEYS:
                return i, j
    for i, row in enumerate(rows[:MAX_SCAN_ROWS]):
        for j, cell in enumerate(row):
            if cell_text(cell) and any(k.lower() in cell_text(cell) for k in NAME_KEYS):
                return i, j
    return None, None


def guess_cols_by_content(rows):
    """
    完全没有表头可用时的兜底：挑「最像姓名的列」和「数字最多的列」。
    返回 (姓名列, 数值列, 表头行号或 -1)
    """
    ncols = max((len(r) for r in rows), default=0)
    if ncols == 0:
        return None, None, -1

    def name_like(v):
        if is_blank(v):
            return False
        t = clean_display(v)
        if not t or t.lower() in JUNK_NAMES or len(t) > 20:
            return False
        return parse_number(t) is None or not re.fullmatch(r"[\d.\s-]+", t)

    best = (0, -1)
    for j in range(ncols):
        cnt = sum(1 for r in rows[:200] if j < len(r) and name_like(r[j]))
        if cnt > best[0]:
            best = (cnt, j)
    name_col = best[1] if best[1] >= 0 else 0

    # 首行若整行没有数字、而下面几行有数字，那首行是表头，跳过
    header_row = -1
    def row_has_num(r):
        return any(parse_number(c) is not None for c in r if c is not None)
    if rows and not row_has_num(rows[0]) and any(row_has_num(r) for r in rows[1:6]):
        header_row = 0

    value_col = None
    best_num = (0, None)
    for j in range(ncols):
        if j == name_col:
            continue
        cnt = sum(1 for r in rows[header_row + 1:] if j < len(r) and parse_number(r[j]) is not None)
        if cnt > best_num[0]:
            best_num = (cnt, j)
    value_col = best_num[1]
    return name_col, value_col, header_row


def header_hit(cell_text, keys):
    """表头模糊命中：忽略空格、大小写。"""
    if cell_text is None:
        return False
    t = re.sub(r"\s+", "", str(cell_text)).lower()
    return any(k.lower() in t for k in keys)


# ---------------------------------------------------------------- 读取单张表

def col_to_index(value):
    """
    把"列"的各种写法统一成 0 起的列序号。
        0 / "0"      -> 0
        "C" / "c"    -> 2
        其他          -> None（认不出来）
    返回 None 时调用方按"用户选错了"处理。
    """
    if isinstance(value, bool):        # bool 是 int 的子类，得先挡掉
        return None
    if isinstance(value, int):
        return value if value >= 0 else None
    t = str(value).strip()
    if not t:
        return None
    if t.isdigit():
        return int(t)
    try:
        return column_index_from_string(t.upper()) - 1
    except Exception:
        return None


def short_label(name):
    """把列名压成简称：'身高(cm)' -> '身高'，'体重（kg）' -> '体重'。"""
    t = re.sub(r"[（(\[【].*?[)）\]】]", "", str(name)).strip()
    t = t or str(name).strip()
    return t[:8] if t else "数值"


def read_table(path, kind, value_cols=None, key_col=None):
    """
    读一张表，返回 (pairs, info)；pairs 为 [(归一化匹配值, 原始匹配值, {列号: 值})]。
    数字列的值是 float（结果里写成真正的数字），文字列的值是 str（原样保留）。

    参数
    ----
    kind       : 'height' / 'age'，只决定"自动模式默认取哪一列"（身高/年龄）
    value_cols : 取值列（要拼到结果里的那些列）。数字列、文字列都可以。
                 None = 自动挑一列；也可以传一列或多列，如 3、"C"、[2, 4, "E"]
    key_col    : 匹配列（拿哪一列去和另一张表对齐）。None = 自动用识别到的姓名列；
                 也可以指定成学号、身份证号等任意一列
    """
    wb = load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    sheet_name = ws.title
    wb.close()

    err = lambda msg: ([], {"file": path, "sheet": sheet_name, "error": msg})

    if not rows:
        return err("工作表是空的")

    keys = HEIGHT_KEYS if kind == "height" else AGE_KEYS
    ncols = max((len(r) for r in rows), default=0)

    # 1) 找表头行 + 姓名列（表头 -> 内容推断 两级降级）
    header_row, name_col = find_name_col(rows)
    guessed = False
    rows_value_col = None
    if name_col is None:
        name_col, rows_value_col, header_row = guess_cols_by_content(rows)
        guessed = True

    # 2) 定"匹配列"：用户选的优先，没选就用自动识别到的姓名列
    key_manual = key_col is not None
    if key_manual:
        kj = col_to_index(key_col)
        if kj is None:
            return err(f"认不出匹配列「{key_col}」，请传列序号（0 起）或列字母（如 B）")
        if kj >= ncols:
            return err(f"找不到第 {kj + 1} 列（这张表只有 {ncols} 列）")
        key_j = kj
    else:
        if name_col is None:
            return err("没认出用来匹配的列，请在卡片上手动指定「匹配列」")
        key_j = name_col

    # 3) 列的元信息（界面上两个下拉、信息行都靠它，不用重复读文件）
    header = rows[header_row] if header_row >= 0 else []
    data_rows = rows[header_row + 1:]

    def col_name(j):
        raw = header[j] if j < len(header) else None
        cname = str(raw).strip() if raw is not None else ""
        return cname or f"第 {get_column_letter(j + 1)} 列"

    def col_filled(j):
        return sum(1 for r in data_rows if j < len(r) and not is_blank(r[j]))

    def col_numeric(j):
        return sum(1 for r in data_rows if j < len(r) and parse_number(r[j]) is not None)

    key_name = col_name(key_j)
    mode = key_mode_of(key_name, key_j == name_col)

    # 4) 决定取值列：可以是一列（自动/指定），也可以是多列（用户勾选）
    manual = value_cols is not None
    if manual and not isinstance(value_cols, (list, tuple)):
        value_cols = [value_cols]

    if manual:
        # 用户勾选的列，逐个校验；重复勾的自动去重，保持勾选顺序
        sel = []
        for spec in value_cols:
            j = col_to_index(spec)
            if j is None:
                return err(f"认不出取值列「{spec}」，请传列序号（0 起）或列字母（如 C）")
            if j >= ncols:
                return err(f"找不到第 {j + 1} 列（这张表只有 {ncols} 列）")
            if j == key_j:
                return err(f"取值列和匹配列不能是同一列（都是 {get_column_letter(j + 1)} 列）")
            if j not in sel:
                sel.append(j)
        # 整列全空才拦下来；文字列（姓名/出生地/性别…）现在也允许，会原样带进结果
        for j in sel:
            if col_filled(j) == 0:
                return err(f"「{col_name(j)}」列里没有任何内容，换一列吧")
        value_sel = sel
    else:
        # 自动挑一列：内容推断 > 表头关键字 > 「数字最多的列」
        auto_col = rows_value_col if rows_value_col is not None else None
        if auto_col is not None and auto_col == key_j:      # 内容推断可能和匹配列撞车
            auto_col = None
        if auto_col is None and header_row >= 0:
            for j, cell in enumerate(rows[header_row]):
                if j == key_j:
                    continue
                if header_hit(cell, keys):
                    auto_col = j
                    break
        if auto_col is None:
            best = None
            for j in range(ncols):
                if j == key_j:
                    continue
                cnt = col_numeric(j)
                if cnt and (best is None or cnt > best[1]):
                    best = (j, cnt)
            auto_col = best[0] if best is not None else None
        if auto_col is None:
            # 整张表没有数字列（例如「学号 + 姓名」）也不能直接报错：
            # 挑内容最多的一列，按文字原样带过来，用户还可以在界面上改选取值列。
            candidates = [(col_filled(j), -j, j) for j in range(ncols) if j != key_j]
            best = max(candidates, default=(0, 0, None))
            if best[0] == 0:
                return err("这张表除了匹配列之外没有可取的内容，请检查文件")
            auto_col = best[2]
        value_sel = [auto_col]

    # 每一列是"数值列"还是"文字/编号列"：编号类一律按文本，
    # 否则 0123→123、18 位身份证经 float 丢精度。只判一次，取值、界面下拉共用。
    def value_col_kind(j):
        """返回 (kind, warning)；kind = 'num' / 'text'。"""
        vals = [r[j] for r in data_rows if j < len(r) and not is_blank(r[j])]
        if not vals:
            return "num", ""
        id_like = header_hit(col_name(j), TEXT_ID_KEYS)
        truncated, must_text = 0, False
        for v in vals:
            t = clean_display(cell_to_text(v))
            if isinstance(v, str) and re.fullmatch(r"\d+", t):
                # 前导零 / 11 位以上长号（手机号、订单号、身份证…）：铁定是编号。
                # 注意别把整列的 "175" 也算进来 —— 那是能求和的测量值，不是编号。
                if t.startswith("0") or len(t) >= 11:
                    must_text = True
            if isinstance(v, (int, float)) and not isinstance(v, bool) \
                    and float(v).is_integer() and len(str(int(v))) >= 15:
                truncated += 1
        # 循环要跑完再返回，否则「身份证」这类列名命中时，超长数字的警告会丢
        note = (f"「{short_label(col_name(j))}」有 {truncated} 行超长数字存成了数值格式，"
                f"Excel 只能存 15 位有效数字，读到的值本身已经不准。"
                f"请把源表该列设为「文本」后重新保存" if truncated else "")
        if id_like or must_text:
            return "text", note
        # 其余按"能不能抠出数字"判：一半以上能抠出 = 数值列（"175cm" 也算）
        num = sum(1 for v in vals if parse_number(v) is not None)
        return ("num" if num * 2 >= len(vals) else "text"), note

    kinds = {j: value_col_kind(j) for j in range(ncols)}
    numeric_cols = {j: kinds[j][0] == "num" for j in value_sel}
    col_labels = {j: short_label(col_name(j)) for j in value_sel}
    id_note = "；".join(dict.fromkeys(kinds[j][1] for j in value_sel if kinds[j][1]))

    # 5) 读数据：按"匹配列"取值做键，按"取值列"取数（每行带一个 {列号: 值}）
    junk = JUNK_NAMES if mode == "name" else {x.upper() for x in JUNK_NAMES}
    pairs = []
    skipped = 0          # 匹配列为空 / 是"合计"之类的行，会被跳过；记个数让人放心
    col_raw_values = {j: [] for j in value_sel}   # 每个取值列的原始数字，给米制纠偏用
    for r in data_rows:
        has_any = any(not is_blank(v) for v in r)
        if key_j >= len(r):
            skipped += 1 if has_any else 0
            continue
        raw_key = r[key_j]
        k = norm_key(raw_key, mode)
        if not k or k in junk:
            skipped += 1 if has_any else 0
            continue
        # 纯数字当姓名（整行是序号之类）就跳过；按编号匹配时数字才是正常的，不能跳
        if mode == "name" and re.fullmatch(r"[\d.]+", k):
            skipped += 1
            continue
        vals = {}
        for j in value_sel:
            v = parse_value(r[j] if j < len(r) else None, numeric_cols[j], col_labels[j])
            vals[j] = v
            # 只有数字才攒给"米→厘米"纠偏用；文字列不会被误乘 100
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                col_raw_values[j].append(float(v))
        pairs.append((k, clean_display(cell_to_text(raw_key)), vals))

    # 6) 列的元信息（给界面上「匹配列」「取值列」两个下拉用）
    columns = []
    for j in range(ncols):
        columns.append({
            "index": j,
            "letter": get_column_letter(j + 1),
            "name": col_name(j),
            "filled": col_filled(j),
            "numeric": col_numeric(j),
            "is_text": kinds[j][0] == "text",
            "is_name": j == name_col,
            "is_key": j == key_j,
            "is_value": j in value_sel,
        })
    value_names = [col_name(j) for j in value_sel]

    # 7) 米 → 厘米的纠偏：逐列判断，只动「表头确实是身高」的那一列，
    #    否则选了体重(1.7kg?) / 视力(1.5) 会被无脑 ×100，值就废了。
    #    （没选列、靠 kind 自动猜的单列场景，保留老的按 kind 判断兜底）
    unit_note = ""
    for j in value_sel:
        name_j = col_name(j)
        looks_height = header_hit(name_j, HEIGHT_KEYS) or (not manual and kind == "height")
        vals_raw = col_raw_values[j]
        if looks_height and vals_raw:
            raw_values_sorted = sorted(vals_raw)
            median = raw_values_sorted[len(raw_values_sorted) // 2]
            if median < 3:
                for p in pairs:
                    v = p[2][j]
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        p[2][j] = round(v * 100, 1)
                unit_note += f"「{short_label(name_j)}」为米制，已自动换算为厘米；"

    # 8) 身份证/长学号被 Excel 当数字存过的话，后几位可能已经变成 0，必须提醒
    key_note = ""
    big_num = sum(1 for r in data_rows
                  if key_j < len(r) and isinstance(r[key_j], (int, float))
                  and not isinstance(r[key_j], bool) and abs(r[key_j]) >= 1e15)
    if big_num:
        key_note = (f"「{key_name}」有 {big_num} 行是数字格式，超过 15 位的号会被 Excel 截断"
                    f"（后几位变 0）。建议把该列设为“文本”后重新保存，或直接核对")

    header_names = []
    if header_row >= 0:
        header_names = [str(c).strip() for c in rows[header_row] if c is not None]

    info = {
        "file": path,
        "sheet": sheet_name,
        "header_row": header_row + 1 if header_row >= 0 else "无表头",
        "guessed": guessed,
        "manual": manual,
        # 匹配列
        "key_col": get_column_letter(key_j + 1),
        "key_col_index": key_j,
        "key_name": key_name,
        "key_mode": mode,
        "key_manual": key_manual,
        "key_filled": col_filled(key_j),
        "key_note": key_note,
        "skipped": skipped,
        # 取值列
        "name_col": get_column_letter((name_col if name_col is not None else key_j) + 1),
        # 取值列（可能多列）：value_cols 是列号列表，value_names 对应的名字
        "value_cols": value_sel,
        "value_cols_str": "、".join(get_column_letter(j + 1) for j in value_sel),
        "value_names": value_names,
        "value_kinds": {j: ("num" if numeric_cols[j] else "text") for j in value_sel},
        # 超长号码被 Excel 存成数值的警告（值已失真，只能提醒改源表格式）
        "id_note": id_note,
        # 没找到姓名表头时，匹配列是"猜"出来的（很可能猜错），提醒用户手动指定
        "guess_note": ("没找到姓名表头，匹配列是按内容猜的，建议两张表都手动指定同一列"
                       if guessed and not key_manual else ""),
        # 单列场景的兼容字段（命令行、核对页还用得上）
        "value_col": get_column_letter(value_sel[0] + 1),
        "value_col_index": value_sel[0],
        "value_name": value_names[0],
        "label": short_label(value_names[0]),
        "columns": columns,
        "header_names": header_names,
        "unit_note": unit_note.rstrip("；"),
        "count": len(pairs),
    }
    return pairs, info



# ---------------------------------------------------------------- 合并

def value_sort_key(v):
    """取值列里数字和文字可能混在一起（如「175」和「缺考」），排序键要能同时处理。"""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return (0, float(v))
    return (1, str(v))


def value_display(v):
    """重复值用 / 并列时的显示写法。

    坑：f"{123456789123:g}" 只有 6 位有效数字，会变成 1.23457e+11，
    长号直接毁掉。整数必须用完整十进制，只有小数才用 :g 去掉多余的 0。
    """
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else f"{v:g}"
    return str(v)


def merge(height_pairs, age_pairs, la="身高", lb="年龄"):
    """
    按"匹配列的归一化值"合并两张表，返回 (结果行列表, 统计信息)。
    pairs 每行是 (匹配键, 原始匹配值, {列号: 数字}) —— 一张表可以带多个取值列。

    结果行：[原始匹配值, 表①各列的值(dict), 表②各列的值(dict), 匹配状态]
    匹配列是姓名还是学号/身份证号，这里不关心，只认 pairs 里的第 0 项。
    la / lb 只是留着兼容旧调用，不参与逻辑（空值统计都在 stats 里）。
    """
    def to_map(pairs):
        m, dups, order, raw_of = {}, {}, [], {}
        for key, raw, vals in pairs:
            if key not in m:
                m[key] = {"raw": raw, "vals": {j: [] for j in vals}}
                order.append(key)
                raw_of[key] = raw
            for j, v in vals.items():
                if v is not None:
                    m[key]["vals"].setdefault(j, []).append(v)
            # 同一个键出现多次、某一列攒下多个值 → 记为重复（结果里用 / 并列）
            for j, vs in m[key]["vals"].items():
                if len(vs) > 1:
                    dups.setdefault(key, {})[j] = list(vs)
        return m, dups, order, raw_of

    h_map, h_dups, h_order, h_raw = to_map(height_pairs)
    a_map, a_dups, a_order, a_raw = to_map(age_pairs)
    raw_of = {**a_raw, **h_raw}

    all_keys = list(h_order) + [k for k in a_order if k not in h_map]

    def fmt(vals):
        if not vals:
            return None
        uniq = sorted(set(vals), key=value_sort_key)
        if len(uniq) == 1:
            v = uniq[0]
            # 数字写成真正的数字（Excel 里能排序/求和）；文字列直接写字符串
            if isinstance(v, float):
                return int(v) if v.is_integer() else round(v, 2)
            return v
        return "/".join(value_display(v) for v in uniq)

    def fmt_all(entry):
        return {j: fmt(vs) for j, vs in entry["vals"].items()}

    rows = []
    only_h, only_a = [], []
    empty_h, empty_a = {}, {}   # 列号 -> [原始匹配值]：两边都有这条，但这一列没值

    for key in all_keys:
        in_h, in_a = key in h_map, key in a_map
        raw = h_map[key]["raw"] if in_h else a_map[key]["raw"]
        h_vals = fmt_all(h_map[key]) if in_h else {}
        a_vals = fmt_all(a_map[key]) if in_a else {}

        if in_h and in_a:
            status = "已匹配"
            for j in h_map[key]["vals"]:
                if h_vals.get(j) is None:
                    empty_h.setdefault(j, []).append(raw)
            for j in a_map[key]["vals"]:
                if a_vals.get(j) is None:
                    empty_a.setdefault(j, []).append(raw)
        elif in_h:
            status = "仅在表①"
            only_h.append(raw)
        else:
            status = "仅在表②"
            only_a.append(raw)

        rows.append([raw, h_vals, a_vals, status])

    stats = {
        "only_height": only_h,
        "only_age": only_a,
        "empty_h": empty_h,      # {列号: [...]} 匹配上但表①该列为空
        "empty_a": empty_a,      # 同上，表②
        "h_dups": h_dups,        # {键: {列号: [重复值]}}
        "a_dups": a_dups,
        "raw_of": raw_of,        # 归一化值 -> 原始写法（核对页里显示原文用）
        "matched": sum(1 for r in rows if r[3].startswith("已匹配")),
    }
    return rows, stats



# ---------------------------------------------------------------- 写结果

HEAD_FILL = PatternFill("solid", fgColor="D9E7F5")
WARN_FILL = PatternFill("solid", fgColor="FDE9E7")
TITLE_FONT = Font(bold=True, size=11)
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def style_header(ws, row_idx, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.font = TITLE_FONT
        cell.fill = HEAD_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = BORDER


def write_result(rows, stats, infos, out_path):
    wb = Workbook()

    # 两张表各带哪些列进结果，完全由用户勾选决定（每张表可以选多列）
    h_cols = list(infos[0].get("value_cols") or [infos[0].get("value_col_index")])
    a_cols = list(infos[1].get("value_cols") or [infos[1].get("value_col_index")])
    h_names = list(infos[0].get("value_names") or [infos[0].get("value_name") or "表①"])
    a_names = list(infos[1].get("value_names") or [infos[1].get("value_name") or "表②"])
    lab_a = "、".join(short_label(n) for n in h_names)
    lab_b = "、".join(short_label(n) for n in a_names)

    # 两边选的列正好重名时（都叫"分数"），表头加个前缀区分
    h_disp = [f"表① {n}" if n in a_names else n for n in h_names]
    a_disp = [f"表② {n}" if n in h_names else n for n in a_names]

    # 匹配列的表头：两张表选的列名一致就写一个，不一致就都写出来
    key_a = infos[0].get("key_name") or "匹配列"
    key_b = infos[1].get("key_name") or "匹配列"
    key_name = key_a if key_a == key_b else f"{key_a} / {key_b}"
    by_name = infos[0].get("key_mode") == "name" and infos[1].get("key_mode") == "name"

    # --- Sheet 1：合并结果
    ws = wb.active
    ws.title = "合并结果"
    ncols = 2 + len(h_cols) + len(a_cols) + 1     # 序号 + 匹配列 + 两边取值列 + 状态
    ws.append(["序号", key_name] + h_disp + a_disp + ["匹配状态"])
    style_header(ws, 1, ncols)
    for i, r in enumerate(rows, start=1):
        values = [r[1].get(j) for j in h_cols] + [r[2].get(j) for j in a_cols]
        ws.append([i, r[0]] + values + [r[3]])
        row_idx = ws.max_row
        for c in range(1, ncols + 1):
            cell = ws.cell(row=row_idx, column=c)
            cell.border = BORDER
            if c >= 2:
                cell.alignment = Alignment(horizontal="center")
            # 文本值（尤其 0123、18 位身份证）设成文本格式，
            # Excel 打开时不会自作主张转成数字 / 科学计数法 / 抹掉前导零。
            if isinstance(cell.value, str):
                cell.number_format = "@"
        if not r[3].startswith("已匹配"):
            for c in range(1, ncols + 1):
                ws.cell(row=row_idx, column=c).fill = WARN_FILL

    # 匹配列有多宽：身份证号 18 位，学号一般 10 位上下，姓名只占几个字
    key_w = 24 if "身份证" in key_name else (18 if not by_name else 16)
    widths = [6, key_w] + [10] * (len(h_cols) + len(a_cols)) + [22]
    for c, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(ncols)}{ws.max_row}"


    # --- Sheet 2：核对信息
    ws2 = wb.create_sheet("核对信息")
    r = 1
    seq = [0]
    marks = "①②③④⑤⑥⑦⑧⑨⑩"

    def line(text, bold=False, size=11):
        nonlocal r
        cell = ws2.cell(row=r, column=1, value=text)
        if bold:
            cell.font = Font(bold=True, size=size)
        r += 1

    def section(title, lines):
        """有空内容才分配序号，没内容就整节跳过，序号保持连续。"""
        nonlocal r
        if not lines:
            return
        line(f"{marks[seq[0]]} {title}" if seq[0] < len(marks) else title, bold=True, size=12)
        seq[0] += 1
        for t in lines:
            line(t)
        r += 1

    info_lines = []
    for info in infos:
        kinds = info.get("value_kinds") or {}
        col_desc = "、".join(
            f"{n}[{'数字' if kinds.get(j) == 'num' else '文字'}]"
            for j, n in zip(info.get("value_cols") or [], info.get("value_names") or []))
        info_lines.append(f"文件：{os.path.basename(info['file'])}　工作表：{info.get('sheet', '')}")
        info_lines.append(f"　　表头行：{info.get('header_row')}　"
                          f"匹配列：{info.get('key_col')}（{info.get('key_name', '')}）　"
                          f"取值列：{info.get('value_cols_str')}（{col_desc}）　"
                          f"有效行数：{info.get('count')}")
        if info.get("id_note"):
            info_lines.append(f"　　⚠ {info['id_note']}")
        if info.get("guess_note"):
            info_lines.append(f"　　⚠ {info['guess_note']}")
        if info.get("header_names"):
            info_lines.append("　　表头内容：" + " | ".join(info["header_names"]))
        if info.get("unit_note"):
            info_lines.append(f"　　{info['unit_note']}")
        if info.get("key_note"):
            info_lines.append(f"　　⚠ {info['key_note']}")
        if info.get("skipped"):
            info_lines.append(f"　　跳过了 {info['skipped']} 行（匹配列为空，或是「合计」这类文字行）")
        if info.get("error"):
            info_lines.append(f"　　错误：{info['error']}")
    section("识别情况", info_lines)

    section("合并结果", [
        f"总记录数（按「{key_name}」去重后）：{len(rows)}",
        f"两边都匹配上：{stats['matched']}",
        f"仅出现在表①（{lab_a}）：{len(stats['only_height'])}",
        f"仅出现在表②（{lab_b}）：{len(stats['only_age'])}",
        f"表①「{key_name}」重复：{len(stats['h_dups'])} 条　"
        f"表②「{key_name}」重复：{len(stats['a_dups'])} 条",
    ])

    section(f"只在表①（{lab_a}）里有的（表②的列留空）", [f"　{n}" for n in stats["only_height"]])
    section(f"只在表②（{lab_b}）里有的（表①的列留空）", [f"　{n}" for n in stats["only_age"]])

    # 匹配上但某一格没值：按列分开列出来，多列时才知道缺的是哪一列
    h_names_map = dict(zip(h_cols, h_names))
    a_names_map = dict(zip(a_cols, a_names))
    for col, raws in stats.get("empty_h", {}).items():
        section(f"匹配上但表①的「{h_names_map.get(col, f'第{col + 1}列')}」为空",
                [f"　{n}" for n in raws])
    for col, raws in stats.get("empty_a", {}).items():
        section(f"匹配上但表②的「{a_names_map.get(col, f'第{col + 1}列')}」为空",
                [f"　{n}" for n in raws])

    raw_of = stats.get("raw_of") or {}
    dup_lines = []
    for side, dups, names_map in (("表①", stats["h_dups"], h_names_map),
                                  ("表②", stats["a_dups"], a_names_map)):
        for name, colvals in dups.items():
            for col, vals in colvals.items():
                uniq = sorted(set(vals), key=value_sort_key)
                val_txt = (value_display(uniq[0]) if len(uniq) == 1
                           else "/".join(value_display(v) for v in uniq))
                dup_lines.append(f"　[{side}] {raw_of.get(name, name)} 的"
                                 f"「{names_map.get(col, f'第{col + 1}列')}」：{val_txt}"
                                 f"（出现 {len(vals)} 次）")
    section(f"「{key_name}」重复（同一张表里出现多次，结果里用 / 合并）", dup_lines)

    # 近似姓名提示：可能是同一个人的错别字/多字少字。按学号/身份证匹配时没有意义，跳过。
    hint_lines, seen_pairs = [], set()
    if by_name:
        for n in stats["only_height"]:
            cand = get_close_matches(n, list(stats["only_age"]), n=1, cutoff=0.75)
            if cand and (n, cand[0]) not in seen_pairs:
                seen_pairs.add((n, cand[0]))
                seen_pairs.add((cand[0], n))
                hint_lines.append(f"　表①的「{n}」≈ 表②的「{cand[0]}」（疑似同一人，未自动合并）")
        for n in stats["only_age"]:
            cand = get_close_matches(n, list(stats["only_height"]), n=1, cutoff=0.75)
            if cand and (n, cand[0]) not in seen_pairs:
                seen_pairs.add((n, cand[0]))
                seen_pairs.add((cand[0], n))
                hint_lines.append(f"　表②的「{n}」≈ 表①的「{cand[0]}」（疑似同一人，未自动合并）")
    section("疑似同一人（姓名不完全一致，请你人工确认）", hint_lines)


    if seq[0] == 0:
        line("（无异常）")

    ws2.column_dimensions["A"].width = 110

    wb.save(out_path)
    return out_path


# ---------------------------------------------------------------- 入口

def pick_files(argv):
    files = [a for a in argv if os.path.isfile(a)]
    if len(files) >= 2:
        return files[0], files[1]

    print("=" * 62)
    print(" Excel 姓名合并工具 —— 把两个表按姓名拼成一张")
    print("=" * 62)
    print("提示：可以直接把两个 xlsx 文件拖到本程序/一键合并.bat 上，就不用敲路径了。\n")
    a = input("请输入【身高表】的路径（可直接拖文件进来）：").strip().strip('"')
    b = input("请输入【年龄表】的路径（可直接拖文件进来）：").strip().strip('"')
    return a, b


def main():
    argv = sys.argv[1:]
    out_path = None
    if "-o" in argv:
        i = argv.index("-o")
        if i + 1 < len(argv):
            out_path = argv[i + 1]
        for j in (i, i + 1):
            if j < len(argv):
                argv[j] = ""
        argv = [a for a in argv if a]

    h_file, a_file = pick_files(argv)

    for label, path in (("身高表", h_file), ("年龄表", a_file)):
        if not path or not os.path.isfile(path):
            print(f"× 找不到{label}文件：{path}")
            return 1
        if path.lower().endswith(".xls"):
            print(f"× 不支持旧版 .xls（{os.path.basename(path)}），请用 Excel 另存为 .xlsx 后再试")
            return 1

    # 让用户确认哪个是身高表：先按文件名猜，猜不出来就问
    def guess(path, kind):
        n = os.path.basename(path)
        if kind == "height":
            return any(k in n for k in ("身高", "height"))
        return any(k in n for k in ("年龄", "age"))

    if guess(h_file, "age") and guess(a_file, "height") and not guess(h_file, "height"):
        h_file, a_file = a_file, h_file
        print("· 按文件名判断，已自动调换两个文件的顺序")

    print(f"\n身高表：{h_file}")
    print(f"年龄表：{a_file}\n")

    h_pairs, h_info = read_table(h_file, "height")
    a_pairs, a_info = read_table(a_file, "age")

    if h_info.get("error"):
        print(f"× 身高表读取失败：{h_info['error']}")
        return 1
    if a_info.get("error"):
        print(f"× 年龄表读取失败：{a_info['error']}")
        return 1

    rows, stats = merge(h_pairs, a_pairs, h_info.get("label") or "身高", a_info.get("label") or "年龄")

    if out_path is None:
        base_dir = os.path.dirname(os.path.abspath(h_file))
        out_path = os.path.join(base_dir, "合并结果.xlsx")
    elif not out_path.lower().endswith((".xlsx", ".xlsm")):
        out_path += ".xlsx"

    write_result(rows, stats, [h_info, a_info], out_path)

    # 控制台摘要
    print("—— 识别结果 ——")
    print(f"身高表：表头第 {h_info['header_row']} 行，匹配列 {h_info['key_col']}"
          f"（{h_info.get('key_name', '')}），取值列 {h_info['value_cols_str']}"
          f"（{'、'.join(h_info.get('value_names', []))}），{h_info['count']} 行")
    print(f"年龄表：表头第 {a_info['header_row']} 行，匹配列 {a_info['key_col']}"
          f"（{a_info.get('key_name', '')}），取值列 {a_info['value_cols_str']}"
          f"（{'、'.join(a_info.get('value_names', []))}），{a_info['count']} 行")
    if h_info.get("unit_note"):
        print(f"· {h_info['unit_note']}")
    for _info in (h_info, a_info):
        if _info.get("key_note"):
            print(f"! {_info['key_note']}")
    print("\n—— 合并结果 ——")
    print(f"合计 {len(rows)} 条，成功匹配 {stats['matched']} 条")
    if stats["only_height"]:
        print(f"仅在表①：{'、'.join(stats['only_height'])}")
    if stats["only_age"]:
        print(f"仅在表②：{'、'.join(stats['only_age'])}")
    for col, raws in stats.get("empty_a", {}).items():
        print(f"表②该列为空：{'、'.join(raws)}")
    for col, raws in stats.get("empty_h", {}).items():
        print(f"表①该列为空：{'、'.join(raws)}")
    if stats["h_dups"] or stats["a_dups"]:
        print(f"匹配值重复：表① {len(stats['h_dups'])} 条，表② {len(stats['a_dups'])} 条"
              f"（已用 / 合并，详见「核对信息」页）")

    print(f"\n✓ 已生成：{out_path}")
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except Exception as e:
        print(f"\n程序出错：{e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)
