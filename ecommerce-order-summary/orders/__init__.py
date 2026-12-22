"""订单文件读取、校验和汇总。"""

from datetime import datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation
from io import BytesIO
from pathlib import PureWindowsPath
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook


PLATFORMS = {
    "拼多多": {
        "id": ("订单号",), "time": ("成交时间(时间戳)", "成交时间（时间戳）"),
        "amount": ("实收金额",), "basis": "实收", "product": ("商品名称",),
        "sku": ("商家编码", "商品规格"), "quantity": ("商品数量",),
    },
    "淘宝": {
        "id": ("订单编号",), "time": ("订单创建时间",),
        "amount": ("买家实付款", "买家实付金额"), "basis": "实付",
        "product": ("宝贝标题", "商品名称"), "sku": ("商家SKU", "商品规格"),
        "quantity": ("购买数量", "商品数量"),
    },
    "抖音": {
        "id": ("主订单编号",), "time": ("下单时间",),
        "amount": ("订单应付金额(分)", "订单应付金额（分）"), "basis": "应付",
        "product": ("商品名称",), "sku": ("商家编码", "商品规格"),
        "quantity": ("商品数量",),
    },
}
CENT = Decimal("0.01")
CHINA = timezone(timedelta(hours=8))
MAX_FILE = 10 * 1024**2
MAX_ROWS = 100_000
AMOUNT_NOTE = "有效导入行均计入，含退款和取消。按行累计，跨平台合计包含实收、实付和应付。"
TIME_NOTE = "拼多多 Unix 秒按 UTC+08:00 显示。淘宝、抖音保留源表中的本地时间。"
DETAILS = {
    "platform": "平台", "order_id": "订单号", "time": "订单时间",
    "time_source": "时间来源字段", "product": "商品名称", "sku": "SKU",
    "quantity": "商品数量", "amount": "金额（元）", "basis": "金额口径",
    "status": "原始状态", "file": "来源文件", "sheet": "工作表", "row": "原始行号",
}
ISSUES = {
    "file": "来源文件", "sheet": "工作表", "row": "原始行号", "order_id": "订单号",
    "field": "字段", "value": "原始值", "reason": "原因", "included": "计入汇总",
}


def select_fields(headers, rules):
    return {
        key: next((alias for alias in aliases if alias in headers), None)
        for key, aliases in rules.items() if key != "basis"
    }


def parse_time(value, platform):
    if platform == "拼多多":
        return datetime.fromtimestamp(int(str(value)), CHINA).strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S")
    pattern = "%Y-%m-%d %H:%M:%S" if platform == "淘宝" else "%Y/%m/%d %H:%M"
    return datetime.strptime(str(value).strip(), pattern).strftime("%Y-%m-%d %H:%M:%S")


def parse_amount(value, platform):
    raw = str(value).strip()
    if platform == "拼多多":
        raw = raw.replace("¥", "").replace("￥", "").replace(",", "")
    amount = Decimal(raw)
    if not amount.is_finite() or abs(amount) > Decimal("999999999999"):
        raise ValueError
    if platform == "抖音":
        if amount != amount.to_integral_value():
            raise ValueError
        amount /= 100
    if amount != amount.quantize(CENT):
        raise ValueError
    return int(amount * 100)


def parse_quantity(value):
    quantity = Decimal(str(value).strip())
    if not quantity.is_finite() or quantity < 0 or quantity != quantity.to_integral_value():
        raise ValueError
    if quantity > 999999999:
        raise ValueError
    return int(quantity)


def is_blank(value):
    return value is None or (isinstance(value, str) and not value.strip())


def normalize(raw, fields, platform, location):
    row = {**location, "platform": platform, "basis": PLATFORMS[platform]["basis"]}
    issues = []

    def issue(field, value, reason):
        issues.append({**location, "field": field, "value": "" if value is None else str(value),
                       "reason": reason})

    order_id = raw.get(fields["id"])
    row["order_id"] = "" if order_id is None else str(order_id).strip()
    if not row["order_id"]:
        issue(fields["id"], order_id, "订单号为空")
    elif isinstance(order_id, (int, float)) and len(row["order_id"]) >= 16:
        issue(fields["id"], order_id, "订单号以长数字存储，可能已丢失精度，请以文本格式重新导出")
        row["order_id"] = ""

    amount = raw.get(fields["amount"])
    row["amount"] = None
    try:
        row["amount"] = parse_amount(amount, platform)
    except (ValueError, InvalidOperation, OverflowError):
        issue(fields["amount"], amount, "金额缺失或格式、单位不符合该平台规则")

    time_source = fields["time"] or PLATFORMS[platform]["time"][0]
    time_value = raw.get(fields["time"])
    row["time_source"] = time_source
    row["time"] = ""
    try:
        row["time"] = parse_time(time_value, platform)
    except (ValueError, OverflowError, OSError):
        issue(time_source, time_value, "时间缺失或格式无效")

    row["status"] = str(raw.get("订单状态") or "").strip()
    if not row["status"]:
        issue("订单状态", None, "订单状态缺失")
    for key in ("product", "sku"):
        value = raw.get(fields[key])
        row[key] = "" if value is None else str(value)
    quantity = raw.get(fields["quantity"])
    row["quantity"] = None
    if not is_blank(quantity):
        try:
            row["quantity"] = parse_quantity(quantity)
        except (ValueError, InvalidOperation, OverflowError):
            issue(fields["quantity"], quantity, "数量须为非负整数")

    included = bool(row["order_id"]) and row["amount"] is not None
    for item in issues:
        item.update(order_id=str(order_id).strip() if order_id is not None else "",
                    included="是" if included else "否")
    return row if included else None, issues


def read_sheet(sheet, filename, selected):
    if sheet.max_column and sheet.max_column > 256:
        raise ValueError("工作表超过 256 列上限")
    row_iterator = sheet.iter_rows(values_only=True)
    header = next(row_iterator, ())
    headers = [str(value).strip() if value is not None else "" for value in header]
    candidates = {
        platform: select_fields(headers, rules) for platform, rules in PLATFORMS.items()
    }
    matched = [platform for platform, fields in candidates.items()
               if fields["id"] and fields["amount"] and fields["time"]]
    if not matched:
        matched = [platform for platform, fields in candidates.items()
                   if fields["id"] and fields["amount"]]
    platform = selected or (matched[0] if len(matched) == 1 else "")
    shown = "、".join(value for value in headers if value) or "无"
    if not platform:
        expected = "；".join(
            f'{name}需补齐「{"、".join(PLATFORMS[name][key][0] for key in ("id", "amount", "time") if not fields[key])}」'
            for name, fields in candidates.items() if not all(fields[key] for key in ("id", "amount", "time"))
        )
        raise ValueError(f"无法确定平台，请手动选择。检测到表头：{shown}。{expected}")
    fields = candidates[platform]
    missing = [PLATFORMS[platform][key][0] for key in ("id", "amount") if not fields[key]]
    if missing:
        raise ValueError(f"缺少关键列：{'、'.join(missing)}。检测到表头：{shown}")
    used = [value for value in fields.values() if value] + ["订单状态"]
    duplicates = sorted({value for value in used if headers.count(value) > 1})
    if duplicates:
        raise ValueError(f"存在重复表头：{'、'.join(duplicates)}")
    rows, issues = [], []
    for line, values in enumerate(row_iterator, 2):
        if line > MAX_ROWS + 1:
            raise ValueError(f"工作表超过 {MAX_ROWS:,} 行上限")
        if all(is_blank(value) for value in values):
            continue
        location = {"file": filename, "sheet": sheet.title, "row": line}
        row, row_issues = normalize(dict(zip(headers, values)), fields, platform, location)
        if row is not None:
            rows.append(row)
        issues.extend(row_issues)
    if not rows and not issues:
        raise ValueError("表头下方没有订单数据")
    return platform, rows, issues


def read_file(upload, selected):
    filename = PureWindowsPath(upload.filename or "").name
    data = upload.stream.read(MAX_FILE + 1)
    info = {"name": filename, "platform": "", "size": len(data), "status": "失败", "rows": 0}
    details, issues = [], []

    def file_issue(reason, sheet=""):
        issues.append({"file": filename, "sheet": sheet, "row": None, "order_id": "",
                       "field": "文件或表头", "value": "", "reason": reason, "included": "否"})

    if not filename.lower().endswith(".xlsx"):
        file_issue("请选择 .xlsx 文件")
    elif len(data) > MAX_FILE:
        file_issue("单个文件不得超过 10 MB")
    elif not data:
        file_issue("文件为空")
    else:
        try:
            with ZipFile(BytesIO(data)) as archive:
                if sum(entry.file_size for entry in archive.infolist()) > 100 * 1024**2:
                    raise ValueError("解压后的工作簿超过 100 MB")
            book = load_workbook(BytesIO(data), read_only=True, data_only=True, keep_links=False)
        except ValueError as error:
            file_issue(str(error))
        except Exception:
            file_issue("无法读取工作簿，文件可能已损坏或加密")
        else:
            platforms = set()
            successes = 0
            try:
                for sheet in book.worksheets:
                    if sheet.title.strip() == "样本说明":
                        continue
                    try:
                        platform, rows, sheet_issues = read_sheet(sheet, filename, selected)
                    except ValueError as error:
                        file_issue(str(error), sheet.title)
                    except Exception:
                        file_issue("无法读取工作表数据，工作簿内容可能已损坏", sheet.title)
                    else:
                        successes += 1
                        platforms.add(platform)
                        details.extend(rows)
                        issues.extend(sheet_issues)
                if not successes and not issues:
                    file_issue("未找到订单工作表")
            finally:
                book.close()
            info.update(platform="、".join(sorted(platforms)), rows=len(details))
            if successes:
                info["status"] = "有异常" if issues else "成功"

    return info, details, issues


def format_amount(cents):
    return format(Decimal(cents) / 100, ".2f")


def summarize(details):
    summary = {name: {"platform": name, "basis": rules["basis"], "rows": 0, "amount": 0,
                      "refunds": 0, "cancellations": 0} for name, rules in PLATFORMS.items()}
    for row in details:
        stats = summary[row["platform"]]
        stats["rows"] += 1
        stats["amount"] += row["amount"]
        stats["refunds"] += row["status"] in {"退款成功", "已退款"}
        stats["cancellations"] += row["status"] == "已取消"
    result = list(summary.values())
    result.append({"platform": "合计", "basis": "混合口径", **{
        key: sum(stats[key] for stats in result)
        for key in ("rows", "amount", "refunds", "cancellations")
    }})
    return result


def append_values(sheet, values):
    sheet.append(values)
    for cell in sheet[sheet.max_row]:
        if isinstance(cell.value, str):
            cell.data_type = "s"


def export_book(summary, details, issues):
    book = Workbook()
    stats = book.active
    stats.title = "汇总统计"
    stats.append(["平台", "金额口径", "有效订单行数", "导入金额（元）", "已退款行数", "已取消行数"])
    for item in summary:
        stats.append([item["platform"], item["basis"], item["rows"], Decimal(item["amount"]) / 100,
                      item["refunds"], item["cancellations"]])
        stats.cell(stats.max_row, 4).number_format = "0.00"
    stats.append([])
    stats.append(["统计说明", AMOUNT_NOTE])
    stats.append(["时间说明", TIME_NOTE])

    for title, fields, records in (("订单明细", DETAILS, details), ("异常数据", ISSUES, issues)):
        sheet = book.create_sheet(title)
        sheet.append(list(fields.values()))
        sheet.freeze_panes = "A2"
        for record in records:
            values = [record[key] for key in fields]
            if "amount" in fields:
                values[7] = Decimal(record["amount"]) / 100
            append_values(sheet, values)
            if "amount" in fields:
                sheet.cell(sheet.max_row, 8).number_format = "0.00"
        sheet.auto_filter.ref = sheet.dimensions
    output = BytesIO()
    book.save(output)
    book.close()
    return output.getvalue()
