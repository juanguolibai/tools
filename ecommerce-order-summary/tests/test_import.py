import os
import unittest
from decimal import Decimal
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from werkzeug.datastructures import MultiDict

from app import create_app
from orders import parse_amount, parse_time


def workbook(*rows):
    output = BytesIO()
    book = Workbook()
    for row in rows:
        book.active.append(row)
    book.save(output)
    book.close()
    return output.getvalue()


class ImportTest(unittest.TestCase):
    def setUp(self):
        self.client = create_app().test_client()

    def upload(self, files, platforms=None):
        form = MultiDict([("files", (BytesIO(data), name)) for name, data in files])
        for platform in platforms or []:
            form.add("platform", platform)
        return self.client.post("/api/import", data=form)

    def test_page_and_empty_batch(self):
        page = self.client.get("/").get_data(as_text=True)
        self.assertIn("导入订单", page)
        self.assertIn('byId("upload-panel").hidden = false', page.split("<script>", 1)[1])
        self.assertEqual(self.upload([]).status_code, 400)

    def test_many_files_in_one_batch(self):
        data = workbook(
            ["订单编号", "订单创建时间", "买家实付款", "订单状态"],
            ["001", "2026-11-05 20:30:00", 2.5, "交易成功"],
        )
        count = 12
        response = self.upload([(f"订单{i}.xlsx", data) for i in range(count)], [""] * count)
        self.assertEqual(response.status_code, 200)
        result = response.json
        self.assertEqual(result["read_files"], count)
        self.assertEqual(result["summary"][-1]["rows"], count)
        self.assertEqual(result["summary"][-1]["amount"], "30.00")
        self.assertEqual(self.client.get(result["download"]).status_code, 200)

    def test_conversions(self):
        self.assertEqual(parse_amount("¥1,023.60", "拼多多"), 102360)
        self.assertEqual(parse_amount(23.6, "淘宝"), 2360)
        self.assertEqual(parse_amount(2360, "抖音"), 2360)
        for platform, value in (("抖音", "1.1"), ("淘宝", "NaN"), ("拼多多", "错误")):
            with self.assertRaises((ValueError, ArithmeticError)):
                parse_amount(value, platform)
        self.assertEqual(parse_time(1793910600, "拼多多"), "2026-11-06 04:30:00")
        self.assertEqual(parse_time("2026-11-05 20:30:00", "淘宝"), "2026-11-05 20:30:00")
        self.assertEqual(parse_time("2026/11/05 20:30", "抖音"), "2026-11-05 20:30:00")

    def test_partial_success_and_export(self):
        valid = workbook(
            ["订单编号", "订单创建时间", "买家实付金额", "订单状态", "宝贝标题"],
            ["001234567890123456", "坏时间", 12.3, "退款成功", "商品"],
            ["00002", "2026-11-05 20:30:00", "坏金额", "已取消"],
            ["00003", "2026-11-05 20:30:00", 1, "已取消"],
        )
        response = self.upload([("有效.xlsx", valid), ("损坏.xlsx", b"bad"), ("空文件.xlsx", b"")])
        self.assertEqual(response.status_code, 200)
        result = response.json
        self.assertEqual(result["read_files"], 1)
        self.assertEqual(result["abnormal_rows"], 2)
        self.assertEqual(result["issue_count"], 4)
        self.assertEqual(result["summary"][-1]["amount"], "13.30")
        self.assertEqual(result["summary"][-1]["refunds"], 1)
        self.assertEqual(result["summary"][-1]["cancellations"], 1)
        self.assertEqual(result["issues"][0]["row"], 2)
        self.assertEqual(result["issues"][0]["included"], "是")
        self.assertEqual(result["issues"][1]["included"], "否")
        response = self.client.get(result["download"])
        self.assertEqual(response.status_code, 200)
        book = load_workbook(BytesIO(response.data))
        self.assertEqual(book.sheetnames, ["汇总统计", "订单明细", "异常数据"])
        detail = book["订单明细"]
        self.assertEqual(detail["B2"].value, "001234567890123456")
        self.assertEqual(detail["B2"].data_type, "s")
        self.assertEqual(detail["H2"].value, 12.3)
        self.assertEqual(book["异常数据"].max_row, 5)
        book.close()

    def test_bad_format_empty_sheet_and_missing_header(self):
        result = self.upload([
            ("错误.csv", b"abc"), ("空表.xlsx", workbook()),
            ("缺列.xlsx", workbook(["订单号"], ["1"])),
        ], ["", "", "拼多多"]).json
        self.assertEqual(result["read_files"], 0)
        messages = [item["reason"] for item in result["issues"]]
        self.assertIn(".xlsx", messages[0])
        self.assertIn("表头", messages[1])
        self.assertIn("实收金额", messages[2])

    def test_manual_selection_when_headers_are_ambiguous(self):
        data = workbook(
            ["订单号", "实收金额", "订单编号", "买家实付款", "订单状态"],
            ["001", 3, "002", 4, "已取消"],
        )
        automatic = self.upload([("混合.xlsx", data)]).json
        self.assertIn("手动选择", automatic["issues"][0]["reason"])
        manual = self.upload([("混合.xlsx", data)], ["淘宝"]).json
        self.assertEqual(manual["detail_page"]["details"][0]["order_id"], "002")
        self.assertEqual(manual["summary"][-1]["amount"], "4.00")

    def test_supplied_samples_reconcile_with_source(self):
        location = os.environ.get("ORDER_SAMPLE_ZIP")
        if not location:
            self.skipTest("设置 ORDER_SAMPLE_ZIP 后运行三平台样本验收")
        source = {
            "拼多多": ("实收金额", lambda value: Decimal(value.replace("¥", "").replace(",", ""))),
            "淘宝": ("买家实付款", lambda value: Decimal(str(value))),
            "抖音": ("订单应付金额(分)", lambda value: Decimal(value) / 100),
        }
        expected = {}
        files = []
        with ZipFile(Path(location)) as archive:
            for name in archive.namelist():
                if not name.endswith(".xlsx"):
                    continue
                data = archive.read(name)
                files.append((name, data))
                platform = name.split("_")[0]
                amount_field, convert = source[platform]
                book = load_workbook(BytesIO(data), read_only=True, data_only=True)
                header, *rows = book["订单导出样本"].values
                amount_index = header.index(amount_field)
                status_index = header.index("订单状态")
                expected[platform] = (
                    sum(convert(row[amount_index]) for row in rows),
                    sum(row[status_index] == "退款成功" for row in rows),
                    sum(row[status_index] == "已取消" for row in rows),
                )
                book.close()

        self.assertEqual(len(files), 3)
        for name, data in files:
            result = self.upload([(name, data)]).json
            self.assertEqual(result["files"][0]["platform"], name.split("_")[0])
            self.assertEqual(result["summary"][-1]["rows"], 40)
        self.assertEqual(self.upload(files[:2]).json["summary"][-1]["rows"], 80)
        result = self.upload(files).json
        self.assertEqual(result["read_files"], 3)
        self.assertEqual(result["summary"][-1]["rows"], 120)
        self.assertFalse(result["issues"])
        self.assertEqual({row["platform"] for row in result["detail_page"]["details"]}, set(source))
        for platform in source:
            pages = [self.client.get(result["detail_url"], query_string={"platform": platform, "page": n}).json
                     for n in (1, 2)]
            self.assertEqual([len(page["details"]) for page in pages], [30, 10])
            self.assertEqual({row["platform"] for page in pages for row in page["details"]}, {platform})
        for row in result["summary"][:-1]:
            amount, refunds, cancellations = expected[row["platform"]]
            self.assertEqual(Decimal(row["amount"]), amount)
            self.assertEqual(row["rows"], 40)
            self.assertEqual(row["refunds"], refunds)
            self.assertEqual(row["cancellations"], cancellations)
            print(f"{row['platform']}：{row['rows']} 行，{row['amount']} 元")
        response = self.client.get(result["download"])
        book = load_workbook(BytesIO(response.data), read_only=True, data_only=True)
        self.assertEqual(book["订单明细"].max_row, 121)
        self.assertEqual(book["异常数据"].max_row, 1)
        self.assertEqual(Decimal(str(book["汇总统计"]["D5"].value)),
                         sum(amount for amount, *_ in expected.values()))
        ids = [row[1] for row in list(book["订单明细"].values)[1:]]
        self.assertEqual(ids[0], ids[40])
        self.assertEqual(ids[0], ids[80])
        print(f"合计：120 行，{result['summary'][-1]['amount']} 元")
        book.close()
