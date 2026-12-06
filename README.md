# excel-batch-toolkit

一个本地运行的 Excel/CSV 批处理小工具：**合并、拆分、去重、两表匹配（VLOOKUP）、汇总报表、一键清洗**。
不用上传文件、不连网，适合每月都要手动折腾的订单表、发票、客户名单、考勤表。

A tiny local Excel/CSV batch toolkit (merge / split / dedupe / join / summary / clean).
No upload, no network, no cloud. Python 3.9+, pandas + openpyxl.

## 功能

| 功能 | 说明 |
|---|---|
| 合并 | 多个 xlsx/csv 纵向合并，自动加「来源文件」列，列不一致时取并集 |
| 拆分 | 按某列的值拆成多个文件，自动处理非法文件名字符 |
| 去重 | 按一列或多列去重，保留第一条或最后一条 |
| 匹配 | 两表按 key 连接（左/内/外），右表重复键只取第一条 |
| 汇总 | 生成「字段概览」「数值汇总」两个 sheet |
| 清洗 | 去首尾空格/全角空格、删空行、千分位与货币符号转数值；保护编号类列不前导零丢失 |

## 图形界面

macOS：双击 `启动工具.command`（首次会自动检查依赖）。
其他平台：`python3 gui.py`（需 `pip install pandas openpyxl`）。

界面里六个按钮对应六个功能，选文件 → 选保存位置 → 看日志，原文件不会被修改。

## 命令行

```bash
python3 xlkit.py merge 订单_10月.xlsx 订单_11月.xlsx -o 合并.xlsx
python3 xlkit.py split 合并.xlsx -c 城市 -o out --prefix 城市
python3 xlkit.py dedupe 合并.xlsx -k 订单号 --keep last -o 去重.xlsx
python3 xlkit.py match 订单.xlsx 客户名单.xlsx -k 客户 -o 带客户等级.xlsx
python3 xlkit.py report 订单.xlsx -o 汇总.xlsx
python3 xlkit.py clean 订单.xlsx -o 清洗后.xlsx
```

多列用逗号分隔，例如 `-k 订单号,商品编码`。

## 演示数据

```bash
python3 examples/make_demo.py
python3 xlkit.py merge examples/demo/订单_2026-10.xlsx examples/demo/订单_2026-11.xlsx -o /tmp/merged.xlsx
python3 xlkit.py report /tmp/merged.xlsx -o /tmp/summary.xlsx
```

## 测试

```bash
python3 -m unittest discover -s tests -v
```

14 个用例：合并 / 拆分 / 去重 / 匹配 / 清洗 / 编码识别 / CLI 退出码。

## 已知限制

- `.xls` 老格式需先另存为 `.xlsx`（或安装 `xlrd==1.2.0`）。
- 单表 10 万行以内体验较好；更大的表建议先筛选。
- 不做公式重算：读的是单元格的缓存值。

## License

MIT

## 安装（3 步）

```bash
git clone https://github.com/hyolaf2210543739-prog/excel-batch-toolkit.git
cd excel-batch-toolkit
python3 -m pip install pandas openpyxl
```

macOS 双击 `启动工具.command` 打开图形界面；Windows/Linux 运行 `python3 gui.py`。

---

## 需要一对一指导？

- 远程安装 / 配置 / 按你的表格定制脚本：闲鱼搜 **哈士奇大师**，拍 1 元「问一个问题」并备注「表格」，我会远程装好并发你操作视频。
- 企业/团队批量处理需求：同店铺私信说明数据量和字段，我出方案和报价。

（本仓库代码 MIT 免费；付费的是"帮你装好、按你的表改好、随问随答"这部分。）
