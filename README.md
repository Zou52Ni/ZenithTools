# ZenithTools

两份名单，谁还没报？谁重复报了？把班级名单和报名记录放在一起，按姓名或学号核对，直接回到原表对应行检查。

Offline roster comparison for class activities, sign-ups and attendance. Use the standalone HTML file or the Python command line.

**[下载 ZIP](https://github.com/Zou52Ni/ZenithTools/archive/refs/heads/main.zip)** · [查看班级示例](examples/class.csv) · [查看报名示例](examples/signup.csv) · [MIT 许可证](LICENSE)

## 电脑上直接使用

1. 下载并解压 ZIP，用新版 Edge 或 Chrome 打开 `ZenithTools.html`。无需安装 Python。
2. 点 **载入示例** 查看结果，或把两份名单分别粘贴、拖入或导入 A 和 B。
3. 选择 **按姓名** 或 **按学号**，点 **开始核对**。快捷键为 Ctrl + Enter，Mac 用 Command + Enter。
4. 切换分类查看原表行号。**复制本组** 可粘贴到表格，**导出全部 CSV** 可保存完整结果。

打开后可以离线使用。页面不上传名单、不自动保存，修改输入后旧结果会清除。清空名单或用示例替换已有内容后，可在提示消失前撤销。

## 先试一个同名的例子

示例中有两位同学都叫许晨，学号分别是 `004` 和 `007`，只有 `004` 报了名。按姓名核对时只能看出有重名，切换到按学号就能查出漏报的是 `007`。

| 按学号核对 | 示例结果 | 回到原表查看 |
| --- | --- | --- |
| 未报名 | 林小满 002、许晨 007 | 班级表第 3、8 行 |
| 名单外 | 宋远 009 | 报名表第 9 行 |
| 重复项 | 周宁 005 | 报名表第 5、6 行 |
| 姓名不符 | 006 对应叶青和叶清 | 两张表的第 7 行 |
| 已匹配 | 5 个不同学号 | 包括只计一次的 005 |

示例数据均为虚构。**重复项是额外标记**，与其他分类可能重叠，不能把五个数字直接相加。名单外或姓名不符的记录需要人工确认。

## 准备数据

- **单列**可以省略表头，每行一个姓名或学号。两边使用相同的字段。
- **多列**请保留首行表头。支持不同列顺序，只读取对应的姓名和学号。可以直接粘贴 Excel 选区。
- **按学号**会区分 `001` 与 `1`。在 Excel 里先把学号列设为文本。仅靠数字格式显示的前导零无法还原。打开导出报告时也请把学号列按文本导入。
- **按姓名**会合并相同姓名。核对时会忽略空白、零宽空格并进行 Unicode NFKC 规范化，保留字母大小写。不会猜测错别字。
- **行号**从 1 开始，包括表头和中间的空行。完全空白的行不参加比较。选定字段缺失时提示原始行号。

```csv
学号,姓名
001,陈晓
002,林小满
```

| 格式 | 读取方式 |
| --- | --- |
| TXT、CSV、TSV | UTF-8 或 GB18030，逗号或制表符分列。双引号可包住含逗号的姓名。每条记录占一行。 |
| XLSX | 支持普通、未加密的工作簿。读取第一张工作表，至多 256 列。请将公式粘贴为值，再导入。 |
| 其他格式 | 在 Excel 或 WPS 中复制所需列，或另存为 CSV。 |

每个文件最多 2 MiB，每份名单最多 20,000 行。遇到不支持的工作簿、旧浏览器或超大文件，可只复制需要的列。页面每组最多预览 300 项，复制和导出包含完整结果。

## Python 命令行

推荐 Python 3.10 或更高版本。在解压后的项目目录打开终端，先用以下命令试跑。Windows 也可以把 `python` 换成 `py`。

```bash
python -m zenithtools examples/class.csv examples/signup.csv --by id
python -m zenithtools examples/class.csv examples/signup.csv --by id -o report.csv
```

默认按姓名核对。第一份文件是班级名单，第二份是报名名单。省略 `-o` 时直接显示差异。指定 `-o` 将新建带 UTF-8 BOM 的 CSV，已有文件不会被覆盖。导出时，以公式符号开头的字段会加上单引号。

纯文本模式只使用标准库。命令行读取 Excel 时需安装可选依赖。

```bash
python -m pip install openpyxl
python -m zenithtools private/class.xlsx private/signup.xlsx --by id -o private/result.csv
```

### 在自己的 Python 代码中使用

```python
from zenithtools import compare, parse, text_rows

roster = parse(text_rows("姓名\n陈晓\n林小满"))
signup = parse(text_rows("姓名\n陈晓"))
for item in compare(roster, signup):
    if item.kind == "missing":
        print(item.left[0].name)  # 林小满
```

## 测试与贡献

```bash
python -m unittest discover -s tests -v
```

安装 openpyxl 后会运行工作簿测试。装有 Node.js 18 或更高版本时，还会用同一批输入逐格比较页面和 Python 版的 CSV 结果。两种检查都会在缺少对应依赖时跳过。

欢迎用虚构数据提交可复现的例子。修改核对规则时，请同步更新 `zenithtools/core.py` 和 HTML 中的 `engine`，并补充测试。请勿将真实名单、学号或报告提交到公开仓库或 Issue。建议把自己的文件放在项目外或本地 `private/` 目录。

---

kmibop ingenuity💤
