# bid-docx-checker

用于检查 `docx` 文档中的常见格式问题，并输出 `csv` 报告。

## 运行前提

- Windows
- Microsoft Word
- Python
- `pywin32`

如果没有安装 Python：

1. 访问 `https://www.python.org/downloads/windows/`
2. 下载并安装最新版 Python
3. 安装时勾选 `Add Python to PATH`
4. 安装完成后，在命令行执行：

```bash
python --version
```

如果能显示版本号，说明安装成功。

安装 `pywin32`：

```bash
pip install pywin32
```

如果机器上装了多个 Python，`py` 默认可能指向没装 `pywin32` 的那个版本（典型报错
`ModuleNotFoundError: No module named 'pywintypes'`）。此时装到指定版本即可：

```bash
py -3.14 -m pip install pywin32
```

`run-bid-docx-checker.bat` 会自动在已注册的 Python 版本中挑选一个能 import
`pywin32` 的解释器来运行，所以只要任意一个版本装好了 `pywin32` 就能用。

## 使用方法

1. 将 `run-bid-docx-checker.bat` 和 `bid-docx-checker.py` 放在同一目录。
2. 把要检查的 `docx` 文件拖到 `run-bid-docx-checker.bat` 上。
3. 等待扫描完成，控制台会显示进度条，填满即结束：

```text
[████████████████                    ]  45%
```

也可以命令行运行：

```bash
python bid-docx-checker.py "你的文档.docx"
```

## 检查内容

- 空格
- 空段落
- 非中文标点
- 标点连续使用
- 加粗
- 加色
- 倾斜
- 下划线
- 页行数不是 23 行

说明：

- 小数点如 `1.9` 中的 `.` 不会按英文标点报错。
- 若 `XML` 段落数和 `Word` 段落数不一致，程序仍会继续扫描全部 `Word` 段落。

## 输出结果

扫描完成后，会在原文档同目录生成：

```text
原文件名_scan_report.csv
```

如果扫描过程中遇到 `Word COM` 连续断开等异常，程序会报错，并尽量额外保存：

```text
原文件名_scan_report_INCOMPLETE.csv
```

报告字段：

- 页码
- 行号
- 位置
- 问题
- 内容
