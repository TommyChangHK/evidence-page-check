# 证据页码核对 · Evidence Page Check

在文书提交前，核对 DOCX 中的证据编号和引用页段，找出缺号、错页、缺卷、页码口径不清或证据卷换版等问题。结果逐条给出引证原文、Word 位置和判定依据。

## 本地运行

需要 Python 3.10 或以上。本版在 Python 3.12 实测。解压后进入技能目录，在本地 Python 环境安装依赖。

```sh
python3 -m pip install -r requirements.txt
```

准备同一提交批次的 DOCX、最终 PDF 证据卷和一份经确认的映射清单。清单记录各卷的相对路径、SHA-256、各证据在 PDF 中的物理页范围，以及采用的页码口径。字段和样例见[核对规则](references/rules.md)。

```sh
python3 scripts/check_citations.py --docx "/路径/提交文书.docx" --manifest "/路径/证据映射.json"
```

报告以 JSON 输出。逐条状态包括「定位通过」「确定问题」「待人工核对」。输入无法完成时返回退出码 2，具体原因写入报告。脚本只读取指定文书、清单和清单所列 PDF。覆盖 DOCX 正文与表格，脚注、页眉页脚和图片文字留待人工查验。定位通过仅表示编号和页段能够按清单对应到原页。

需要复现虚构回归时，另外安装 `python-docx==1.2.0`，再运行 `python3 scripts/evaluate.py`。评测方法见[发布前评测](references/evaluation.md)。
