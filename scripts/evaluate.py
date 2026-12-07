"""Generate fictional Word/PDF inputs, compare per-citation gold labels, and report."""
from copy import deepcopy
from hashlib import sha256
from importlib.metadata import version
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory

from docx import Document
from docx.oxml import OxmlElement
from pypdf import PdfWriter

from check_citations import RULE_VERSION, check

PASS = "定位通过"
ERROR = "确定问题"
REVIEW = "待人工核对"


def volume(path, version):
    writer = PdfWriter()
    for number in range(12):
        writer.add_blank_page(width=595 + number, height=842)
    writer.add_metadata({"/Title": "Fictional evidence " + version})
    with path.open("wb") as output:
        writer.write(output)
    return sha256(path.read_bytes()).hexdigest()


def word(path, rows):
    document = Document()
    for kind, text in rows:
        if kind == "table":
            document.add_table(rows=1, cols=1).cell(0, 0).text = text
        else:
            paragraph = document.add_paragraph()
            for part in text if isinstance(text, tuple) else (text,):
                paragraph.add_run(part)
            if kind == "tracked":
                paragraph._p.append(OxmlElement("w:ins"))
    document.save(path)


def scenario(name, text, expected, *, configure=None, state=None, rows=None):
    return {"name": name, "rows": rows or [("body", text)], "expected": expected,
            "configure": configure, "state": state}


def absent_basis(config):
    config["default_page_basis"] = None


def duplicate_id(config):
    config["evidence"].append({"id": 3, "volume": "B", "start": 1, "end": 2})


def ambiguous_print(config):
    config["evidence"][0]["printed"].append([2, 5])


def version_mismatch(config):
    config["volumes"][0]["file"] = "卷-改版.pdf"


def cases():
    return [
        scenario("正好位于证据首末页", "证据三第4页，证据3第6页",
                 [(PASS, "located", [4, 4]), (PASS, "located", [6, 6])]),
        scenario("全角与连续页范围", "见证据３（第４至６页）", [(PASS, "located", [4, 6])]),
        scenario("两端都带页字", "见证据3第4页至第6页", [(PASS, "located", [4, 6])]),
        scenario("范围中含页仍检查尾页", "证据3第5页至第7页", [(ERROR, "outside_evidence_range", [5, 7])]),
        scenario("错挂到相邻证据", "见证据3第7页", [(ERROR, "outside_evidence_range", [7, 7])]),
        scenario("跨整卷尾页", "见证据四第13页", [(ERROR, "outside_evidence_range", [13, 13])]),
        scenario("缺证据编号", "证据五第8页", [(ERROR, "evidence_not_listed", None)]),
        scenario("目录不全时缺编号", "证据五第8页", [(REVIEW, "evidence_not_listed", None)],
                 configure=lambda c: c.update(complete=False)),
        scenario("零不是页", "证据3第零页", [(ERROR, "invalid_page_range", None)]),
        scenario("反向区间", "证据3第6到4页", [(ERROR, "invalid_page_range", None)]),
        scenario("封面引发印刷与物理差异", "证据三印刷第2页", [(PASS, "located", [4, 4])]),
        scenario("印刷连续范围", "证据三盖章第2至4页", [(PASS, "located", [4, 6])]),
        scenario("证据内部页码", "证据3证据内第2页", [(PASS, "located", [5, 5])]),
        scenario("证据内部范围越界", "证据3证据内第2至4页", [(ERROR, "outside_evidence_range", [5, 7])]),
        scenario("页码口径不明确", "证据3第4页", [(REVIEW, "page_basis_missing", None)], configure=absent_basis),
        scenario("页码口径明示可核", "证据3PDF第4页", [(PASS, "located", [4, 4])], configure=absent_basis),
        scenario("印刷页无映射", "证据三印刷第9页", [(REVIEW, "printed_mapping_unresolved", None)]),
        scenario("同一印刷页有冲突", "证据三印刷第2页", [(REVIEW, "printed_mapping_unresolved", None)],
                 configure=ambiguous_print),
        scenario("印刷页映射不连续", "证据三印刷第2至4页", [(REVIEW, "printed_mapping_unresolved", None)],
                 configure=lambda c: c["evidence"][0].update(printed=[[2, 4], [3, 6], [4, 5]])),
        scenario("多个卷编号相同", "证据3第4页", [(REVIEW, "evidence_ambiguous", None)], configure=duplicate_id),
        scenario("同页数换卷", "证据3第4页", [(REVIEW, "volume_changed", None)], configure=version_mismatch),
        scenario("卷缺失", "证据3第4页", [(REVIEW, "volume_unreadable", None)],
                 configure=lambda c: c["volumes"][0].update(file="缺卷.pdf")),
        scenario("清单页段超卷", "证据3第4页", [(REVIEW, "manifest_range_out_of_volume", None)],
                 configure=lambda c: c["evidence"][0].update(end=13)),
        scenario("缺页码", "另见证据三。", [(REVIEW, "missing_or_unsupported_page_expression", None)]),
        scenario("多编号简写", "见证据3、4第8页。", [(REVIEW, "missing_or_unsupported_page_expression", None)]),
        scenario("复合编号不能当缺失的单号", "见证据5-1第8页。", [(REVIEW, "missing_or_unsupported_page_expression", None)]),
        scenario("带号的引用", "见证据第3号第5页。", [(PASS, "located", [5, 5])]),
        scenario("截断的范围", "见证据3第4页至", [(REVIEW, "missing_or_unsupported_page_expression", None)]),
        scenario("混合编号不强行取数字", "见证据3A第4页", [(REVIEW, "unsupported_number", None)]),
        scenario("未支持的中文大数不截短", "见证据三百第4页", [(REVIEW, "unsupported_number", None)]),
        scenario("中文二十和页数两位", "证据二十第十一页", [(PASS, "located", [11, 11])]),
        scenario("日期金额条号和普通页码", "2026年12月7日。合同第8条。判决第4页。价款3,000元。",
                 [], state="未识别到引证"),
        scenario("数量原误报", "当事人提交证据材料2份、附件4页。谈判纪要第2页回顾当日情况。",
                 [], state="未识别到引证"),
        scenario("数量多位数字全角和中文", "证据材料12份，证据材料３ 册，证据材料二十余件，证据材料两组。",
                 [], state="未识别到引证"),
        scenario("数量范围和计页", "随信报送证据材料3至5份，共证据材料12页。", [], state="未识别到引证"),
        scenario("数量和真正引证同段", "已收证据材料2份，请见证据3第4页及证据材料4号第8页。",
                 [(PASS, "located", [4, 4]), (PASS, "located", [8, 8])]),
        scenario("数量和真引证同表格段", "", [(PASS, "located", [6, 6])],
                 rows=[("table", "证据材料4组。见证据三第6页。")]),
        scenario("编号前缀和量词同形的证据名称", "证据编号4；证据3项目收货记录；证据4份额协议。",
                 [(REVIEW, "missing_or_unsupported_page_expression", None)] * 3),
        scenario("Word跨run及表格", "", [(PASS, "located", [5, 5]), (ERROR, "outside_evidence_range", [7, 7])],
                 rows=[("body", ("证", "据三", "第5页")), ("table", "参见证据三第7页")]),
        scenario("未接受修订停止", "", [], state="输入无法完成", rows=[("tracked", "证据3第4页")]),
    ]


def run(root):
    checksum = volume(root / "卷.pdf", "v1")
    changed = volume(root / "卷-改版.pdf", "v2")
    assert checksum != changed
    checksum_b = volume(root / "附卷.pdf", "supplement")
    initial = {"schema": 1, "complete": True, "default_page_basis": "physical",
               "volumes": [{"id": "A", "file": "卷.pdf", "sha256": checksum},
                           {"id": "B", "file": "附卷.pdf", "sha256": checksum_b}],
               "evidence": [{"id": 3, "volume": "A", "start": 4, "end": 6, "printed": [[2, 4], [3, 5], [4, 6]]},
                            {"id": 4, "volume": "A", "start": 7, "end": 10},
                            {"id": 20, "volume": "A", "start": 11, "end": 12}]}
    docx, manifest = root / "虚构文书.docx", root / "虚构证据映射.json"
    totals = {PASS: [0, 0], ERROR: [0, 0], REVIEW: [0, 0]}
    summary = []
    for sample in cases():
        config = deepcopy(initial)
        if sample["configure"]:
            sample["configure"](config)
        manifest.write_text(json.dumps(config, ensure_ascii=False), encoding="utf-8")
        word(docx, sample["rows"])
        hashes = {entry: sha256(entry.read_bytes()).hexdigest() for entry in root.iterdir()}
        report = check(docx, manifest)
        assert hashes == {entry: sha256(entry.read_bytes()).hexdigest() for entry in root.iterdir()}
        expected = sample["expected"]
        actual = [(row["status"], row["reason"], row.get("physical_pages")) for row in report["results"]]
        for index, expected_row in enumerate(expected):
            totals[expected_row[0]][1] += 1
            if index < len(actual) and actual[index] == expected_row:
                totals[expected_row[0]][0] += 1
        ok = actual == expected and (sample["state"] is None or report["status"] == sample["state"])
        ok = ok and all(("open_at_pdf_page" in row) == (row["status"] == PASS) for row in report["results"])
        if sample["name"] == "Word跨run及表格":
            ok = ok and [(row["paragraph"], row["zone"], row["character"]) for row in report["results"]] == [
                (1, "正文", 1), (2, "表格", 3)]
        if sample["name"] == "数量和真正引证同段":
            text = sample["rows"][0][1]
            ok = ok and [row["character"] for row in report["results"]] == [
                text.index("证据3") + 1, text.index("证据材料4号") + 1]
        summary.append({"用例": sample["name"], "通过": ok, "预期": expected, "实得": actual,
                        "报告状态": report["status"]})
    # Also exercise the public CLI and its failure status, using the last fixture.
    process = subprocess.run([sys.executable, "-B", str(Path(__file__).with_name("check_citations.py")),
        "--docx", str(docx), "--manifest", str(manifest)], capture_output=True, text=True)
    cli_ok = process.returncode == 2 and json.loads(process.stdout)["status"] == "输入无法完成"
    return {"规则版本": RULE_VERSION, "样本范围": "公开基线，全虚构",
            "运行版本": {"python": sys.version.split()[0], "pypdf": version("pypdf"),
                         "python-docx": version("python-docx")},
            "用例通过": sum(row["通过"] for row in summary), "用例总数": len(summary),
            "逐条判定一致": {state: {"通过": value[0], "总数": value[1]} for state, value in totals.items()},
            "CLI阻断返回和JSON输出": cli_ok, "独立盲测": "待完成", "明细": summary}


if __name__ == "__main__":
    with TemporaryDirectory() as temporary:
        result = run(Path(temporary).resolve())
    print(json.dumps(result, ensure_ascii=False, indent=2))
    raise SystemExit(0 if result["用例通过"] == result["用例总数"] and result["CLI阻断返回和JSON输出"] else 1)
