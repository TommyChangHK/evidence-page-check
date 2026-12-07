"""Verify explicit evidence-page citations against a confirmed local PDF manifest."""
import argparse
from collections import defaultdict
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import re
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from pypdf import PdfReader
from pypdf.errors import PdfReadError

RULE_VERSION = "0.1.1"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
BASES = {"PDF物理": "physical", "PDF": "physical", "物理": "physical",
         "证据内": "relative", "印刷": "printed", "盖章": "printed"}
HAN_DIGITS = "零一二三四五六七八九"
NUMBER = r"(?:[0-9０-９]+|[〇零一二三四五六七八九十百千万两]+)"
MIXED_ID = r"(?!(?:[0-9０-９]+PDF(?:物理)?\s*第))[0-9０-９]*[A-Za-z][A-Za-z0-9０-９]*"
EVIDENCE = re.compile(
    rf"证据(?P<label>材料|编号)?\s*(?P<ordinal>第)?\s*(?P<id>{MIXED_ID}|{NUMBER})\s*(?P<marked>号)?",
    re.IGNORECASE,
)
JOIN = r"\s*(?:[,，:：（(]\s*)?"
RANGE = r"(?:至|到|[-－—–~～])"
PAGE = re.compile(
    rf"{JOIN}(?P<basis>{'|'.join(BASES)})?\s*第\s*(?P<first>{NUMBER})\s*"
    rf"(?:(?:页\s*)?{RANGE}\s*第?\s*(?P<last>{NUMBER})\s*)?页",
    re.IGNORECASE,
)
CONTINUED = re.compile(rf"\s*{RANGE}|\s*[、,，]\s*(?:第\s*)?{NUMBER}\s*页")
GROUPED = re.compile(rf"\s*[-－—–、/／,，]\s*{NUMBER}")
QUANTITY_UNIT = re.compile(
    rf"\s*(?:{RANGE}\s*{NUMBER}\s*)?(?:余|多|来)?\s*"
    r"(?:份(?!额)|组(?!织)|项(?!目|下)|卷(?!宗|内)|本(?!身)|页(?!码)|条(?!款)|段(?!落)|件|册|套|张|宗|批|包|个|种)"
)
SHA = re.compile(r"[a-f0-9]{64}")
BLOCKED_XML = {W + key for key in ("ins", "del", "moveFrom", "moveTo", "txbxContent", "vanish", "webHidden")}
SCOPE = {"checked": ["正文段落", "表格单元内段落"],
         "excluded": ["脚注", "尾注", "页眉页脚", "图片中的文字", "引用语义及证据证明力"]}


def digest(data):
    return sha256(data).hexdigest()


def read_file(path, suffix, max_bytes):
    absolute = path.absolute()
    if absolute.resolve() != absolute or path.suffix.lower() != suffix or not path.is_file():
        raise ValueError("文件须为明确的本地常规文件，不接受链接或路径跳转")
    if path.stat().st_size > max_bytes:
        raise ValueError("文件超出本版单文件大小限制")
    with path.open("rb") as handle:
        data = handle.read(max_bytes + 1)
    if len(data) > max_bytes or not data:
        raise ValueError("文件为空或超出本版大小限制")
    return data


def number(token):
    if len(token) <= 6 and token.isdecimal():
        return int(token)
    token = token.replace("〇", "零").replace("两", "二")
    if len(token) == 1 and token in HAN_DIGITS:
        return HAN_DIGITS.index(token)
    han = re.fullmatch(r"([一二三四五六七八九]?)十([一二三四五六七八九]?)", token)
    if han:
        return (HAN_DIGITS.index(han[1]) if han[1] else 1) * 10 + (HAN_DIGITS.index(han[2]) if han[2] else 0)
    return None


def paragraphs(raw):
    with ZipFile(BytesIO(raw)) as archive:
        entry = archive.getinfo("word/document.xml")
        if entry.file_size > 8 * 1024 * 1024 or archive.namelist().count(entry.filename) != 1:
            raise ValueError("DOCX 正文过大或存在重名部件")
        xml = archive.read(entry)
    if b"<!DOCTYPE" in xml.upper() or b"<!ENTITY" in xml.upper():
        raise ValueError("DOCX 正文含不受支持的实体声明")
    document = ET.fromstring(xml)
    body = document.find(W + "body")
    if body is None or any(node.tag in BLOCKED_XML for node in body.iter()):
        raise ValueError("请提交无未接受修订、隐藏文字或文本框的清洁 DOCX")

    def walk(parent, zone="正文"):
        for child in parent:
            if child.tag == W + "p":
                values = []
                for part in child.iter():
                    if part.tag == W + "t":
                        values.append(part.text or "")
                    elif part.tag in (W + "tab", W + "br", W + "cr"):
                        values.append(" ")
                yield zone, "".join(values)
            else:
                yield from walk(child, "表格" if child.tag == W + "tc" else zone)

    yield from walk(body)


def parse_manifest(raw):
    config = json.loads(raw)
    if (not isinstance(config, dict) or type(config.get("schema")) is not int or config["schema"] != 1
            or type(config.get("complete")) is not bool or config.get("default_page_basis") not in (None, *BASES.values())
            or not isinstance(config.get("volumes"), list) or not config["volumes"]
            or not isinstance(config.get("evidence"), list)):
        raise ValueError("清单须明确记录完整性、默认口径、卷和证据")
    volumes = {}
    for volume in config["volumes"]:
        key, name, checksum = (volume.get(field) for field in ("id", "file", "sha256")) if isinstance(volume, dict) else (None,) * 3
        if (not isinstance(key, str) or not key or key in volumes or not isinstance(name, str) or not name
                or not isinstance(checksum, str) or not SHA.fullmatch(checksum)):
            raise ValueError("卷号重复或卷文件及指纹缺失")
        relative = Path(name)
        if relative.is_absolute() or relative.as_posix() != name or ".." in relative.parts or relative.suffix.lower() != ".pdf":
            raise ValueError("卷文件必须是清单目录内准确列明的相对 PDF 路径")
        volumes[key] = volume
    by_id = defaultdict(list)
    for item in config["evidence"]:
        if (not isinstance(item, dict) or any(type(item.get(key)) is not int for key in ("id", "start", "end"))
                or not isinstance(item.get("volume"), str) or item["volume"] not in volumes
                or item["id"] < 1 or not 1 <= item["start"] <= item["end"]):
            raise ValueError("证据编号、卷号或物理页段无效")
        printed = item.get("printed", [])
        if not isinstance(printed, list) or any(not isinstance(pair, list) or len(pair) != 2
                or any(type(value) is not int or value < 1 for value in pair) for pair in printed):
            raise ValueError("印刷页映射须为正整数对")
        by_id[item["id"]].append(item)
    return config, volumes, by_id


def check_volume(directory, volume):
    result = {"id": volume["id"], "file": volume["file"], "expected_sha256": volume["sha256"]}
    try:
        raw = read_file(directory / volume["file"], ".pdf", 100 * 1024 * 1024)
        result["sha256"] = digest(raw)
        if result["sha256"] != volume["sha256"]:
            return {**result, "issue": "volume_changed"}
        pdf = PdfReader(BytesIO(raw))
        if pdf.is_encrypted or len(pdf.pages) < 1:
            raise ValueError("加密或空白卷")
        return {**result, "page_count": len(pdf.pages)}
    except (OSError, ValueError, PdfReadError):
        return {**result, "issue": "volume_unreadable"}


def locate(item, basis, first, last):
    start, end = item["start"], item["end"]
    if basis == "physical":
        return first, last
    if basis == "relative":
        return start + first - 1, start + last - 1
    index = defaultdict(list)
    for label, page in item.get("printed", []):
        if first <= label <= last:
            index[label].append(page)
    if len(index) != last - first + 1 or any(len(pages) != 1 for pages in index.values()):
        return None
    pages = [index[label][0] for label in sorted(index)]
    if any(a + 1 != b for a, b in zip(pages, pages[1:])):
        return None
    return pages[0], pages[-1]


def decision(evidence_id, pages, default, complete, matches, volumes, incomplete):
    if evidence_id is None:
        return "待人工核对", "unsupported_number", {}
    if incomplete:
        return "待人工核对", "missing_or_unsupported_page_expression", {}
    if pages:
        first, last = number(pages["first"]), number(pages["last"] or pages["first"])
        if first is None or last is None:
            return "待人工核对", "unsupported_number", {}
        if first < 1 or last < first:
            return "确定问题", "invalid_page_range", {}
    if not matches:
        return ("确定问题" if complete else "待人工核对"), "evidence_not_listed", {}
    if len(matches) != 1:
        return "待人工核对", "evidence_ambiguous", {}
    item = matches[0]
    volume = volumes[item["volume"]]
    if volume.get("issue"):
        return "待人工核对", volume["issue"], {"volume": item["volume"]}
    if not pages:
        return "待人工核对", "missing_or_unsupported_page_expression", {}
    basis = BASES.get((pages["basis"] or "").upper()) or default
    if not basis:
        return "待人工核对", "page_basis_missing", {}
    if item["end"] > volume["page_count"]:
        return "待人工核对", "manifest_range_out_of_volume", {}
    physical = locate(item, basis, first, last)
    if physical is None:
        return "待人工核对", "printed_mapping_unresolved", {}
    result = {"volume": item["volume"], "file": volume["file"], "basis": basis, "physical_pages": list(physical)}
    if physical[0] < item["start"] or physical[1] > item["end"]:
        return "确定问题", "outside_evidence_range", result
    return "定位通过", "located", {**result, "open_at_pdf_page": physical[0]}


def check(docx, manifest):
    report = {"rule_version": RULE_VERSION, "coverage": SCOPE, "inputs": {}, "results": []}
    try:
        doc_bytes = read_file(docx, ".docx", 30 * 1024 * 1024)
        manifest_bytes = read_file(manifest, ".json", 3 * 1024 * 1024)
        report["inputs"].update(docx={"file": docx.name, "sha256": digest(doc_bytes)},
                                manifest={"file": manifest.name, "sha256": digest(manifest_bytes)})
        config, volumes, by_id = parse_manifest(manifest_bytes)
        text = list(paragraphs(doc_bytes))
    except (OSError, ValueError, KeyError, BadZipFile, ET.ParseError) as error:
        return {**report, "status": "输入无法完成", "input_issue": str(error)}
    verified = {key: check_volume(manifest.absolute().parent, value) for key, value in volumes.items()}
    report["inputs"]["volumes"] = list(verified.values())
    for paragraph_number, (zone, content) in enumerate(text, 1):
        for match in EVIDENCE.finditer(content):
            # Test the suffix after the whole number. A regex exclusion on the
            # number itself could backtrack and turn “12份” into citation “1”.
            numbered = match["label"] == "编号" or match["ordinal"] or match["marked"]
            if not numbered and re.fullmatch(NUMBER, match["id"]) and QUANTITY_UNIT.match(content, match.end()):
                continue
            pages = PAGE.match(content, match.end())
            evidence_id = number(match["id"])
            incomplete = bool(CONTINUED.match(content, pages.end()) if pages else GROUPED.match(content, match.end()))
            status, code, details = decision(evidence_id, pages, config.get("default_page_basis"), config["complete"],
                                              by_id.get(evidence_id, []), verified, incomplete)
            end = pages.end() if pages else match.end()
            report["results"].append({"reference": content[match.start():end], "paragraph": paragraph_number,
                                      "zone": zone, "character": match.start() + 1,
                                      "evidence_id": evidence_id, "status": status, "reason": code, **details})
    outcomes = {row["status"] for row in report["results"]}
    any_unbound_volume = any("issue" in row for row in verified.values())
    if not outcomes:
        report["status"] = "未识别到引证"
    elif "确定问题" in outcomes:
        report["status"] = "发现确定问题"
    elif "待人工核对" in outcomes or any_unbound_volume:
        report["status"] = "存在待核项"
    else:
        report["status"] = "已完成定位核对"
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--docx", required=True, type=Path)
    parser.add_argument("--manifest", required=True, type=Path)
    args = parser.parse_args()
    report = check(args.docx, args.manifest)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 2 if report["status"] == "输入无法完成" else 0


if __name__ == "__main__":
    raise SystemExit(main())
