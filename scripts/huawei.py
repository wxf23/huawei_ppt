"""CyberPPT content handoff and ppt-master export with Huawei's native master."""
import argparse
import hashlib
import json
import re
import subprocess
import sys
import tempfile
from copy import deepcopy
from pathlib import Path
from xml.etree import ElementTree as ET

from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.packuri import PackURI
from pptx.oxml.ns import qn

ROOT = Path(__file__).resolve().parents[1]
SKILLS = Path.home() / ".dsh/skills"
MASTER = SKILLS / "ppt-master/scripts"
CYBER = SKILLS / "cyber-ppt/scripts"
TEMPLATE = ROOT / "templates/huawei_master.pptx"
MANUAL = ROOT / "references/华为ICT学院-视觉识别规范手册20241105.pdf"
LAYOUTS = {"cover": "探索", "toc": "1_Contents page", "content": "1_Chinese text page",
           "section": "1_Chinese text page", "ending": "End page"}
COLORS = {"C7000B", "231815", "595757", "9FA0A0", "DCDDDD", "FFFFFF"}
MIN_FONT_PT = 10
MIN_FONT_PX = MIN_FONT_PT * 96 / 72


def require(test, message):
    if not test:
        raise ValueError(message)


def run(script, *args, report=None):
    result = subprocess.run([sys.executable, str(script), *map(str, args)],
                            stdout=subprocess.PIPE if report else None)
    if report:
        report.write_bytes(result.stdout)
    result.check_returncode()


def validate(plan):
    pages = plan["slides"]
    count = plan["source_pages"]
    require(type(count) is int and 0 < len(pages) <= count, "原稿每页最多输出一页")
    require(plan["decision"].strip() and plan["audience"].strip(), "缺少决策或受众")
    require(2 <= len(plan["storylines"]) <= 3 and 1 <= plan["selected"] <= len(plan["storylines"]),
            "需要比较两到三条故事线，并选定其中一条")
    for story in plan["storylines"]:
        require(all(story[k].strip() for k in ("s", "c", "r", "reason")), "SCR 或取舍理由不完整")
    used, titles = set(), set()
    previous = 0
    for i, page in enumerate(pages, 1):
        n = page["source_page"]
        require(type(n) is int and previous < n <= count and page["slide"] == i,
                f"P{i} 原稿页码重复、倒序或越界")
        previous = n
        require(page["layout"] in LAYOUTS, f"P{i} 未知版式")
        for key in ("charts", "tables", "kpis", "annotations", "caveats", "evidence_ids", "required_components"):
            require(isinstance(page.get(key), list), f"P{i} {key} 必须为数组")
        require(isinstance(page.get("so_what"), str) and isinstance(page.get("subtitle"), str),
                f"P{i} 请用字符串填写 so_what 和 subtitle")
        title = page["title"].strip()
        if page["layout"] == "content":
            require(title and title not in titles and not re.fullmatch(
                r".{0,24}(需求分析|项目概览|工作汇报|方案对比|背景介绍)", title),
                f"P{i} 请写出可由证据支持的独立判断")
            require(all(page[k] for k in ("argument", "density", "so_what", "evidence_ids",
                                           "required_components", "notes")), f"P{i} 缺少论据或组件计划")
        titles.add(title)
        for key in page["evidence_ids"]:
            entry = plan["evidence"][key]
            require(all(entry[k] for k in ("source", "type", "limit", "keep"))
                    and isinstance(entry["keep"], list) and all(t.strip() for t in entry["keep"]),
                    f"{key} 缺少出处、类型、限制或上屏文字")
            used.add(key)
    require(used == set(plan["evidence"]), f"未分配的证据 {set(plan['evidence']) - used}")


def verify_text(texts, phrases, page):
    lines = [re.sub(r"\s+", "", t) for t in texts]
    for phrase in phrases:
        term = re.sub(r"\s+", "", phrase)
        if not term:
            continue
        pattern = (r"(?<![0-9.])" if term[0].isdigit() else "") + re.escape(term)
        if term[-1].isdigit():
            pattern += r"(?![0-9.])"
        require(any(re.search(pattern, line) for line in lines), f"P{page} 正文缺少 {phrase}")


def _font_px(value, context):
    match = re.fullmatch(r"([0-9]+(?:\.[0-9]+)?)(?:px)?", value.strip())
    require(match, f"{context} 字号格式无效 {value!r}")
    return float(match.group(1))


def inspect_svg_font_sizes(svg, page):
    """Require every authored text run in the SVG to meet the 10pt floor."""
    def visit(element, inherited):
        raw = element.get("font-size", inherited)
        name = element.tag.rsplit("}", 1)[-1]
        if name in {"text", "tspan"} and (element.text or "").strip():
            size = _font_px(raw, f"P{page} 文本《{(element.text or '').strip()[:24]}》")
            require(size + 0.01 >= MIN_FONT_PX,
                    f"P{page} 字号 {size:g}px 小于 10pt（{MIN_FONT_PX:.2f}px）：{(element.text or '').strip()[:24]}")
        for child in element:
            visit(child, raw)

    visit(svg, "16")


def inspect_zone_clearance(svg, page):
    """Keep the source zone visibly separated from the flow and text columns."""
    groups = {}
    for group in svg.findall("{*}g"):
        raw = group.get("data-pptx-bounds")
        gid = group.get("id")
        if not raw or not gid:
            continue
        parts = raw.split()
        require(len(parts) == 4, f"P{page} {gid} 的 data-pptx-bounds 需要四个数字")
        groups[gid] = tuple(float(part) for part in parts)
    source = groups.get("source")
    if source is None:
        return
    sx, sy, sw, _ = source
    sx2 = sx + sw
    above = []
    for gid, (x, y, width, height) in groups.items():
        if gid != "source" and x < sx2 and sx < x + width:
            above.append((gid, y + height))
    if not above:
        return
    bottom = max(bottom for _, bottom in above)
    require(sy - bottom >= 8,
            f"P{page} 来源区与上方内容区仅 {sy - bottom:.1f}px，至少留 8px；请移动流程/来源边界")


def inspect_pptx_font_sizes(slide, page):
    """Require every non-empty native text run in the delivered slide to be at least 10pt."""
    minimum = MIN_FONT_PT * 100
    for run in slide._element.xpath(".//a:r"):
        text = "".join(run.xpath("./a:t/text()"))
        if not text.strip():
            continue
        sizes = run.xpath("./a:rPr/@sz")
        require(sizes, f"P{page} 文本缺少字号设置：{text.strip()[:24]}")
        size = int(sizes[0])
        require(size >= minimum,
                f"P{page} 字号 {size / 100:g}pt 小于 10pt：{text.strip()[:24]}")


def inspect_svg(path, page, phrases):
    svg = ET.parse(path).getroot()
    require(svg.get("viewBox") == "0 0 1280 720" and
            svg.get("data-pptx-page-role") == page["layout"], f"{path.name} 画布或页面角色错误")
    groups = {g.get("id") for g in svg.findall("{*}g") if len(g)}
    absent = set(page["required_components"]) - groups
    require(not absent, f"{path.name} 缺少组件 {absent}")
    inspect_zone_clearance(svg, page["slide"])
    for el in svg.iter():
        for key in ("fill", "stroke"):
            value = el.get(key, "none")
            require(value == "none" or value in {"#" + c for c in COLORS}, f"非华为色 {value}")
    inspect_svg_font_sizes(svg, page["slide"])
    verify_text(["".join(t.itertext()) for t in svg.iterfind(".//{*}text")], phrases, page["slide"])


def bind_master(raw, output, pages):
    """Keep the exporter slide parts, charts, hyperlinks and media. Import only template masters."""
    deck, template = Presentation(raw), Presentation(TEMPLATE)
    require(len(deck.slides) == len(pages), "导出页数与大纲不符")
    layouts = {l.name: l for m in template.slide_masters for l in m.slide_layouts}
    deck.slide_width, deck.slide_height = template.slide_width, template.slide_height
    # Isolate brand resources from similarly named chart, image and notes resources.
    for part in template.part.package.iter_parts():
        if str(part.partname).startswith(("/ppt/media/", "/ppt/theme/")):
            part.partname = PackURI(str(part.partname).replace("/ppt/media/", "/ppt/media/hw_")
                                   .replace("/ppt/theme/", "/ppt/theme/hw_"))
    for slide, page in zip(deck.slides, pages):
        part = slide.part
        part.drop_rel(next(r.rId for r in part.rels.values() if r.reltype == RT.SLIDE_LAYOUT))
        part.relate_to(layouts[LAYOUTS[page["layout"]]].part, RT.SLIDE_LAYOUT)
        if page.get("notes"):
            slide.notes_slide.notes_text_frame.text = page["notes"]
        # LibreOffice reflows auto-fit text in nested groups despite wrap="none".
        for fit in slide._element.xpath('.//a:bodyPr[@wrap="none"]/a:spAutoFit'):
            fit.tag = qn("a:noAutofit")
        for font in slide._element.xpath(".//a:latin | .//a:ea"):
            font.set("typeface", "Arial" if font.tag == qn("a:latin") else "Microsoft YaHei")
    master_ids = deck._element.find(qn("p:sldMasterIdLst"))
    for item in list(master_ids):
        master_ids.remove(item)
        deck.part.drop_rel(item.get(qn("r:id")))
    for item in template._element.find(qn("p:sldMasterIdLst")):
        new = deepcopy(item)
        master = template.part.related_part(item.get(qn("r:id")))
        new.set(qn("r:id"), deck.part.relate_to(master, RT.SLIDE_MASTER))
        master_ids.append(new)
    theme = deck.part.part_related_by(RT.THEME)
    theme.blob = template.part.part_related_by(RT.THEME).blob
    deck.save(output)


def inspect_pptx(path, pages, checklist):
    deck = Presentation(path)
    require(len(deck.slides) == len(pages), "母版绑定后页数错误")
    for i, (slide, page, phrases) in enumerate(zip(deck.slides, pages, checklist), 1):
        require(slide.slide_layout.name == LAYOUTS[page["layout"]], f"P{i} 华为版式未绑定")
        colors = set(slide._element.xpath(".//a:srgbClr/@val"))
        require(colors <= COLORS, f"P{i} 成稿色板外颜色 {colors - COLORS}")
        inspect_pptx_font_sizes(slide, i)
        text = ["".join(p.xpath(".//a:t/text()")) for p in slide._element.xpath(".//a:p")]
        verify_text(text, phrases, i)


def build(project, phase):
    run(MASTER / "attribution_guard.py")
    for file in (MANUAL, TEMPLATE, CYBER / "build_content_lock.py"):
        require(file.is_file(), f"缺少 {file}")
    source = project / "outline.json"
    plan = json.loads(source.read_text(encoding="utf-8"))
    validate(plan)
    pages = plan["slides"]
    validation = project / "validation"
    validation.mkdir(exist_ok=True)
    digest = hashlib.sha256(source.read_bytes()).hexdigest()
    checklist = []
    for i, page in enumerate(pages, 1):
        lock_path = validation / f"content_{i:02}.json"
        if phase == "lock":
            run(CYBER / "build_content_lock.py", "--outline", source, "--slide", i, "--out", lock_path)
        lock = json.loads(lock_path.read_text(encoding="utf-8"))
        require(lock["locked"] and lock["slide"] == i and not lock["missing_fields"]
                and lock["source_outline_sha256"] == digest, f"P{i} 内容锁缺失或过期，请重新 lock")
        for field in ("title", "subtitle", "charts", "tables", "kpis", "annotations", "caveats",
                      "so_what", "evidence_ids", "required_components"):
            require(lock[field] == page[field], f"P{i} 内容锁与原稿字段 {field} 不符")
        checklist.append([lock["title"], lock["subtitle"], lock["so_what"], *lock["caveats"],
                          *lock["kpis"], *lock["annotations"],
                          *(v for k in page["evidence_ids"] for v in plan["evidence"][k]["keep"])])
    if phase == "lock":
        return
    files = sorted((project / "svg_output").glob("*.svg"))
    require(len(files) == len(pages), "SVG 页数与大纲不符")
    for i, (file, page, phrases) in enumerate(zip(files, pages, checklist), 1):
        require(file.name.startswith(f"{i:02}_"), f"检查 SVG 顺序 {file.name}")
        inspect_svg(file, page, phrases)
    run(MASTER / "svg_quality_checker.py", project, "--quick-generate", "--canonical-authoring",
        "--stage", "final", "--json")
    out = project / "exports"
    out.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory(dir=project) as tmp:
        raw, result = Path(tmp) / "native.pptx", Path(tmp) / "huawei.pptx"
        run(MASTER / "svg_to_pptx.py", project, "--quick-generate", "--no-animations", "--no-merge", "--no-notes",
            "--native-charts-and-tables", "--primary-language", "zh-CN", "-o", raw)
        bind_master(raw, result, pages)
        inspect_pptx(result, pages, checklist)
        report = validation / "delivery.json"
        run(MASTER / "pptx_delivery_check.py", result, report=report)
        result.replace(out / "huawei.pptx")
    audit = json.loads(report.read_text(encoding="utf-8"))
    audit["file"]["path"] = str(out / "huawei.pptx")
    report.write_text(json.dumps(audit, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(out / "huawei.pptx")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("phase", choices=["lock", "export"])
    parser.add_argument("project", type=Path)
    args = parser.parse_args()
    build(args.project.resolve(), args.phase)
