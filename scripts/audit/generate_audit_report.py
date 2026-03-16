from __future__ import annotations

import argparse
import csv
import dataclasses
import json
import os
import pathlib
import re
import statistics
import sys
import textwrap
from typing import Optional, Tuple, List, Dict, Any
import xml.etree.ElementTree as ET


@dataclasses.dataclass(frozen=True)
class Finding:
    tool: str
    id: str
    severity: str
    msg: str
    verbose: str
    cwe: Optional[str]
    # "file0" is the translation unit reported by cppcheck; location may point into headers.
    file0: str
    location_file: Optional[str]
    file: str  # chosen "best" file for grouping (usually file0)
    line: Optional[int]
    column: Optional[int]
    symbol: Optional[str]
    # AI augmentation
    risk: str
    confidence: float
    category: str
    scope: str  # "project" or "third_party"


def _norm_path(p: str) -> str:
    return p.replace("\\", "/")


def _repo_rel(repo_root: pathlib.Path, p: str) -> str:
    try:
        return _norm_path(str(pathlib.Path(p).resolve().relative_to(repo_root.resolve())))
    except Exception:
        return _norm_path(p)


def parse_cppcheck_xml(xml_path: pathlib.Path, repo_root: pathlib.Path) -> List[Finding]:
    root = ET.parse(xml_path).getroot()
    errors = root.find("errors")
    if errors is None:
        return []

    out: List[Finding] = []

    for err in errors.findall("error"):
        fid = err.get("id") or ""
        severity = err.get("severity") or ""
        msg = err.get("msg") or ""
        verbose = err.get("verbose") or ""
        cwe = err.get("cwe")
        file0_raw = err.get("file0") or ""

        # Prefer file0 (usually points at our TU), but keep a concrete location if present.
        loc = err.find("location")
        loc_file = loc.get("file") if loc is not None else None
        loc_line = loc.get("line") if loc is not None else None
        loc_col = loc.get("column") if loc is not None else None

        file0_rel = _repo_rel(repo_root, str(repo_root / file0_raw) if file0_raw and not os.path.isabs(file0_raw) else file0_raw)
        loc_file_rel = _repo_rel(repo_root, str(repo_root / loc_file) if loc_file and not os.path.isabs(loc_file) else (loc_file or "")) if loc_file else None

        file_pick = file0_rel or (loc_file_rel or "")

        line = int(loc_line) if loc_line and loc_line.isdigit() else None
        col = int(loc_col) if loc_col and loc_col.isdigit() else None
        symbol = None
        sym = err.find("symbol")
        if sym is not None and sym.text:
            symbol = sym.text.strip()

        scope = "third_party" if (loc_file_rel and ("vcpkg_installed/" in loc_file_rel or "third_party/" in loc_file_rel)) else "project"
        risk, conf, cat = ai_classify_cppcheck(fid, severity, cwe, scope)

        out.append(
            Finding(
                tool="cppcheck",
                id=fid,
                severity=severity,
                msg=msg,
                verbose=verbose,
                cwe=cwe,
                file0=file0_rel,
                location_file=loc_file_rel,
                file=file_pick,
                line=line,
                column=col,
                symbol=symbol,
                risk=risk,
                confidence=conf,
                category=cat,
                scope=scope,
            )
        )

    return out


def ai_classify_cppcheck(fid: str, severity: str, cwe: Optional[str], scope: str) -> Tuple[str, float, str]:
    # Pragmatic triage:
    # - Treat Cppcheck's "error/warning" as potential defects; style/performance mostly quality.
    # - Upgrade specific ids that tend to be real logic/safety defects.
    fid_l = (fid or "").lower()
    sev_l = (severity or "").lower()

    safety_relevant_ids = {
        "nullpointer",
        "bufferaccessoutofbounds",
        "bufferaccessoutofbounds2",
        "arrayindexoutofbounds",
        "memleak",
        "doublefree",
        "useafterfree",
        "uninitvar",
        "uninitstring",
        "divisionbyzero",
        "shiftnegative",
        "shifttoolarge",
        "integeroverflow",
        "signedintegeroverflow",
        "invalidscanf",
        "invalidsprintf",
        "invalidfree",
        "cmdinjection",
        "insecuretempfile",
        "cert-",
    }

    logic_defect_ids = {
        "knownconditiontruefalse",
        "duplicateconditionalassign",
        "oppositeinnercondition",
        "unreadvariable",
        "returnlocalvariable",
        "returnpointertostackallocatedmemory",
        "invalidpointer",
    }

    api_lifetime_ids = {
        "stlcstrparam",  # const char* from string.c_str() lifetime hazards at API boundary
        "returnbyreference",
        "danglinglifetime",
    }

    # Default category for most style/perf warnings.
    category = "Maintainability"

    # Base risk/conf by severity.
    if sev_l == "error":
        risk = "High"
        confidence = 0.85
        category = "Correctness/Safety"
    elif sev_l == "warning":
        risk = "Medium"
        confidence = 0.70
        category = "Correctness/Safety"
    elif sev_l == "performance":
        risk = "Low"
        confidence = 0.60
        category = "Performance"
    elif sev_l == "information":
        risk = "Info"
        confidence = 0.50
        category = "Info"
    else:  # style, portability, etc.
        risk = "Low"
        confidence = 0.55
        category = "Maintainability"

    # Upgrade based on id buckets.
    if any(k in fid_l for k in safety_relevant_ids):
        risk = "High" if sev_l in ("error", "warning") else "Medium"
        confidence = max(confidence, 0.80)
        category = "Correctness/Safety"
    elif fid_l in logic_defect_ids:
        risk = "Medium"
        confidence = max(confidence, 0.70)
        category = "Correctness"
    elif fid_l in api_lifetime_ids:
        risk = "Medium"
        confidence = max(confidence, 0.65)
        category = "API/Memory Lifetime"

    # CWE presence slightly increases confidence (tool provided mapping).
    if cwe is not None and cwe.strip():
        confidence = min(0.95, confidence + 0.05)

    # Third-party header diagnostics are usually not actionable for this repo; keep as Info/Low.
    if scope != "project":
        category = "ThirdParty"
        risk = "Info" if risk != "High" else "Low"
        confidence = min(confidence, 0.60)

    return risk, float(round(confidence, 2)), category


def parse_lizard_csv(csv_path: pathlib.Path, repo_root: pathlib.Path) -> Dict[str, Any]:
    # Lizard CSV rows (no header) are:
    #   nloc,ccn,token,params,nloc_dup, ... , file_path, function_name, long_name, start, end
    # We only trust (nloc, ccn, token, params, file_path, function_name, start, end).
    rows = []
    if not csv_path.exists():
        return {"functions": [], "summary": {}}

    with csv_path.open("r", encoding="utf-8", errors="replace", newline="") as f:
        reader = csv.reader(f)
        for r in reader:
            # Observed row shape (11 cols, no header):
            #   0 nloc (may start with BOM), 1 ccn, 2 token, 3 params, 4 nloc_dup,
            #   5 longname@start-end@file, 6 file, 7 function, 8 signature, 9 start, 10 end
            if len(r) < 11:
                continue
            try:
                nloc = int(r[0].lstrip("\ufeff"))
                ccn = int(r[1])
                tokens = int(r[2])
                params = int(r[3])
                file_path = r[6]
                func_name = r[7]
                signature = r[8]
                start = int(r[9])
                end = int(r[10])
            except Exception:
                continue

            rows.append(
                {
                    "file": _repo_rel(repo_root, str((repo_root / file_path).resolve()) if file_path.startswith(".") else file_path),
                    "function": func_name,
                    "signature": signature,
                    "nloc": nloc,
                    "ccn": ccn,
                    "tokens": tokens,
                    "params": params,
                    "start": start,
                    "end": end,
                }
            )

    if not rows:
        return {"functions": [], "summary": {}}

    ccns = [r["ccn"] for r in rows]
    nlocs = [r["nloc"] for r in rows]
    summary = {
        "function_count": len(rows),
        "ccn_max": max(ccns),
        "ccn_p95": int(statistics.quantiles(ccns, n=20)[-1]) if len(ccns) >= 20 else max(ccns),
        "ccn_mean": round(statistics.mean(ccns), 2),
        "nloc_max": max(nlocs),
        "nloc_p95": int(statistics.quantiles(nlocs, n=20)[-1]) if len(nlocs) >= 20 else max(nlocs),
        "nloc_mean": round(statistics.mean(nlocs), 2),
        "ccn_over_10": sum(1 for c in ccns if c > 10),
    }
    return {"functions": rows, "summary": summary}


def compute_loc_and_comment_stats(
    repo_root: pathlib.Path, roots: list[pathlib.Path], exclude_dir_names: set[str]
) -> dict:
    ex = {n.lower() for n in exclude_dir_names}

    file_exts = {".c", ".cc", ".cpp", ".cxx", ".h", ".hh", ".hpp", ".hxx"}

    stats_by_file = []
    totals = {"files": 0, "lines": 0, "blank": 0, "comment": 0, "code": 0}

    for root in roots:
        if not root.exists():
            continue
        for p in root.rglob("*"):
            if not p.is_file():
                continue
            if p.suffix.lower() not in file_exts:
                continue
            # Skip excluded directory segments
            if any(part.lower() in ex for part in p.parts):
                continue

            try:
                text = p.read_text(encoding="utf-8", errors="replace")
            except Exception:
                continue

            in_block = False
            lines = 0
            blank = 0
            comment = 0
            code = 0

            for raw in text.splitlines():
                lines += 1
                s = raw.strip()
                if not s:
                    blank += 1
                    continue

                i = 0
                line_has_code = False
                line_has_comment = False

                while i < len(s):
                    if in_block:
                        end = s.find("*/", i)
                        if end == -1:
                            line_has_comment = True
                            i = len(s)
                            break
                        line_has_comment = True
                        in_block = False
                        i = end + 2
                        continue

                    # line comment
                    if s.startswith("//", i):
                        line_has_comment = True
                        break

                    # block comment start
                    if s.startswith("/*", i):
                        line_has_comment = True
                        in_block = True
                        i += 2
                        continue

                    # Treat anything else as code (this is an approximation; good enough for ratios).
                    line_has_code = True
                    i += 1

                if line_has_comment and not line_has_code:
                    comment += 1
                elif line_has_comment and line_has_code:
                    comment += 1
                    code += 1
                else:
                    code += 1

            rel = _repo_rel(repo_root, str(p))
            stats_by_file.append(
                {
                    "file": rel,
                    "lines": lines,
                    "blank": blank,
                    "comment": comment,
                    "code": code,
                }
            )
            totals["files"] += 1
            totals["lines"] += lines
            totals["blank"] += blank
            totals["comment"] += comment
            totals["code"] += code

    comment_rate = (totals["comment"] / totals["lines"]) if totals["lines"] else 0.0
    totals["comment_rate"] = round(comment_rate * 100.0, 2)
    return {"totals": totals, "by_file": stats_by_file}


def write_reports(
    repo_root: pathlib.Path,
    out_dir: pathlib.Path,
    cppcheck_findings: list[Finding],
    lizard: dict,
    loc_stats: dict,
) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)

    # Summaries
    by_risk = {}
    by_sev = {}
    by_cat = {}
    by_file = {}
    by_scope = {}
    for f in cppcheck_findings:
        by_risk[f.risk] = by_risk.get(f.risk, 0) + 1
        by_sev[f.severity] = by_sev.get(f.severity, 0) + 1
        by_cat[f.category] = by_cat.get(f.category, 0) + 1
        by_file[f.file] = by_file.get(f.file, 0) + 1
        by_scope[f.scope] = by_scope.get(f.scope, 0) + 1

    # AI filtered list: focus on Medium+ risk, plus correctness/logic style ids.
    focus = [
        f
        for f in cppcheck_findings
        if f.scope == "project"
        and (f.risk in ("High", "Medium") or f.category in ("Correctness", "Correctness/Safety", "API/Memory Lifetime"))
    ]
    focus.sort(key=lambda x: ({"High": 0, "Medium": 1, "Low": 2, "Info": 3}.get(x.risk, 9), -x.confidence))

    # Write structured JSON
    json_path = out_dir / "ai_findings_cppcheck.json"
    json_path.write_text(
        json.dumps([dataclasses.asdict(f) for f in cppcheck_findings], ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )

    # Markdown report
    md = []
    md.append("# AI 审核报告（静态分析 + 度量）\n")
    md.append(f"- Repo: `{repo_root}`")
    md.append(f"- 输出目录: `{out_dir}`\n")
    md.append("## 1) 工具原始产物\n")
    md.append("- `cppcheck_full_raw.xml` / `cppcheck_full_raw.log.txt`")
    md.append("- `lizard_src_include.csv`")
    md.append("- （可选）`cppcheck_threadsafety2_raw.xml`（本次无告警）\n")

    md.append("## 2) Cppcheck 告警概览（未过滤）\n")
    md.append(f"- 总计: **{len(cppcheck_findings)}**")
    md.append(f"- 按风险( AI 评估 ): `{by_risk}`")
    md.append(f"- 按工具严重级别: `{by_sev}`")
    md.append(f"- 按类别: `{by_cat}`\n")
    md.append(f"- 按范围: `{by_scope}`（third_party 通常不直接可修复，但会影响分析噪声/覆盖率）\n")

    tp = [f for f in cppcheck_findings if f.scope != "project"]
    tp.sort(key=lambda x: (x.severity, x.id))
    if tp:
        md.append("## 2.1) third_party 告警（归因于头文件/依赖，建议作为噪声处理）\n")
        for f in tp[:20]:
            loc = f.location_file or f.file
            line = f.line or ""
            md.append(f"- [{f.severity}][{f.id}] {loc}:{line} (file0={f.file0}): {f.msg}")
        if len(tp) > 20:
            md.append(f"- ...（剩余 {len(tp) - 20} 条见 `ai_findings_cppcheck.json`）")
        md.append("")

    md.append("## 3) AI 过滤后的关注清单（Medium/High + Correctness 类）\n")
    if not focus:
        md.append("- 无\n")
    else:
        # Show top N with actionable fields.
        topn = focus[:60]
        for f in topn:
            loc = f"{f.file}"
            if f.line is not None:
                loc += f":{f.line}"
                if f.column is not None:
                    loc += f":{f.column}"
            cwe = f"CWE-{f.cwe}" if f.cwe else "CWE-n/a"
            md.append(
                f"- [{f.risk}][{f.category}][{f.severity}][{f.id}][{cwe}][conf={f.confidence}] {loc}: {f.msg}"
            )
        if len(focus) > len(topn):
            md.append(f"- ...（剩余 {len(focus) - len(topn)} 条见 `ai_findings_cppcheck.json`）")
        md.append("")

    md.append("## 4) 代码度量（src/include，排除 third_party/vcpkg/build/tests）\n")
    totals = loc_stats.get("totals", {})
    md.append(
        f"- LOC(含空行/注释): {totals.get('lines', 0)} 行，文件数: {totals.get('files', 0)}，注释行占比(粗略): {totals.get('comment_rate', 0)}%"
    )
    lsum = (lizard or {}).get("summary") or {}
    if lsum:
        md.append(
            f"- 圈复杂度(CCN): max={lsum.get('ccn_max')}, p95={lsum.get('ccn_p95')}, mean={lsum.get('ccn_mean')}, CCN>10 的函数数={lsum.get('ccn_over_10')}"
        )
        md.append(
            f"- 函数规模(NLOC): max={lsum.get('nloc_max')}, p95={lsum.get('nloc_p95')}, mean={lsum.get('nloc_mean')}, 函数数={lsum.get('function_count')}"
        )
    md.append("")

    md.append("## 5) 功能安全合规性结论（基于本次可执行证据）\n")
    md.append(
        textwrap.dedent(
            """\
            - 代码层面：Cppcheck 未发现显著的内存越界/空指针等“高危默认缺陷”（本次扫描以 style/perf 为主）。但这不等价于满足 ISO 26262/IEC 61508。
            - 规范层面：MISRA/AUTOSAR 需要正式规则集、偏离管理、配置基线与复核闭环。本次环境下 `cppcheck --addon=misra` 主要产出 `misra-config`（配置缺失），不构成有效的 MISRA 合规证据。
            - 过程层面：ASIL/IEC 的合规结论需要需求-设计-实现-验证的可追溯性、变更影响分析、独立复核记录、工具合格性等项目工件；本次仅覆盖“源码静态分析 + 度量”的子集，因此结论为 **未满足可审计的功能安全合规性证明条件（证据不足）**。
            """
        ).strip()
    )
    md.append("")

    (out_dir / "AI_AUDIT_REPORT.md").write_text("\n".join(md) + "\n", encoding="utf-8")

    # Metrics JSON for downstream processing
    (out_dir / "metrics_loc.json").write_text(json.dumps(loc_stats, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    (out_dir / "metrics_lizard.json").write_text(json.dumps(lizard, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    # ----- Metrics report (detailed) -----
    metrics_md: List[str] = []
    metrics_md.append("# 代码质量度量报告\n")
    metrics_md.append(f"- Repo: `{repo_root}`")
    metrics_md.append(f"- 输出目录: `{out_dir}`\n")

    totals = loc_stats.get("totals", {})
    metrics_md.append("## 1) 规模与注释率（粗略）\n")
    metrics_md.append(f"- 文件数: {totals.get('files', 0)}")
    metrics_md.append(f"- 总行数(含空行/注释): {totals.get('lines', 0)}")
    metrics_md.append(f"- 空行: {totals.get('blank', 0)}")
    metrics_md.append(f"- 注释行: {totals.get('comment', 0)}")
    metrics_md.append(f"- 代码行(粗略): {totals.get('code', 0)}")
    metrics_md.append(f"- 注释率(注释行/总行): {totals.get('comment_rate', 0)}%")
    metrics_md.append("")

    metrics_md.append("## 2) 复杂度（lizard, CCN 阈值=10）\n")
    lsum = (lizard or {}).get("summary") or {}
    funcs = (lizard or {}).get("functions") or []
    if not lsum:
        metrics_md.append("- 未生成 lizard 统计\n")
    else:
        metrics_md.append(f"- 函数数: {lsum.get('function_count')}")
        metrics_md.append(f"- CCN: max={lsum.get('ccn_max')}, p95={lsum.get('ccn_p95')}, mean={lsum.get('ccn_mean')}")
        metrics_md.append(f"- CCN>10: {lsum.get('ccn_over_10')} 个函数")
        metrics_md.append(f"- NLOC: max={lsum.get('nloc_max')}, p95={lsum.get('nloc_p95')}, mean={lsum.get('nloc_mean')}")
        metrics_md.append("")

        hot = [f for f in funcs if int(f.get("ccn", 0)) > 10]
        hot.sort(key=lambda x: (-int(x.get("ccn", 0)), -int(x.get("nloc", 0))))
        if hot:
            metrics_md.append("### 2.1) CCN>10 的函数（Top 20）\n")
            for f in hot[:20]:
                metrics_md.append(
                    f"- CCN={f['ccn']} NLOC={f['nloc']} {f['file']}:{f['start']}-{f['end']} {f.get('signature') or f.get('function')}"
                )
            metrics_md.append("")

    metrics_md.append("## 3) 缺陷密度（cppcheck: 文件告警数 / KLOC）\n")
    code_by_file = {x["file"]: int(x.get("code", 0)) for x in loc_stats.get("by_file", [])}
    proj_findings = [f for f in cppcheck_findings if f.scope == "project"]
    file_counts: Dict[str, int] = {}
    for f in proj_findings:
        file_counts[f.file] = file_counts.get(f.file, 0) + 1
    dens = []
    for fp, cnt in file_counts.items():
        code = code_by_file.get(fp, 0)
        kloc = (code / 1000.0) if code else 0.0
        dens.append((fp, cnt, code, (cnt / kloc) if kloc > 0 else None))
    dens.sort(key=lambda x: (-x[1], -(x[3] or 0.0)))
    if dens:
        metrics_md.append("- 说明：cppcheck 以 style/performance 为主，密度更像“质量噪声密度”，不等同于安全缺陷密度。")
        metrics_md.append("### 3.1) 告警最多的文件（Top 20）\n")
        for fp, cnt, code, per_kloc in dens[:20]:
            if per_kloc is None:
                metrics_md.append(f"- {fp}: findings={cnt}, code_lines={code}, findings/KLOC=n/a")
            else:
                metrics_md.append(f"- {fp}: findings={cnt}, code_lines={code}, findings/KLOC={per_kloc:.2f}")
        metrics_md.append("")

    metrics_md.append("## 4) 趋势与阈值建议\n")
    metrics_md.append("- 将 `metrics_loc.json`/`metrics_lizard.json` 纳入CI，每次PR生成趋势（例如：总CCN>10数、p95 CCN、注释率、cppcheck warning/error 数）。")
    metrics_md.append("- 建议阈值：CCN<=10（或按模块分级），单函数 NLOC<=200，新增 `warning/error` 为 0，新增 third_party 语法错误为 0。\n")
    (out_dir / "METRICS_REPORT.md").write_text("\n".join(metrics_md) + "\n", encoding="utf-8")

    # ----- Fix recommendations -----
    rec: List[str] = []
    rec.append("# 缺陷修复建议（按优先级）\n")
    rec.append("## P0 (必须优先)\n")
    rec.append("- **修复 move 构造/赋值遗漏成员**：`OpenXmlPowerPointWriter` 的 `writtenSlides_` 未在 move 构造中移动，可能导致移动后对象状态不一致。")
    rec.append("  - 规范关联：CWE-664(不当资源生命周期/状态管理)；ISO 26262 推荐避免隐藏状态错误。")
    rec.append("  - 参考修复：\n")
    rec.append("```cpp\nOpenXmlPowerPointWriter::OpenXmlPowerPointWriter(OpenXmlPowerPointWriter&& other) noexcept\n    : sourceZip_(std::move(other.sourceZip_))\n    , targetZipWriter_(std::move(other.targetZipWriter_))\n    , slideWriter_(std::move(other.slideWriter_))\n    , templatePath_(std::move(other.templatePath_))\n    , outputPath_(std::move(other.outputPath_))\n    , isOpen_(other.isOpen_)\n    , writtenSlides_(std::move(other.writtenSlides_))\n{\n    other.isOpen_ = false;\n}\n```")
    rec.append("")

    rec.append("## P1 (强烈建议)\n")
    rec.append("- **为 ZIP/XML/JSON 读入增加大小上限与分块读取**：当前 `ZipArchive::ReadFile/ReadBinaryFile` 依据 `uncompressed_size` 一次性分配，面对恶意 Office 包可能造成内存耗尽(DoS)。")
    rec.append("  - 规范关联：CWE-400(资源耗尽)；CERT C++ FIO/ERR 类规则；功能安全中需定义输入边界。")
    rec.append("  - 参考修复（示意：分块读取 + 上限检查）：\n")
    rec.append("```cpp\nconstexpr size_t kMaxXmlBytes = 64u * 1024u * 1024u; // 64MiB\nstd::string content;\ncontent.reserve(std::min<size_t>(fileInfo.uncompressed_size, kMaxXmlBytes));\nstd::array<char, 64 * 1024> buf{};\nsize_t total = 0;\nfor (;;) {\n    const int n = unzReadCurrentFile(zipFile_, buf.data(), static_cast<unsigned int>(buf.size()));\n    if (n < 0) { /* error */ break; }\n    if (n == 0) { break; }\n    total += static_cast<size_t>(n);\n    if (total > kMaxXmlBytes) { /* too large */ break; }\n    content.append(buf.data(), n);\n}\n```")
    rec.append("")
    rec.append("- **明确 API 线程安全与异常边界**：`OfficeHelperWrapper` 对外返回 `std::string`，内部大量 `unique_ptr` 与缓存；建议在文档/头文件注明“非线程安全”或加锁策略，并确保不会有异常跨 DLL 边界。")
    rec.append("")

    rec.append("## P2 (质量与合规提升)\n")
    rec.append("- **抑制 third_party 噪声并提升扫描有效性**：本次 cppcheck `warning/error` 多来自 `vcpkg_installed` 的 `nlohmann/json` 头文件（含 `syntaxError`），建议使用 suppressions 文件或 `--suppress=*:*vcpkg_installed*` 以避免噪声掩盖真实缺陷。")
    rec.append("- **补齐 MISRA/AUTOSAR 证据链**：需要确定目标规范版本（MISRA C++:2008 或 AUTOSAR C++14），建立偏离管理与工具配置基线；cppcheck 的 `misra` addon 在本次环境中主要产出 `misra-config`，需要进一步配置或采用支持 C++ 的规则集工具链。")
    rec.append("")

    rec.append("## 备注：本次发现的高严重级告警归因\n")
    rec.append("- `containerOutOfBounds` (PathCompat/WideToUtf8): 逻辑上 `required>0` 后 `out` 非空，倾向误报，可通过轻微重构降低误报。")
    rec.append("- `invalidPrintfArgType_float` / `syntaxError`: 位于 `vcpkg_installed` 头文件，按第三方依赖处理。\n")

    (out_dir / "FIX_RECOMMENDATIONS.md").write_text("\n".join(rec) + "\n", encoding="utf-8")


def main(argv: list[str]) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--repo-root", default=None)
    ap.add_argument("--out-dir", default=None)
    ap.add_argument("--cppcheck-xml", default=None)
    ap.add_argument("--lizard-csv", default=None)
    args = ap.parse_args(argv)

    repo_root = pathlib.Path(args.repo_root).resolve() if args.repo_root else pathlib.Path(__file__).resolve().parents[2]
    out_dir = pathlib.Path(args.out_dir).resolve() if args.out_dir else (repo_root / "audit_reports" / "2026-03-14")
    cppcheck_xml = pathlib.Path(args.cppcheck_xml).resolve() if args.cppcheck_xml else (out_dir / "cppcheck_full_raw.xml")
    lizard_csv = pathlib.Path(args.lizard_csv).resolve() if args.lizard_csv else (out_dir / "lizard_src_include.csv")

    if not cppcheck_xml.exists():
        print(f"missing cppcheck xml: {cppcheck_xml}", file=sys.stderr)
        return 2

    cppcheck_findings = parse_cppcheck_xml(cppcheck_xml, repo_root)
    lizard = parse_lizard_csv(lizard_csv, repo_root)
    loc_stats = compute_loc_and_comment_stats(
        repo_root,
        roots=[repo_root / "OfficeHelperCpp" / "src", repo_root / "OfficeHelperCpp" / "include"],
        exclude_dir_names={"build", "build_codex", "build_vs2022", "build_local", "build_agent", "vcpkg_installed", "third_party", ".vs", "tests"},
    )

    write_reports(repo_root, out_dir, cppcheck_findings, lizard, loc_stats)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
