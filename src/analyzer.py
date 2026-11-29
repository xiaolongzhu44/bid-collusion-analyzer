"""Comprehensive, explainable bid collusion (围串标) detection engine."""

from __future__ import annotations

import math
from collections import defaultdict
from datetime import datetime, timezone
from itertools import combinations
import re
from typing import Any, Optional

import numpy as np

from src.models import (
    AnalysisConfig,
    AnalysisReport,
    FileMetadata,
    PairRiskSummary,
    QuoteItem,
    RiskFinding,
    SupplierQuote,
)

# Generic metadata values commonly produced by OS/Office defaults or libraries
_GENERIC_META_VALUES = frozenset(
    {
        "",
        "admin",
        "administrator",
        "user",
        "owner",
        "pc",
        "system",
        "default",
        "unknown",
        "none",
        "null",
        "n/a",
        "lenovo",
        "hp",
        "dell",
        "asus",
        "acer",
        "huawei",
        "apple",
        "microsoft",
        "microsoft office",
        "wps",
        "wps office",
        "kingsoft",
        "excel",
        "openpyxl",
        "pandas",
        "python",
        "win10",
        "win11",
        "windows",
        "管理员",
        "用户",
        "默认",
        "无",
    }
)

# Common boilerplate remarks that do not indicate shared authoring on their own
_BOILERPLATE_REMARKS = frozenset(
    {
        "",
        "-",
        "--",
        "/",
        "\\",
        "无",
        "暂无",
        "含税",
        "不含税",
        "含运费",
        "含税含运费",
        "现货",
        "定制",
        "国产",
        "进口",
        "原装",
        "合格",
        "符合要求",
        "响应",
        "满足",
        "备注",
    }
)

_WHITESPACE_RE = re.compile(r"\s+")
_ITEM_GROUP_PREFIX_RE = re.compile(r"^([A-Za-z]+|\d+)[.\-_]")


def _norm_text(value: Optional[str]) -> str:
    """Normalize text for reliable comparison."""
    if not value:
        return ""
    return _WHITESPACE_RE.sub(" ", str(value).strip()).lower()


def _is_meaningful_meta(value: Optional[str]) -> bool:
    """Return True if metadata string is non-empty and not a generic default."""
    norm = _norm_text(value)
    return bool(norm) and norm not in _GENERIC_META_VALUES


def _to_naive_utc(dt: Optional[datetime]) -> Optional[datetime]:
    """Convert timezone-aware or naive datetime to naive UTC for safe subtraction."""
    if dt is None:
        return None
    if dt.tzinfo is not None:
        return dt.astimezone(timezone.utc).replace(tzinfo=None)
    return dt


def _risk_level_from_score(score: float) -> str:
    """Map numeric 0-100 risk score to Chinese risk level."""
    if score >= 60.0:
        return "高风险"
    if score >= 30.0:
        return "中风险"
    return "低风险"


def _effective_unit_price(item: QuoteItem) -> Optional[float]:
    """Return usable positive/zero unit price, or derive from total/qty if missing."""
    if item.unit_price is not None and math.isfinite(item.unit_price):
        return float(item.unit_price)
    if (
        item.total_price is not None
        and math.isfinite(item.total_price)
        and item.quantity is not None
        and math.isfinite(item.quantity)
        and item.quantity > 1e-9
    ):
        return float(item.total_price) / float(item.quantity)
    return None


def _effective_total_price(item: QuoteItem) -> Optional[float]:
    """Return usable total price, or derive from qty * unit_price if missing."""
    if item.total_price is not None and math.isfinite(item.total_price):
        return float(item.total_price)
    if (
        item.unit_price is not None
        and math.isfinite(item.unit_price)
        and item.quantity is not None
        and math.isfinite(item.quantity)
    ):
        return float(item.unit_price) * float(item.quantity)
    return None


def _is_non_round_price(price: float) -> bool:
    """Check whether a price has non-round decimals or irregular digits."""
    if not math.isfinite(price) or price <= 0:
        return False
    # Has fractional part beyond integer
    if abs(price - round(price)) > 1e-4:
        return True
    # Large integer not ending in 0 or 5
    int_val = int(round(price))
    return int_val >= 100 and (int_val % 5 != 0)


def _item_display_label(item: QuoteItem) -> str:
    """Format a concise human-readable label for a QuoteItem."""
    name = (item.item_name or "").strip()
    spec = (item.spec or "").strip()
    code = (item.item_code or "").strip()
    if name and spec:
        return f"{name}({spec})"
    if name:
        return name
    if code:
        return f"编码:{code}"
    return f"第{item.row_index}行"


def _build_supplier_labels(quotes: list[SupplierQuote]) -> list[str]:
    """Ensure unique supplier labels across all quotes."""
    raw_names = [(q.supplier_name or q.supplier_id or f"供应商{idx + 1}").strip() for idx, q in enumerate(quotes)]
    counts: dict[str, int] = defaultdict(int)
    for name in raw_names:
        counts[name] += 1

    labels: list[str] = []
    seen: dict[str, int] = defaultdict(int)
    for idx, name in enumerate(raw_names):
        if counts[name] > 1:
            seen[name] += 1
            sid = (quotes[idx].supplier_id or str(seen[name])).strip()
            candidate = f"{name}({sid})"
            if candidate in labels:
                candidate = f"{name}#{idx + 1}"
            labels.append(candidate)
        else:
            labels.append(name)
    return labels


def _align_supplier_items(
    quotes: list[SupplierQuote],
    supplier_labels: list[str],
) -> tuple[list[str], dict[str, dict[str, QuoteItem]], dict[str, str]]:
    """
    Align quote items across suppliers cleanly, handling duplicate item names.

    Returns:
        ordered_keys: List of aligned item keys in appearance order.
        item_map: supplier_label -> {item_key: QuoteItem}
        key_labels: item_key -> display label
    """
    ordered_keys: list[str] = []
    seen_keys: set[str] = set()
    item_map: dict[str, dict[str, QuoteItem]] = {}
    key_labels: dict[str, str] = {}

    for label, quote in zip(supplier_labels, quotes):
        per_supplier: dict[str, QuoteItem] = {}
        # Count base key occurrences within this supplier to disambiguate duplicates
        base_counts: dict[tuple[str, str], int] = defaultdict(int)
        raw_bases: list[tuple[tuple[str, str], QuoteItem]] = []

        for item in quote.items:
            n_name = _norm_text(item.item_name)
            n_spec = _norm_text(item.spec)
            n_code = _norm_text(item.item_code)
            if n_name:
                base = (n_name, n_spec)
            elif n_code:
                base = (f"__code__:{n_code}", n_spec)
            else:
                base = (f"__row__:{item.row_index}", "")
            base_counts[base] += 1
            raw_bases.append((base, item))

        occ_tracker: dict[tuple[str, str], int] = defaultdict(int)
        code_occ_tracker: dict[tuple[str, str, str], int] = defaultdict(int)

        for base, item in raw_bases:
            n_code = _norm_text(item.item_code)
            if base_counts[base] > 1 and n_code:
                c_key = (base[0], base[1], n_code)
                c_occ = code_occ_tracker[c_key]
                code_occ_tracker[c_key] += 1
                key = f"{base[0]}|{base[1]}|code:{n_code}#{c_occ}"
            else:
                occ = occ_tracker[base]
                occ_tracker[base] += 1
                key = f"{base[0]}|{base[1]}#{occ}"

            per_supplier[key] = item
            if key not in seen_keys:
                seen_keys.add(key)
                ordered_keys.append(key)
                key_labels[key] = _item_display_label(item)

        item_map[label] = per_supplier

    return ordered_keys, item_map, key_labels


def _check_calc_mismatch(item: QuoteItem) -> tuple[bool, float, float]:
    """
    Check whether qty * unit_price != total_price.

    Returns (is_mismatch, expected_total, actual_total).
    """
    if (
        item.quantity is None
        or item.unit_price is None
        or item.total_price is None
        or not (math.isfinite(item.quantity) and math.isfinite(item.unit_price) and math.isfinite(item.total_price))
    ):
        return False, 0.0, 0.0
    expected = float(item.quantity) * float(item.unit_price)
    actual = float(item.total_price)
    tol = max(0.05, 0.005 * abs(expected))
    is_bad = item.calc_mismatch or abs(expected - actual) > tol
    return is_bad, expected, actual


class _FindingBuilder:
    """Helper to generate sequential finding IDs and collect RiskFinding items."""

    def __init__(self) -> None:
        self._seq = 0
        self.findings: list[RiskFinding] = []

    def add(
        self,
        category: str,
        severity: str,
        score_impact: float,
        title: str,
        description: str,
        involved_suppliers: list[str],
        evidence: list[dict[str, Any]],
        recommendation: str,
    ) -> None:
        self._seq += 1
        sev = severity if severity in ("HIGH", "MEDIUM", "LOW") else "MEDIUM"
        self.findings.append(
            RiskFinding(
                finding_id=f"F-{self._seq:03d}",
                category=category,
                severity=sev,  # type: ignore[arg-type]
                score_impact=round(float(score_impact), 1),
                title=title,
                description=description,
                involved_suppliers=list(dict.fromkeys(involved_suppliers)),
                evidence=evidence,
                recommendation=recommendation,
            )
        )


def _analyze_metadata_forensics(
    quotes: list[SupplierQuote],
    labels: list[str],
    config: AnalysisConfig,
    fb: _FindingBuilder,
) -> None:
    """Dimension 1: Metadata & file forensics across supplier files."""
    cat = "文件与元数据取证"
    meta_by_label: dict[str, FileMetadata] = {
        lbl: q.metadata for lbl, q in zip(labels, quotes)
    }

    # 1.1 Identical SHA256 (exact file byte duplicate)
    sha_groups: dict[str, list[str]] = defaultdict(list)
    for lbl, meta in meta_by_label.items():
        if meta.sha256 and meta.sha256.strip():
            sha_groups[meta.sha256.strip().lower()].append(lbl)

    for sha, group in sha_groups.items():
        if len(group) >= 2:
            fb.add(
                category=cat,
                severity="HIGH",
                score_impact=45.0,
                title=f"不同供应商报价文件SHA256完全一致 ({len(group)}家)",
                description=(
                    f"供应商 {', '.join(group)} 提交的报价文件SHA256哈希完全相同（{sha[:16]}...），"
                    "说明文件内容与元数据字节完全一致，存在直接复制或同一主体代编文件的极高风险。"
                ),
                involved_suppliers=group,
                evidence=[
                    {"supplier": s, "file_name": meta_by_label[s].file_name, "sha256": sha}
                    for s in group
                ],
                recommendation="立即核查相关供应商的原始电子报价文件来源，确认是否存在同一单位或人员批量制作并分发标书的行为。",
            )

    # 1.2 Identical author / last_modified_by / company
    total_suppliers = len(labels)

    def _check_identity_field(field_attr: str, field_cn: str, base_impact: float, always_high_subset: bool) -> None:
        groups: dict[str, list[str]] = defaultdict(list)
        raw_display: dict[str, str] = {}
        for lbl, meta in meta_by_label.items():
            val = getattr(meta, field_attr, "")
            if _is_meaningful_meta(val):
                norm = _norm_text(val)
                groups[norm].append(lbl)
                raw_display.setdefault(norm, str(val).strip())

        for norm_val, group in groups.items():
            if len(group) < 2:
                continue
            disp = raw_display[norm_val]
            # If ALL >=4 suppliers share the same 'author', it may stem from a buyer-issued template
            if field_attr == "author" and total_suppliers >= 4 and len(group) == total_suppliers:
                fb.add(
                    category=cat,
                    severity="LOW",
                    score_impact=8.0,
                    title=f"全部供应商文件创建者({field_cn})一致: {disp}",
                    description=(
                        f"全部 {total_suppliers} 家供应商文件的“{field_cn}”均为“{disp}”。"
                        "若招标方曾下发统一Excel模板，此项可能为模板遗留；否则需警惕统一编制。"
                    ),
                    involved_suppliers=group,
                    evidence=[
                        {
                            "supplier": s,
                            "field": field_attr,
                            "value": getattr(meta_by_label[s], field_attr, ""),
                            "file_name": meta_by_label[s].file_name,
                        }
                        for s in group
                    ],
                    recommendation="核对招标方是否发放了同一原始Excel模板；若非统一模板，需进一步排查制作人关系。",
                )
            else:
                sev = "HIGH" if (always_high_subset or len(group) >= 2) else "MEDIUM"
                impact = base_impact if len(group) == 2 else min(40.0, base_impact + 6.0)
                fb.add(
                    category=cat,
                    severity=sev,
                    score_impact=impact,
                    title=f"多家供应商文件{field_cn}相同: {disp} ({len(group)}家)",
                    description=(
                        f"供应商 {', '.join(group)} 的报价文件属性中“{field_cn}”均为“{disp}”，"
                        "不同独立投标单位使用相同文档作者/修改者/公司属性，属于典型的关联编制或代编特征。"
                    ),
                    involved_suppliers=group,
                    evidence=[
                        {
                            "supplier": s,
                            "field": field_attr,
                            "value": getattr(meta_by_label[s], field_attr, ""),
                            "file_name": meta_by_label[s].file_name,
                        }
                        for s in group
                    ],
                    recommendation=f"要求 {', '.join(group)} 解释文件“{field_cn}”属性一致的原因，核查是否存在共用人员或电脑编制标书。",
                )

    _check_identity_field("author", "作者(Author)", 26.0, True)
    _check_identity_field("last_modified_by", "最后修改人(LastModifiedBy)", 28.0, True)
    _check_identity_field("company", "所属单位(Company)", 24.0, True)

    # Cross-field check: author of A == last_modified_by of B
    for lbl_a, lbl_b in combinations(labels, 2):
        ma, mb = meta_by_label[lbl_a], meta_by_label[lbl_b]
        pairs_to_check = [
            (ma.author, mb.last_modified_by, "作者", "最后修改人"),
            (mb.author, ma.last_modified_by, "最后修改人", "作者"),
        ]
        for va, vb, fa_cn, fb_cn in pairs_to_check:
            if _is_meaningful_meta(va) and _is_meaningful_meta(vb) and _norm_text(va) == _norm_text(vb):
                # Avoid duplicating if both already have identical author or identical last_modified_by
                if _norm_text(ma.author) == _norm_text(mb.author) or _norm_text(ma.last_modified_by) == _norm_text(mb.last_modified_by):
                    continue
                fb.add(
                    category=cat,
                    severity="HIGH",
                    score_impact=24.0,
                    title=f"供应商文件交叉作者/修改人一致: {va.strip()}",
                    description=(
                        f"供应商 {lbl_a} 的{fa_cn}与 {lbl_b} 的{fb_cn}同为“{va.strip()}”，"
                        "提示两份报价文件可能由同一人员先后创建或修改。"
                    ),
                    involved_suppliers=[lbl_a, lbl_b],
                    evidence=[
                        {"supplier": lbl_a, "author": ma.author, "last_modified_by": ma.last_modified_by},
                        {"supplier": lbl_b, "author": mb.author, "last_modified_by": mb.last_modified_by},
                    ],
                    recommendation="核查相关人员是否同时参与两家供应商的投标文件编制。",
                )
                break

    # 1.3 Close creation or modification timestamps
    window_min = max(1.0, float(config.timestamp_window_minutes))

    # If all >=3 suppliers share nearly identical modified_time (e.g. batch platform export or openpyxl save),
    # do not treat modified_time proximity as pairwise collusion evidence.
    all_mod_times = [_to_naive_utc(meta_by_label[s].modified_time) for s in labels]
    all_mod_batch = False
    if total_suppliers >= 3 and all(t is not None for t in all_mod_times):
        mod_span_min = (max(all_mod_times) - min(all_mod_times)).total_seconds() / 60.0  # type: ignore[arg-type]
        if mod_span_min <= 5.0:
            all_mod_batch = True

    all_cre_times = [_to_naive_utc(meta_by_label[s].created_time) for s in labels]
    all_cre_batch = False
    if total_suppliers >= 4 and all(t is not None for t in all_cre_times):
        cre_span_min = (max(all_cre_times) - min(all_cre_times)).total_seconds() / 60.0  # type: ignore[arg-type]
        if cre_span_min <= window_min:
            all_cre_batch = True

    for lbl_a, lbl_b in combinations(labels, 2):
        ma, mb = meta_by_label[lbl_a], meta_by_label[lbl_b]
        mod_a, mod_b = _to_naive_utc(ma.modified_time), _to_naive_utc(mb.modified_time)
        cre_a, cre_b = _to_naive_utc(ma.created_time), _to_naive_utc(mb.created_time)

        mod_diff = abs((mod_a - mod_b).total_seconds()) / 60.0 if (mod_a and mod_b) else None
        cre_diff = abs((cre_a - cre_b).total_seconds()) / 60.0 if (cre_a and cre_b) else None

        close_mod = (not all_mod_batch) and (mod_diff is not None and mod_diff <= window_min)
        close_cre = (not all_cre_batch) and (cre_diff is not None and cre_diff <= window_min)

        if close_mod or close_cre:

            parts: list[str] = []
            ev: list[dict[str, Any]] = []
            if close_mod and mod_diff is not None:
                parts.append(f"最后修改时间相距 {mod_diff:.1f} 分钟")
                ev.append(
                    {
                        "type": "modified_time",
                        lbl_a: mod_a.isoformat() if mod_a else None,
                        lbl_b: mod_b.isoformat() if mod_b else None,
                        "diff_minutes": round(mod_diff, 2),
                    }
                )
            if close_cre and cre_diff is not None:
                parts.append(f"创建时间相距 {cre_diff:.1f} 分钟")
                ev.append(
                    {
                        "type": "created_time",
                        lbl_a: cre_a.isoformat() if cre_a else None,
                        lbl_b: cre_b.isoformat() if cre_b else None,
                        "diff_minutes": round(cre_diff, 2),
                    }
                )

            tight = (mod_diff is not None and mod_diff <= 10.0) or (close_mod and close_cre)
            sev = "HIGH" if tight and (close_mod and close_cre) else "MEDIUM"
            impact = 20.0 if sev == "HIGH" else 14.0
            fb.add(
                category=cat,
                severity=sev,
                score_impact=impact,
                title=f"文件时间戳高度接近: {lbl_a} 与 {lbl_b}",
                description=(
                    f"供应商 {lbl_a} 与 {lbl_b} 的报价文件{'、'.join(parts)}（阈值 {window_min:.0f} 分钟内），"
                    "存在集中连续制作或同一时段批量导出文件的嫌疑。"
                ),
                involved_suppliers=[lbl_a, lbl_b],
                evidence=ev,
                recommendation="结合文件作者、报价结构及提交时间，核查两家供应商是否存在集中制标行为。",
            )

    # 1.4 Identical style_signature / template anomalies
    style_groups: dict[str, list[str]] = defaultdict(list)
    for lbl, meta in meta_by_label.items():
        sig = (meta.style_signature or "").strip()
        if sig:
            style_groups[sig].append(lbl)

    for sig, group in style_groups.items():
        if len(group) < 2:
            continue
        if total_suppliers >= 3 and len(group) == total_suppliers:
            fb.add(
                category=cat,
                severity="LOW",
                score_impact=4.0,
                title=f"全部供应商文件样式指纹一致 ({len(group)}家)",
                description=(
                    f"全部 {total_suppliers} 家供应商的单元格字体、边框、列宽样式指纹完全一致（{sig[:18]}...）。"
                    "若各方基于统一招标清单模板填写，属正常现象；否则提示源自同一底稿。"
                ),
                involved_suppliers=group,
                evidence=[{"supplier": s, "style_signature": sig} for s in group],
                recommendation="确认采购人是否提供了统一格式的Excel报价模板。",
            )
        else:
            fb.add(
                category=cat,
                severity="MEDIUM",
                score_impact=16.0,
                title=f"部分供应商文件样式指纹异常一致 ({len(group)}家)",
                description=(
                    f"在 {total_suppliers} 家供应商中，仅 {', '.join(group)} 共享完全相同的样式指纹（{sig[:18]}...），"
                    "而其他供应商格式不同，说明这几份报价极可能基于同一非公开模板或复制自同一文件。"
                ),
                involved_suppliers=group,
                evidence=[
                    {"supplier": s, "file_name": meta_by_label[s].file_name, "style_signature": sig}
                    for s in group
                ],
                recommendation="重点比对上述供应商的报价规律与元数据，排查是否由同一模板衍生。",
            )


def _find_best_constant_cluster(
    values: list[tuple[str, float]],
    rel_tol: float,
    abs_tol: float = 0.0,
    exclude_near_one: bool = False,
) -> tuple[list[tuple[str, float]], float, float]:
    """
    Find the largest cluster of (item_key, value) pairs tightly grouped around a constant.

    Returns (cluster_items, mean, cv_or_std).
    """
    if not values:
        return [], 0.0, 0.0

    best_cluster: list[tuple[str, float]] = []
    for _, anchor in values:
        if exclude_near_one and abs(anchor - 1.0) <= 0.002:
            continue
        bound = max(abs_tol, abs(anchor) * rel_tol)
        cluster = [(k, v) for k, v in values if abs(v - anchor) <= bound]
        if len(cluster) > len(best_cluster):
            best_cluster = cluster

    if not best_cluster:
        return [], 0.0, 0.0

    arr = np.array([v for _, v in best_cluster], dtype=float)
    mean_val = float(np.mean(arr))
    std_val = float(np.std(arr))
    cv_val = std_val / abs(mean_val) if abs(mean_val) > 1e-12 else 0.0
    return best_cluster, mean_val, cv_val


def _analyze_price_patterns(
    quotes: list[SupplierQuote],
    labels: list[str],
    ordered_keys: list[str],
    item_map: dict[str, dict[str, QuoteItem]],
    key_labels: dict[str, str],
    config: AnalysisConfig,
    fb: _FindingBuilder,
) -> dict[tuple[str, str], dict[str, Any]]:
    """
    Dimension 2: Exact matches, fixed ratios, constant diffs, and correlations.

    Returns pairwise metrics dict keyed by (lbl_a, lbl_b) for PairRiskSummary.
    """
    cat = "报价雷同与规律性比例"
    pair_metrics: dict[tuple[str, str], dict[str, Any]] = {}

    # Precompute per-item median across all suppliers (used to guard Pearson correlation false positives)
    item_medians: dict[str, float] = {}
    if len(labels) >= 3:
        for key in ordered_keys:
            vals = []
            for lbl in labels:
                it = item_map[lbl].get(key)
                if it is not None:
                    p = _effective_unit_price(it)
                    if p is not None and p > 0:
                        vals.append(p)
            if len(vals) >= 3:
                med = float(np.median(vals))
                if med > 1e-9:
                    item_medians[key] = med

    min_exact = max(1, int(config.exact_match_min_items))
    min_ratio_items = max(2, int(config.min_ratio_items))
    ratio_tol = max(1e-4, float(config.ratio_tolerance))

    for lbl_a, lbl_b in combinations(labels, 2):
        map_a = item_map[lbl_a]
        map_b = item_map[lbl_b]

        common_price_pairs: list[tuple[str, float, float, QuoteItem, QuoteItem]] = []
        exact_matches: list[dict[str, Any]] = []
        non_round_exact_count = 0

        for key in ordered_keys:
            ia = map_a.get(key)
            ib = map_b.get(key)
            if ia is None or ib is None:
                continue

            ua = _effective_unit_price(ia)
            ub = _effective_unit_price(ib)
            ta = _effective_total_price(ia)
            tb = _effective_total_price(ib)

            # Use unit price if available in both, otherwise total price
            pa = ua if (ua is not None and ub is not None) else ta
            pb = ub if (ua is not None and ub is not None) else tb
            price_kind = "unit_price" if (ua is not None and ub is not None) else "total_price"

            if pa is not None and pb is not None and pa > 0 and pb > 0:
                common_price_pairs.append((key, pa, pb, ia, ib))
                if abs(pa - pb) <= 1e-6:
                    is_nr = _is_non_round_price(pa)
                    if is_nr:
                        non_round_exact_count += 1
                    exact_matches.append(
                        {
                            "item": key_labels[key],
                            "field": price_kind,
                            "price": round(pa, 4),
                            "non_round_decimal": is_nr,
                        }
                    )
                elif ta is not None and tb is not None and ta > 0 and tb > 0 and abs(ta - tb) <= 1e-4:
                    is_nr = _is_non_round_price(ta)
                    if is_nr:
                        non_round_exact_count += 1
                    exact_matches.append(
                        {
                            "item": key_labels[key],
                            "field": "total_price",
                            "price": round(ta, 4),
                            "non_round_decimal": is_nr,
                        }
                    )

        common_count = len(common_price_pairs)
        exact_count = len(exact_matches)

        # Correlation, global ratio mean & CV
        corr = 0.0
        ratio_mean: Optional[float] = None
        ratio_cv: Optional[float] = None

        if common_count >= 1:
            arr_a = np.array([x[1] for x in common_price_pairs], dtype=float)
            arr_b = np.array([x[2] for x in common_price_pairs], dtype=float)
            ratios = arr_b / arr_a
            ratio_mean = float(np.mean(ratios))
            if common_count >= 2:
                std_r = float(np.std(ratios))
                ratio_cv = (std_r / ratio_mean) if ratio_mean > 1e-12 else 0.0
                if float(np.std(arr_a)) > 1e-9 and float(np.std(arr_b)) > 1e-9:
                    c_val = float(np.corrcoef(arr_a, arr_b)[0, 1])
                    if math.isfinite(c_val):
                        corr = max(-1.0, min(1.0, c_val))

        pair_metrics[(lbl_a, lbl_b)] = {
            "common_items": common_count,
            "exact_price_matches": exact_count,
            "price_correlation": round(corr, 6),
            "ratio_mean": round(ratio_mean, 6) if ratio_mean is not None else None,
            "ratio_cv": round(ratio_cv, 6) if ratio_cv is not None else None,
        }

        if common_count == 0:
            continue

        # 2.1 Exact price matches check
        exact_rate = exact_count / common_count
        if exact_count >= min_exact and (non_round_exact_count >= 1 or exact_rate >= 0.25 or exact_count >= 3):
            if non_round_exact_count >= 2 or exact_rate >= 0.5 or exact_count >= 5:
                sev = "HIGH"
                impact = min(40.0, 22.0 + 3.0 * exact_count + 4.0 * non_round_exact_count)
            else:
                sev = "MEDIUM"
                impact = min(26.0, 14.0 + 2.5 * exact_count + 3.0 * non_round_exact_count)

            fb.add(
                category=cat,
                severity=sev,
                score_impact=impact,
                title=f"多清单项报价完全雷同: {lbl_a} 与 {lbl_b} ({exact_count}/{common_count}项)",
                description=(
                    f"供应商 {lbl_a} 与 {lbl_b} 在 {common_count} 项共有清单中出现 {exact_count} 项报价完全一致"
                    f"（占比 {exact_rate:.1%}，其中非整数精确尾数雷同 {non_round_exact_count} 项），"
                    "独立测算出现相同精细价格的概率极低。"
                ),
                involved_suppliers=[lbl_a, lbl_b],
                evidence=exact_matches[:20],
                recommendation="重点核查报价雷同清单项的组价依据与成本测算底稿。",
            )

        # 2.2 Fixed multiplier / constant ratio check (P_B / P_A)
        ratio_found = False
        if common_count >= min_ratio_items and ratio_mean is not None:
            ratio_items = [(k, pb / pa) for k, pa, pb, _, _ in common_price_pairs]

            # Global check (excluding ratio ~ 1.0 which is covered by exact matches)
            if (
                ratio_cv is not None
                and ratio_cv <= ratio_tol
                and abs(ratio_mean - 1.0) > 0.002
            ):
                ratio_found = True
                sev = "HIGH"
                impact = min(42.0, 28.0 + 2.0 * common_count)
                ev = [
                    {
                        "item": key_labels[k],
                        lbl_a: round(pa, 4),
                        lbl_b: round(pb, 4),
                        "ratio_b_over_a": round(pb / pa, 6),
                    }
                    for k, pa, pb, _, _ in common_price_pairs[:15]
                ]
                fb.add(
                    category=cat,
                    severity=sev,
                    score_impact=impact,
                    title=f"报价呈高度固定比例上浮/下浮: {lbl_b}/{lbl_a}≈{ratio_mean:.4f} (CV={ratio_cv:.4f})",
                    description=(
                        f"供应商 {lbl_b} 相对 {lbl_a} 在全部 {common_count} 个共有清单项上的价格比值均值约为 "
                        f"{ratio_mean:.4f}，离散系数 CV={ratio_cv:.4f}（<=容差 {ratio_tol:.4f}），"
                        "高度符合“基准报价×固定系数”批量生成陪标报价的典型特征。"
                    ),
                    involved_suppliers=[lbl_a, lbl_b],
                    evidence=ev,
                    recommendation="对比两家公司单价构成，核查是否存在将一份报价按固定比例上浮后作为另一家投标报价的行为。",
                )
            else:
                # Check dominant constant-ratio subset (catches cases where 1-2 items were tweaked to hide ratio)
                # Require >= 4 items, >= 70% coverage, and tight CV to prevent random market-spread false positives
                tight_tol = min(0.0045, ratio_tol * 0.4)
                cluster, c_mean, c_cv = _find_best_constant_cluster(
                    ratio_items, rel_tol=tight_tol, exclude_near_one=True
                )
                min_cluster = max(min_ratio_items, 4, math.ceil(common_count * 0.70))
                if common_count >= 4 and len(cluster) >= min_cluster and c_cv <= min(0.004, ratio_tol * 0.4):
                    ratio_found = True
                    cluster_keys = {k for k, _ in cluster}
                    ev = [
                        {
                            "item": key_labels[k],
                            lbl_a: round(pa, 4),
                            lbl_b: round(pb, 4),
                            "ratio_b_over_a": round(pb / pa, 6),
                        }
                        for k, pa, pb, _, _ in common_price_pairs
                        if k in cluster_keys
                    ][:15]
                    sev = "HIGH" if len(cluster) >= 5 or (len(cluster) / common_count) >= 0.75 else "MEDIUM"
                    impact = 32.0 if sev == "HIGH" else 22.0
                    fb.add(
                        category=cat,
                        severity=sev,
                        score_impact=impact,
                        title=f"大比例清单呈固定倍数关系: {lbl_b}/{lbl_a}≈{c_mean:.4f} ({len(cluster)}/{common_count}项)",
                        description=(
                            f"供应商 {lbl_b} 与 {lbl_a} 在 {common_count} 项共有报价中有 {len(cluster)} 项"
                            f"（占比 {len(cluster)/common_count:.1%}）价格比值高度集中在 {c_mean:.4f}（CV={c_cv:.4f}），"
                            "疑似按固定系数调价后对少数项微调规避检查。"
                        ),
                        involved_suppliers=[lbl_a, lbl_b],
                        evidence=ev,
                        recommendation="逐项核查符合固定比例的清单项，确认是否存在人为批量乘系数生成报价的行为。",
                    )

        # 2.3 Constant price difference (P_B - P_A ≈ const)
        if not ratio_found and common_count >= min_ratio_items:
            arr_a = np.array([x[1] for x in common_price_pairs], dtype=float)
            # Only meaningful if supplier A's prices vary across items
            if float(np.std(arr_a)) > 1e-3 and len({round(x, 2) for x in arr_a}) >= 2:
                diff_items = [
                    (k, pb - pa)
                    for k, pa, pb, _, _ in common_price_pairs
                    if abs(pb - pa) > 0.01
                ]
                if len(diff_items) >= min_ratio_items:
                    d_cluster, d_mean, _ = _find_best_constant_cluster(
                        diff_items, rel_tol=0.01, abs_tol=0.5, exclude_near_one=False
                    )
                    d_arr = np.array([v for _, v in d_cluster], dtype=float)
                    d_std = float(np.std(d_arr)) if len(d_arr) > 0 else 999.0
                    is_all_items = len(d_cluster) == common_count
                    min_d_cluster = (
                        min_ratio_items
                        if is_all_items
                        else max(min_ratio_items, 4, math.ceil(common_count * 0.70))
                    )
                    if (
                        len(d_cluster) >= min_d_cluster
                        and abs(d_mean) > 0.5
                        and d_std <= max(0.5, 0.008 * abs(d_mean))
                    ):
                        d_keys = {k for k, _ in d_cluster}
                        ev = [
                            {
                                "item": key_labels[k],
                                lbl_a: round(pa, 4),
                                lbl_b: round(pb, 4),
                                "diff_b_minus_a": round(pb - pa, 4),
                            }
                            for k, pa, pb, _, _ in common_price_pairs
                            if k in d_keys
                        ][:15]
                        fb.add(
                            category=cat,
                            severity="HIGH" if len(d_cluster) >= 4 else "MEDIUM",
                            score_impact=28.0 if len(d_cluster) >= 4 else 20.0,
                            title=f"多清单项存在固定差额规律: {lbl_b}-{lbl_a}≈{d_mean:+.2f} ({len(d_cluster)}/{common_count}项)",
                            description=(
                                f"供应商 {lbl_b} 与 {lbl_a} 在 {len(d_cluster)}/{common_count} 项报价中保持近乎恒定的价格差额"
                                f"（均值 {d_mean:+.2f}，标准差 {d_std:.3f}），存在整体加减固定金额报价的规律性异常。"
                            ),
                            involved_suppliers=[lbl_a, lbl_b],
                            evidence=ev,
                            recommendation="核查两家供应商的报价加价逻辑及原始报价模板。",
                        )

        # 2.4 Abnormally high Pearson correlation (with multi-scale market guard!)
        if common_count >= 4 and corr >= float(config.high_corr_threshold) and not ratio_found:
            arr_a = np.array([x[1] for x in common_price_pairs], dtype=float)
            arr_b = np.array([x[2] for x in common_price_pairs], dtype=float)
            scale_ratio = float(np.max(arr_a) / max(1e-9, float(np.min(arr_a))))

            # Check relative deviation correlation when >= 3 suppliers provide market anchor
            dev_a: list[float] = []
            dev_b: list[float] = []
            for k, pa, pb, _, _ in common_price_pairs:
                med = item_medians.get(k)
                if med is not None:
                    dev_a.append((pa - med) / med)
                    dev_b.append((pb - med) / med)

            dev_corr = 0.0
            if len(dev_a) >= 4:
                da = np.array(dev_a, dtype=float)
                db = np.array(dev_b, dtype=float)
                if float(np.std(da)) > 0.005 and float(np.std(db)) > 0.005:
                    dc = float(np.corrcoef(da, db)[0, 1])
                    if math.isfinite(dc):
                        dev_corr = dc

            tight_ratio_cv = ratio_cv is not None and ratio_cv <= max(0.03, ratio_tol * 2.0)
            similar_scale = scale_ratio < 8.0
            correlated_deviations = dev_corr >= 0.82

            if similar_scale or correlated_deviations or (len(labels) < 3 and tight_ratio_cv):
                sev = "HIGH" if (tight_ratio_cv and correlated_deviations) else "MEDIUM"
                impact = 24.0 if sev == "HIGH" else 16.0
                fb.add(
                    category=cat,
                    severity=sev,
                    score_impact=impact,
                    title=f"报价曲线高度同步: {lbl_a} 与 {lbl_b} (r={corr:.4f})",
                    description=(
                        f"供应商 {lbl_a} 与 {lbl_b} 在 {common_count} 项报价中的皮尔逊相关系数达 {corr:.4f}"
                        f"（且比值波动CV={ratio_cv:.4f}，偏离市场中位数相关性={dev_corr:.2f}），"
                        "排除正常量级跨度影响后仍呈高度线性同步。"
                    ),
                    involved_suppliers=[lbl_a, lbl_b],
                    evidence=[
                        {
                            "common_items": common_count,
                            "pearson_r": round(corr, 6),
                            "ratio_mean": round(ratio_mean, 4) if ratio_mean else None,
                            "ratio_cv": round(ratio_cv, 4) if ratio_cv is not None else None,
                            "deviation_corr": round(dev_corr, 4),
                        }
                    ],
                    recommendation="结合具体清单单价分布及企业关联关系，进一步排查串通定价。",
                )

    return pair_metrics


def _analyze_shared_errors_and_structure(
    quotes: list[SupplierQuote],
    labels: list[str],
    ordered_keys: list[str],
    item_map: dict[str, dict[str, QuoteItem]],
    key_labels: dict[str, str],
    fb: _FindingBuilder,
) -> dict[str, float]:
    """
    Dimension 3: Shared calculation mismatches, identical remarks/typos,
    missing-item patterns, and hardcoded total anomalies.

    Returns single-supplier anomaly score map for edge cases.
    """
    cat = "错误雷同与结构异常"
    single_scores: dict[str, float] = {lbl: 0.0 for lbl in labels}
    quote_by_label = {lbl: q for lbl, q in zip(labels, quotes)}

    # Precompute calc mismatches per supplier
    mismatches_by_supplier: dict[str, dict[str, tuple[float, float]]] = {}
    for lbl in labels:
        mm: dict[str, tuple[float, float]] = {}
        for key, item in item_map[lbl].items():
            is_bad, exp, act = _check_calc_mismatch(item)
            if is_bad:
                mm[key] = (exp, act)
        mismatches_by_supplier[lbl] = mm
        if len(mm) >= 2 and len(labels) == 1:
            single_scores[lbl] += min(25.0, 8.0 * len(mm))

    # 3.1 Shared calculation discrepancies across pairs
    for lbl_a, lbl_b in combinations(labels, 2):
        mm_a = mismatches_by_supplier[lbl_a]
        mm_b = mismatches_by_supplier[lbl_b]
        shared_keys = [k for k in ordered_keys if k in mm_a and k in mm_b]
        if not shared_keys:
            continue

        same_error_pattern = 0
        ev: list[dict[str, Any]] = []
        for k in shared_keys:
            exp_a, act_a = mm_a[k]
            exp_b, act_b = mm_b[k]
            rel_err_a = (act_a - exp_a) / exp_a if abs(exp_a) > 1e-9 else 0.0
            rel_err_b = (act_b - exp_b) / exp_b if abs(exp_b) > 1e-9 else 0.0
            abs_err_a = act_a - exp_a
            abs_err_b = act_b - exp_b
            pattern_match = (
                abs(act_a - act_b) <= 0.05
                or abs(abs_err_a - abs_err_b) <= 0.05
                or abs(rel_err_a - rel_err_b) <= 0.015
            )
            if pattern_match:
                same_error_pattern += 1
            ev.append(
                {
                    "item": key_labels[k],
                    f"{lbl_a}_expected": round(exp_a, 2),
                    f"{lbl_a}_actual": round(act_a, 2),
                    f"{lbl_b}_expected": round(exp_b, 2),
                    f"{lbl_b}_actual": round(act_b, 2),
                    "same_error_pattern": pattern_match,
                }
            )

        if same_error_pattern >= 1 or len(shared_keys) >= 2:
            sev = "HIGH" if (same_error_pattern >= 1 or len(shared_keys) >= 2) else "MEDIUM"
            impact = min(38.0, 22.0 + 6.0 * same_error_pattern + 4.0 * len(shared_keys))
            fb.add(
                category=cat,
                severity=sev,
                score_impact=impact,
                title=f"相同清单项出现雷同计算错误: {lbl_a} 与 {lbl_b} ({len(shared_keys)}项)",
                description=(
                    f"供应商 {lbl_a} 与 {lbl_b} 在相同的 {len(shared_keys)} 个清单项上均出现“数量×单价≠合价”错误"
                    f"（其中 {same_error_pattern} 项错误差值/比例高度一致），独立报价极不可能巧合性地在同处算错。"
                ),
                involved_suppliers=[lbl_a, lbl_b],
                evidence=ev[:15],
                recommendation="调取两份报价表的原始公式与修订记录，核查是否存在复制错误底稿后未重新计算的行为。",
            )

    # 3.2 Identical unusual remark text / typos across suppliers
    for lbl_a, lbl_b in combinations(labels, 2):
        shared_remarks: list[dict[str, Any]] = []
        for key in ordered_keys:
            ia = item_map[lbl_a].get(key)
            ib = item_map[lbl_b].get(key)
            if ia is None or ib is None:
                continue
            ra = (ia.remark or "").strip()
            rb = (ib.remark or "").strip()
            na, nb = _norm_text(ra), _norm_text(rb)
            if na and nb and na == nb and na not in _BOILERPLATE_REMARKS:
                # Ignore very short generic tokens unless >= 4 chars
                if len(na) >= 4 or any(ch in na for ch in ("(", "（", "：", ":", "、", "，", ",", "!")):
                    shared_remarks.append(
                        {"item": key_labels[key], "remark": ra}
                    )

        if len(shared_remarks) >= 2 or (
            len(shared_remarks) == 1 and len(shared_remarks[0]["remark"]) >= 6
        ):
            # Check if majority of suppliers share the same remark (likely prefilled in tender BOQ template)
            non_template_remarks = []
            for entry in shared_remarks:
                r_norm = _norm_text(entry["remark"])
                # Find key for this item
                matching_count = sum(
                    1
                    for lbl in labels
                    if any(
                        key_labels[k] == entry["item"] and _norm_text(it.remark) == r_norm
                        for k, it in item_map[lbl].items()
                    )
                )
                is_minority_overlap = (len(labels) < 3) or (matching_count <= len(labels) // 2)
                if is_minority_overlap:
                    non_template_remarks.append(entry)

            if non_template_remarks:
                sev = "HIGH" if len(non_template_remarks) >= 2 else "MEDIUM"
                impact = min(30.0, 16.0 + 5.0 * len(non_template_remarks))
                fb.add(
                    category=cat,
                    severity=sev,
                    score_impact=impact,
                    title=f"异常备注/文本描述完全雷同: {lbl_a} 与 {lbl_b} ({len(non_template_remarks)}处)",
                    description=(
                        f"供应商 {lbl_a} 与 {lbl_b} 在相同清单项中出现 {len(non_template_remarks)} 处"
                        "完全一致的非制式备注文字（含特殊措辞或拼写特征），提示可能复制自同一份报价底稿。"
                    ),
                    involved_suppliers=[lbl_a, lbl_b],
                    evidence=non_template_remarks[:15],
                    recommendation="核对双方备注中的特殊表达或错别字来源，确认是否出自同一编写人。",
                )

    # 3.3 Identical missing/zero-price item patterns (when >= 3 suppliers exist so we know items are expected)
    if len(labels) >= 3 and len(ordered_keys) >= 4:
        missing_sets: dict[str, set[str]] = {}
        for lbl in labels:
            m_set: set[str] = set()
            for key in ordered_keys:
                it = item_map[lbl].get(key)
                if it is None:
                    m_set.add(key)
                else:
                    p = _effective_unit_price(it)
                    if p is None or p <= 0:
                        m_set.add(key)
            missing_sets[lbl] = m_set

        for lbl_a, lbl_b in combinations(labels, 2):
            ma, mb = missing_sets[lbl_a], missing_sets[lbl_b]
            if len(ma) >= 2 and ma == mb:
                # Confirm not everyone is missing these items
                others_have = any(
                    any(k not in missing_sets[o] for k in ma)
                    for o in labels
                    if o not in (lbl_a, lbl_b)
                )
                if others_have:
                    fb.add(
                        category=cat,
                        severity="MEDIUM",
                        score_impact=18.0,
                        title=f"漏报/零报价清单模式完全一致: {lbl_a} 与 {lbl_b} ({len(ma)}项)",
                        description=(
                            f"其他供应商正常报价的情况下，{lbl_a} 与 {lbl_b} 恰好遗漏或零报价了完全相同的 {len(ma)} 个清单项。"
                        ),
                        involved_suppliers=[lbl_a, lbl_b],
                        evidence=[{"missing_item": key_labels[k]} for k in ordered_keys if k in ma][:15],
                        recommendation="核查两家供应商同时漏报相同清单项的原因。",
                    )

    # 3.4 Hardcoded totals alongside matching anomalies & shared error cells
    for lbl_a, lbl_b in combinations(labels, 2):
        qa, qb = quote_by_label[lbl_a], quote_by_label[lbl_b]
        err_a = {e.strip() for e in qa.metadata.error_cells if e and e.strip()}
        err_b = {e.strip() for e in qb.metadata.error_cells if e and e.strip()}
        shared_errs = sorted(err_a & err_b)
        if shared_errs:
            fb.add(
                category=cat,
                severity="HIGH",
                score_impact=22.0,
                title=f"共享Excel公式错误单元格: {lbl_a} 与 {lbl_b}",
                description=(
                    f"供应商 {lbl_a} 与 {lbl_b} 的工作簿中存在相同错误单元格标识（{', '.join(shared_errs[:8])}），"
                    "可能源自同一受损或错误公式模板。"
                ),
                involved_suppliers=[lbl_a, lbl_b],
                evidence=[{"shared_error_cells": shared_errs}],
                recommendation="检查相关工作表错误单元格公式来源。",
            )

        # Hardcoded totals where formulas are expected (while other items/suppliers use formulas)
        hc_a = qa.metadata.hardcoded_total_count
        hc_b = qb.metadata.hardcoded_total_count
        has_shared_mismatch = bool(set(mismatches_by_supplier[lbl_a]) & set(mismatches_by_supplier[lbl_b]))
        if hc_a >= 2 and hc_b >= 2:
            # Find specific items where both hardcoded total while having matching anomaly or other suppliers use formulas
            shared_hc_items: list[dict[str, Any]] = []
            for key in ordered_keys:
                ia = item_map[lbl_a].get(key)
                ib = item_map[lbl_b].get(key)
                if ia and ib and (not ia.has_formula) and (not ib.has_formula):
                    ta = _effective_total_price(ia)
                    tb = _effective_total_price(ib)
                    if ta is not None and tb is not None and ta > 0 and tb > 0:
                        others_use_formula = any(
                            item_map[o].get(key) is not None and item_map[o][key].has_formula
                            for o in labels
                            if o not in (lbl_a, lbl_b)
                        )
                        if others_use_formula or has_shared_mismatch:
                            shared_hc_items.append(
                                {
                                    "item": key_labels[key],
                                    f"{lbl_a}_total": round(ta, 2),
                                    f"{lbl_b}_total": round(tb, 2),
                                }
                            )
            if len(shared_hc_items) >= 2:
                fb.add(
                    category=cat,
                    severity="MEDIUM",
                    score_impact=16.0,
                    title=f"关键合价行同时采用硬编码数值而非公式: {lbl_a} 与 {lbl_b}",
                    description=(
                        f"其他供应商采用公式自动计算合价时，{lbl_a}（{hc_a}处）与 {lbl_b}（{hc_b}处）"
                        f"在相同的 {len(shared_hc_items)} 项合价列中均填入静态硬编码数值，疑似人工倒推填报或复制粘贴数值。"
                    ),
                    involved_suppliers=[lbl_a, lbl_b],
                    evidence=shared_hc_items[:15],
                    recommendation="要求补充提供带完整计算公式的报价底稿，核查合价倒推痕迹。",
                )

    return single_scores


def _partition_item_groups(
    ordered_keys: list[str],
    item_map: dict[str, dict[str, QuoteItem]],
    labels: list[str],
) -> list[tuple[str, list[str]]]:
    """
    Partition ordered items into logical sections/lots for bid rotation analysis.

    Uses item_code prefix if clear multi-item groups exist, otherwise splits into
    contiguous halves/thirds when at least 6 items are present.
    """
    if len(ordered_keys) < 6:
        return []

    # Try grouping by item_code prefix (e.g., A-01 / B-01 or 1.1 / 2.1)
    prefix_groups: dict[str, list[str]] = defaultdict(list)
    for key in ordered_keys:
        code = ""
        for lbl in labels:
            it = item_map[lbl].get(key)
            if it and it.item_code and it.item_code.strip():
                code = it.item_code.strip()
                break
        m = _ITEM_GROUP_PREFIX_RE.match(code)
        if m:
            prefix_groups[m.group(1).upper()].append(key)

    valid_prefix_groups = [(g, ks) for g, ks in prefix_groups.items() if len(ks) >= 2]
    if len(valid_prefix_groups) >= 2 and sum(len(ks) for _, ks in valid_prefix_groups) >= len(ordered_keys) * 0.7:
        return [(f"标段/分类 {g}", ks) for g, ks in valid_prefix_groups]

    # Fallback: split into 2 or 3 contiguous blocks
    n = len(ordered_keys)
    if n >= 9:
        k1 = n // 3
        k2 = (2 * n) // 3
        return [
            ("前半段(第1组)", ordered_keys[:k1]),
            ("中段(第2组)", ordered_keys[k1:k2]),
            ("后半段(第3组)", ordered_keys[k2:]),
        ]
    mid = n // 2
    return [("前半段清单", ordered_keys[:mid]), ("后半段清单", ordered_keys[mid:])]


def _analyze_cover_and_rotation(
    quotes: list[SupplierQuote],
    labels: list[str],
    ordered_keys: list[str],
    item_map: dict[str, dict[str, QuoteItem]],
    key_labels: dict[str, str],
    config: AnalysisConfig,
    fb: _FindingBuilder,
) -> None:
    """Dimension 4: Cover bidding (陪标) & alternating/split-lot low-bid rotation."""
    cat = "围标与陪标行为模式"
    margin_max = max(0.01, float(config.cover_bid_margin_max))
    min_items = max(3, int(config.min_ratio_items))

    # 4.1 Cover bidding (陪标): Supplier B consistently bids slightly above Supplier A
    for lbl_a, lbl_b in combinations(labels, 2):
        # Evaluate both directions: B covering A, and A covering B
        pairs = []
        for key in ordered_keys:
            ia, ib = item_map[lbl_a].get(key), item_map[lbl_b].get(key)
            if ia is None or ib is None:
                continue
            pa = _effective_unit_price(ia)
            pb = _effective_unit_price(ib)
            if pa is not None and pb is not None and pa > 0 and pb > 0:
                pairs.append((key, pa, pb))

        if len(pairs) < min_items:
            continue

        for target, cover, idx_t, idx_c in ((lbl_a, lbl_b, 1, 2), (lbl_b, lbl_a, 2, 1)):
            margins = [(x[0], x[idx_t], x[idx_c], (x[idx_c] - x[idx_t]) / x[idx_t]) for x in pairs]
            in_band = [m for m in margins if 0.001 <= m[3] <= margin_max]
            undercut = [m for m in margins if m[3] < -0.005]

            in_band_ratio = len(in_band) / len(margins)
            undercut_ratio = len(undercut) / len(margins)

            if in_band_ratio >= 0.70 and undercut_ratio <= 0.15:
                band_vals = np.array([m[3] for m in in_band], dtype=float)
                mean_margin = float(np.mean(band_vals))
                std_margin = float(np.std(band_vals))

                sev = "HIGH" if (in_band_ratio >= 0.80 and std_margin <= 0.006) else "MEDIUM"
                impact = 32.0 if sev == "HIGH" else 18.0
                ev = [
                    {
                        "item": key_labels[k],
                        "target_price": round(pt, 4),
                        "cover_price": round(pc, 4),
                        "markup_pct": f"{mg * 100:.2f}%",
                    }
                    for k, pt, pc, mg in in_band[:15]
                ]
                fb.add(
                    category=cat,
                    severity=sev,
                    score_impact=impact,
                    title=f"疑似护航陪标模式: {cover} 紧贴高于 {target} ({len(in_band)}/{len(margins)}项)",
                    description=(
                        f"在 {len(margins)} 项共有清单中，{cover} 有 {len(in_band)} 项（占比 {in_band_ratio:.1%}）"
                        f"报价持续略高于 {target} 0.1%~{margin_max * 100:.1f}%（平均高出 {mean_margin * 100:.2f}%），"
                        f"且极少低于 {target}，高度符合“主标压低竞争、陪标紧随护航”的围标特征。"
                    ),
                    involved_suppliers=[target, cover],
                    evidence=ev,
                    recommendation=f"重点核查 {cover} 与 {target} 是否存在利益关联，以及 {cover} 是否长期扮演陪标角色。",
                )

    # 4.2 Alternating / split-lot low-bid rotation (轮流低价/分标段围标)
    groups = _partition_item_groups(ordered_keys, item_map, labels)
    if len(labels) >= 2 and len(groups) >= 2:
        # For each group, determine which supplier is lowest most frequently
        group_winners: list[tuple[str, str, float, list[str]]] = []
        for g_name, g_keys in groups:
            win_counts: dict[str, int] = defaultdict(int)
            valid_items = 0
            for key in g_keys:
                prices = []
                for lbl in labels:
                    it = item_map[lbl].get(key)
                    p = _effective_unit_price(it) if it is not None else None
                    if p is not None and p > 0:
                        prices.append((lbl, p))
                if len(prices) < 2:
                    continue
                valid_items += 1
                min_p = min(p for _, p in prices)
                for lbl, p in prices:
                    if abs(p - min_p) <= max(1e-6, 0.002 * min_p):
                        win_counts[lbl] += 1
            if valid_items >= 2 and win_counts:
                top_lbl, top_cnt = max(win_counts.items(), key=lambda kv: kv[1])
                if top_cnt / valid_items >= 0.70:
                    group_winners.append((g_name, top_lbl, top_cnt / valid_items, g_keys))

        # Check pairs of distinct suppliers who win different groups while bidding anomalously high on the other's group
        winner_suppliers = list({w[1] for w in group_winners})
        if len(winner_suppliers) >= 2:
            for lbl_a, lbl_b in combinations(winner_suppliers, 2):
                groups_a = [w for w in group_winners if w[1] == lbl_a]
                groups_b = [w for w in group_winners if w[1] == lbl_b]
                if not groups_a or not groups_b:
                    continue

                # Measure how high A bids on B's winning groups and vice versa
                a_on_b_markups: list[float] = []
                b_on_a_markups: list[float] = []
                ev_rot: list[dict[str, Any]] = []

                for g_name, _, share, g_keys in groups_b:
                    local_markups = []
                    for k in g_keys:
                        ia, ib = item_map[lbl_a].get(k), item_map[lbl_b].get(k)
                        pa = _effective_unit_price(ia) if ia else None
                        pb = _effective_unit_price(ib) if ib else None
                        if pa and pb and pa > 0 and pb > 0:
                            local_markups.append((pa - pb) / pb)
                    if local_markups:
                        med_m = float(np.median(local_markups))
                        a_on_b_markups.extend(local_markups)
                        ev_rot.append(
                            {
                                "group": g_name,
                                "low_bidder": lbl_b,
                                "low_share": f"{share:.0%}",
                                "other_supplier": lbl_a,
                                "other_median_markup_pct": f"{med_m * 100:.1f}%",
                            }
                        )

                for g_name, _, share, g_keys in groups_a:
                    local_markups = []
                    for k in g_keys:
                        ia, ib = item_map[lbl_a].get(k), item_map[lbl_b].get(k)
                        pa = _effective_unit_price(ia) if ia else None
                        pb = _effective_unit_price(ib) if ib else None
                        if pa and pb and pa > 0 and pb > 0:
                            local_markups.append((pb - pa) / pa)
                    if local_markups:
                        med_m = float(np.median(local_markups))
                        b_on_a_markups.extend(local_markups)
                        ev_rot.append(
                            {
                                "group": g_name,
                                "low_bidder": lbl_a,
                                "low_share": f"{share:.0%}",
                                "other_supplier": lbl_b,
                                "other_median_markup_pct": f"{med_m * 100:.1f}%",
                            }
                        )

                if a_on_b_markups and b_on_a_markups:
                    med_ab = float(np.median(a_on_b_markups))
                    med_ba = float(np.median(b_on_a_markups))
                    # Guard against normal ~3-5% specialization: require clear elevated markup >= 12% both ways
                    if med_ab >= 0.12 and med_ba >= 0.12:
                        sev = "HIGH" if (med_ab >= 0.20 and med_ba >= 0.20) else "MEDIUM"
                        impact = 30.0 if sev == "HIGH" else 22.0
                        fb.add(
                            category=cat,
                            severity=sev,
                            score_impact=impact,
                            title=f"疑似轮流低价/分标段围标: {lbl_a} 与 {lbl_b}",
                            description=(
                                f"供应商 {lbl_a} 与 {lbl_b} 在不同清单分段中交替占据绝对低价优势，"
                                f"而在对方占优分段中分别报出高出对方 {med_ba * 100:.1f}% 与 {med_ab * 100:.1f}% 的异常高价，"
                                "呈现“各让一标段、相互高价陪衬”的轮流中标风险。"
                            ),
                            involved_suppliers=[lbl_a, lbl_b],
                            evidence=ev_rot,
                            recommendation="核查分标段或分包中标历史，排查是否存在协商划定优势区域、轮流低价围标的行为。",
                        )


def _compute_pair_summaries_and_scores(
    labels: list[str],
    findings: list[RiskFinding],
    pair_metrics: dict[tuple[str, str], dict[str, Any]],
    single_scores: dict[str, float],
) -> tuple[list[PairRiskSummary], dict[str, float], float, str]:
    """Aggregate findings into PairRiskSummary, per-supplier scores, and overall score."""
    pair_summaries: list[PairRiskSummary] = []
    pair_score_lookup: dict[tuple[str, str], float] = {}

    for lbl_a, lbl_b in combinations(labels, 2):
        pair_findings = [
            f
            for f in findings
            if lbl_a in f.involved_suppliers and lbl_b in f.involved_suppliers
        ]

        # Cap per-category contribution slightly so one noisy dimension cannot alone fake 100,
        # while multi-dimensional evidence accumulates naturally up to 100.
        cat_sums: dict[str, float] = defaultdict(float)
        for f in pair_findings:
            # Findings involving all suppliers (e.g. template style shared by 5) carry lighter pairwise weight
            dilution = 1.0 if len(f.involved_suppliers) <= 2 else max(0.5, 2.0 / len(f.involved_suppliers))
            cat_sums[f.category] += f.score_impact * dilution

        raw_score = sum(min(50.0, v) for v in cat_sums.values())
        pair_score = min(100.0, round(raw_score, 1))
        risk_level = _risk_level_from_score(pair_score)
        pair_score_lookup[(lbl_a, lbl_b)] = pair_score
        pair_score_lookup[(lbl_b, lbl_a)] = pair_score

        sorted_pf = sorted(pair_findings, key=lambda x: x.score_impact, reverse=True)
        key_reasons = [f.title for f in sorted_pf[:5]]

        metrics = pair_metrics.get((lbl_a, lbl_b), {})
        pair_summaries.append(
            PairRiskSummary(
                supplier_a=lbl_a,
                supplier_b=lbl_b,
                risk_score=pair_score,
                risk_level=risk_level,
                common_items=int(metrics.get("common_items", 0)),
                exact_price_matches=int(metrics.get("exact_price_matches", 0)),
                price_correlation=float(metrics.get("price_correlation", 0.0)),
                ratio_mean=metrics.get("ratio_mean"),
                ratio_cv=metrics.get("ratio_cv"),
                findings_count=len(pair_findings),
                key_reasons=key_reasons,
            )
        )

    pair_summaries.sort(key=lambda p: p.risk_score, reverse=True)

    # Compute per-supplier risk score (0-100)
    supplier_scores: dict[str, float] = {}
    for lbl in labels:
        partner_scores = sorted(
            [pair_score_lookup[(lbl, other)] for other in labels if other != lbl],
            reverse=True,
        )
        max_p = partner_scores[0] if partner_scores else 0.0
        extra_partners = sum(s for s in partner_scores[1:] if s >= 30.0)
        s_score = max_p + 0.15 * extra_partners + 0.25 * single_scores.get(lbl, 0.0)
        if not partner_scores:
            s_score = single_scores.get(lbl, 0.0)
        supplier_scores[lbl] = min(100.0, round(s_score, 1))

    # Compute overall tender risk score (0-100)
    if pair_summaries:
        max_pair_score = pair_summaries[0].risk_score
        elevated_rest = [p.risk_score for p in pair_summaries[1:] if p.risk_score >= 30.0]
        breadth_bonus = min(15.0, 0.2 * sum(elevated_rest))
        overall_score = min(100.0, round(max_pair_score + breadth_bonus, 1))
    else:
        overall_score = min(100.0, round(max(supplier_scores.values(), default=0.0), 1))

    overall_level = _risk_level_from_score(overall_score)
    return pair_summaries, supplier_scores, overall_score, overall_level


def _build_summary_text(
    total_suppliers: int,
    total_items: int,
    overall_score: float,
    overall_level: str,
    findings: list[RiskFinding],
    pair_summaries: list[PairRiskSummary],
    supplier_scores: dict[str, float],
) -> str:
    """Generate a clear Chinese executive summary for the analysis report."""
    if total_suppliers == 0:
        return "未提供任何供应商报价数据，无法执行围串标风险分析。"

    high_cnt = sum(1 for f in findings if f.severity == "HIGH")
    med_cnt = sum(1 for f in findings if f.severity == "MEDIUM")
    low_cnt = sum(1 for f in findings if f.severity == "LOW")

    lines = [
        f"本次共分析 {total_suppliers} 家供应商报价数据（对齐清单项 {total_items} 项），"
        f"综合围串标风险评分 {overall_score:.1f}/100，风险等级为【{overall_level}】。",
        f"累计识别风险线索 {len(findings)} 条（高风险 {high_cnt} 条、中风险 {med_cnt} 条、低风险 {low_cnt} 条）。",
    ]

    if total_suppliers == 1:
        lines.append("当前仅包含 1 家供应商报价，已完成单份报价计算合规性检查；开展围串标关联比对至少需要 2 家供应商。")
        return "\n".join(lines)

    suspicious_pairs = [p for p in pair_summaries if p.risk_score >= 30.0]
    if suspicious_pairs:
        lines.append("重点可疑关联供应商组合：")
        for p in suspicious_pairs[:3]:
            reasons = "；".join(p.key_reasons[:3]) if p.key_reasons else "多项指标异常"
            lines.append(
                f"  - {p.supplier_a} ↔ {p.supplier_b}（评分 {p.risk_score:.1f}，{p.risk_level}）：{reasons}"
            )
    else:
        lines.append("两两比对未发现达到中/高风险阈值的围串标关联组合，整体竞争性较为正常。")

    high_suppliers = sorted(
        [(s, sc) for s, sc in supplier_scores.items() if sc >= 30.0],
        key=lambda x: x[1],
        reverse=True,
    )
    if high_suppliers:
        top_str = "、".join(f"{s}({sc:.1f}分)" for s, sc in high_suppliers[:5])
        lines.append(f"需重点核查的供应商：{top_str}。")

    if overall_level == "高风险":
        lines.append(
            "审计建议：建议立即冻结评标或启动异常报价复核，调取相关供应商原始电子文件及投递记录，"
            "核实股权/人员关联，并要求高风险供应商对异常比例、雷同错误及元数据一致性作出书面澄清。"
        )
    elif overall_level == "中风险":
        lines.append(
            "审计建议：建议结合商务标评审，对中风险供应商的报价构成、文件来源及历史投标记录开展补充核验。"
        )
    else:
        lines.append("审计建议：当前样本整体风险较低，建议按常规评标程序推进。")

    return "\n".join(lines)


def analyze_quotes(
    quotes: list[SupplierQuote],
    config: AnalysisConfig | None = None,
) -> AnalysisReport:
    """
    Analyze supplier quotes across 5 collusion & anomaly dimensions.

    Dimensions:
      1. Metadata & file forensics (文件与元数据取证)
      2. Exact matches, fixed ratios & arithmetic patterns (报价雷同与规律性比例)
      3. Shared errors & structural anomalies (错误雷同与结构异常)
      4. Cover bidding & bid rotation (围标与陪标行为模式)
      5. Pairwise risk matrix & overall scoring (综合风险评分)
    """
    cfg = config if config is not None else AnalysisConfig()
    if not quotes:
        return AnalysisReport(
            created_at=datetime.now(),
            total_suppliers=0,
            total_items=0,
            overall_risk_score=0.0,
            overall_risk_level="低风险",
            findings=[],
            pair_summaries=[],
            supplier_scores={},
            quotes=[],
            summary_text="未提供任何供应商报价数据，无法进行围串标风险分析。",
        )

    labels = _build_supplier_labels(quotes)
    ordered_keys, item_map, key_labels = _align_supplier_items(quotes, labels)
    fb = _FindingBuilder()

    # Run all detection dimensions
    if len(quotes) >= 2:
        _analyze_metadata_forensics(quotes, labels, cfg, fb)
        pair_metrics = _analyze_price_patterns(
            quotes, labels, ordered_keys, item_map, key_labels, cfg, fb
        )
    else:
        pair_metrics = {}

    single_scores = _analyze_shared_errors_and_structure(
        quotes, labels, ordered_keys, item_map, key_labels, fb
    )

    if len(quotes) >= 2:
        _analyze_cover_and_rotation(
            quotes, labels, ordered_keys, item_map, key_labels, cfg, fb
        )

    # Sort findings by severity (HIGH > MEDIUM > LOW) then descending score_impact
    sev_order = {"HIGH": 0, "MEDIUM": 1, "LOW": 2}
    fb.findings.sort(key=lambda f: (sev_order.get(f.severity, 3), -f.score_impact))

    pair_summaries, supplier_scores, overall_score, overall_level = (
        _compute_pair_summaries_and_scores(labels, fb.findings, pair_metrics, single_scores)
    )

    summary_text = _build_summary_text(
        total_suppliers=len(quotes),
        total_items=len(ordered_keys),
        overall_score=overall_score,
        overall_level=overall_level,
        findings=fb.findings,
        pair_summaries=pair_summaries,
        supplier_scores=supplier_scores,
    )

    return AnalysisReport(
        created_at=datetime.now(),
        total_suppliers=len(quotes),
        total_items=len(ordered_keys),
        overall_risk_score=overall_score,
        overall_risk_level=overall_level,
        findings=fb.findings,
        pair_summaries=pair_summaries,
        supplier_scores=supplier_scores,
        quotes=quotes,
        summary_text=summary_text,
    )