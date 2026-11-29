"""Core data models for the Bid Collusion Analyzer."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from typing import Any, Literal, Optional


@dataclass
class FileMetadata:
    """Extracted workbook and author metadata for a supplier quote."""

    file_path: str
    file_name: str
    supplier_name: str = ""
    author: str = ""
    last_modified_by: str = ""
    company: str = ""
    created_time: Optional[datetime] = None
    modified_time: Optional[datetime] = None
    title: str = ""
    revision: str = ""
    sha256: str = ""
    custom_props: dict[str, Any] = field(default_factory=dict)
    style_signature: str = ""
    formula_count: int = 0
    hardcoded_total_count: int = 0
    error_cells: list[str] = field(default_factory=list)


@dataclass
class QuoteItem:
    """Single line item in a supplier quotation."""

    row_index: int
    item_code: str = ""
    item_name: str = ""
    spec: str = ""
    unit: str = ""
    quantity: Optional[float] = None
    unit_price: Optional[float] = None
    total_price: Optional[float] = None
    raw_total_formula: Optional[str] = None
    remark: str = ""
    calc_mismatch: bool = False
    has_formula: bool = False


@dataclass
class SupplierQuote:
    """Normalized quotation data for one supplier."""

    supplier_id: str
    supplier_name: str
    metadata: FileMetadata
    items: list[QuoteItem] = field(default_factory=list)
    declared_total: Optional[float] = None
    computed_total: float = 0.0
    sheet_name: str = ""


@dataclass
class RiskFinding:
    """Detected collusion or anomaly risk finding."""

    finding_id: str
    category: str
    severity: Literal["HIGH", "MEDIUM", "LOW"]
    score_impact: float
    title: str
    description: str
    involved_suppliers: list[str] = field(default_factory=list)
    evidence: list[dict[str, Any]] = field(default_factory=list)
    recommendation: str = ""


@dataclass
class PairRiskSummary:
    """Pairwise risk comparison metrics between two suppliers."""

    supplier_a: str
    supplier_b: str
    risk_score: float
    risk_level: str
    common_items: int = 0
    exact_price_matches: int = 0
    price_correlation: float = 0.0
    ratio_mean: Optional[float] = None
    ratio_cv: Optional[float] = None
    findings_count: int = 0
    key_reasons: list[str] = field(default_factory=list)


@dataclass
class AnalysisConfig:
    """Configurable thresholds for collusion detection algorithms."""

    ratio_tolerance: float = 0.015
    min_ratio_items: int = 3
    exact_match_min_items: int = 2
    timestamp_window_minutes: int = 60
    high_corr_threshold: float = 0.985
    cover_bid_margin_max: float = 0.08


@dataclass
class AnalysisReport:
    """Complete collusion analysis report across all suppliers."""

    created_at: datetime = field(default_factory=datetime.now)
    total_suppliers: int = 0
    total_items: int = 0
    overall_risk_score: float = 0.0
    overall_risk_level: str = "LOW"
    findings: list[RiskFinding] = field(default_factory=list)
    pair_summaries: list[PairRiskSummary] = field(default_factory=list)
    supplier_scores: dict[str, float] = field(default_factory=dict)
    quotes: list[SupplierQuote] = field(default_factory=list)
    summary_text: str = ""