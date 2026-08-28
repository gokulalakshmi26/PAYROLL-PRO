"""
payroll_pipeline.py
====================
Hard-sequenced payroll orchestrator that enforces the mandatory execution
order for this payroll system:

    14 Footing Components
        --> Inclusion Calculation
        --> Exclusion Calculation
        --> Gross = Inclusion + Exclusion
        --> Deductions
        --> Net Salary = Gross - Total Deductions

CRITICAL RULE (enforced, not just documented)
----------------------------------------------
Inclusion/Exclusion must NOT be calculated while any applicable footing
component is still pending. Gross must NOT be calculated before both
Inclusion and Exclusion exist. Net Salary must NOT be calculated before
Gross and Deductions exist. Every `calculate_*` method below checks this
and raises `PayrollSequenceError` instead of silently computing a
partially-processed value.

Why this is a separate module
------------------------------
The existing engine (Modules/module_6_pfmode.py: `calculate_payroll_components`
+ `process_payroll_task`) already computes Old/New Inclusion, Old/New
Exclusion, Gross-up, Gross Amount and Net Salary per employee, and it
already builds a `component_summary` of which footing components ran.
But that summary is assembled *after* the Gross/Net numbers are already
computed (see the `_mark_completed(...)` calls near the end of
`process_payroll_task`) -- it reports what happened, it does not gate
what is allowed to happen. This module adds that missing hard gate as a
standalone, non-invasive wrapper: it does not import, call, or modify
app.py, module_8_runpayroll.py, or module_6_pfmode.py, so nothing in the
running app changes by adding this file. Integrating it (having Run
Payroll call through this pipeline instead of / in addition to today's
direct calculation) is a separate, deliberate step for whoever wires it
in.

Typical usage
-------------
    from payroll_pipeline import PayrollPipeline, FootingStage

    pipeline = PayrollPipeline(monthly_df)

    pipeline.run_stage(FootingStage.NEW_HIRE, my_new_hire_handler)
    pipeline.run_stage(FootingStage.TRANSFER, my_transfer_handler)
    pipeline.run_stage(FootingStage.PROMOTION, my_promotion_handler)
    pipeline.run_stage(FootingStage.INCREMENT, my_increment_handler)
    pipeline.run_stage(FootingStage.EMPLOYEE_SEPARATION, my_separation_handler)
    pipeline.run_stage(FootingStage.LOP, my_lop_handler)
    pipeline.mark_not_applicable(FootingStage.LOP_REVERSAL, "no reversal file this cycle")
    pipeline.run_stage(FootingStage.OVERTIME, my_overtime_handler)
    pipeline.run_stage(FootingStage.SALES_COMMISSION, my_commission_handler)
    pipeline.run_stage(FootingStage.BONUS, my_bonus_handler)
    pipeline.mark_not_applicable(FootingStage.NEW_DEDUCTION, "no new deduction file this cycle")
    pipeline.run_stage(FootingStage.PF, my_pf_handler)
    pipeline.run_stage(FootingStage.VPF, my_vpf_handler)
    pipeline.run_stage(FootingStage.SALARY_HOLD, my_salary_hold_handler)

    pipeline.calculate_inclusion()
    pipeline.calculate_exclusion()
    pipeline.calculate_gross()
    pipeline.calculate_deductions()
    pipeline.calculate_net_salary()

    result_df = pipeline.df
"""

from __future__ import annotations

import logging
from enum import Enum
from typing import Callable, Dict, Iterable, List, Optional

import pandas as pd

logger = logging.getLogger(__name__)


# ---------------------------------------------------------------------------
# 1. The 14 footing components, in the exact mandatory hierarchical order.
#    Declaration order IS the enforced order -- do not reorder this enum.
# ---------------------------------------------------------------------------

class FootingStage(str, Enum):
    NEW_HIRE = "New Hire"
    TRANSFER = "Transfer"
    PROMOTION = "Promotion"
    INCREMENT = "Increment"
    EMPLOYEE_SEPARATION = "Employee Separation"
    LOP = "LOP"
    LOP_REVERSAL = "LOP Reversal"
    OVERTIME = "Overtime"
    SALES_COMMISSION = "Sales Commission"
    BONUS = "Bonus"
    NEW_DEDUCTION = "New Deduction"
    PF = "PF"
    VPF = "VPF"
    SALARY_HOLD = "Salary Hold"


FOOTING_ORDER: List[FootingStage] = list(FootingStage)


# Documentation-only pointer to where each stage is actually implemented
# today in this codebase. Nothing in this file calls these -- wiring the
# real call (with its own file/DB/session context) is the integrator's
# job via `run_stage(stage, handler, ...)`.
FOOTING_STAGE_REFERENCE: Dict[FootingStage, str] = {
    FootingStage.NEW_HIRE: "Modules/new_hire_processing.py: process_new_hires_master_update(master_df, newhire_df)",
    FootingStage.TRANSFER: "transfer_4.py: process_transfer_master(transfer_file_content, master_df, code_column)",
    FootingStage.PROMOTION: "promotion_4.py: process_promotion_master(...) + apply_promotion_to_monthly(...)",
    FootingStage.INCREMENT: "increment_4.py: process_increment_master(...) + apply_increment_to_monthly(...)",
    FootingStage.EMPLOYEE_SEPARATION: "employee_separation_4.py: process_employee_separation_master(separation_df, master_df, id_col_master)",
    FootingStage.LOP: "lop_processing_with_validation.py: apply_provided_lop_logic(wage_sheet, attendance)",
    FootingStage.LOP_REVERSAL: "Modules/module_6_pfmode.py: calculate_payroll_components(..., lop_reversal_days=...)",
    FootingStage.OVERTIME: "Modules/module_7_uploadattendance.py + ot_file handling in Modules/module_6_pfmode.py",
    FootingStage.SALES_COMMISSION: "sales_commission_4.py: calculate_sales_commission(...) / apply_commission_to_master_dataframe(...)",
    FootingStage.BONUS: "Modules/bonus_logic.py: calculate_bonus(wage_sheet_df, bonus_df, bonus_choice, bonus_percentage)",
    FootingStage.NEW_DEDUCTION: "other_deductions file handling in Modules/module_6_pfmode.py / Modules/module_8_runpayroll.py",
    FootingStage.PF: "lop_processing_with_validation.py: calculate_pf_amount(basic_pay, pf_rate, mode); Modules/module_6_pfmode.py: resolve_pf_mode / calculate_payroll_components",
    FootingStage.VPF: "vpf_4.py: process_vpf(vpf_file_content, master_df, monthly_file_content, master_code_column)",
    FootingStage.SALARY_HOLD: "salary_hold file / manual_holds handling in Modules/module_6_pfmode.py",
}


class StageStatus(str, Enum):
    PENDING = "PENDING"
    COMPLETED = "COMPLETED"
    NOT_APPLICABLE = "NOT_APPLICABLE"   # explicitly skipped for this run (no file/data supplied)


class DownstreamStage(str, Enum):
    INCLUSION = "Inclusion"
    EXCLUSION = "Exclusion"
    GROSS = "Gross"
    DEDUCTIONS = "Deductions"
    NET_SALARY = "Net Salary"


DOWNSTREAM_ORDER: List[DownstreamStage] = list(DownstreamStage)


class PayrollSequenceError(RuntimeError):
    """Raised when a stage is attempted before its prerequisites are resolved.

    This is the "hard dependency" the spec requires:
    Footing Components must be completed -> then Inclusion/Exclusion can run.
    Inclusion + Exclusion -> Gross.
    Gross - Total Deductions -> Net Salary.
    """


# ---------------------------------------------------------------------------
# 2. Column resolution helpers (self-contained; mirrors the alias-matching
#    convention already used across this codebase, e.g.
#    Modules/module_4_monthlques.py: find_matching_column /
#    Modules/module_6_pfmode.py: resolve_numeric_column).
# ---------------------------------------------------------------------------

def _find_column(columns: Iterable[str], aliases: Iterable[str]) -> Optional[str]:
    """Return the first column whose normalized name matches one of `aliases`."""
    normalized_lookup = {str(c).strip().lower(): c for c in columns}
    for alias in aliases:
        key = str(alias).strip().lower()
        if key in normalized_lookup:
            return normalized_lookup[key]
    return None


def _resolve_numeric(df: pd.DataFrame, aliases: Iterable[str]) -> pd.Series:
    """Best-effort numeric Series for the first matching alias, else all-zero."""
    col = _find_column(df.columns, aliases)
    if col is None:
        return pd.Series(0.0, index=df.index)
    return pd.to_numeric(df[col], errors="coerce").fillna(0.0)


# Default header aliases for each Inclusion component. Override per-run via
# `calculate_inclusion(column_aliases=...)` if your sheet uses other names.
DEFAULT_INCLUSION_ALIASES: Dict[str, List[str]] = {
    "Basic Pay": ["basic pay", "basic salary", "fixed basic 51%", "basic"],
    "Dearness Allowance": ["dearness allowance", "da", "fixed da"],
    "Other Allowance": ["other allowance", "other allowances", "fixed other allowance"],
    "LTA": ["lta", "leave travel allowance"],
    "Leave Encashment": ["leave encashment"],
    "Daily Allowance": ["daily allowance"],
}

# Default header aliases for each Exclusion component (Sec. 2(b) Payment of
# Wages Act style exclusions, per the spec).
DEFAULT_EXCLUSION_ALIASES: Dict[str, List[str]] = {
    "Statutory Bonus": ["statutory bonus", "bonus amount", "bonus"],
    "Value of House Accommodation": ["value of house accommodation", "house accommodation"],
    "Employer PF Contribution": ["employer pf contribution", "employer pf", "company pf contribution", "pf amount"],
    "Conveyance Allowance": ["conveyance allowance"],
    "Special Expenses": ["sum paid to defray special expenses", "special expenses"],
    "HRA": ["house rent allowance (hra)", "hra", "fixed hra"],
    "Award/Settlement": ["award/settlement", "award", "settlement"],
    "Overtime Allowance": ["overtime allowance", "ot pay", "ot amount", "overtime amount"],
    "Commission": ["commission amount", "commission", "sales commission"],
    "Gratuity": ["gratuity"],
    "Retrenchment/Retirement/Ex Gratia": [
        "retrenchment compensation", "retirement benefit", "ex gratia", "ex-gratia",
    ],
}

# Default header aliases for Deduction components.
DEFAULT_DEDUCTION_ALIASES: Dict[str, List[str]] = {
    "VPF": ["vpf amount", "vpf"],
    "Employer PF / Company Contribution": ["employer pf contribution", "employer pf", "company pf contribution"],
    "Employee-Specific Deductions": ["employee deduction", "employee specific deduction"],
    "Loan/Recovery": ["loan amount", "recovery amount", "loan/recovery"],
    "Other Deductions": ["other deductions", "new deduction", "new deduction amount"],
}


# ---------------------------------------------------------------------------
# 3. The pipeline itself.
# ---------------------------------------------------------------------------

class PayrollPipeline:
    """Sequenced, gated payroll calculation pipeline for one payroll run.

    `df` is the running employee-level table. Footing-stage handlers receive
    the current `df` and must return the (possibly updated) DataFrame; the
    pipeline stores whatever they return as the new `df`, so each stage sees
    the cumulative effect of every prior stage -- exactly the "final values
    produced after all applicable footing components have been processed"
    requirement for Inclusion.
    """

    def __init__(self, df: pd.DataFrame):
        if df is None:
            raise ValueError("PayrollPipeline requires an initial DataFrame (may be empty, not None).")
        self.df: pd.DataFrame = df
        self._footing_status: Dict[FootingStage, StageStatus] = {
            stage: StageStatus.PENDING for stage in FOOTING_ORDER
        }
        self._downstream_status: Dict[DownstreamStage, StageStatus] = {
            stage: StageStatus.PENDING for stage in DOWNSTREAM_ORDER
        }
        self._footing_notes: Dict[FootingStage, str] = {}

    # -- Footing stage execution -------------------------------------------------

    def _assert_stage_order(self, stage: FootingStage) -> None:
        """A stage may only run once every stage before it in FOOTING_ORDER is resolved."""
        idx = FOOTING_ORDER.index(stage)
        unresolved_predecessors = [
            s for s in FOOTING_ORDER[:idx]
            if self._footing_status[s] == StageStatus.PENDING
        ]
        if unresolved_predecessors:
            names = ", ".join(s.value for s in unresolved_predecessors)
            raise PayrollSequenceError(
                f"Cannot process footing stage '{stage.value}' -- earlier stage(s) in the "
                f"mandatory order are still pending: {names}. Complete or explicitly mark "
                f"them not-applicable first."
            )

    def run_stage(
        self,
        stage: FootingStage,
        handler: Callable[[pd.DataFrame], pd.DataFrame],
        *,
        note: str = "",
    ) -> pd.DataFrame:
        """Execute one footing stage's handler and mark it COMPLETED.

        `handler(df) -> df` performs the actual footing-component logic
        (typically a thin wrapper around the existing function referenced in
        FOOTING_STAGE_REFERENCE[stage]) and returns the updated DataFrame.
        """
        if not isinstance(stage, FootingStage):
            raise TypeError(f"stage must be a FootingStage, got {type(stage)!r}")
        self._assert_stage_order(stage)

        logger.info("Running footing stage: %s", stage.value)
        result = handler(self.df)
        if not isinstance(result, pd.DataFrame):
            raise TypeError(
                f"Footing stage '{stage.value}' handler must return a DataFrame, got {type(result)!r}"
            )
        self.df = result
        self._footing_status[stage] = StageStatus.COMPLETED
        if note:
            self._footing_notes[stage] = note
        return self.df

    def mark_not_applicable(self, stage: FootingStage, reason: str) -> None:
        """Explicitly resolve a footing stage as not applicable for this run
        (e.g. no New Deduction file was uploaded this cycle). This still
        counts as "resolved" for sequencing purposes -- it is the pipeline
        equivalent of the existing `_mark_completed(..., condition)` pattern
        in Modules/module_6_pfmode.py, made explicit instead of implicit.
        """
        if not isinstance(stage, FootingStage):
            raise TypeError(f"stage must be a FootingStage, got {type(stage)!r}")
        self._assert_stage_order(stage)
        self._footing_status[stage] = StageStatus.NOT_APPLICABLE
        self._footing_notes[stage] = reason
        logger.info("Footing stage marked not applicable: %s (%s)", stage.value, reason)

    @property
    def all_footing_resolved(self) -> bool:
        return all(status != StageStatus.PENDING for status in self._footing_status.values())

    def pending_footing_stages(self) -> List[FootingStage]:
        return [s for s, status in self._footing_status.items() if status == StageStatus.PENDING]

    def _require_footing_complete(self, for_stage_name: str) -> None:
        pending = self.pending_footing_stages()
        if pending:
            names = ", ".join(s.value for s in pending)
            raise PayrollSequenceError(
                f"Cannot calculate {for_stage_name} -- {len(pending)} of the 14 footing "
                f"component(s) are still pending: {names}. All 14 footing components must "
                f"be COMPLETED or explicitly marked NOT_APPLICABLE before {for_stage_name} "
                f"may run."
            )

    def _require_downstream(self, prerequisite: DownstreamStage, for_stage_name: str) -> None:
        if self._downstream_status[prerequisite] != StageStatus.COMPLETED:
            raise PayrollSequenceError(
                f"Cannot calculate {for_stage_name} -- '{prerequisite.value}' has not been "
                f"calculated yet. Do not skip, reorder, or prematurely execute a stage."
            )

    # -- Downstream calculations ---------------------------------------------

    def calculate_inclusion(
        self,
        column_aliases: Optional[Dict[str, List[str]]] = None,
        output_column: str = "Inclusion",
    ) -> pd.DataFrame:
        """Inclusion = Basic Pay + Dearness Allowance + Other Allowance + LTA
        + Leave Encashment + Daily Allowance.

        Uses the final `self.df` values, i.e. only after all 14 footing
        components have run (or been marked not applicable).
        """
        self._require_footing_complete("Inclusion")

        aliases = column_aliases or DEFAULT_INCLUSION_ALIASES
        components = {name: _resolve_numeric(self.df, alias_list) for name, alias_list in aliases.items()}

        inclusion = pd.Series(0.0, index=self.df.index)
        for series in components.values():
            inclusion = inclusion.add(series, fill_value=0.0)

        self.df[output_column] = inclusion
        self._downstream_status[DownstreamStage.INCLUSION] = StageStatus.COMPLETED
        logger.info("Inclusion calculated for %d row(s).", len(self.df))
        return self.df

    def calculate_exclusion(
        self,
        column_aliases: Optional[Dict[str, List[str]]] = None,
        output_column: str = "Exclusion",
    ) -> pd.DataFrame:
        """Exclusion = sum of all applicable exclusion components that are
        actually present in the data (Statutory Bonus, Value of House
        Accommodation, Employer PF/pension contribution, Conveyance
        Allowance, special-expenses reimbursements, HRA, Award/Settlement
        remuneration, Overtime Allowance, Commission, Gratuity,
        Retrenchment/Retirement/Ex Gratia payments).

        Only components whose column is actually found contribute; missing
        components contribute 0, matching "only applicable and available
        values should be included."
        """
        self._require_footing_complete("Exclusion")
        self._require_downstream(DownstreamStage.INCLUSION, "Exclusion")

        aliases = column_aliases or DEFAULT_EXCLUSION_ALIASES
        applicable = {
            name: _find_column(self.df.columns, alias_list)
            for name, alias_list in aliases.items()
        }
        components = {
            name: _resolve_numeric(self.df, alias_list)
            for name, alias_list in aliases.items()
            if applicable[name] is not None
        }

        exclusion = pd.Series(0.0, index=self.df.index)
        for series in components.values():
            exclusion = exclusion.add(series, fill_value=0.0)

        self.df[output_column] = exclusion
        self._downstream_status[DownstreamStage.EXCLUSION] = StageStatus.COMPLETED
        logger.info(
            "Exclusion calculated for %d row(s) using applicable components: %s",
            len(self.df), ", ".join(components.keys()) or "(none found)",
        )
        return self.df

    def calculate_gross(self, output_column: str = "Gross") -> pd.DataFrame:
        """Gross = Inclusion + Exclusion. Requires both to already exist."""
        self._require_footing_complete("Gross")
        self._require_downstream(DownstreamStage.INCLUSION, "Gross")
        self._require_downstream(DownstreamStage.EXCLUSION, "Gross")

        self.df[output_column] = self.df["Inclusion"].add(self.df["Exclusion"], fill_value=0.0)
        self._downstream_status[DownstreamStage.GROSS] = StageStatus.COMPLETED
        logger.info("Gross calculated for %d row(s).", len(self.df))
        return self.df

    def calculate_deductions(
        self,
        column_aliases: Optional[Dict[str, List[str]]] = None,
        output_column: str = "Total Deductions",
    ) -> pd.DataFrame:
        """Total Deductions = sum of applicable deduction amounts (VPF,
        employer PF/company contribution where the payroll design deducts
        it, employee-specific deductions, loan/recovery amounts, and any
        other configured deduction). Requires Gross to already exist.
        """
        self._require_footing_complete("Deductions")
        self._require_downstream(DownstreamStage.GROSS, "Deductions")

        aliases = column_aliases or DEFAULT_DEDUCTION_ALIASES
        applicable = {
            name: _find_column(self.df.columns, alias_list)
            for name, alias_list in aliases.items()
        }
        components = {
            name: _resolve_numeric(self.df, alias_list)
            for name, alias_list in aliases.items()
            if applicable[name] is not None
        }

        total_deductions = pd.Series(0.0, index=self.df.index)
        for series in components.values():
            total_deductions = total_deductions.add(series, fill_value=0.0)

        self.df[output_column] = total_deductions
        self._downstream_status[DownstreamStage.DEDUCTIONS] = StageStatus.COMPLETED
        logger.info(
            "Deductions calculated for %d row(s) using applicable components: %s",
            len(self.df), ", ".join(components.keys()) or "(none found)",
        )
        return self.df

    def calculate_net_salary(self, output_column: str = "Net Salary") -> pd.DataFrame:
        """Net Salary = Gross - Total Deductions. Requires Gross and
        Deductions to already exist -- the last stage in the mandatory flow.
        """
        self._require_footing_complete("Net Salary")
        self._require_downstream(DownstreamStage.GROSS, "Net Salary")
        self._require_downstream(DownstreamStage.DEDUCTIONS, "Net Salary")

        self.df[output_column] = self.df["Gross"].subtract(self.df["Total Deductions"], fill_value=0.0)
        self._downstream_status[DownstreamStage.NET_SALARY] = StageStatus.COMPLETED
        logger.info("Net Salary calculated for %d row(s).", len(self.df))
        return self.df

    def run_full_calculation(
        self,
        inclusion_aliases: Optional[Dict[str, List[str]]] = None,
        exclusion_aliases: Optional[Dict[str, List[str]]] = None,
        deduction_aliases: Optional[Dict[str, List[str]]] = None,
    ) -> pd.DataFrame:
        """Convenience helper: run Inclusion -> Exclusion -> Gross ->
        Deductions -> Net Salary in the mandatory order. Raises
        PayrollSequenceError immediately if any footing stage is still
        pending, rather than partially computing anything.
        """
        self.calculate_inclusion(inclusion_aliases)
        self.calculate_exclusion(exclusion_aliases)
        self.calculate_gross()
        self.calculate_deductions(deduction_aliases)
        self.calculate_net_salary()
        return self.df

    # -- Reporting -------------------------------------------------------------

    def status_report(self) -> Dict[str, object]:
        """Machine-readable snapshot of every stage's status, for logging /
        auditing (this is the true, gating version of the post-hoc
        `component_summary` currently built in
        Modules/module_6_pfmode.py's `process_payroll_task`).
        """
        return {
            "footing_components": {
                stage.value: {
                    "status": status.value,
                    "note": self._footing_notes.get(stage, ""),
                }
                for stage, status in self._footing_status.items()
            },
            "all_footing_resolved": self.all_footing_resolved,
            "downstream": {
                stage.value: status.value for stage, status in self._downstream_status.items()
            },
        }
