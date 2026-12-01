"""Single source of truth for the analysis cohort.

Analysis cohort = adults (age >= 18) with a record in the study database. In
revision f the 23 participants younger than 18 were briefly pooled with the
adults (commit f6f99d7) and then excluded again by PI decision (26 Oct 2026):
children and adolescents are a different population for mastication.
Swallowing / coordination analyses additionally require at least one detected
swallow.
"""
from __future__ import annotations

import pandas as pd

ADULT_MIN_AGE = 18


def analysis_cohort(df: pd.DataFrame) -> pd.DataFrame:
    """Adults (age >= 18) with a database record."""
    return df[df["age"] >= ADULT_MIN_AGE].copy()


def analysis_cohort_valid_swallow(df: pd.DataFrame) -> pd.DataFrame:
    """Cohort participants with at least one detected swallow (swallowing/coordination)."""
    d = analysis_cohort(df)
    return d[d["valid_swallow"]].copy()


# names used by the archived builders
adults = analysis_cohort
adults_valid_swallow = analysis_cohort_valid_swallow
