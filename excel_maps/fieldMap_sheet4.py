"""
fieldMap_sheet4.py
FIELD_MAP for 'Conversion OP-Diagnostics' (Sheet 4).
Covers Laboratory + Radiology across all 3 periods, plus the
Blended average row. Comments show current values for verification.
"""

FIELD_MAP_CONVERSION = [
    {"area": "Laboratory", "period": "Q2-25", "placeholder": "CONV-LABORATORY-Q225"},  # 25.6%
    {"area": "Laboratory", "period": "Q2-26", "placeholder": "CONV-LABORATORY-Q226"},  # 25.0%
    {"area": "Laboratory", "period": "Q1-26", "placeholder": "CONV-LABORATORY-Q126"},  # 28.0%
    {"area": "Radiology", "period": "Q2-25", "placeholder": "CONV-RADIOLOGY-Q225"},  # 21.3%
    {"area": "Radiology", "period": "Q2-26", "placeholder": "CONV-RADIOLOGY-Q226"},  # 27.0%
    {"area": "Radiology", "period": "Q1-26", "placeholder": "CONV-RADIOLOGY-Q126"},  # 25.0%
]

# Blended average row (across Laboratory + Radiology, per period)
BLENDED_FIELD_MAP = [
    {"period": "Q2-25", "placeholder": "CONV-BLENDED-Q225"},  # 23.4%
    {"period": "Q2-26", "placeholder": "CONV-BLENDED-Q226"},  # 26.0%
    {"period": "Q1-26", "placeholder": "CONV-BLENDED-Q126"},  # 26.5%
]