"""
fieldMap_sheet3.py
FIELD_MAP for 'Revenue by Department' (Sheet 3).
Single period (Q2-26 / May-2026) — each department gets a thousands
placeholder and a full-SAR placeholder. Comments show current values.
"""

FIELD_MAP_REVENUE_DEPT = [
    {"department": "OBGYN", "placeholder_thousands": "REV-OBGYN-THOUSANDS", "placeholder_sar": "REV-OBGYN-SAR"},  # thousands=1,000, sar=1,000,000
    {"department": "Internal Medicine", "placeholder_thousands": "REV-INTERNAL_MEDICINE-THOUSANDS", "placeholder_sar": "REV-INTERNAL_MEDICINE-SAR"},  # thousands=5,430, sar=5,430,000
    {"department": "Pediatrics & Neonatology", "placeholder_thousands": "REV-PEDIATRICS_NEONATOLOGY-THOUSANDS", "placeholder_sar": "REV-PEDIATRICS_NEONATOLOGY-SAR"},  # thousands=700, sar=700,000
    {"department": "Cardiology & Vascular", "placeholder_thousands": "REV-CARDIOLOGY_VASCULAR-THOUSANDS", "placeholder_sar": "REV-CARDIOLOGY_VASCULAR-SAR"},  # thousands=5,400, sar=5,400,000
    {"department": "Emergency Department", "placeholder_thousands": "REV-EMERGENCY_DEPARTMENT-THOUSANDS", "placeholder_sar": "REV-EMERGENCY_DEPARTMENT-SAR"},  # thousands=9,001, sar=9,001,000
    {"department": "General Surgery", "placeholder_thousands": "REV-GENERAL_SURGERY-THOUSANDS", "placeholder_sar": "REV-GENERAL_SURGERY-SAR"},  # thousands=3,200, sar=3,200,000
    {"department": "Ophthalmology", "placeholder_thousands": "REV-OPHTHALMOLOGY-THOUSANDS", "placeholder_sar": "REV-OPHTHALMOLOGY-SAR"},  # thousands=2,000, sar=2,000,000
    {"department": "Pulmonology", "placeholder_thousands": "REV-PULMONOLOGY-THOUSANDS", "placeholder_sar": "REV-PULMONOLOGY-SAR"},  # thousands=1,200, sar=1,200,000
    {"department": "Orthopedics", "placeholder_thousands": "REV-ORTHOPEDICS-THOUSANDS", "placeholder_sar": "REV-ORTHOPEDICS-SAR"},  # thousands=890, sar=890,000
    {"department": "ENT", "placeholder_thousands": "REV-ENT-THOUSANDS", "placeholder_sar": "REV-ENT-SAR"},  # thousands=1,118, sar=1,118,000
    {"department": "Dental", "placeholder_thousands": "REV-DENTAL-THOUSANDS", "placeholder_sar": "REV-DENTAL-SAR"},  # thousands=941, sar=941,000
    {"department": "Neurology", "placeholder_thousands": "REV-NEUROLOGY-THOUSANDS", "placeholder_sar": "REV-NEUROLOGY-SAR"},  # thousands=872, sar=872,000
    {"department": "Rheumatology", "placeholder_thousands": "REV-RHEUMATOLOGY-THOUSANDS", "placeholder_sar": "REV-RHEUMATOLOGY-SAR"},  # thousands=824, sar=824,000
    {"department": "Urology", "placeholder_thousands": "REV-UROLOGY-THOUSANDS", "placeholder_sar": "REV-UROLOGY-SAR"},  # thousands=823, sar=823,000
    {"department": "Neurosurgery", "placeholder_thousands": "REV-NEUROSURGERY-THOUSANDS", "placeholder_sar": "REV-NEUROSURGERY-SAR"},  # thousands=539, sar=539,000
    {"department": "Plastic Surgery", "placeholder_thousands": "REV-PLASTIC_SURGERY-THOUSANDS", "placeholder_sar": "REV-PLASTIC_SURGERY-SAR"},  # thousands=343, sar=343,000
    {"department": "Psychiatry", "placeholder_thousands": "REV-PSYCHIATRY-THOUSANDS", "placeholder_sar": "REV-PSYCHIATRY-SAR"},  # thousands=25, sar=25,000
    {"department": "Nephrology", "placeholder_thousands": "REV-NEPHROLOGY-THOUSANDS", "placeholder_sar": "REV-NEPHROLOGY-SAR"},  # thousands=4, sar=4,000
    {"department": "Nutrition", "placeholder_thousands": "REV-NUTRITION-THOUSANDS", "placeholder_sar": "REV-NUTRITION-SAR"},  # thousands=1, sar=1,000
]

# Grand total across all departments
TOTAL_FIELD_MAP = {
    "placeholder_thousands": "REV-TOTAL-THOUSANDS",  # 34,311
    "placeholder_sar": "REV-TOTAL-SAR",  # 34,311,000
}