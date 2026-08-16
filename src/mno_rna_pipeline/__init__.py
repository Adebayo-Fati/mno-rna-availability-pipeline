"""mno_rna_pipeline — Generic MNO RNA (Radio Network Availability) ETL pipeline.

Daily ETL from raw vendor Excel exports into a Postgres star schema, plus a
report builder that writes the results into a live Excel tracker workbook.
See the top-level README for architecture and usage.
"""

__version__ = "0.1.0"
