# SAP-BI-Tools
Tools to support SAP development

## SAP Cost Centre Hierarchy
SAP Analytics Cloud (SAC) exports can need cleaning before they are useful for reporting. Cost centre codes, descriptions and reporting groups may sit in separate tables, leaving analysts to piece the hierarchy together manually. [cost_centre_hierarchy.py](cost_centre_hierarchy.py) automates that work and produces tables you can reuse each time you receive a new export.

### Run from the command line
From the project folder, run:

python -m pip install -r requirements.txt
python cost_centre_hierarchy.py --input SAP_Mock_Export.xlsx

### Outputs

The script saves each table in the `output/` folder as both CSV and Parquet.

| Table | What you can use it for |
|---|---|
| `current` | Group spend by the latest cost centre hierarchy. |
| `history` | Report against the hierarchy recorded for an earlier date. |
| `hierarchy_changes` | See which cost centres were added, moved, renamed or removed between exports. |

Open the CSV files in Excel to inspect the results, or load the Parquet files into Power BI Desktop or a Fabric Lakehouse for reporting.
