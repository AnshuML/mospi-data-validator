# MoSPI PLFS Data Validation Agent

Automated validation toolkit for cross-checking MoSPI **PLFS** source Excel workbooks against:
1. **Official MoSPI MCP Server** (`https://mcp.mospi.gov.in/mcp`)
2. **MoSPI PLFS REST API** (`https://api.mospi.gov.in/api/plfs/getData`)
3. **PostgreSQL `.sql` Dump Files** (offline ETL output verification)

Includes automatic **Cross-State Swap Detection** to pinpoint cases where state codes were shuffled during ETL ingestion.

## Setup

```powershell
uv sync --extra dev --python 3.13
```

## Usage

### 1. Validate Excel files against MoSPI MCP (single file or batch folder of 100+ files)

```powershell
uv run mospi-validate validate .\data\ --tolerance 0.1 --excel-out .\reports\audit.xlsx --json-out .\reports\audit.json --html-out .\reports\audit.html
```

### 2. Validate Excel files against a PLFS PostgreSQL `.sql` dump (or 3-way with MoSPI MCP)

```powershell
uv run mospi-validate inspect-sql .\data\plfs_dump.sql
uv run mospi-validate validate .\data\ --sql-dump .\data\plfs_dump.sql --three-way --tolerance 0.1 --excel-out .\reports\sql_audit.xlsx --html-out .\reports\sql_audit.html
```

### 3. Inspect PLFS Indicators & Metadata via MoSPI MCP

```powershell
uv run mospi-validate inspect-mcp --frequency-code 1 --indicator-code 2
```
