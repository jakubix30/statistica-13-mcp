# Statistica 13 MCP Server (Python + pywin32 + FastMCP)

Serwer MCP (Model Context Protocol) do automatyzacji **Dell / TIBCO Statistica 13** w Pythonie z wykorzystaniem `pywin32` (COM) oraz `FastMCP`.

## Wymagania

- Windows z zainstalowaną **Statistica 13** (`STATISTICA.Application` COM ProgID)
- Python 3.10+
- `fastmcp`, `pywin32`

## Instalacja

```powershell
cd D:\Projects\statistica-13-mcp
python -m venv .venv
.\.venv\Scripts\pip.exe install -e .
```

## Uruchomienie

```powershell
.\.venv\Scripts\statistica-mcp.exe
```

Lub bezpośrednio przez Pythona:

```powershell
.\.venv\Scripts\python.exe -m statistica_mcp.server
```

## Konfiguracja w kliencie MCP (np. Claude Desktop / Cursor / Antigravity)

Zobacz [mcp_config.example.json](mcp_config.example.json).

## Dostępne narzędzia MCP

- **Aplikacja**: `connect_statistica`, `get_status`, `set_visibility`, `quit_statistica`
- **Arkusze (Spreadsheets)**: `list_spreadsheets`, `open_spreadsheet`, `create_spreadsheet`, `get_spreadsheet_info`, `read_spreadsheet_data`, `write_spreadsheet_data`, `save_spreadsheet`, `close_spreadsheet`
- **Analizy i statystyki**: `list_analysis_modules`, `create_analysis`, `compute_descriptive_stats`
- **Makra SVB i wyrażenia**: `run_svb_macro`, `evaluate_expression`
- **Skoroszyty, wykresy i raporty**: `list_workbooks`, `list_graphs`, `list_reports`, `export_graph`, `save_workbook`, `list_supported_formats`
