# Statistica 13 MCP Server (Python + pywin32 + FastMCP)

Serwer MCP (Model Context Protocol) do automatyzacji **Dell / TIBCO Statistica 13** na Windows z wykorzystaniem `pywin32` (COM), automatyzacji Win32 oraz `FastMCP`.

## Wymagania

- Windows z zainstalowaną **Statistica 13** (`STATISTICA.Application` COM ProgID)
- Python 3.10+
- `fastmcp >= 2.0.0`, `pywin32 >= 306`

## Instalacja

```powershell
git clone https://github.com/jakubix30/statistica-13-mcp.git
cd statistica-13-mcp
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

## Konfiguracja w kliencie MCP (Claude Desktop / Cursor / Antigravity / lazy-mcp)

Zobacz [mcp_config.example.json](mcp_config.example.json).

## Dostępne narzędzia MCP

- **Aplikacja**:
  - `connect_statistica`, `get_status`, `set_visibility`, `quit_statistica`
- **Arkusze (Spreadsheets)**:
  - `list_spreadsheets`, `open_spreadsheet`, `create_spreadsheet`, `get_spreadsheet_info`, `read_spreadsheet_data`, `write_spreadsheet_data`, `save_spreadsheet`, `close_spreadsheet`
- **Analizy i statystyki**:
  - `list_analysis_modules`, `create_analysis`, `compute_descriptive_stats`, `run_descriptive_stats_workbook`, `run_normality_test`, `run_ttest_one_sample`, `run_ttest_independent`, `run_correlation_matrix`, `run_multiple_regression`
- **Kalkulator prawdopodobieństwa (Win32 `WM_COMMAND 10338`)**:
  - `run_probability_calculator` — otwiera i automatyzuje modalne okno *Kalkulatora prawdopodobieństwa* (18 rozkładów, obliczanie $X$ z $p$ / $p$ z $X$, tryb dwustronny / $1-p$, opcjonalny zrzut samego okna do PNG, parametr `close_after=False` pozostawiający okno otwarte)
- **Makra SVB i wyrażenia**:
  - `run_svb_macro`, `evaluate_expression`
- **Skoroszyty, wykresy i raporty**:
  - `list_workbooks`, `list_graphs`, `list_reports`, `export_graph`, `save_workbook`, `list_supported_formats`

## Polskie znaki w Windows 11 z włączonym *Beta: UTF-8* (`ACP=65001`)

Jeśli w systemie Windows jest włączona opcja *Beta: Użyj formatu Unicode UTF-8 dla obsługi języków na całym świecie*, Statistica 13 może wyświetlać uszkodzone polskie znaki. Dostępny jest dedykowany mod Windhawk (`statistica-cp1250-fix`):

- Gist: https://gist.github.com/jakubix30/832c488f125e802c11ead34b09649f35
