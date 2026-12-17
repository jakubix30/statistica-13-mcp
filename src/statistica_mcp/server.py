"""FastMCP server for TIBCO/Dell Statistica 13."""

from __future__ import annotations

from typing import Any

from fastmcp import FastMCP

from .com_client import StatisticaClient
from .constants import ANALYSIS_MODULES, FILE_FORMATS
from .prob_calc import run_probability_calculator as _run_prob_calc

mcp = FastMCP(
    name="statistica-13-mcp",
    instructions=(
        "MCP server for automating TIBCO/Dell Statistica 13 via COM (pywin32). "
        "Use connect_statistica or open_spreadsheet to begin working with data, "
        "list_analysis_modules to discover available statistical modules, and "
        "run_svb_macro for custom Statistica Visual Basic automation."
    ),
)

_client = StatisticaClient()


@mcp.tool()
def connect_statistica(
    visible: bool = True, attach_existing: bool = True
) -> dict[str, Any]:
    """Connect to a running Statistica 13 instance or launch a new one."""
    return _client.connect(visible=visible, attach_existing=attach_existing)


@mcp.tool()
def get_status() -> dict[str, Any]:
    """Get Statistica 13 application status, version, and open document counts."""
    return _client.get_status()


@mcp.tool()
def set_visibility(visible: bool) -> dict[str, Any]:
    """Show or hide the Statistica 13 application window."""
    return _client.set_visibility(visible=visible)


@mcp.tool()
def quit_statistica(save_changes: bool = False) -> dict[str, Any]:
    """Gracefully close Statistica 13."""
    return _client.quit(save_changes=save_changes)


@mcp.tool()
def list_spreadsheets() -> list[dict[str, Any]]:
    """List all open spreadsheets in Statistica 13."""
    return _client.list_spreadsheets()


@mcp.tool()
def open_spreadsheet(file_path: str, visible: bool = True) -> dict[str, Any]:
    """Open a .sta, .xlsx, .xls, .csv, or .txt file as a Statistica spreadsheet."""
    return _client.open_spreadsheet(file_path=file_path, visible=visible)


@mcp.tool()
def create_spreadsheet(
    cases: int = 10,
    variables: int = 5,
    name: str | None = None,
    variable_names: list[str] | None = None,
    visible: bool = True,
) -> dict[str, Any]:
    """Create a new Statistica 13 spreadsheet with the specified dimensions."""
    return _client.create_spreadsheet(
        cases=cases,
        variables=variables,
        name=name,
        variable_names=variable_names,
        visible=visible,
    )


@mcp.tool()
def get_spreadsheet_info(
    spreadsheet_name: str | None = None,
) -> dict[str, Any]:
    """Get variable names, types, and dimensions of the active or named spreadsheet."""
    return _client.get_spreadsheet_info(spreadsheet_name=spreadsheet_name)


@mcp.tool()
def read_spreadsheet_data(
    spreadsheet_name: str | None = None,
    start_case: int = 1,
    end_case: int = 50,
    variables: list[str] | None = None,
) -> dict[str, Any]:
    """Read rows (1-based case indices) from the active or named spreadsheet."""
    return _client.read_spreadsheet_data(
        spreadsheet_name=spreadsheet_name,
        start_case=start_case,
        end_case=end_case,
        variables=variables,
    )


@mcp.tool()
def write_spreadsheet_data(
    rows: list[dict[str, Any]],
    spreadsheet_name: str | None = None,
    start_case: int = 1,
) -> dict[str, Any]:
    """Write rows (list of dicts mapping variable name -> value) into a spreadsheet."""
    return _client.write_spreadsheet_data(
        rows=rows,
        spreadsheet_name=spreadsheet_name,
        start_case=start_case,
    )


@mcp.tool()
def save_spreadsheet(
    file_path: str,
    file_format: str = "sta",
    spreadsheet_name: str | None = None,
    overwrite: bool = True,
) -> dict[str, Any]:
    """Save a spreadsheet to disk (.sta, .xlsx, .xls, .txt, .html, .xml, .pdf)."""
    return _client.save_spreadsheet(
        file_path=file_path,
        file_format=file_format,
        spreadsheet_name=spreadsheet_name,
        overwrite=overwrite,
    )


@mcp.tool()
def close_spreadsheet(
    spreadsheet_name: str | None = None, save: bool = False
) -> dict[str, Any]:
    """Close the active or named spreadsheet."""
    return _client.close_spreadsheet(spreadsheet_name=spreadsheet_name, save=save)


@mcp.tool()
def list_analysis_modules(filter_text: str | None = None) -> dict[str, Any]:
    """List available Statistica 13 analysis modules and their COM IDs."""
    items = ANALYSIS_MODULES
    if filter_text:
        needle = filter_text.strip().lower()
        items = {k: v for k, v in items.items() if needle in k.lower()}
    return {"count": len(items), "modules": items}


@mcp.tool()
def create_analysis(
    module: str,
    spreadsheet_name: str | None = None,
    visible: bool = False,
) -> dict[str, Any]:
    """Initialize a Statistica 13 Analysis object for a module (e.g. 'scBasicStatistics')."""
    return _client.create_analysis(
        module=module,
        spreadsheet_name=spreadsheet_name,
        visible=visible,
    )


@mcp.tool()
def compute_descriptive_stats(
    spreadsheet_name: str | None = None,
    variables: list[str] | None = None,
    group_by: str | None = None,
) -> dict[str, Any]:
    """Compute descriptive statistics (valid_n, missing_n, mean, std_dev, min, median, max), optionally grouped."""
    return _client.compute_descriptive_stats(
        spreadsheet_name=spreadsheet_name,
        variables=variables,
        group_by=group_by,
    )


@mcp.tool()
def run_descriptive_stats_workbook(
    spreadsheet_name: str | None = None,
    variables: list[str] | None = None,
    group_by: str | None = None,
    visible: bool = True,
) -> dict[str, Any]:
    """Run native Statistica 13 Descriptive Statistics (scBasicStatistics) and route output to a Workbook."""
    return _client.run_descriptive_stats_workbook(
        spreadsheet_name=spreadsheet_name,
        variables=variables,
        group_by=group_by,
        visible=visible,
    )


@mcp.tool()
def run_normality_test(
    spreadsheet_name: str | None = None,
    variables: list[str] | None = None,
    shapiro_wilk: bool = True,
    ks_test: bool = True,
    lilliefors: bool = True,
    visible: bool = True,
) -> dict[str, Any]:
    """Run Frequency Tables normality tests (Shapiro-Wilk, K-S, Lilliefors) into a Workbook."""
    return _client.run_normality_test(
        spreadsheet_name=spreadsheet_name,
        variables=variables,
        shapiro_wilk=shapiro_wilk,
        ks_test=ks_test,
        lilliefors=lilliefors,
        visible=visible,
    )


@mcp.tool()
def run_ttest_one_sample(
    constant: float,
    spreadsheet_name: str | None = None,
    variables: list[str] | None = None,
    visible: bool = True,
) -> dict[str, Any]:
    """Run single-sample t-test against a constant into a Workbook."""
    return _client.run_ttest_one_sample(
        constant=constant,
        spreadsheet_name=spreadsheet_name,
        variables=variables,
        visible=visible,
    )


@mcp.tool()
def run_ttest_independent(
    dependent_var: str,
    grouping_var: str,
    spreadsheet_name: str | None = None,
    separate_variance: bool = False,
    levene: bool = True,
    brown_forsythe: bool = True,
    normality_plots: bool = False,
    box_whisker_plot: bool = False,
    visible: bool = True,
) -> dict[str, Any]:
    """Run independent-samples t-test by groups (with Levene/Brown-Forsythe, normality & box plots)."""
    return _client.run_ttest_independent(
        dependent_var=dependent_var,
        grouping_var=grouping_var,
        spreadsheet_name=spreadsheet_name,
        separate_variance=separate_variance,
        levene=levene,
        brown_forsythe=brown_forsythe,
        normality_plots=normality_plots,
        box_whisker_plot=box_whisker_plot,
        visible=visible,
    )


@mcp.tool()
def run_correlation_matrix(
    var_list1: list[str],
    var_list2: list[str] | None = None,
    spreadsheet_name: str | None = None,
    group_by: str | None = None,
    detailed: bool = True,
    scatterplot_2d: bool = True,
    visible: bool = True,
) -> dict[str, Any]:
    """Run Correlation Matrix (scBasicStatistics, Statistics=1) with optional 2D scatterplot."""
    return _client.run_correlation_matrix(
        var_list1=var_list1,
        var_list2=var_list2,
        spreadsheet_name=spreadsheet_name,
        group_by=group_by,
        detailed=detailed,
        scatterplot_2d=scatterplot_2d,
        visible=visible,
    )


@mcp.tool()
def run_multiple_regression(
    dependent_var: str,
    independent_vars: list[str],
    spreadsheet_name: str | None = None,
    group_by: str | None = None,
    summary: bool = True,
    redundancy: bool = False,
    normal_plot_residuals: bool = False,
    residuals_vs_predicted: bool = False,
    residuals_summary: bool = False,
    visible: bool = True,
) -> dict[str, Any]:
    """Run Multiple Regression (scMultipleRegression=1701) with summary, redundancy & residual plots."""
    return _client.run_multiple_regression(
        dependent_var=dependent_var,
        independent_vars=independent_vars,
        spreadsheet_name=spreadsheet_name,
        group_by=group_by,
        summary=summary,
        redundancy=redundancy,
        normal_plot_residuals=normal_plot_residuals,
        residuals_vs_predicted=residuals_vs_predicted,
        residuals_summary=residuals_summary,
        visible=visible,
    )


@mcp.tool()
def run_svb_macro(code: str, visible: bool = False) -> dict[str, Any]:
    """Execute Statistica Visual Basic (SVB) macro code inside Statistica 13."""
    return _client.run_svb_macro(code=code, visible=visible)


@mcp.tool()
def evaluate_expression(expression: str) -> dict[str, Any]:
    """Evaluate a Statistica SCL expression using Application.EvaluateSCL."""
    return _client.evaluate_expression(expression=expression)


@mcp.tool()
def list_workbooks() -> list[dict[str, Any]]:
    """List all open Statistica 13 workbooks."""
    return _client.list_workbooks()


@mcp.tool()
def list_graphs() -> list[dict[str, Any]]:
    """List all open Statistica 13 graphs."""
    return _client.list_graphs()


@mcp.tool()
def list_reports() -> list[dict[str, Any]]:
    """List all open Statistica 13 reports."""
    return _client.list_reports()


@mcp.tool()
def export_graph(
    file_path: str, graph_name: str | None = None
) -> dict[str, Any]:
    """Export the active or named Statistica graph (e.g. .png, .jpg, .svg, .pdf)."""
    return _client.export_graph(file_path=file_path, graph_name=graph_name)


@mcp.tool()
def save_workbook(
    file_path: str, workbook_name: str | None = None
) -> dict[str, Any]:
    """Save the active or named Statistica workbook (.stw)."""
    return _client.save_workbook(file_path=file_path, workbook_name=workbook_name)


@mcp.tool()
def list_supported_formats() -> dict[str, int]:
    """List supported Statistica 13 file formats and their COM FileFormat codes."""
    return FILE_FORMATS


@mcp.tool()
def run_probability_calculator(
    distribution: str = "t",
    x: float | str | None = None,
    p: float | str | None = None,
    param1: float | str | None = None,
    param2: float | str | None = None,
    param3: float | str | None = None,
    compute_x_from_p: bool = False,
    two_tailed: bool = False,
    one_minus_p: bool = False,
    fixed_scaling: bool | None = None,
    send_to_report: bool = False,
    create_graph: bool = False,
    screenshot_path: str | None = None,
    close_after: bool = False,
) -> dict[str, Any]:
    """Open and automate Statistica 13 Probability Calculator (WM_COMMAND 10338).

    By default leaves the dialog open (close_after=False) so results are visible in the UI.
    Optionally captures a PNG screenshot of the dialog window to screenshot_path.
    """
    return _run_prob_calc(
        distribution=distribution,
        x=x,
        p=p,
        param1=param1,
        param2=param2,
        param3=param3,
        compute_x_from_p=compute_x_from_p,
        two_tailed=two_tailed,
        one_minus_p=one_minus_p,
        fixed_scaling=fixed_scaling,
        send_to_report=send_to_report,
        create_graph=create_graph,
        screenshot_path=screenshot_path,
        close_after=close_after,
    )


def main() -> None:
    mcp.run()


if __name__ == "__main__":
    main()
