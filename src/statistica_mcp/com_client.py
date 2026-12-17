"""Thread-safe pywin32 COM client for TIBCO/Dell Statistica 13."""

from __future__ import annotations

import atexit
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
import threading
from typing import Any

import pythoncom
import pywintypes
import win32com.client

from .constants import FILE_FORMATS, VARIABLE_TYPES, resolve_analysis_id


class StatisticaCOMError(RuntimeError):
    """Raised when a Statistica 13 COM operation fails."""


class StatisticaClient:
    """Manages a single-threaded STA COM connection to Statistica 13."""

    PROG_ID = "STATISTICA.Application"

    def __init__(self) -> None:
        self._executor = ThreadPoolExecutor(
            max_workers=1, thread_name_prefix="statistica-com"
        )
        self._com_initialized = False
        self._app: Any = None
        self._spreadsheet_refs: dict[str, Any] = {}
        self._lock = threading.Lock()
        atexit.register(self._shutdown_executor)

    def _shutdown_executor(self) -> None:
        try:
            self._executor.shutdown(wait=False, cancel_futures=True)
        except Exception:
            pass

    def _ensure_com_thread(self) -> None:
        if not self._com_initialized:
            pythoncom.CoInitialize()
            self._com_initialized = True

    def run(self, fn, *args, **kwargs) -> Any:
        """Execute a callable on the dedicated STA COM thread."""

        def _wrapper():
            self._ensure_com_thread()
            try:
                return fn(*args, **kwargs)
            except pywintypes.com_error as exc:
                raise StatisticaCOMError(f"Statistica COM error: {exc}") from exc

        return self._executor.submit(_wrapper).result()

    def _get_app(
        self,
        *,
        connect_if_needed: bool = True,
        visible: bool | None = None,
        attach_existing: bool = True,
    ) -> Any:
        if self._app is not None:
            try:
                _ = self._app.Version
                if visible is not None:
                    self._app.Visible = bool(visible)
                return self._app
            except pywintypes.com_error:
                self._app = None

        if not connect_if_needed:
            raise StatisticaCOMError(
                "Not connected to Statistica 13. Call connect_statistica first."
            )

        app = None
        if attach_existing:
            try:
                app = win32com.client.GetActiveObject(self.PROG_ID)
            except pywintypes.com_error:
                app = None

        if app is None:
            app = win32com.client.Dispatch(self.PROG_ID)

        if visible is not None:
            app.Visible = bool(visible)

        try:
            app.DisplayAlert = False
        except pywintypes.com_error:
            pass

        self._app = app
        return self._app

    # ------------------------------------------------------------------
    # Application lifecycle
    # ------------------------------------------------------------------

    def connect(
        self, visible: bool = True, attach_existing: bool = True
    ) -> dict[str, Any]:
        def _op():
            app = self._get_app(
                connect_if_needed=True,
                visible=visible,
                attach_existing=attach_existing,
            )
            return self._build_status_dict(app)

        return self.run(_op)

    def get_status(self) -> dict[str, Any]:
        def _op():
            app = self._get_app(connect_if_needed=True)
            return self._build_status_dict(app)

        return self.run(_op)

    def _build_status_dict(self, app: Any) -> dict[str, Any]:
        active_doc = None
        try:
            if app.ActiveDocument is not None:
                active_doc = getattr(app.ActiveDocument, "Name", None)
        except pywintypes.com_error:
            pass

        return {
            "connected": True,
            "version": str(app.Version),
            "process_id": int(app.ProcessID),
            "visible": bool(app.Visible),
            "active_document": active_doc,
            "open_spreadsheets": int(app.Spreadsheets.Count),
            "open_workbooks": int(app.Workbooks.Count),
            "open_graphs": int(app.Graphs.Count),
            "open_reports": int(app.Reports.Count),
        }

    def set_visibility(self, visible: bool) -> dict[str, Any]:
        def _op():
            app = self._get_app(connect_if_needed=True, visible=visible)
            return {"visible": bool(app.Visible)}

        return self.run(_op)

    def quit(self, save_changes: bool = False) -> dict[str, Any]:
        def _op():
            if self._app is None:
                return {"quit": False, "message": "No active Statistica instance."}
            try:
                if not save_changes:
                    for i in range(int(self._app.Spreadsheets.Count), 0, -1):
                        try:
                            self._app.Spreadsheets.Item(i).Close(False)
                        except pywintypes.com_error:
                            pass
                self._app.Quit()
            finally:
                self._spreadsheet_refs.clear()
                self._app = None
            return {"quit": True}

        return self.run(_op)

    # ------------------------------------------------------------------
    # Collection helpers
    # ------------------------------------------------------------------

    @staticmethod
    def _put_indexed(obj: Any, prop_name: str, *args: Any) -> None:
        """Invoke an indexed COM DISPATCH_PROPERTYPUT property on a dynamic object."""
        dispid = obj._oleobj_.GetIDsOfNames(prop_name)
        obj._oleobj_.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYPUT, 0, *args)

    @staticmethod
    def _iter_collection(collection: Any) -> list[Any]:
        count = int(collection.Count)
        return [collection.Item(i) for i in range(1, count + 1)]

    def _resolve_spreadsheet(self, app: Any, name: str | None = None) -> Any:
        if name:
            target = name.strip().lower()
            for ss in self._iter_collection(app.Spreadsheets):
                ss_name = str(getattr(ss, "Name", "")).lower()
                ss_full = str(getattr(ss, "FullName", "")).lower()
                if target in (ss_name, ss_full) or Path(ss_full).name.lower() == target:
                    return ss
            raise StatisticaCOMError(f"Open spreadsheet '{name}' not found.")

        ss = app.ActiveSpreadsheet
        if ss is None:
            if int(app.Spreadsheets.Count) > 0:
                ss = app.Spreadsheets.Item(1)
            else:
                raise StatisticaCOMError("No active or open spreadsheet in Statistica.")
        return ss

    # ------------------------------------------------------------------
    # Spreadsheets & Data
    # ------------------------------------------------------------------

    def list_spreadsheets(self) -> list[dict[str, Any]]:
        def _op():
            app = self._get_app(connect_if_needed=True)
            active = app.ActiveSpreadsheet
            active_name = getattr(active, "FullName", None) if active else None
            result = []
            for idx, ss in enumerate(self._iter_collection(app.Spreadsheets), start=1):
                full_name = str(getattr(ss, "FullName", ""))
                result.append(
                    {
                        "index": idx,
                        "name": str(ss.Name),
                        "full_name": full_name,
                        "cases": int(ss.NumberOfCases),
                        "variables": int(ss.NumberOfVariables),
                        "is_active": active is not None and full_name == active_name,
                    }
                )
            return result

        return self.run(_op)

    def open_spreadsheet(
        self, file_path: str, visible: bool = True
    ) -> dict[str, Any]:
        path = str(Path(file_path).resolve())
        if not Path(path).exists():
            raise FileNotFoundError(f"File not found: {path}")

        def _op():
            app = self._get_app(connect_if_needed=True)
            ext = Path(path).suffix.lower()
            if ext in (".xlsx", ".xls"):
                ss = app.ImportXLSAsSpreadsheet(
                    path, 1, False, True, False, 0, 0, 0, 0
                )
            elif ext in (".csv", ".txt", ".tsv"):
                sep = "," if ext == ".csv" else "\t"
                ss = app.ImportTextAuto(path, sep, 1, '"', False, False, True)
            else:
                ss = app.Open(path, False, visible)

            if ss is None:
                raise StatisticaCOMError(f"Failed to open '{path}' in Statistica.")

            try:
                ss.Visible = visible
            except pywintypes.com_error:
                pass

            self._spreadsheet_refs[str(ss.Name).lower()] = ss
            return self._spreadsheet_summary(ss)

        return self.run(_op)

    def create_spreadsheet(
        self,
        cases: int = 10,
        variables: int = 5,
        name: str | None = None,
        variable_names: list[str] | None = None,
        visible: bool = True,
    ) -> dict[str, Any]:
        if cases < 1 or variables < 1:
            raise ValueError("cases and variables must be >= 1")

        def _op():
            app = self._get_app(connect_if_needed=True)
            ss = app.Spreadsheets.New()
            ss.SetSize(cases, variables)
            if name:
                ss.Name = name
            if variable_names:
                for idx, vname in enumerate(variable_names[:variables], start=1):
                    self._put_indexed(ss, "VariableName", idx, str(vname))
            ss.Visible = visible
            self._spreadsheet_refs[str(ss.Name).lower()] = ss
            return self._spreadsheet_summary(ss)

        return self.run(_op)

    def _spreadsheet_summary(self, ss: Any) -> dict[str, Any]:
        n_vars = int(ss.NumberOfVariables)
        n_cases = int(ss.NumberOfCases)
        variables = []
        for v in range(1, n_vars + 1):
            vtype_code = int(ss.VariableType(v))
            variables.append(
                {
                    "index": v,
                    "name": str(ss.VariableName(v)),
                    "type_code": vtype_code,
                    "type": VARIABLE_TYPES.get(vtype_code, f"Code({vtype_code})"),
                }
            )
        return {
            "name": str(ss.Name),
            "full_name": str(getattr(ss, "FullName", "")),
            "cases": n_cases,
            "variables": n_vars,
            "variable_list": variables,
        }

    def get_spreadsheet_info(
        self, spreadsheet_name: str | None = None
    ) -> dict[str, Any]:
        def _op():
            app = self._get_app(connect_if_needed=True)
            ss = self._resolve_spreadsheet(app, spreadsheet_name)
            return self._spreadsheet_summary(ss)

        return self.run(_op)

    def read_spreadsheet_data(
        self,
        spreadsheet_name: str | None = None,
        start_case: int = 1,
        end_case: int = 50,
        variables: list[str] | None = None,
    ) -> dict[str, Any]:
        def _op():
            app = self._get_app(connect_if_needed=True)
            ss = self._resolve_spreadsheet(app, spreadsheet_name)
            total_cases = int(ss.NumberOfCases)
            total_vars = int(ss.NumberOfVariables)

            s_case = max(1, start_case)
            e_case = min(total_cases, end_case)

            var_indices: list[int] = []
            var_names: list[str] = []
            if variables:
                name_to_idx = {
                    str(ss.VariableName(i)).lower(): i
                    for i in range(1, total_vars + 1)
                }
                for req in variables:
                    key = req.strip().lower()
                    if key in name_to_idx:
                        idx = name_to_idx[key]
                        var_indices.append(idx)
                        var_names.append(str(ss.VariableName(idx)))
                    else:
                        raise StatisticaCOMError(
                            f"Variable '{req}' not found in '{ss.Name}'."
                        )
            else:
                var_indices = list(range(1, total_vars + 1))
                var_names = [str(ss.VariableName(i)) for i in var_indices]

            rows: list[dict[str, Any]] = []
            for c in range(s_case, e_case + 1):
                row: dict[str, Any] = {"_case": c}
                for v_idx, v_name in zip(var_indices, var_names):
                    vtype = int(ss.VariableType(v_idx))
                    if vtype == 3:
                        val = str(ss.Text(c, v_idx))
                        row[v_name] = val if val != "" else None
                    else:
                        raw = ss.Value(c, v_idx)
                        if app.IsNAN(raw):
                            row[v_name] = None
                        else:
                            row[v_name] = raw
                rows.append(row)

            return {
                "spreadsheet": str(ss.Name),
                "total_cases": total_cases,
                "start_case": s_case,
                "end_case": e_case,
                "variables": var_names,
                "rows": rows,
            }

        return self.run(_op)

    def write_spreadsheet_data(
        self,
        rows: list[dict[str, Any]],
        spreadsheet_name: str | None = None,
        start_case: int = 1,
    ) -> dict[str, Any]:
        if not rows:
            return {"written_rows": 0}

        def _op():
            app = self._get_app(connect_if_needed=True)
            ss = self._resolve_spreadsheet(app, spreadsheet_name)

            all_keys: list[str] = []
            for r in rows:
                for k in r.keys():
                    if k not in all_keys:
                        all_keys.append(k)

            n_vars = int(ss.NumberOfVariables)
            n_cases = int(ss.NumberOfCases)
            existing_names = {
                str(ss.VariableName(i)).lower(): i for i in range(1, n_vars + 1)
            }

            col_map: dict[str, int] = {}
            for key in all_keys:
                if key.lower() in existing_names:
                    col_map[key] = existing_names[key.lower()]
                else:
                    n_vars += 1
                    ss.SetSize(n_cases, n_vars)
                    self._put_indexed(ss, "VariableName", n_vars, key)
                    col_map[key] = n_vars

            needed_cases = start_case + len(rows) - 1
            if needed_cases > n_cases:
                ss.SetSize(needed_cases, n_vars)

            for offset, row in enumerate(rows):
                c = start_case + offset
                for key, val in row.items():
                    v_idx = col_map[key]
                    if val is None:
                        self._put_indexed(ss, "Value", c, v_idx, app.GetNAN())
                    elif isinstance(val, str):
                        self._put_indexed(ss, "VariableType", v_idx, 3)
                        self._put_indexed(ss, "Value", c, v_idx, val)
                    else:
                        self._put_indexed(ss, "Value", c, v_idx, float(val))

            return {
                "spreadsheet": str(ss.Name),
                "written_rows": len(rows),
                "total_cases": int(ss.NumberOfCases),
                "total_variables": int(ss.NumberOfVariables),
            }

        return self.run(_op)

    def save_spreadsheet(
        self,
        file_path: str,
        file_format: str = "sta",
        spreadsheet_name: str | None = None,
        overwrite: bool = True,
    ) -> dict[str, Any]:
        target = str(Path(file_path).resolve())
        fmt_key = file_format.lower().lstrip(".")

        def _op():
            app = self._get_app(connect_if_needed=True)
            ss = self._resolve_spreadsheet(app, spreadsheet_name)
            if fmt_key == "pdf":
                ss.SaveAsPDF(target)
            elif fmt_key in FILE_FORMATS:
                ss.SaveAs(target, overwrite)
            else:
                raise ValueError(f"Unsupported format: {file_format}")
            return {"saved": True, "path": target, "spreadsheet": str(ss.Name)}

        return self.run(_op)

    def close_spreadsheet(
        self, spreadsheet_name: str | None = None, save: bool = False
    ) -> dict[str, Any]:
        def _op():
            app = self._get_app(connect_if_needed=True)
            ss = self._resolve_spreadsheet(app, spreadsheet_name)
            name = str(ss.Name)
            ss.Close(save)
            self._spreadsheet_refs.pop(name.lower(), None)
            return {"closed": True, "spreadsheet": name}

        return self.run(_op)

    # ------------------------------------------------------------------
    # Analyses & Statistics
    # ------------------------------------------------------------------

    def create_analysis(
        self,
        module: str | int,
        spreadsheet_name: str | None = None,
        visible: bool = False,
    ) -> dict[str, Any]:
        analysis_id = resolve_analysis_id(module)

        def _op():
            app = self._get_app(connect_if_needed=True)
            ss = self._resolve_spreadsheet(app, spreadsheet_name)
            analysis = app.Analysis(analysis_id, ss)
            analysis.Visible = visible
            return {
                "analysis_id": analysis_id,
                "name": str(getattr(analysis, "Name", "")),
                "spreadsheet": str(ss.Name),
                "state": int(getattr(analysis, "State", 0)),
            }

        return self.run(_op)

    def compute_descriptive_stats(
        self,
        spreadsheet_name: str | None = None,
        variables: list[str] | None = None,
        group_by: str | None = None,
    ) -> dict[str, Any]:
        """Compute descriptive statistics for numeric variables, optionally grouped."""
        import math

        def _calc_stats(vals: list[float], missing: int) -> dict[str, Any]:
            if not vals:
                return {"valid_n": 0, "missing_n": missing}
            vals_sorted = sorted(vals)
            n = len(vals)
            mean = sum(vals) / n
            var = sum((x - mean) ** 2 for x in vals) / (n - 1) if n > 1 else 0.0
            std = math.sqrt(var)
            mid = n // 2
            median = (
                vals_sorted[mid]
                if n % 2 == 1
                else (vals_sorted[mid - 1] + vals_sorted[mid]) / 2.0
            )
            return {
                "valid_n": n,
                "missing_n": missing,
                "mean": mean,
                "std_dev": std,
                "variance": var,
                "min": vals_sorted[0],
                "median": median,
                "max": vals_sorted[-1],
            }

        def _op():
            app = self._get_app(connect_if_needed=True)
            ss = self._resolve_spreadsheet(app, spreadsheet_name)
            n_cases = int(ss.NumberOfCases)
            n_vars = int(ss.NumberOfVariables)
            name_map = {
                str(ss.VariableName(i)).lower(): i for i in range(1, n_vars + 1)
            }

            group_idx: int | None = None
            group_name: str | None = None
            if group_by:
                gkey = group_by.strip().lower()
                if gkey not in name_map:
                    raise StatisticaCOMError(f"Grouping variable '{group_by}' not found.")
                group_idx = name_map[gkey]
                group_name = str(ss.VariableName(group_idx))

            if variables:
                indices = []
                for v in variables:
                    k = v.strip().lower()
                    if k not in name_map:
                        raise StatisticaCOMError(f"Variable '{v}' not found.")
                    indices.append(name_map[k])
            else:
                indices = [i for i in range(1, n_vars + 1) if i != group_idx]

            def _read_cell(c: int, v_idx: int) -> Any:
                if int(ss.VariableType(v_idx)) == 3:
                    txt = str(ss.Text(c, v_idx))
                    return txt if txt != "" else None
                raw = ss.Value(c, v_idx)
                return None if app.IsNAN(raw) else raw

            if group_idx is None:
                stats_out: dict[str, Any] = {}
                for v_idx in indices:
                    if int(ss.VariableType(v_idx)) == 3:
                        continue
                    v_name = str(ss.VariableName(v_idx))
                    vals: list[float] = []
                    missing = 0
                    for c in range(1, n_cases + 1):
                        val = ss.Value(c, v_idx)
                        if app.IsNAN(val):
                            missing += 1
                        else:
                            vals.append(float(val))
                    stats_out[v_name] = _calc_stats(vals, missing)
                return {
                    "spreadsheet": str(ss.Name),
                    "cases": n_cases,
                    "statistics": stats_out,
                }

            groups: dict[str, dict[int, tuple[list[float], int]]] = {}
            for c in range(1, n_cases + 1):
                gval = _read_cell(c, group_idx)
                glabel = "<missing>" if gval is None else str(gval)
                if glabel not in groups:
                    groups[glabel] = {v_idx: ([], 0) for v_idx in indices if int(ss.VariableType(v_idx)) != 3}
                for v_idx, (vals, missing) in groups[glabel].items():
                    val = ss.Value(c, v_idx)
                    if app.IsNAN(val):
                        groups[glabel][v_idx] = (vals, missing + 1)
                    else:
                        vals.append(float(val))

            grouped_out: dict[str, dict[str, Any]] = {}
            for glabel, vmap in groups.items():
                grouped_out[glabel] = {
                    str(ss.VariableName(v_idx)): _calc_stats(vals, missing)
                    for v_idx, (vals, missing) in vmap.items()
                }

            return {
                "spreadsheet": str(ss.Name),
                "cases": n_cases,
                "group_by": group_name,
                "groups": grouped_out,
            }

        return self.run(_op)

    def run_descriptive_stats_workbook(
        self,
        spreadsheet_name: str | None = None,
        variables: list[str] | None = None,
        group_by: str | None = None,
        visible: bool = True,
    ) -> dict[str, Any]:
        """Run native Statistica 13 BasicStatistics (Descriptive Statistics) into a Workbook."""

        def _op():
            app = self._get_app(connect_if_needed=True)
            ss = self._resolve_spreadsheet(app, spreadsheet_name)
            n_vars = int(ss.NumberOfVariables)
            name_map = {
                str(ss.VariableName(i)).lower(): i for i in range(1, n_vars + 1)
            }

            group_idx: int | None = None
            if group_by:
                gkey = group_by.strip().lower()
                if gkey not in name_map:
                    raise StatisticaCOMError(f"Grouping variable '{group_by}' not found.")
                group_idx = name_map[gkey]

            if variables:
                var_indices = []
                for v in variables:
                    k = v.strip().lower()
                    if k not in name_map:
                        raise StatisticaCOMError(f"Variable '{v}' not found.")
                    var_indices.append(str(name_map[k]))
            else:
                var_indices = [
                    str(i)
                    for i in range(1, n_vars + 1)
                    if i != group_idx and int(ss.VariableType(i)) != 3
                ]

            if not var_indices:
                raise StatisticaCOMError("No numeric variables selected for analysis.")

            an = app.Analysis(1301, ss)
            an.Visible = False
            if group_idx is not None:
                an.ByGroupEnabled = True
                an.ByGroupVariables = str(group_idx)
                an.ByGroupAccumulateTabularResults = True
            an.Dialog.Statistics = 0
            an.Run()
            an.Dialog.Variables = " ".join(var_indices)
            out = an.Dialog.Summary
            routed = an.RouteOutput(out)
            if routed is not None:
                try:
                    routed.Visible = visible
                except pywintypes.com_error:
                    pass
            wb_name = None
            try:
                if app.ActiveWorkbook is not None:
                    wb_name = str(app.ActiveWorkbook.Name)
            except pywintypes.com_error:
                pass
            an.Close()
            return {
                "spreadsheet": str(ss.Name),
                "workbook": wb_name,
                "group_by": group_by,
                "variables": var_indices,
                "open_workbooks": int(app.Workbooks.Count),
            }

        return self.run(_op)

    def _resolve_var_indices(
        self, ss: Any, variables: list[str] | None, *, exclude_idx: int | None = None
    ) -> list[str]:
        n_vars = int(ss.NumberOfVariables)
        name_map = {str(ss.VariableName(i)).lower(): i for i in range(1, n_vars + 1)}
        if variables:
            out = []
            for v in variables:
                k = v.strip().lower()
                if k not in name_map:
                    raise StatisticaCOMError(f"Variable '{v}' not found.")
                out.append(str(name_map[k]))
            return out
        return [
            str(i)
            for i in range(1, n_vars + 1)
            if i != exclude_idx and int(ss.VariableType(i)) != 3
        ]

    def _route_and_capture_wb(
        self, app: Any, an: Any, out: Any, visible: bool
    ) -> str | None:
        routed = an.RouteOutput(out)
        if routed is not None:
            try:
                routed.Visible = visible
            except pywintypes.com_error:
                pass
        try:
            if app.ActiveWorkbook is not None:
                return str(app.ActiveWorkbook.Name)
        except pywintypes.com_error:
            pass
        return None

    def run_normality_test(
        self,
        spreadsheet_name: str | None = None,
        variables: list[str] | None = None,
        shapiro_wilk: bool = True,
        ks_test: bool = True,
        lilliefors: bool = True,
        visible: bool = True,
    ) -> dict[str, Any]:
        """Run Frequency Tables normality tests (Shapiro-Wilk, K-S, Lilliefors) into a Workbook."""

        def _op():
            app = self._get_app(connect_if_needed=True)
            ss = self._resolve_spreadsheet(app, spreadsheet_name)
            var_indices = self._resolve_var_indices(ss, variables)
            if not var_indices:
                raise StatisticaCOMError("No numeric variables selected.")
            an = app.Analysis(1301, ss)
            an.Visible = False
            an.Dialog.Statistics = 9
            an.Run()
            an.Dialog.Variables = " ".join(var_indices)
            an.Dialog.KSTestMeanStddvKnown = ks_test
            an.Dialog.LillieforsTest = lilliefors
            an.Dialog.ShapiroWilkWTest = shapiro_wilk
            wb_name = self._route_and_capture_wb(
                app, an, an.Dialog.TestsForNormality, visible
            )
            an.Close()
            return {"spreadsheet": str(ss.Name), "workbook": wb_name, "variables": var_indices}

        return self.run(_op)

    def run_ttest_one_sample(
        self,
        constant: float,
        spreadsheet_name: str | None = None,
        variables: list[str] | None = None,
        visible: bool = True,
    ) -> dict[str, Any]:
        """Run single-sample t-test against a constant into a Workbook."""

        def _op():
            app = self._get_app(connect_if_needed=True)
            ss = self._resolve_spreadsheet(app, spreadsheet_name)
            var_indices = self._resolve_var_indices(ss, variables)
            if not var_indices:
                raise StatisticaCOMError("No numeric variables selected.")
            an = app.Analysis(1301, ss)
            an.Visible = False
            an.Dialog.Statistics = 6
            an.Run()
            an.Dialog.Variables = " ".join(var_indices)
            an.Dialog.TestMeansAgainstConstant = True
            an.Dialog.Constant = float(constant)
            wb_name = self._route_and_capture_wb(app, an, an.Dialog.TTests, visible)
            an.Close()
            return {
                "spreadsheet": str(ss.Name),
                "workbook": wb_name,
                "constant": float(constant),
                "variables": var_indices,
            }

        return self.run(_op)

    def run_ttest_independent(
        self,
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
        """Run independent-samples t-test by groups (with optional Levene/B-F, normality & box plots)."""

        def _op():
            app = self._get_app(connect_if_needed=True)
            ss = self._resolve_spreadsheet(app, spreadsheet_name)
            dep_idx = self._resolve_var_indices(ss, [dependent_var])[0]
            grp_idx = self._resolve_var_indices(ss, [grouping_var])[0]
            an = app.Analysis(1301, ss)
            an.Visible = False
            an.Dialog.Statistics = 3
            an.Run()
            an.Dialog.Variables = f"{dep_idx} | {grp_idx}"
            an.Dialog.Levene = levene
            an.Dialog.BrownForsythe = brown_forsythe
            an.Dialog.TTestWithSeparateVarianceEstimates = separate_variance
            wb_name = self._route_and_capture_wb(app, an, an.Dialog.Summary, visible)
            if normality_plots:
                self._route_and_capture_wb(
                    app, an, an.Dialog.CategorizedNormalProbabilityPlot, visible
                )
            if box_whisker_plot:
                self._route_and_capture_wb(app, an, an.Dialog.BoxWhiskerPlot, visible)
            an.Close()
            return {
                "spreadsheet": str(ss.Name),
                "workbook": wb_name,
                "dependent_var": dependent_var,
                "grouping_var": grouping_var,
                "separate_variance": separate_variance,
            }

        return self.run(_op)

    def run_correlation_matrix(
        self,
        var_list1: list[str],
        var_list2: list[str] | None = None,
        spreadsheet_name: str | None = None,
        group_by: str | None = None,
        detailed: bool = True,
        scatterplot_2d: bool = True,
        visible: bool = True,
    ) -> dict[str, Any]:
        """Run Correlation Matrix (scBasicStatistics, Statistics=1) with optional 2D scatterplot."""

        def _op():
            app = self._get_app(connect_if_needed=True)
            ss = self._resolve_spreadsheet(app, spreadsheet_name)
            idx1 = self._resolve_var_indices(ss, var_list1)
            idx2 = self._resolve_var_indices(ss, var_list2) if var_list2 else []
            an = app.Analysis(1301, ss)
            an.Visible = False
            if group_by:
                grp_idx = self._resolve_var_indices(ss, [group_by])[0]
                an.ByGroupEnabled = True
                an.ByGroupVariables = grp_idx
                an.ByGroupAccumulateTabularResults = True
            an.Dialog.Statistics = 1
            an.Run()
            if idx2:
                an.Dialog.TwoVariablesLists = f"{' '.join(idx1)} | {' '.join(idx2)}"
            else:
                an.Dialog.VariableList = " ".join(idx1)
            an.Dialog.DetailedTableOfResults = detailed
            wb_name = self._route_and_capture_wb(app, an, an.Dialog.Summary, visible)
            if scatterplot_2d:
                self._route_and_capture_wb(app, an, an.Dialog.Scatterplot2D, visible)
            an.Close()
            return {
                "spreadsheet": str(ss.Name),
                "workbook": wb_name,
                "var_list1": var_list1,
                "var_list2": var_list2,
                "group_by": group_by,
            }

        return self.run(_op)

    def run_multiple_regression(
        self,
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

        def _op():
            app = self._get_app(connect_if_needed=True)
            ss = self._resolve_spreadsheet(app, spreadsheet_name)
            dep_idx = self._resolve_var_indices(ss, [dependent_var])[0]
            ind_idx = self._resolve_var_indices(ss, independent_vars)
            an = app.Analysis(1701, ss)
            an.Visible = False
            if group_by:
                grp_idx = self._resolve_var_indices(ss, [group_by])[0]
                an.ByGroupEnabled = True
                an.ByGroupVariables = grp_idx
                an.ByGroupAccumulateTabularResults = True
            an.Dialog.Variables = f"{dep_idx} | {' '.join(ind_idx)}"
            an.Run()
            wb_name = None
            if summary:
                wb_name = self._route_and_capture_wb(
                    app, an, an.Dialog.Summary, visible
                )
            if redundancy:
                wb_name = self._route_and_capture_wb(
                    app, an, an.Dialog.Redundancy, visible
                ) or wb_name
            if normal_plot_residuals or residuals_vs_predicted or residuals_summary:
                an.Dialog.ResidualAnalysis()
                if residuals_summary:
                    self._route_and_capture_wb(
                        app, an, an.Dialog.ResidualsAndPredicted, visible
                    )
                if normal_plot_residuals:
                    self._route_and_capture_wb(
                        app, an, an.Dialog.NormalPlotOfResiduals, visible
                    )
                if residuals_vs_predicted:
                    self._route_and_capture_wb(
                        app, an, an.Dialog.ScatterplotOfPredictedVsResiduals, visible
                    )
            an.Close()
            return {
                "spreadsheet": str(ss.Name),
                "workbook": wb_name,
                "dependent_var": dependent_var,
                "independent_vars": independent_vars,
                "group_by": group_by,
            }

        return self.run(_op)

    # ------------------------------------------------------------------
    # SVB Macros & Expressions
    # ------------------------------------------------------------------

    def run_svb_macro(self, code: str, visible: bool = False) -> dict[str, Any]:
        def _op():
            app = self._get_app(connect_if_needed=True)
            macro = app.Macros.New()
            macro.Visible = visible
            macro.Code = code
            macro.Execute()
            macro.Close(False)
            return {"executed": True}

        return self.run(_op)

    def evaluate_expression(self, expression: str) -> dict[str, Any]:
        def _op():
            app = self._get_app(connect_if_needed=True)
            result = app.EvaluateSCL(expression)
            return {"expression": expression, "result": result}

        return self.run(_op)

    # ------------------------------------------------------------------
    # Workbooks, Graphs & Reports
    # ------------------------------------------------------------------

    def list_workbooks(self) -> list[dict[str, Any]]:
        def _op():
            app = self._get_app(connect_if_needed=True)
            return [
                {
                    "index": idx,
                    "name": str(wb.Name),
                    "full_name": str(getattr(wb, "FullName", "")),
                }
                for idx, wb in enumerate(self._iter_collection(app.Workbooks), start=1)
            ]

        return self.run(_op)

    def list_graphs(self) -> list[dict[str, Any]]:
        def _op():
            app = self._get_app(connect_if_needed=True)
            return [
                {
                    "index": idx,
                    "name": str(g.Name),
                    "full_name": str(getattr(g, "FullName", "")),
                }
                for idx, g in enumerate(self._iter_collection(app.Graphs), start=1)
            ]

        return self.run(_op)

    def list_reports(self) -> list[dict[str, Any]]:
        def _op():
            app = self._get_app(connect_if_needed=True)
            return [
                {
                    "index": idx,
                    "name": str(r.Name),
                    "full_name": str(getattr(r, "FullName", "")),
                }
                for idx, r in enumerate(self._iter_collection(app.Reports), start=1)
            ]

        return self.run(_op)

    def export_graph(
        self,
        file_path: str,
        graph_name: str | None = None,
    ) -> dict[str, Any]:
        target = str(Path(file_path).resolve())

        def _op():
            app = self._get_app(connect_if_needed=True)
            graph = None
            if graph_name:
                target_name = graph_name.strip().lower()
                for g in self._iter_collection(app.Graphs):
                    if str(g.Name).lower() == target_name:
                        graph = g
                        break
                if graph is None:
                    raise StatisticaCOMError(f"Graph '{graph_name}' not found.")
            else:
                graph = app.ActiveGraph
                if graph is None and int(app.Graphs.Count) > 0:
                    graph = app.Graphs.Item(1)
            if graph is None:
                raise StatisticaCOMError("No active or open graph in Statistica.")

            if Path(target).suffix.lower() == ".pdf":
                graph.SaveAsPDF(target)
            else:
                graph.SaveAs(target, True)
            return {"exported": True, "path": target, "graph": str(graph.Name)}

        return self.run(_op)

    def save_workbook(
        self, file_path: str, workbook_name: str | None = None
    ) -> dict[str, Any]:
        target = str(Path(file_path).resolve())

        def _op():
            app = self._get_app(connect_if_needed=True)
            wb = None
            if workbook_name:
                target_name = workbook_name.strip().lower()
                for w in self._iter_collection(app.Workbooks):
                    if str(w.Name).lower() == target_name:
                        wb = w
                        break
                if wb is None:
                    raise StatisticaCOMError(f"Workbook '{workbook_name}' not found.")
            else:
                wb = app.ActiveWorkbook
                if wb is None and int(app.Workbooks.Count) > 0:
                    wb = app.Workbooks.Item(1)
            if wb is None:
                raise StatisticaCOMError("No active or open workbook in Statistica.")

            wb.SaveAs(target, True)
            return {"saved": True, "path": target, "workbook": str(wb.Name)}

        return self.run(_op)
