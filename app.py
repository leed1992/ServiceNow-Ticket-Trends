#!/usr/bin/env python3
"""
ServiceNow Ticket Trends — optimized with taskbar icon fix (Windows AppUserModelID).
Save as a .py file in the same folder as logo.ico (or adjust LOGO_PATH).
"""
import sys
import os
import json
import re
import tempfile
import shutil
from datetime import datetime
from typing import Dict, List
import pandas as pd
from PySide6 import QtCore, QtGui, QtWidgets

# Optional theme
try:
    import qdarktheme
    HAS_QDARK = True
except Exception:
    HAS_QDARK = False

APP_TITLE = "ServiceNow Ticket Trends"
TEMPLATE_FILE = "regex_templates.json"
EXPORT_FILE_DEFAULT = "servicenow_trends_export.xlsx"
EXPORT_AUGMENTED_DEFAULT = "servicenow_trends_augmented.xlsx"
LOGO_PATH = "logo.ico"  # place logo.ico next to this script or set absolute path

# Fields for which we keep separate template sections
TEXT_FIELDS = ["short_description", "description", "close_notes", "work_notes"]

# Thresholds / tuning
UI_PREVIEW_ROWS = 2000            # number of rows to load into the table view for interactivity
CSV_EXPORT_THRESHOLD = 100_000    # prefer CSV for very large augmented exports

# ---------------- Template Store ----------------
class TemplateStore:
    def __init__(self, path=TEMPLATE_FILE):
        self.path = path
        self.data = {"current": {f: {} for f in TEXT_FIELDS}, "history": []}
        self._load()

    def _load(self):
        if os.path.exists(self.path):
            try:
                with open(self.path, "r", encoding="utf-8") as f:
                    raw = json.load(f)
                cur = raw.get("current", {})
                normalized = {f: (cur.get(f) or {}) for f in TEXT_FIELDS}
                self.data["current"] = normalized
                self.data["history"] = raw.get("history", [])
            except Exception:
                self.data = {"current": {f: {} for f in TEXT_FIELDS}, "history": []}

    def save(self):
        out = {"current": self.data["current"], "history": self.data.get("history", [])}
        with open(self.path, "w", encoding="utf-8") as f:
            json.dump(out, f, indent=2, ensure_ascii=False)

    def get_current(self):
        return self.data.get("current", {})

    def set_current(self, templates, note="edit"):
        snapshot = {
            "timestamp": datetime.utcnow().isoformat() + "Z",
            "note": note,
            "templates": templates
        }
        self.data["history"].append(snapshot)
        normalized = {f: (templates.get(f) or {}) for f in TEXT_FIELDS}
        self.data["current"] = normalized
        self.save()

    def list_history(self):
        return self.data.get("history", [])

    def revert_to(self, index):
        chosen = self.data["history"][index]
        self.data["history"].append({
            "timestamp": datetime.utcnow().isoformat() + "Z",
            "note": f"revert to {index}",
            "templates": self.data["current"]
        })
        normalized = {f: (chosen["templates"].get(f) or {}) for f in TEXT_FIELDS}
        self.data["current"] = normalized
        self.save()

# ---------------- Data utils ----------------
DEFAULT_COLUMN_MAP = {
    "number": ["number", "ticket", "incident", "case"],
    "opened_at": ["opened_at", "created", "created_on", "created_at", "open_time"],
    "closed_at": ["closed_at", "resolved_at", "closed", "close_time"],
    "short_description": ["short_description", "description", "summary", "title"],
    "assignment_group": ["assignment_group", "group", "team"],
    "state": ["state", "status"],
    "priority": ["priority", "p", "prio"],
    "category": ["category"],
    "subcategory": ["subcategory"],
}

def smart_find_column(df: pd.DataFrame, targets: List[str]) -> str | None:
    cols_lower = {c.lower(): c for c in df.columns}
    for t in targets:
        if t in cols_lower:
            return cols_lower[t]
    for want in targets:
        for c in df.columns:
            if want in c.lower():
                return c
    return None

def load_file(path: str) -> pd.DataFrame:
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        try:
            return pd.read_csv(path, dtype=str, encoding="utf-8")
        except UnicodeDecodeError:
            try:
                return pd.read_csv(path, dtype=str, encoding="cp1252")
            except UnicodeDecodeError:
                return pd.read_csv(path, dtype=str, encoding="iso-8859-1")
    else:
        return pd.read_excel(path, dtype=str)

# ---------------- Template compilation / caching ----------------
_COMPILED_TEMPLATES_CACHE: Dict[str, Dict[str, re.Pattern]] = {}

def compile_templates_joined(templates: Dict[str, Dict[str, List[str]]]) -> Dict[str, Dict[str, re.Pattern]]:
    global _COMPILED_TEMPLATES_CACHE
    cache_key = json.dumps(templates or {}, sort_keys=True)
    if cache_key in _COMPILED_TEMPLATES_CACHE:
        return _COMPILED_TEMPLATES_CACHE[cache_key]  # type: ignore

    compiled_store: Dict[str, Dict[str, re.Pattern]] = {}
    for field, mapping in (templates or {}).items():
        cmap: Dict[str, re.Pattern] = {}
        for label, patterns in (mapping or {}).items():
            if not patterns:
                cmap[label] = re.compile(r"(?!x)x")
                continue
            try:
                joined = "|".join(f"(?:{p})" for p in patterns if p is not None)
                cmap[label] = re.compile(joined, re.I)
            except Exception:
                safe_joined = "|".join(re.escape(p) for p in patterns if p is not None)
                cmap[label] = re.compile(safe_joined, re.I)
        compiled_store[field] = cmap

    _COMPILED_TEMPLATES_CACHE = {cache_key: compiled_store}
    return compiled_store

def apply_regex_templates(df: pd.DataFrame, templates: Dict[str, Dict[str, List[str]]], col_candidates: Dict[str, str]) -> pd.DataFrame:
    if df is None or df.empty:
        return df.copy()

    df_out = df.copy(deep=False)
    compiled = compile_templates_joined(templates)

    for field in TEXT_FIELDS:
        out_col = f"regex_category_{field}"
        text_col = col_candidates.get(field) if col_candidates else None
        if not text_col or text_col not in df_out.columns:
            found = smart_find_column(df_out, DEFAULT_COLUMN_MAP.get(field, [field]))
            text_col = found
        if not text_col or text_col not in df_out.columns:
            df_out[out_col] = "Uncategorized"
            continue

        series = df_out[text_col].fillna("").astype(str)
        assigned = pd.Series("", index=series.index, dtype="string")
        mapping = compiled.get(field, {})
        for label, patt in mapping.items():
            if not patt.pattern:
                continue
            try:
                mask = series.str.contains(patt, regex=True, na=False)
            except Exception:
                mask = series.apply(lambda s: bool(patt.search(s)))
            to_set = mask & (assigned == "")
            if to_set.any():
                assigned[to_set] = label
            if (assigned != "").all():
                break
        assigned = assigned.fillna("").replace("", "Uncategorized")
        df_out[out_col] = assigned

    return df_out

def analyze_trends(df: pd.DataFrame, colmap: Dict[str, str]) -> Dict[str, pd.DataFrame]:
    opened_col = colmap["opened_at"]
    opened = pd.to_datetime(df[opened_col], errors="coerce", infer_datetime_format=True)

    if colmap.get("closed_at") and colmap["closed_at"] in df.columns:
        closed = pd.to_datetime(df[colmap["closed_at"]], errors="coerce", infer_datetime_format=True)
    else:
        closed = pd.Series(pd.NaT, index=df.index)

    ts = pd.DataFrame({
        "opened_date": opened.dt.date,
        "week": opened.dt.to_period("W").astype(str),
        "month": opened.dt.to_period("M").astype(str),
    })

    ts_open_daily = ts.groupby("opened_date").size().rename("tickets_opened").reset_index()
    ts_open_weekly = ts.groupby("week").size().rename("tickets_opened").reset_index()
    ts_open_monthly = ts.groupby("month").size().rename("tickets_opened").reset_index()
    ts_open_weekly["delta_vs_prev"] = ts_open_weekly["tickets_opened"].diff()

    state_col = colmap.get("state")
    prio_col = colmap.get("priority")
    grp_col = colmap.get("assignment_group")

    by_state = pd.DataFrame()
    by_priority = pd.DataFrame()
    by_group = pd.DataFrame()

    if state_col and state_col in df.columns:
        try:
            series = df[state_col].astype("category")
        except Exception:
            series = df[state_col]
        by_state = series.value_counts(dropna=False).rename_axis("state").reset_index(name="count")

    if prio_col and prio_col in df.columns:
        try:
            series = df[prio_col].astype("category")
        except Exception:
            series = df[prio_col]
        by_priority = series.value_counts(dropna=False).rename_axis("priority").reset_index(name="count")

    if grp_col and grp_col in df.columns:
        try:
            series = df[grp_col].astype("category")
        except Exception:
            series = df[grp_col]
        by_group = series.value_counts(dropna=False).rename_axis("assignment_group").reset_index(name="count")

    by_regex = {}
    for field in TEXT_FIELDS:
        col = f"regex_category_{field}"
        if col in df.columns:
            by_regex[field] = df[col].value_counts(dropna=False).rename_axis(col).reset_index(name="count")
        else:
            by_regex[field] = pd.DataFrame()

    result = {
        "time_daily": ts_open_daily,
        "time_weekly": ts_open_weekly,
        "time_monthly": ts_open_monthly,
        "by_state": by_state,
        "by_priority": by_priority,
        "by_group": by_group,
    }
    for field, dfc in by_regex.items():
        result[f"by_regex_{field}"] = dfc

    return result

# ---------------- Excel sheet name sanitization + uniqueness ----------------
_INVALID_SHEET_CHARS = re.compile(r'[:\\/?*\[\]]')

def _sanitize_sheet_name(name: str, fallback: str = "sheet") -> str:
    if not isinstance(name, str):
        name = str(name)
    name = _INVALID_SHEET_CHARS.sub("-", name)
    name = name.strip()
    if len(name) > 31:
        name = name[:31]
    if not name:
        name = fallback
    return name

def _unique_sheet_name(base: str, existing: set, fallback_base: str = "sheet") -> str:
    safe = _sanitize_sheet_name(base, fallback=fallback_base)
    if safe not in existing:
        existing.add(safe)
        return safe
    for i in range(1, 1000):
        suffix = f"_{i}"
        max_base_len = 31 - len(suffix)
        candidate = (safe[:max_base_len] + suffix) if len(safe) > max_base_len else safe + suffix
        if candidate not in existing:
            existing.add(candidate)
            return candidate
    fallback = f"{fallback_base}1"
    existing.add(fallback)
    return fallback

def export_to_excel(analysis: Dict[str, pd.DataFrame], out_path: str):
    dirn = os.path.dirname(out_path)
    if dirn and not os.path.exists(dirn):
        os.makedirs(dirn, exist_ok=True)

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        used = set()
        idx = 1
        for name, df in analysis.items():
            if df is None or df.empty:
                idx += 1
                continue
            sheet_base = name.replace("_", " ")
            safe_name = _unique_sheet_name(sheet_base, used, fallback_base=f"sheet{idx}")
            df.to_excel(writer, sheet_name=safe_name, index=False)
            idx += 1

# ---------------- Robust augmented export helpers and function ----------------
def _sanitize_column_name(col: str) -> str:
    return re.sub(r'[\x00:\?\/\\\*\[\]]', '-', str(col))[:128].strip() or "col"

def _sanitize_cell_value(val: str, max_len: int = 32767) -> str:
    if val is None:
        return ""
    s = str(val)
    s = s.replace("\x00", " ")
    s = re.sub(r"[\x01-\x08\x0b\x0c\x0e-\x1f]", " ", s)
    if len(s) > max_len:
        head = s[: max_len - 20]
        tail = s[-16:]
        s = f"{head}...{tail}"
    return s

def export_augmented_file(original_df: pd.DataFrame, augmented_df: pd.DataFrame, out_path: str, category_prefix: str = "category_"):
    if original_df is None:
        raise RuntimeError("No original data provided")

    df_out = original_df.copy()

    for field in TEXT_FIELDS:
        aug_col = f"regex_category_{field}"
        out_col = f"{category_prefix}{field}"
        if aug_col in augmented_df.columns:
            df_out[out_col] = augmented_df[aug_col].astype(str).fillna("").values
        else:
            df_out[out_col] = "Uncategorized"

    df_out.columns = [_sanitize_column_name(c) for c in df_out.columns]

    dirn = os.path.dirname(out_path)
    if dirn and not os.path.exists(dirn):
        os.makedirs(dirn, exist_ok=True)

    try:
        df_tmp = df_out.fillna("").astype(str)
        df_tmp = df_tmp.replace({r'[\x00]': ' '}, regex=True)
        df_tmp = df_tmp.replace({r'[\x01-\x08\x0b\x0c\x0e-\x1f]': ' '}, regex=True)
        for col in df_tmp.columns:
            df_tmp[col] = df_tmp[col].apply(lambda v: _sanitize_cell_value(v))
        df_out = df_tmp
    except Exception:
        for c in df_out.columns:
            df_out[c] = df_out[c].astype(str).fillna("").apply(lambda v: _sanitize_cell_value(v))

    df_out = df_out.fillna("").astype(str)

    ext = os.path.splitext(out_path)[1].lower()

    if len(df_out) >= CSV_EXPORT_THRESHOLD:
        csv_path = os.path.splitext(out_path)[0] + ".csv"
        df_out.to_csv(csv_path, index=False, encoding="utf-8")
        return

    if ext in [".xls", ".xlsx"]:
        fd, tmp_path = tempfile.mkstemp(suffix=ext)
        os.close(fd)
        try:
            with pd.ExcelWriter(tmp_path, engine="openpyxl") as writer:
                used = set()
                sheet_name = _unique_sheet_name("data", used, fallback_base="data")
                df_out.to_excel(writer, index=False, sheet_name=sheet_name)
            try:
                shutil.move(tmp_path, out_path)
            except Exception:
                try:
                    if os.path.exists(out_path):
                        os.remove(out_path)
                    shutil.move(tmp_path, out_path)
                except Exception as e_move:
                    if os.path.exists(tmp_path):
                        os.remove(tmp_path)
                    raise RuntimeError(f"Could not move temp file to target path: {e_move}")
            return
        except Exception as e:
            if os.path.exists(tmp_path):
                os.remove(tmp_path)
            fallback_csv = os.path.splitext(out_path)[0] + "_augmented.csv"
            try:
                df_out.to_csv(fallback_csv, index=False, encoding="utf-8")
            except Exception as e_csv:
                raise RuntimeError(f"Excel export failed: {e}; CSV fallback also failed: {e_csv}")
            raise RuntimeError(f"Excel export failed: {e}; wrote fallback CSV to: {fallback_csv}")
    else:
        df_out.to_csv(out_path, index=False, encoding="utf-8")
        return

# ---------------- UI ----------------
class FileDropArea(QtWidgets.QFrame):
    fileDropped = QtCore.Signal(str)
    def __init__(self):
        super().__init__()
        self.setAcceptDrops(True)
        self.setFrameShape(QtWidgets.QFrame.StyledPanel)
        self.setStyleSheet("border: 2px dashed #6c757d; border-radius: 8px;")
        layout = QtWidgets.QVBoxLayout(self)
        label = QtWidgets.QLabel("Drag & drop ServiceNow CSV/XLS here or click to select")
        label.setAlignment(QtCore.Qt.AlignCenter)
        layout.addWidget(label)
    def mousePressEvent(self, event):
        dlg = QtWidgets.QFileDialog(self)
        dlg.setFileMode(QtWidgets.QFileDialog.ExistingFile)
        dlg.setNameFilters(["Data files (*.csv *.xls *.xlsx)", "All files (*)"])
        if dlg.exec():
            files = dlg.selectedFiles()
            if files:
                self.fileDropped.emit(files[0])
    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
    def dropEvent(self, event):
        urls = event.mimeData().urls()
        if urls:
            path = urls[0].toLocalFile()
            self.fileDropped.emit(path)

class PandasModel(QtCore.QAbstractTableModel):
    def __init__(self, df=pd.DataFrame(), parent=None):
        super().__init__(parent)
        self._df = df
    def rowCount(self, parent=None): return len(self._df)
    def columnCount(self, parent=None): return len(self._df.columns)
    def data(self, index, role=QtCore.Qt.DisplayRole):
        if not index.isValid(): return None
        if role == QtCore.Qt.DisplayRole:
            row, col = index.row(), index.column()
            try:
                val = self._df.iloc[row, col]
                return "" if pd.isna(val) else str(val)
            except Exception:
                return ""
        return None
    def headerData(self, section, orientation, role=QtCore.Qt.DisplayRole):
        if role == QtCore.Qt.DisplayRole:
            if orientation == QtCore.Qt.Horizontal:
                return str(self._df.columns[section])
            else:
                return str(section)
        return None

class FilterableTable(QtWidgets.QWidget):
    def __init__(self, df: pd.DataFrame):
        super().__init__()
        layout = QtWidgets.QVBoxLayout(self)
        self.filterEdit = QtWidgets.QLineEdit()
        self.filterEdit.setPlaceholderText("Type to filter...")
        layout.addWidget(self.filterEdit)
        self.table = QtWidgets.QTableView()
        layout.addWidget(self.table)

        preview_df = df.head(UI_PREVIEW_ROWS).copy() if df is not None else pd.DataFrame()
        model = PandasModel(preview_df)
        self.proxy = QtCore.QSortFilterProxyModel()
        self.proxy.setSourceModel(model)
        self.proxy.setFilterCaseSensitivity(QtCore.Qt.CaseInsensitive)
        self.proxy.setFilterKeyColumn(-1)
        self.table.setModel(self.proxy)
        self.table.setSortingEnabled(True)
        self.filterEdit.textChanged.connect(self.proxy.setFilterFixedString)

class TemplatesEditor(QtWidgets.QWidget):
    templatesChanged = QtCore.Signal(dict)
    def __init__(self, store: TemplateStore):
        super().__init__()
        self.store = store
        self.setLayout(QtWidgets.QVBoxLayout())

        header = QtWidgets.QHBoxLayout()
        self.noteEdit = QtWidgets.QLineEdit()
        self.noteEdit.setPlaceholderText("Change note (e.g., 'added login patterns')")
        saveBtn = QtWidgets.QPushButton("Save templates")
        saveBtn.clicked.connect(self.save_templates)
        header.addWidget(self.noteEdit)
        header.addWidget(saveBtn)
        self.layout().addLayout(header)

        splitter = QtWidgets.QSplitter(QtCore.Qt.Horizontal)
        self.layout().addWidget(splitter, 1)

        left = QtWidgets.QWidget()
        left.setLayout(QtWidgets.QVBoxLayout())
        left_label = QtWidgets.QLabel("Current templates JSON per field")
        description = QtWidgets.QLabel(
            "Structure: {\"short_description\": {\"Label A\": [\"regex1\",\"regex2\"], ...}, \"description\": {...}, \"close_notes\": {...}, \"work_notes\": {...}}"
        )
        description.setWordWrap(True)
        self.currentEdit = QtWidgets.QPlainTextEdit()
        self.currentEdit.setPlaceholderText(json.dumps({f: {} for f in TEXT_FIELDS}, indent=2))
        left.layout().addWidget(left_label)
        left.layout().addWidget(description)
        left.layout().addWidget(self.currentEdit)
        splitter.addWidget(left)

        right = QtWidgets.QWidget()
        right.setLayout(QtWidgets.QVBoxLayout())
        right_label = QtWidgets.QLabel("History (double-click to revert)")
        self.historyList = QtWidgets.QListWidget()
        self.historyList.itemDoubleClicked.connect(self.revert_selected)
        right.layout().addWidget(right_label)
        right.layout().addWidget(self.historyList)
        splitter.addWidget(right)

        self.load_from_store()

    def load_from_store(self):
        current = self.store.get_current()
        self.currentEdit.setPlainText(json.dumps(current, indent=2, ensure_ascii=False))
        self.historyList.clear()
        for idx, item in enumerate(self.store.list_history()):
            ts = item.get("timestamp", "")
            note = item.get("note", "")
            templates = item.get("templates", {})
            labels = []
            for f in TEXT_FIELDS:
                keys = templates.get(f, {}).keys() if templates.get(f) else []
                labels.append(f"{f}:{','.join(keys) if keys else '-'}")
            self.historyList.addItem(f"[{idx}] {ts} — {note} — " + " | ".join(labels))

    def save_templates(self):
        txt = self.currentEdit.toPlainText()
        try:
            parsed = json.loads(txt)
            if not isinstance(parsed, dict):
                raise ValueError("Top level must be a JSON object mapping field -> {label: [regex,...]}")
            normalized = {}
            for f in TEXT_FIELDS:
                obj = parsed.get(f, {})
                if not isinstance(obj, dict):
                    raise ValueError(f"Field '{f}' must map to an object of labels: [regex,...]")
                for lbl, pats in obj.items():
                    if not isinstance(lbl, str) or not isinstance(pats, list) or not all(isinstance(p, str) for p in pats):
                        raise ValueError(f"In field '{f}', label '{lbl}' must map to a list of regex strings.")
                normalized[f] = obj
            note = self.noteEdit.text().strip() or "edit"
            self.store.set_current(normalized, note=note)
            global _COMPILED_TEMPLATES_CACHE
            _COMPILED_TEMPLATES_CACHE = {}
            self.load_from_store()
            self.templatesChanged.emit(normalized)
            QtWidgets.QMessageBox.information(self, "Saved", "Templates saved and applied.")
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Invalid JSON", str(e))

    def revert_selected(self, item):
        idx_text = item.text().split("]")[0].strip("[")
        try:
            idx = int(idx_text)
            self.store.revert_to(idx)
            global _COMPILED_TEMPLATES_CACHE
            _COMPILED_TEMPLATES_CACHE = {}
            self.load_from_store()
            self.templatesChanged.emit(self.store.get_current())
            QtWidgets.QMessageBox.information(self, "Reverted", f"Reverted to history index {idx}.")
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Revert failed", str(e))

class TrendsApp(QtWidgets.QMainWindow):
    def __init__(self):
        super().__init__()
        # set window icon (title bar)
        try:
            abs_icon = os.path.abspath(LOGO_PATH)
            icon = QtGui.QIcon(abs_icon)
            if not icon.isNull():
                self.setWindowIcon(icon)
        except Exception:
            pass

        self.setWindowTitle(APP_TITLE)
        self.resize(1200, 780)
        self.store = TemplateStore()
        self.df = None
        self.analysis = {}
        self.augmented_df = None

        tabs = QtWidgets.QTabWidget()
        self.setCentralWidget(tabs)

        # Upload tab
        uploadTab = QtWidgets.QWidget()
        uploadTab.setLayout(QtWidgets.QVBoxLayout())
        self.drop = FileDropArea()
        self.drop.fileDropped.connect(self.load_file)
        uploadTab.layout().addWidget(self.drop)
        self.mapPanel = QtWidgets.QGroupBox("Column mapping (set column names for each field)")
        self.mapPanel.setLayout(QtWidgets.QFormLayout())
        uploadTab.layout().addWidget(self.mapPanel)
        self.mapEdits = {}
        for key, targets in DEFAULT_COLUMN_MAP.items():
            edit = QtWidgets.QLineEdit()
            edit.setPlaceholderText(f"Auto-detect from: {', '.join(targets)}")
            self.mapPanel.layout().addRow(QtWidgets.QLabel(key), edit)
            self.mapEdits[key] = edit
        for f in TEXT_FIELDS:
            if f not in self.mapEdits:
                edit = QtWidgets.QLineEdit()
                edit.setPlaceholderText(f"Column name for {f}")
                self.mapPanel.layout().addRow(QtWidgets.QLabel(f), edit)
                self.mapEdits[f] = edit

        analyzeBtn = QtWidgets.QPushButton("Analyze")
        analyzeBtn.clicked.connect(self.run_analysis)
        uploadTab.layout().addWidget(analyzeBtn)
        tabs.addTab(uploadTab, "Upload")

        # Trends tab
        self.trendsTab = QtWidgets.QTabWidget()
        tabs.addTab(self.trendsTab, "Trends")

        # Templates tab
        templatesTab = TemplatesEditor(self.store)
        templatesTab.templatesChanged.connect(self.on_templates_changed)
        tabs.addTab(templatesTab, "Templates")

        # Export tab
        exportTab = QtWidgets.QWidget()
        exportTab.setLayout(QtWidgets.QFormLayout())
        self.pathEdit = QtWidgets.QLineEdit(EXPORT_FILE_DEFAULT)
        self.augPathEdit = QtWidgets.QLineEdit(EXPORT_AUGMENTED_DEFAULT)
        self.categoryPrefixEdit = QtWidgets.QLineEdit("category_")
        btn_export_analysis = QtWidgets.QPushButton("Export Analysis to Excel")
        btn_export_analysis.clicked.connect(self.export_excel)
        btn_export_augmented = QtWidgets.QPushButton("Export Original + Category Columns")
        btn_export_augmented.clicked.connect(self.export_augmented)
        exportTab.layout().addRow(QtWidgets.QLabel("Analysis file path"), self.pathEdit)
        exportTab.layout().addRow(btn_export_analysis)
        exportTab.layout().addRow(QtWidgets.QLabel("Augmented data file path (original + categories)"), self.augPathEdit)
        exportTab.layout().addRow(QtWidgets.QLabel("Category column prefix (will be appended before field name)"), self.categoryPrefixEdit)
        exportTab.layout().addRow(btn_export_augmented)
        tabs.addTab(exportTab, "Export")

        if HAS_QDARK:
            qdarktheme.setup_theme("auto")
        else:
            self._apply_fusion_dark()

    def _apply_fusion_dark(self):
        app = QtWidgets.QApplication.instance()
        app.setStyle("Fusion")
        dark = QtGui.QPalette()
        dark.setColor(QtGui.QPalette.Window, QtGui.QColor(53, 53, 53))
        dark.setColor(QtGui.QPalette.WindowText, QtCore.Qt.white)
        dark.setColor(QtGui.QPalette.Base, QtGui.QColor(25, 25, 25))
        dark.setColor(QtGui.QPalette.AlternateBase, QtGui.QColor(53, 53, 53))
        dark.setColor(QtGui.QPalette.ToolTipBase, QtCore.Qt.white)
        dark.setColor(QtGui.QPalette.ToolTipText, QtCore.Qt.white)
        dark.setColor(QtGui.QPalette.Text, QtCore.Qt.white)
        dark.setColor(QtGui.QPalette.Button, QtGui.QColor(53, 53, 53))
        dark.setColor(QtGui.QPalette.ButtonText, QtCore.Qt.white)
        dark.setColor(QtGui.QPalette.BrightText, QtGui.QColor(255,0,0))
        dark.setColor(QtGui.QPalette.Highlight, QtGui.QColor(76, 163, 224))
        dark.setColor(QtGui.QPalette.HighlightedText, QtCore.Qt.black)
        app.setPalette(dark)

    def load_file(self, path):
        try:
            self.df = load_file(path)
            self.df.columns = [c.strip() for c in self.df.columns]
            for key, targets in DEFAULT_COLUMN_MAP.items():
                found = smart_find_column(self.df, targets)
                if found:
                    self.mapEdits[key].setText(found)
            for f in TEXT_FIELDS:
                found = smart_find_column(self.df, [f])
                if found:
                    self.mapEdits[f].setText(found)
            QtWidgets.QMessageBox.information(self, "Loaded", f"{len(self.df)} rows loaded")
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Load failed", str(e))

    def run_analysis(self):
        if self.df is None:
            QtWidgets.QMessageBox.warning(self, "No data", "Please upload a CSV/XLS first.")
            return
        colmap = {}
        for key, edit in self.mapEdits.items():
            val = edit.text().strip()
            if val and val in self.df.columns:
                colmap[key] = val
        if not colmap.get("opened_at"):
            QtWidgets.QMessageBox.critical(self, "Missing columns", "Need at least 'opened_at'.")
            return
        if not any(colmap.get(f) for f in TEXT_FIELDS):
            QtWidgets.QMessageBox.warning(self, "No text fields mapped", "No text fields (short_description/description/close_notes/work_notes) were mapped. Regex categories will be empty.")

        try:
            self.augmented_df = apply_regex_templates(self.df, self.store.get_current(), colmap)
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Regex application failed", str(e))
            return

        try:
            self.analysis = analyze_trends(self.augmented_df, colmap)
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Analysis failed", str(e))
            return

        self.trendsTab.clear()
        for name, df in self.analysis.items():
            widget = FilterableTable(df)
            self.trendsTab.addTab(widget, name.replace("_", " ").title())

        QtWidgets.QMessageBox.information(self, "Analysis complete", "Analysis and regex categorization complete.")

    def export_excel(self):
        if not self.analysis:
            QtWidgets.QMessageBox.warning(self, "No analysis", "Run analysis before exporting.")
            return
        out_path = self.pathEdit.text().strip() or EXPORT_FILE_DEFAULT
        try:
            export_to_excel(self.analysis, out_path)
            QtWidgets.QMessageBox.information(self, "Exported", f"Excel exported to:\n{out_path}")
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Export failed", str(e))

    def export_augmented(self):
        if self.df is None or self.augmented_df is None:
            QtWidgets.QMessageBox.warning(self, "No augmented data", "Run analysis to generate categories first.")
            return
        out_path = self.augPathEdit.text().strip() or EXPORT_AUGMENTED_DEFAULT
        category_prefix = self.categoryPrefixEdit.text().strip() or "category_"
        try:
            export_augmented_file(self.df, self.augmented_df, out_path, category_prefix)
            QtWidgets.QMessageBox.information(self, "Exported", f"Augmented file exported to:\n{out_path}\nCategory prefix: {category_prefix}")
        except RuntimeError as rexc:
            QtWidgets.QMessageBox.warning(self, "Excel export failed, fallback written", str(rexc))
        except Exception as e:
            QtWidgets.QMessageBox.critical(self, "Export failed", str(e))

    def on_templates_changed(self, _templates):
        if self.df is not None:
            self.run_analysis()

# ---------------- Windows taskbar AppID helper ----------------
def _set_windows_appid(app_id: str):
    """
    On Windows set a distinct AppUserModelID so the taskbar shows the application icon
    and groups windows correctly. Call before creating the main window and set QApplication icon.
    """
    if sys.platform != "win32":
        return
    try:
        # Set AppUserModelID for current process
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(app_id)
    except Exception:
        pass

def main():
    # If running on Windows, set AppUserModelID before creating the QApplication
    if sys.platform == "win32":
        # Choose an app id unique to your application
        appid = "com.example.servicenow.tickettrends"  # change to your company/app id if desired
        _set_windows_appid(appid)

    app = QtWidgets.QApplication(sys.argv)

    # Set global application icon (taskbar/window) using absolute path
    try:
        abs_icon = os.path.abspath(LOGO_PATH)
        app_icon = QtGui.QIcon(abs_icon)
        if not app_icon.isNull():
            app.setWindowIcon(app_icon)
    except Exception:
        pass

    app.setApplicationName(APP_TITLE)

    w = TrendsApp()

    # Ensure main window icon is set (again) with absolute path before show
    try:
        abs_icon = os.path.abspath(LOGO_PATH)
        icon = QtGui.QIcon(abs_icon)
        if not icon.isNull():
            w.setWindowIcon(icon)
    except Exception:
        pass

    w.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
