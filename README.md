# Spotfire-Dxp-Details-Extractor

This IronPython script extracts structural metadata from a Spotfire analysis file and exports it into three CSV files: pages.csv, visualizations.csv, and data_tables.csv.  

The script scans all pages, visualizations, and data tables in the document, capturing details such as page order, visualization type, data table bindings, marking and filtering schemes, and axis expressions (X, Y, Color, Size).  

It is designed for inventory, documentation, governance, and migration assessments, helping teams understand report structure before refactoring or modernization.  

Output files provide a structured overview of the analysis for audit, scoping, and dependency analysis purposes.  

```
# Spotfire Basic Metadata Extractor (Pages, Visualizations, Data Tables)

# Author: Your team

# Scope: Phase-1 Inventory & Scoping

# Output: Three CSV files in chosen folder:

#         - pages.csv

#         - visualizations.csv

#         - data_tables.csv

from System import DateTime

from System.IO import Directory, Path, StreamWriter

from System.Text import Encoding

#from System.Windows.Forms import FolderBrowserDialog, DialogResult
 
import clr

clr.AddReference("System.Windows.Forms")

clr.AddReference("System.Drawing")

from System.Windows.Forms import FolderBrowserDialog, DialogResult
 
# Spotfire APIs

from Spotfire.Dxp.Application.Visuals import *#VisualTypeIdentifiers, Visualization, BarChart, LineChart, ScatterPlot, CrossTable, MapChart

from Spotfire.Dxp.Data import DataTable

# ==============================

# CONFIG

# ==============================

# Optional: hard-code the output directory here. Leave empty "" to choose at runtime.

OUTPUT_DIR = ""   # e.g., r"C:\Temp\spotfire_inventory"

# ==============================

# Helpers

# ==============================

def pick_folder():

    dlg = FolderBrowserDialog()

    dlg.Description = "Select output folder for Spotfire inventory CSVs"

    if dlg.ShowDialog() == DialogResult.OK:

        return dlg.SelectedPath

    return None

def ensure_folder(folder):

    if not folder:

        return None

    if not Directory.Exists(folder):

        Directory.CreateDirectory(folder)

    return folder

def csv_escape(val):

    if val is None:

        return ""

    s = unicode(val)  # IronPython 2.x

    # normalize newlines/spaces

    s = s.replace("\r\n", " ").replace("\n", " ").replace("\r", " ").strip()

    # escape quotes

    if '"' in s:

        s = s.replace('"', '""')

    # always quote to be safe (commas/semicolons in expressions are common)

    return u'"%s"' % s

def write_csv(path, header_list, rows_iterable):

    sw = StreamWriter(path, False, Encoding.UTF8)

    try:

        sw.WriteLine(",".join([csv_escape(h) for h in header_list]))

        for row in rows_iterable:

            sw.WriteLine(",".join([csv_escape(col) for col in row]))

    finally:

        sw.Flush()

        sw.Close()

def get_visual_type_name(visual):

    # visual.TypeId is a GUID-like identifier; map common types to friendly names.

    tid = visual.TypeId

    # Fallback to TypeId string if no simple match is known

    name = unicode(tid)

    try:

        # Use 'As[...]' checks for common visual classes

        if visual.AsBarChart:      return "Bar Chart"

        if visual.AsLineChart:     return "Line Chart"

        if visual.AsScatterPlot:   return "Scatter Plot"

        if visual.AsCrossTable:    return "Cross Table"

        if visual.AsMapChart:      return "Map Chart"

        # You can add more casts here (KPIChart, PieChart, HeatMap, etc.) in your advanced extractor

    except:

        pass

    return name

def get_visual_axes_expressions(visual):

    """

    Returns a dict of generic axis/role expressions per viz type.

    Not all properties exist on all visuals. We keep it defensive.

    Keys we try to fill: X, Y, Color, Size, Tooltip

    Cross Table: we put Row/Column hierarchies into X and Y respectively.

    """

    expr = {"X":"", "Y":"", "Color":"", "Size":"", "Tooltip":""}

    try:

        bc = visual.AsBarChart

        if bc:

            expr["X"] = getattr(bc.CategoryAxis, "Expression", "") or ""

            expr["Y"] = getattr(bc.ValueAxis, "Expression", "") or ""

            expr["Color"] = getattr(getattr(bc, "ColorAxis", None), "Expression", "") or ""

            return expr

    except: pass

    try:

        lc = visual.AsLineChart

        if lc:

            expr["X"] = getattr(lc.XAxis, "Expression", "") or ""

            expr["Y"] = getattr(lc.YAxis, "Expression", "") or ""

            expr["Color"] = getattr(getattr(lc, "ColorAxis", None), "Expression", "") or ""

            return expr

    except: pass

    try:

        sc = visual.AsScatterPlot

        if sc:

            expr["X"] = getattr(sc.XAxis, "Expression", "") or ""

            expr["Y"] = getattr(sc.YAxis, "Expression", "") or ""

            expr["Color"] = getattr(getattr(sc, "ColorAxis", None), "Expression", "") or ""

            expr["Size"]  = getattr(getattr(sc, "SizeAxis",  None), "Expression", "") or ""

            return expr

    except: pass

    try:

        ct = visual.AsCrossTable

        if ct:

            # Row/Column hierarchies (list of hierarchy objects with Expression property)

            try:

                rows = [h.Expression for h in ct.RowHierarchies]

            except:

                rows = []

            try:

                cols = [h.Expression for h in ct.ColumnHierarchies]

            except:

                cols = []

            expr["X"] = "; ".join([r for r in rows if r])

            expr["Y"] = "; ".join([c for c in cols if c])

            return expr

    except: pass

    try:

        mc = visual.AsMapChart

        if mc:

            # Advanced: per-layer expressions; for basic extractor we leave blank.

            return expr

    except: pass

    # Unknown/unsupported type in the basic extractor

    return expr

# ==============================

# Resolve and prepare output folder

# ==============================

out_dir = OUTPUT_DIR

if not out_dir:

    out_dir = pick_folder()

if not out_dir:

    raise Exception("No output folder selected. Aborting.")

ensure_folder(out_dir)

timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss")

pages_path = Path.Combine(out_dir, "pages.csv")

viz_path = Path.Combine(out_dir, "visualizations.csv")

tables_path = Path.Combine(out_dir, "data_tables.csv")

# ==============================

# Extract: Pages

# ==============================

pages_header = ["Page_Order", "Page_Name", "Purpose_Placeholder", "Primary_Audience_Placeholder"]

pages_rows = []

order = 1

for page in Document.Pages:

    # Page.Title is user-facing

    pages_rows.append([order, page.Title, "", ""])

    order += 1

write_csv(pages_path, pages_header, pages_rows)

# ==============================

# Extract: Visualizations

# ==============================

viz_header = [

    "Page_Name", "Visualization_Name", "Viz_Type",

    "Data_Table", "Marking", "Filtering_Scheme",

    "X_Axis_Expr", "Y_Axis_Expr", "Color_Expr", "Size_Expr", "Tooltip_Expr"

]

viz_rows = []

for page in Document.Pages:

    for visual in page.Visuals:

        # Visual Title (can be empty if user hid title)

        viz_name = unicode(visual.Title) if visual.Title else ""

        viz_type = get_visual_type_name(visual)

        # Data table, marking, filtering scheme (through Visualization base)

        data_table_name = ""

        marking_name = ""

        filtering_scheme_name = ""

        try:

            v = visual.AsVisualization

            if v:

                try:

                    if v.Data and v.Data.DataTableReference:

                        data_table_name = v.Data.DataTableReference.Name

                except: pass

                try:

                    if v.Data and v.Data.MarkingReference:

                        marking_name = v.Data.MarkingReference.Name

                except: pass

                try:

                    if v.Data and v.Data.FilteringSchemeReference:

                        filtering_scheme_name = v.Data.FilteringSchemeReference.Name

                except: pass

        except:

            pass

        # Expressions (best-effort per viz type)

        ex = get_visual_axes_expressions(visual)

        viz_rows.append([

            page.Title, viz_name, viz_type,

            data_table_name, marking_name, filtering_scheme_name,

            ex.get("X",""), ex.get("Y",""), ex.get("Color",""), ex.get("Size",""), ex.get("Tooltip","")

        ])

write_csv(viz_path, viz_header, viz_rows)

# ==============================

# Extract: Data Tables

# ==============================

tables_header = ["Data_Table", "Row_Count", "Column_Count"]

tables_rows = []

for dt in Document.Data.Tables:

    try:

        name = dt.Name

    except:

        name = ""

    try:

        rows = dt.RowCount

    except:

        rows = ""

    try:

        cols = dt.Columns.Count

    except:

        cols = ""

    tables_rows.append([name, rows, cols])

write_csv(tables_path, tables_header, tables_rows)

# ==============================

# Done

# ==============================

# You can add a small confirmation by writing a row count summary to the console

# (View → Panels → Script Console) if desired:

print("Spotfire basic inventory exported to: " + out_dir)

print("Pages:         %d" % len(pages_rows))

print("Visualizations:%d" % len(viz_rows))

print("Data Tables:   %d" % len(tables_rows))
```
