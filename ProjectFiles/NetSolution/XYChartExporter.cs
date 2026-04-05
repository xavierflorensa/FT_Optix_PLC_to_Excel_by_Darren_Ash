#region Using directives
using System;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using Xdr = DocumentFormat.OpenXml.Drawing.Spreadsheet;
using FTOptix.CommunicationDriver;
using FTOptix.Core;
using FTOptix.CoreBase;
using FTOptix.HMIProject;
using FTOptix.NativeUI;
using FTOptix.NetLogic;
using FTOptix.RAEtherNetIP;
using FTOptix.Report;
using FTOptix.Retentivity;
using FTOptix.UI;
using FTOptix.WebUI;
using UAManagedCore;
using FTOptix.InfluxDBStore;
using FTOptix.Store;
using FTOptix.InfluxDBStoreRemote;
using FTOptix.DataLogger;
using OpcUa = UAManagedCore.OpcUa;
#endregion

// ============================================================
//  XYChartExporter – FactoryTalk Optix NetLogic
// ============================================================
//  REQUIRED NuGet package (add to project .csproj):
//      DocumentFormat.OpenXml  (version 2.x or 3.x)
//
//  VARIABLES – create these as children of this NetLogic node
//  in Optix Studio (all are String type unless noted):
//  ┌─────────────────────────┬────────────┬────────────────────────────────────────────────────┐
//  │ Variable Name           │ Type       │ Example / Notes                                    │
//  ├─────────────────────────┼────────────┼────────────────────────────────────────────────────┤
//  │ XTagPath                │ String     │ CommDrivers/EIP1/Ctrl/Program:Main/ArrayX          │
//  │                         │            │ (project-relative browse path)                     │
//  │ YTagPath                │ String     │ CommDrivers/EIP1/Ctrl/Program:Main/ArrayY          │
//  │                         │            │ (project-relative browse path)                     │
//  │ ChartTitle              │ String     │ Process XY Response                                │
//  │ XAxisName               │ String     │ Time (s)                                           │
//  │ YAxisName               │ String     │ Pressure (PSI)                                     │
//  │ XColumnHeader           │ String     │ X                                                  │
//  │ YColumnHeader           │ String     │ Y                                                  │
//  │ PenType                 │ String     │ Line | LineMarker | Marker | Smooth | SmoothMarker │
//  │ PenColor                │ String     │ RRGGBB hex, e.g. 2E75B6 (no #)                     │
//  │ PenWidth                │ Int32      │ 2  (points; 1–6 recommended)                       │
//  │ MarkerColor             │ String     │ RRGGBB hex, e.g. FF0000 (no #)                     │
//  │ MarkerSize              │ Int32      │ 5  (in points)                                     │
//  │ RelativeProjectPath     │ String     │ res/exports   (relative to project root)           │
//  │ FileName                │ String     │ XYChart.xlsx                                       │
//  │ DataSheetName           │ String     │ Data                                               │
//  │ SummarySheetName        │ String     │ Summary                                            │
//  │ ExportStatus            │ String     │ (written by code – read-only at runtime)           │
//  └─────────────────────────┴────────────┴────────────────────────────────────────────────────┘
// ============================================================
public class XYChartExporter : BaseNetLogic
{
    public override void Start()
    {
        // Insert code to be executed when the user-defined logic is started
    }

    public override void Stop()
    {
        // Insert code to be executed when the user-defined logic is stopped
    }
    // ── Variable name constants ───────────────────────────────
    private const string V_X_TAG_PATH = "XTagPath";
    private const string V_Y_TAG_PATH = "YTagPath";
    private const string V_CHART_TITLE = "ChartTitle";
    private const string V_X_AXIS = "XAxisName";
    private const string V_Y_AXIS = "YAxisName";
    private const string V_X_COL_HDR = "XColumnHeader";
    private const string V_Y_COL_HDR = "YColumnHeader";
    private const string V_PEN_TYPE = "PenType";
    private const string V_PEN_COLOR = "PenColor";
    private const string V_PEN_WIDTH = "PenWidth";
    private const string V_MARKER_COLOR = "MarkerColor";
    private const string V_MARKER_SIZE = "MarkerSize";
    private const string V_FILE_PATH = "RelativeProjectPath";
    private const string V_FILE_NAME = "FileName";
    private const string V_DATA_SHEET = "DataSheetName";
    private const string V_SUMMARY_SHEET = "SummarySheetName";
    private const string V_STATUS = "ExportStatus";

    // ── Chart anchor position (cells B2 → O30 on Summary sheet) ─
    private const int CHART_FROM_COL = 1;
    private const int CHART_FROM_ROW = 1;
    private const int CHART_TO_COL = 14;
    private const int CHART_TO_ROW = 28;

    // =============================================================
    //  PUBLIC EXPORT METHODS
    // =============================================================

    /// <summary>
    /// Main entry point. Reads X/Y arrays from the PLC tags and
    /// generates a new Excel workbook with a Data sheet and a
    /// Summary sheet containing an XY scatter chart.
    /// Bind a button's PressedEventHandler to this method.
    /// </summary>
    [ExportMethod]
    public void ExportXYDataToExcel()
    {
        SetStatus("Running…");
        try
        {
            Log.Info(nameof(XYChartExporter), "Export started.");
            var cfg = ReadConfig();

            double[] xData = ReadArrayTag(cfg.XTagPath, "X");
            double[] yData = ReadArrayTag(cfg.YTagPath, "Y");

            if (xData == null || yData == null)
            {
                SetStatus("ERROR: Tag read failed – see Output log.");
                return;
            }

            int count = Math.Min(xData.Length, yData.Length);
            if (count == 0)
            {
                SetStatus("WARNING: 0 data points – nothing to export.");
                return;
            }

            string fullPath = ResolveFilePath(cfg.RelativeProjectPath, cfg.FileName);
            EnsureDirectory(fullPath);

            BuildWorkbook(
                fullPath,
                xData.Take(count).ToArray(),
                yData.Take(count).ToArray(),
                cfg);

            string msg = $"OK – {count} points → {fullPath}";
            SetStatus(msg);
            Log.Info(nameof(XYChartExporter), msg);
        }
        catch (Exception ex)
        {
            string msg = $"ERROR: {ex.Message}";
            SetStatus(msg);
            Log.Error(nameof(XYChartExporter), $"{msg}\n{ex.StackTrace}");
        }
    }

    /// <summary>
    /// Validates that both tags exist and are readable arrays.
    /// Writes a summary to ExportStatus and the Output log.
    /// Useful to call from an "Test Tags" button during commissioning.
    /// </summary>
    [ExportMethod]
    public void TestTagConnection()
    {
        try
        {
            var cfg = ReadConfig();
            var xData = ReadArrayTag(cfg.XTagPath, "X");
            var yData = ReadArrayTag(cfg.YTagPath, "Y");

            int xLen = xData?.Length ?? -1;
            int yLen = yData?.Length ?? -1;

            string msg = $"X tag: {(xData != null ? $"OK ({xLen} elements)" : "FAIL")}  |  " +
                         $"Y tag: {(yData != null ? $"OK ({yLen} elements)" : "FAIL")}";
            SetStatus(msg);
            Log.Info(nameof(XYChartExporter), $"Tag test – {msg}");
        }
        catch (Exception ex)
        {
            SetStatus($"ERROR: {ex.Message}");
            Log.Error(nameof(XYChartExporter), ex.Message);
        }
    }

    // =============================================================
    //  CONFIGURATION
    // =============================================================

    private ExportConfig ReadConfig() => new ExportConfig
    {
        XTagPath = GetStr(V_X_TAG_PATH),
        YTagPath = GetStr(V_Y_TAG_PATH),
        ChartTitle = GetStr(V_CHART_TITLE, "XY Chart"),
        XAxisName = GetStr(V_X_AXIS, "X Axis"),
        YAxisName = GetStr(V_Y_AXIS, "Y Axis"),
        XColumnHeader = GetStr(V_X_COL_HDR, "X"),
        YColumnHeader = GetStr(V_Y_COL_HDR, "Y"),
        PenType = GetStr(V_PEN_TYPE, "Line"),
        PenColor = NormaliseHex(GetStr(V_PEN_COLOR, "2E75B6")),
        PenWidth = GetInt(V_PEN_WIDTH, 2),
        MarkerColor = NormaliseHex(GetStr(V_MARKER_COLOR, "FF0000")),
        MarkerSize = GetInt(V_MARKER_SIZE, 5),
        RelativeProjectPath = GetStr(V_FILE_PATH, "res/exports"),
        FileName = GetStr(V_FILE_NAME, "XYChart.xlsx"),
        DataSheetName = GetStr(V_DATA_SHEET, "Data"),
        SummarySheetName = GetStr(V_SUMMARY_SHEET, "Summary"),
    };

    // =============================================================
    //  TAG READ
    // =============================================================

    /// <summary>
    /// Resolves a tag by its Optix browse path relative to the project
    /// root (e.g. "CommDrivers/EIP1/Controller/Program:Main/ArrayX").
    /// Returns a double[] regardless of the PLC's native array type.
    /// </summary>
    private double[] ReadArrayTag(string tagPath, string label)
    {
        if (string.IsNullOrWhiteSpace(tagPath))
        {
            Log.Error(nameof(XYChartExporter), $"{label} tag path is empty.");
            return null;
        }

        IUAVariable variable = null;

        try
        {
            variable = Project.Current.Get<IUAVariable>(tagPath);
        }
        catch (Exception ex)
        {
            Log.Error(nameof(XYChartExporter),
                $"{label} tag browse path '{tagPath}' could not be resolved: {ex.Message}");
            return null;
        }

        if (variable == null)
        {
            Log.Error(nameof(XYChartExporter),
                $"{label} tag not found at browse path: '{tagPath}'. " +
                "Verify the path is relative to the project root, e.g. " +
                "'CommDrivers/EIP1/Controller/Program:Main/ArrayX'.");
            return null;
        }

        try
        {
            //Read tag with RemoteRead is case tag is not on scan
            UAValue uaVal = variable.RemoteRead();

            // Cast directly to Array — if the tag is not an array type this returns null
            Array rawArray = uaVal.Value as Array;
            if (rawArray == null)
            {
                Log.Error(nameof(XYChartExporter),
                    $"Tag '{tagPath}' is not a numeric array or its value could not be read. " +
                    "Ensure the tag maps to an array type (e.g. REAL[], DINT[], INT[]).");
                return null;
            }

            double[] result = new double[rawArray.Length];
            for (int i = 0; i < rawArray.Length; i++)
            {
                result[i] = Convert.ToDouble(rawArray.GetValue(i));
            }

            return result;
        }
        catch (Exception ex)
        {
            Log.Error(nameof(XYChartExporter),
                $"Error reading array from tag '{tagPath}': {ex.Message}");
            return null;
        }
    }

    // =============================================================
    //  WORKBOOK BUILDER
    // =============================================================

    private void BuildWorkbook(string filePath, double[] xData, double[] yData, ExportConfig cfg)
    {
        using var doc = SpreadsheetDocument.Create(filePath, SpreadsheetDocumentType.Workbook);

        var wbPart = doc.AddWorkbookPart();
        wbPart.Workbook = new Workbook();

        // Set the Summary sheet (index 1) as the active tab when the workbook opens
        var bookViews = new BookViews();
        bookViews.Append(new WorkbookView { ActiveTab = 1U });
        wbPart.Workbook.Append(bookViews);

        var sheets = wbPart.Workbook.AppendChild(new Sheets());

        // ── Sheet 1 : Data ───────────────────────────────────────
        var dataPart = wbPart.AddNewPart<WorksheetPart>();
        var sheetData = new SheetData();
        dataPart.Worksheet = new Worksheet(sheetData);

        FillDataSheet(sheetData, xData, yData, cfg);
        dataPart.Worksheet.Save();

        sheets.Append(new Sheet
        {
            Id = wbPart.GetIdOfPart(dataPart),
            SheetId = 1,
            Name = cfg.DataSheetName
        });

        // ── Sheet 2 : Summary / Chart ────────────────────────────
        var summaryPart = wbPart.AddNewPart<WorksheetPart>();

        // Mark this sheet as the active/selected tab on open
        var sheetViews = new SheetViews();
        sheetViews.Append(new SheetView { TabSelected = true, WorkbookViewId = 0U });
        summaryPart.Worksheet = new Worksheet(sheetViews, new SheetData());

        EmbedChart(summaryPart, wbPart, xData.Length, cfg);
        summaryPart.Worksheet.Save();

        sheets.Append(new Sheet
        {
            Id = wbPart.GetIdOfPart(summaryPart),
            SheetId = 2,
            Name = cfg.SummarySheetName
        });

        wbPart.Workbook.Save();
    }

    // =============================================================
    //  DATA SHEET
    // =============================================================

    private void FillDataSheet(
        SheetData sd,
        double[] xData,
        double[] yData,
        ExportConfig cfg)
    {
        // Header row (row 1)
        var header = new Row { RowIndex = 1 };
        header.Append(TextCell("A1", cfg.XColumnHeader));
        header.Append(TextCell("B1", cfg.YColumnHeader));
        sd.Append(header);

        // Numeric rows (row 2 … n+1)
        for (int i = 0; i < xData.Length; i++)
        {
            uint ri = (uint)(i + 2);
            var row = new Row { RowIndex = ri };
            row.Append(NumberCell($"A{ri}", xData[i]));
            row.Append(NumberCell($"B{ri}", yData[i]));
            sd.Append(row);
        }
    }

    // =============================================================
    //  CHART EMBEDDING
    // =============================================================

    private void EmbedChart(
        WorksheetPart summaryPart,
        WorkbookPart wbPart,
        int dataCount,
        ExportConfig cfg)
    {
        // DrawingsPart attached to the summary worksheet
        var drawingPart = summaryPart.AddNewPart<DrawingsPart>();

        // Wire the Drawing element into the worksheet XML
        // (Drawing must appear after SheetData in schema order)
        summaryPart.Worksheet.Append(
            new Drawing { Id = summaryPart.GetIdOfPart(drawingPart) });

        // ChartPart lives inside the DrawingsPart
        var chartPart = drawingPart.AddNewPart<ChartPart>();
        BuildChartXml(chartPart, cfg, dataCount);
        chartPart.ChartSpace.Save();

        // Anchor: TwoCellAnchor places chart from cell B2 to O30
        var wsDrawing = new Xdr.WorksheetDrawing();
        wsDrawing.AddNamespaceDeclaration("xdr",
            "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing");
        wsDrawing.AddNamespaceDeclaration("a",
            "http://schemas.openxmlformats.org/drawingml/2006/main");
        wsDrawing.AddNamespaceDeclaration("r",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
        wsDrawing.AddNamespaceDeclaration("c",
            "http://schemas.openxmlformats.org/drawingml/2006/chart");

        var anchor = new Xdr.TwoCellAnchor { EditAs = Xdr.EditAsValues.OneCell };
        anchor.Append(new Xdr.FromMarker
        {
            ColumnId = new Xdr.ColumnId(CHART_FROM_COL.ToString()),
            ColumnOffset = new Xdr.ColumnOffset("0"),
            RowId = new Xdr.RowId(CHART_FROM_ROW.ToString()),
            RowOffset = new Xdr.RowOffset("0")
        });
        anchor.Append(new Xdr.ToMarker
        {
            ColumnId = new Xdr.ColumnId(CHART_TO_COL.ToString()),
            ColumnOffset = new Xdr.ColumnOffset("0"),
            RowId = new Xdr.RowId(CHART_TO_ROW.ToString()),
            RowOffset = new Xdr.RowOffset("0")
        });

        // GraphicFrame references the ChartPart
        var frame = new Xdr.GraphicFrame { Macro = "" };
        frame.Append(new Xdr.NonVisualGraphicFrameProperties(
            new Xdr.NonVisualDrawingProperties { Id = 2U, Name = "XY Chart 1" },
            new Xdr.NonVisualGraphicFrameDrawingProperties()));
        frame.Append(new Xdr.Transform(
            new A.Offset { X = 0L, Y = 0L },
            new A.Extents { Cx = 0L, Cy = 0L }));
        frame.Append(new A.Graphic(
            new A.GraphicData(
                new C.ChartReference { Id = drawingPart.GetIdOfPart(chartPart) })
            { Uri = "http://schemas.openxmlformats.org/drawingml/2006/chart" }));

        anchor.Append(frame);
        anchor.Append(new Xdr.ClientData());

        wsDrawing.Append(anchor);
        drawingPart.WorksheetDrawing = wsDrawing;
    }

    // =============================================================
    //  CHART XML
    // =============================================================

    private void BuildChartXml(ChartPart chartPart, ExportConfig cfg, int dataCount)
    {
        var cs = new C.ChartSpace();
        cs.AddNamespaceDeclaration("c",
            "http://schemas.openxmlformats.org/drawingml/2006/chart");
        cs.AddNamespaceDeclaration("a",
            "http://schemas.openxmlformats.org/drawingml/2006/main");
        cs.AddNamespaceDeclaration("r",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships");

        var chart = new C.Chart();

        // ── Title ────────────────────────────────────────────────
        chart.Append(BuildChartTitle(cfg.ChartTitle));
        chart.Append(new C.AutoTitleDeleted { Val = false });

        // ── Plot area ────────────────────────────────────────────
        var plotArea = new C.PlotArea();
        plotArea.Append(new C.Layout());

        // Scatter chart element
        var scatter = new C.ScatterChart();
        scatter.Append(new C.ScatterStyle { Val = MapPenType(cfg.PenType) });
        scatter.Append(new C.VaryColors { Val = false });
        scatter.Append(BuildSeries(cfg, dataCount));

        // The chart needs to reference two value-axes by ID
        scatter.Append(new C.AxisId { Val = 100U }); // X value axis
        scatter.Append(new C.AxisId { Val = 200U }); // Y value axis

        plotArea.Append(scatter);
        plotArea.Append(BuildValueAxis(100U, 200U, C.AxisPositionValues.Bottom, cfg.XAxisName));
        plotArea.Append(BuildValueAxis(200U, 100U, C.AxisPositionValues.Left, cfg.YAxisName, rotated: true));

        chart.Append(plotArea);

        // ── Legend ───────────────────────────────────────────────
        var legend = new C.Legend();
        legend.Append(new C.LegendPosition { Val = C.LegendPositionValues.Bottom });
        legend.Append(new C.Overlay { Val = false });
        chart.Append(legend);

        chart.Append(new C.PlotVisibleOnly { Val = true });

        cs.Append(chart);
        chartPart.ChartSpace = cs;
    }

    // ── Series ───────────────────────────────────────────────────

    private C.ScatterChartSeries BuildSeries(ExportConfig cfg, int dataCount)
    {
        string ds = cfg.DataSheetName;
        string xRef = $"'{ds}'!$A$2:$A${dataCount + 1}";
        string yRef = $"'{ds}'!$B$2:$B${dataCount + 1}";

        var series = new C.ScatterChartSeries();
        series.Append(new C.Index { Val = 0U });
        series.Append(new C.Order { Val = 0U });

        // Series label (uses chart title)
        var seriesTx = new C.SeriesText();
        seriesTx.Append(new C.StringReference(
            new C.Formula($"'{ds}'!$B$1"),
            new C.StringCache(
                new C.PointCount { Val = 1U },
                new C.StringPoint(new C.NumericValue(cfg.YColumnHeader)) { Index = 0U }
            )));
        series.Append(seriesTx);

        // ── Line / shape formatting ───────────────────────────────
        series.Append(BuildSeriesShapeProperties(cfg));

        // ── Marker ───────────────────────────────────────────────
        series.Append(BuildMarker(cfg));

        // ── Data references ──────────────────────────────────────
        var xValues = new C.XValues();
        xValues.Append(new C.NumberReference(
            new C.Formula(xRef),
            new C.NumberingCache(new C.FormatCode("General"), new C.PointCount { Val = (uint)dataCount })));
        series.Append(xValues);

        var yValues = new C.YValues();
        yValues.Append(new C.NumberReference(
            new C.Formula(yRef),
            new C.NumberingCache(new C.FormatCode("General"), new C.PointCount { Val = (uint)dataCount })));
        series.Append(yValues);

        return series;
    }

    // ── Series line/fill shape properties ───────────────────────

    private C.ShapeProperties BuildSeriesShapeProperties(ExportConfig cfg)
    {
        var spPr = new C.ShapeProperties();
        bool hasLine = IsLineType(cfg.PenType);

        if (hasLine)
        {
            // Width: 1 pt = 12700 EMU
            var ln = new A.Outline { Width = cfg.PenWidth * 12700 };
            ln.Append(new A.SolidFill(
                new A.RgbColorModelHex { Val = cfg.PenColor }));
            ln.Append(new A.Round());
            spPr.Append(ln);
        }
        else
        {
            // Marker-only: no line
            var ln = new A.Outline();
            ln.Append(new A.NoFill());
            spPr.Append(ln);
        }

        return spPr;
    }

    // ── Marker ───────────────────────────────────────────────────

    private C.Marker BuildMarker(ExportConfig cfg)
    {
        var marker = new C.Marker();
        bool hasMarker = IsMarkerType(cfg.PenType);

        if (hasMarker)
        {
            marker.Append(new C.Symbol { Val = C.MarkerStyleValues.Circle });
            marker.Append(new C.Size { Val = (byte)Math.Clamp(cfg.MarkerSize, 2, 72) });

            var spPr = new C.ShapeProperties();
            // Marker fill
            spPr.Append(new A.SolidFill(
                new A.RgbColorModelHex { Val = cfg.MarkerColor }));
            // Marker border (same colour, 1pt)
            var ln = new A.Outline { Width = 9525 };
            ln.Append(new A.SolidFill(
                new A.RgbColorModelHex { Val = cfg.MarkerColor }));
            spPr.Append(ln);
            marker.Append(spPr);
        }
        else
        {
            marker.Append(new C.Symbol { Val = C.MarkerStyleValues.None });
        }

        return marker;
    }

    // ── Axes ─────────────────────────────────────────────────────

    private C.ValueAxis BuildValueAxis(
        uint axisId,
        uint crossesAxisId,
        C.AxisPositionValues position,
        string titleText,
        bool rotated = false)
    {
        var axis = new C.ValueAxis();
        axis.Append(new C.AxisId { Val = axisId });
        axis.Append(new C.Scaling(new C.Orientation { Val = C.OrientationValues.MinMax }));
        axis.Append(new C.Delete { Val = false });
        axis.Append(new C.AxisPosition { Val = position });

        // Axis title
        var bodyPr = rotated
            ? new A.BodyProperties { Rotation = -5400000 } // -90°
            : new A.BodyProperties();

        axis.Append(new C.Title(
            new C.ChartText(
                new C.RichText(
                    bodyPr,
                    new A.ListStyle(),
                    new A.Paragraph(
                        new A.Run(
                            new A.RunProperties { Language = "en-US", Bold = false },
                            new A.Text(titleText))))),
            new C.Overlay { Val = false }));

        axis.Append(new C.NumberingFormat
        {
            FormatCode = "General",
            SourceLinked = true
        });
        axis.Append(new C.MajorTickMark { Val = C.TickMarkValues.Outside });
        axis.Append(new C.MinorTickMark { Val = C.TickMarkValues.None });
        axis.Append(new C.TickLabelPosition { Val = C.TickLabelPositionValues.NextTo });
        axis.Append(new C.CrossingAxis { Val = crossesAxisId });
        axis.Append(new C.Crosses { Val = C.CrossesValues.AutoZero });

        return axis;
    }

    // ── Chart title ──────────────────────────────────────────────

    private C.Title BuildChartTitle(string titleText)
    {
        var title = new C.Title();
        title.Append(new C.ChartText(
            new C.RichText(
                new A.BodyProperties(),
                new A.ListStyle(),
                new A.Paragraph(
                    new A.ParagraphProperties(
                        new A.DefaultRunProperties { Bold = true, FontSize = 1400 }),
                    new A.Run(
                        new A.RunProperties { Language = "en-US", Bold = true },
                        new A.Text(titleText))))));
        title.Append(new C.Overlay { Val = false });
        return title;
    }

    // =============================================================
    //  PEN TYPE HELPERS
    // =============================================================

    private static C.ScatterStyleValues MapPenType(string penType) =>
        penType.ToLower().Trim() switch
        {
            "linemarker" => C.ScatterStyleValues.LineMarker,
            "marker" => C.ScatterStyleValues.Marker,
            "smooth" => C.ScatterStyleValues.Smooth,
            "smoothmarker" => C.ScatterStyleValues.SmoothMarker,
            _ => C.ScatterStyleValues.Line          // default
        };

    private static bool IsLineType(string penType) =>
        penType.ToLower() is "line" or "linemarker" or "smooth" or "smoothmarker";

    private static bool IsMarkerType(string penType) =>
        penType.ToLower() is "marker" or "linemarker" or "smoothmarker";

    // =============================================================
    //  CELL FACTORY HELPERS
    // =============================================================

    private static Cell TextCell(string cellRef, string text) =>
        new Cell
        {
            CellReference = cellRef,
            DataType = CellValues.InlineString,
            InlineString = new InlineString(new Text(text))
        };

    private static Cell NumberCell(string cellRef, double value) =>
        new Cell
        {
            CellReference = cellRef,
            DataType = CellValues.Number,
            CellValue = new CellValue(
                value.ToString("R", System.Globalization.CultureInfo.InvariantCulture))
        };

    // =============================================================
    //  OPTIX VARIABLE ACCESSORS
    // =============================================================

    private string GetStr(string name, string fallback = "")
    {
        try
        {
            IUAVariable v = LogicObject.GetVariable(name);
            if (v == null) return fallback;
            string s = (string)v.Value;
            return string.IsNullOrEmpty(s) ? fallback : s;
        }
        catch { return fallback; }
    }

    private int GetInt(string name, int fallback = 0)
    {
        try
        {
            IUAVariable v = LogicObject.GetVariable(name);
            return v == null ? fallback : (int)v.Value;
        }
        catch { return fallback; }
    }

    private void SetStatus(string message)
    {
        try
        {
            IUAVariable v = LogicObject.GetVariable(V_STATUS);
            if (v != null) v.Value = message;
        }
        catch { /* status variable is optional */ }
    }

    // =============================================================
    //  FILE / PATH UTILITIES
    // =============================================================

    private static string ResolveFilePath(string relativePath, string fileName)
    {
        // Project.Current.ProjectDirectory returns the absolute path to the
        // Optix project folder (the folder containing the .aaproj file).
        string root = Project.Current.ProjectDirectory;
        string combined = Path.Combine(root, relativePath, fileName);
        return Path.GetFullPath(combined);
    }

    private static void EnsureDirectory(string filePath)
    {
        string dir = Path.GetDirectoryName(filePath);
        if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            Directory.CreateDirectory(dir);
    }

    private static string NormaliseHex(string hex)
    {
        hex = hex?.TrimStart('#').ToUpperInvariant() ?? "000000";

        // Optix colors are ARGB (8 chars) — strip the leading alpha byte to get RRGGBB
        if (hex.Length == 8)
            hex = hex.Substring(2, 6);

        if (hex.Length < 6)
            hex = hex.PadLeft(6, '0');
        else if (hex.Length > 6)
            hex = hex.Substring(0, 6);

        return hex;
    }

    // =============================================================
    //  CONFIG RECORD
    // =============================================================

    private sealed class ExportConfig
    {
        public string XTagPath { get; init; }
        public string YTagPath { get; init; }
        public string ChartTitle { get; init; }
        public string XAxisName { get; init; }
        public string YAxisName { get; init; }
        public string XColumnHeader { get; init; }
        public string YColumnHeader { get; init; }
        public string PenType { get; init; }
        public string PenColor { get; init; }
        public int PenWidth { get; init; }
        public string MarkerColor { get; init; }
        public int MarkerSize { get; init; }
        public string RelativeProjectPath { get; init; }
        public string FileName { get; init; }
        public string DataSheetName { get; init; }
        public string SummarySheetName { get; init; }
    }
}
