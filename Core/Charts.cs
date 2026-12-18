namespace MsProjectMcp.Core;

/// <summary>Agrega gráficos nativos a un .xlsx usando Excel (Office instalado).</summary>
public static class Charts
{
    public static string AddLineChart(string xlsx, string sheet, int lastRow, int lastCol, string title) => Add(xlsx, sheet, lastRow, lastCol, title, 4 /*xlLine*/);
    public static string AddStackedColumns(string xlsx, string sheet, int lastRow, int lastCol, string title) => Add(xlsx, sheet, lastRow, lastCol, title, 52 /*xlColumnStacked*/);

    static string Add(string xlsx, string sheet, int lastRow, int lastCol, string title, int type)
    {
        dynamic? xl = null;
        try
        {
            xl = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application")!)!;
            xl.DisplayAlerts = false; xl.Visible = false;
            var wb = xl.Workbooks.Open(xlsx);
            var ws = wb.Worksheets[sheet];
            var rng = ws.Range(ws.Cells[1, 1], ws.Cells[lastRow, lastCol]);
            double left = Convert.ToDouble(ws.Cells[1, lastCol + 2].Left);
            var shp = ws.Shapes.AddChart2(-1, type, left, 10, 640, 360);
            var ch = shp.Chart;
            ch.SetSourceData(rng);
            ch.HasTitle = true; ch.ChartTitle.Text = title;
            if (type == 4) { try { ch.Axes(2).MaximumScale = 100; } catch { } }
            wb.Save(); wb.Close(false);
            return "ok";
        }
        catch (Exception ex) { return "sin gráfico: " + ex.Message; }
        finally
        {
            if (xl != null) { try { xl.Quit(); } catch { } System.Runtime.InteropServices.Marshal.ReleaseComObject(xl); }
        }
    }
}
