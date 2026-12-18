using System.ComponentModel;
using System.Globalization;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using ModelContextProtocol.Server;
using MsProjectMcp.Core;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;

namespace MsProjectMcp.Tools;

[McpServerToolType]
public static class ImportTools
{
    static readonly string[] MonthsEs = { "ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic" };
    static readonly string[] MonthsEn = { "jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec" };

    static int Month(string s)
    {
        s = s.ToLowerInvariant().Trim('.');
        if (s.Length < 3) return 0;
        s = s[..3];
        if (s == "set") return 9;
        int i = Array.IndexOf(MonthsEs, s); if (i >= 0) return i + 1;
        i = Array.IndexOf(MonthsEn, s); return i >= 0 ? i + 1 : 0;
    }

    /// <summary>Interpreta etiquetas de escala de tiempo. Devuelve fecha y si es solo mes.</summary>
    static (DateTime d, bool monthOnly)? ParseLabel(string w, int year)
    {
        w = w.Trim().Trim(',', ';', '(', ')');
        Match m;
        if ((m = Regex.Match(w, @"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})$")).Success)
        {
            int y = int.Parse(m.Groups[3].Value); if (y < 100) y += 2000;
            try { return (new DateTime(y, int.Parse(m.Groups[2].Value), int.Parse(m.Groups[1].Value)), false); } catch { return null; }
        }
        if ((m = Regex.Match(w, @"^(\d{1,2})/(\d{1,2})$")).Success) // dd/MM sin año (escala de MS Project)
        {
            try { return (new DateTime(year, int.Parse(m.Groups[2].Value), int.Parse(m.Groups[1].Value)), false); } catch { return null; }
        }
        if ((m = Regex.Match(w, @"^(\d{1,2})[\-/ .]([A-Za-zé]{3,10})\.?(?:[\-/ .](\d{2,4}))?$")).Success && Month(m.Groups[2].Value) > 0)
        {
            int y = m.Groups[3].Success ? int.Parse(m.Groups[3].Value) : year; if (y < 100) y += 2000;
            try { return (new DateTime(y, Month(m.Groups[2].Value), int.Parse(m.Groups[1].Value)), false); } catch { return null; }
        }
        if ((m = Regex.Match(w, @"^([A-Za-zé]{3,10})\.?[\-/ ']?(\d{2,4})$")).Success && Month(m.Groups[1].Value) > 0)
        {
            int y = int.Parse(m.Groups[2].Value); if (y < 100) y += 2000;
            return (new DateTime(y, Month(m.Groups[1].Value), 1), true);
        }
        if (Regex.IsMatch(w, @"^[A-Za-zé]{3,10}\.?$") && Month(w) > 0 && (w.Length <= 4 || Month(w) > 0 && w.Length <= 10))
            return (new DateTime(year, Month(w), 1), true);
        return null;
    }

    static string Hex(UglyToad.PdfPig.Graphics.Colors.IColor? c)
    {
        if (c == null) return "";
        try { var (r, g, b) = c.ToRGBValues(); return $"#{(int)(r * 255):X2}{(int)(g * 255):X2}{(int)(b * 255):X2}"; } catch { return ""; }
    }

    static bool NearWhite(string hex) =>
        hex.Length == 7 && Convert.ToInt32(hex[1..3], 16) > 235 && Convert.ToInt32(hex[3..5], 16) > 235 && Convert.ToInt32(hex[5..7], 16) > 235;

    [McpServerTool(Name = "pdf_read_schedule"), Description(
        "Lee un cronograma (Gantt) de un PDF vectorial y devuelve, por fila, el texto de las columnas y las barras e hitos con sus fechas, calculadas desde la escala de tiempo del encabezado. " +
        "Las filas sin barras justo debajo de una tarea suelen ser la continuación de un nombre largo: únelas. Luego revisa el resultado (y mira el PDF) y pásalo a schedule_build. Si el PDF es escaneado (sin vectores), mira la imagen y arma la spec a mano. " +
        "anchor: 'auto' (detecta las líneas de la escala: sirve para PDF de MS Project y para tablas con etiquetas centradas), 'period_center' (etiqueta centrada sobre su semana/mes), 'left' (etiqueta alineada a la izquierda del periodo) o 'tick' (el centro de la etiqueta es la fecha). Revisa escala.error_max_dias y compara un par de barras con el PDF.")]
    public static string PdfReadSchedule(string path, int page = 1, [Description("Año para etiquetas sin año (ej. 05-oct)")] int year = 0,
        string anchor = "auto", [Description("Desplazamiento manual en días si las fechas salen corridas")] double offsetDays = 0,
        [Description("Devolver también todas las palabras con coordenadas (depuración)")] bool rawWords = false,
        [Description("Fecha base yyyy-MM-dd para escalas relativas ('mes 1', 'sem 1', 'día 1', 'año 1'): mes 1 = esta fecha. Por defecto, el 1 de enero del año indicado.")] string relativeStart = "") => Sta.Run(() =>
    {
        if (year == 0) year = DateTime.Today.Year;
        var relBase = relativeStart != "" ? Pj.ParseDate(relativeStart) : new DateTime(year, 1, 1);
        using var doc = PdfDocument.Open(path);
        if (page < 1 || page > doc.NumberOfPages) throw new Exception($"El PDF tiene {doc.NumberOfPages} páginas.");
        var pg = doc.GetPage(page);
        var words = pg.GetWords().Where(w => !string.IsNullOrWhiteSpace(w.Text)).ToList();
        double pw = pg.Width, ph = pg.Height;

        // 1) etiquetas de fecha agrupadas por línea
        var labels = new List<(double x, double l, double r, double y, double top, DateTime d, bool mo, string t)>();
        bool relative = false;
        var sorted = words.OrderByDescending(w => Math.Round(w.BoundingBox.Bottom)).ThenBy(w => w.BoundingBox.Left).ToList();
        for (int i = 0; i < sorted.Count; i++)
        {
            var w = sorted[i]; var bb = w.BoundingBox;
            // escala relativa de MS Project: "mes 3", "sem 12", "día 5", "año 2" (dos palabras)
            string unit = w.Text.ToLowerInvariant().Trim('.');
            if (unit is "mes" or "sem" or "semana" or "día" or "dia" or "año" or "ano" && i + 1 < sorted.Count)
            {
                var n = sorted[i + 1]; var nb = n.BoundingBox;
                if (Math.Abs(nb.Bottom - bb.Bottom) < 2 && nb.Left - bb.Right < 8 && int.TryParse(n.Text, out int k) && k > 0 && k < 1000)
                {
                    var d = unit switch { "mes" => relBase.AddMonths(k - 1), "sem" or "semana" => relBase.AddDays(7 * (k - 1)), "año" or "ano" => relBase.AddYears(k - 1), _ => relBase.AddDays(k - 1) };
                    labels.Add(((bb.Left + nb.Right) / 2, bb.Left, nb.Right, Math.Round(bb.Bottom), Math.Max(bb.Top, nb.Top), d, unit == "mes", w.Text + " " + n.Text));
                    relative = true; i++; continue;
                }
            }
            var r = ParseLabel(w.Text, year);
            if (r != null) labels.Add(((bb.Left + bb.Right) / 2, bb.Left, bb.Right, Math.Round(bb.Bottom), bb.Top, r.Value.d, r.Value.monthOnly, w.Text));
        }
        if (relative) labels = labels.Where(l => l.t.Contains(' ')).ToList(); // con escala relativa, ignorar fechas sueltas de la tabla
        // la línea de la escala con más etiquetas (prefiere el nivel inferior, más fino)
        var header = labels.GroupBy(l => Math.Round(l.y / 3)).OrderByDescending(g => g.Count()).ThenBy(g => g.Key).FirstOrDefault()?.OrderBy(l => l.x).ToList();
        object? mapping = null; Func<double, DateTime>? toDate = null; double gridLeft = pw * 0.35, period = 7;
        if (header != null && header.Count >= 2)
        {
            var hl = header.ToList();
            for (int i = 1; i < hl.Count; i++) // años: la escala siempre avanza (ene después de dic)
                while (hl[i].d <= hl[i - 1].d) { var z = hl[i]; z.d = z.d.AddYears(1); hl[i] = z; }
            var diffs = hl.Zip(hl.Skip(1), (a, b) => (b.d - a.d).TotalDays).OrderBy(x => x).ToList();
            period = diffs[diffs.Count / 2];
            double colPt = hl.Zip(hl.Skip(1), (a, b) => b.x - a.x).OrderBy(x => x).ElementAt((hl.Count - 1) / 2);

            // auto: buscar las líneas verticales de la escala; si cada etiqueta empieza junto a una línea, la línea es la fecha (MS Project alinea a la izquierda)
            string mode = anchor;
            var xs = hl.Select(l => l.x).ToList();
            if (anchor == "auto")
            {
                double y0 = hl.Min(l => l.y) - 6, y1 = hl.Max(l => l.top) + 6;
                var vlines = new List<double>();
                foreach (var pth in pg.ExperimentalAccess.Paths)
                {
                    var bbn = pth.GetBoundingRectangle(); if (bbn == null) continue;
                    var b = bbn.Value;
                    if (b.Width < 1.6 && b.Height >= 3 && b.Bottom <= y1 && b.Top >= y0) vlines.Add((b.Left + b.Right) / 2);
                    else if (!pth.IsFilled)
                        foreach (var sp in pth)
                            foreach (var ln in sp.Commands.OfType<UglyToad.PdfPig.Core.PdfSubpath.Line>())
                                if (Math.Abs(ln.From.X - ln.To.X) < 0.6 && Math.Abs(ln.From.Y - ln.To.Y) >= 3 && Math.Min(ln.From.Y, ln.To.Y) <= y1 && Math.Max(ln.From.Y, ln.To.Y) >= y0)
                                    vlines.Add(ln.From.X);
                }
                double tol = Math.Min(8, colPt * 0.25);
                var ticks = hl.Select(l => vlines.Where(v => v <= l.l + 1 && l.l - v <= tol).DefaultIfEmpty(double.NaN).Max()).ToList();
                if (ticks.Count(t => !double.IsNaN(t)) >= Math.Max(2, hl.Count * 0.6))
                {
                    mode = "tick_lines";
                    xs = hl.Select((l, i) => double.IsNaN(ticks[i]) ? l.l - 2 : ticks[i]).ToList();
                }
                else mode = "period_center";
            }
            else if (anchor == "left") xs = hl.Select(l => l.l - 2).ToList();

            double sx = xs.Average(), sd = hl.Average(l => l.d.ToOADate());
            double num = hl.Select((l, i) => (xs[i] - sx) * (l.d.ToOADate() - sd)).Sum(), den = xs.Sum(x => (x - sx) * (x - sx));
            double daysPerPt = num / den, b0 = sd - daysPerPt * sx;
            // etiqueta centrada sobre su columna: el centro es la fecha + medio periodo
            double shift = mode == "period_center" ? period / 2 : 0;
            toDate = x => DateTime.FromOADate(b0 + daysPerPt * x + shift + offsetDays);
            gridLeft = (mode == "period_center" ? hl.First().x - (period / 2) / daysPerPt : xs.First()) - 4;
            double resid = hl.Select((l, i) => Math.Abs(b0 + daysPerPt * xs[i] - l.d.ToOADate())).Max();
            mapping = new
            {
                etiquetas = hl.Select(l => $"{l.t}={l.d:yyyy-MM-dd}").ToList(), periodo_dias = period, dias_por_pt = Math.Round(daysPerPt, 4),
                ancla = mode, inicio_grilla_x = Math.Round(gridLeft), error_max_dias = Math.Round(resid, 2),
            };
        }
        double headerY = header?.Max(l => l.y) ?? ph;

        // 2) líneas de texto
        // agrupar por cercanía vertical (tolerancia 3.5 pt) para no partir líneas por palabras cortas con otra línea base
        var groups = new List<List<Word>>();
        double lastY = double.MaxValue;
        foreach (var w in words.Where(w => w.BoundingBox.Top < headerY - 1 || header == null).OrderByDescending(w => (w.BoundingBox.Bottom + w.BoundingBox.Top) / 2))
        {
            double yc = (w.BoundingBox.Bottom + w.BoundingBox.Top) / 2;
            if (groups.Count == 0 || lastY - yc > 3.5) { groups.Add(new List<Word>()); lastY = yc; }
            groups[^1].Add(w);
        }
        var lines = groups
            .Select(g => new { y = g.Average(w => (w.BoundingBox.Bottom + w.BoundingBox.Top) / 2), h = g.Max(w => w.BoundingBox.Height), ws = g.OrderBy(w => w.BoundingBox.Left).ToList() })
            .ToList();

        // 3) barras y rombos
        var bars = new List<(double x0, double x1, double y, double h, string c, bool diamond)>();
        foreach (var path_ in pg.ExperimentalAccess.Paths)
        {
            if (!path_.IsFilled) continue;
            var bb = path_.GetBoundingRectangle(); if (bb == null) continue;
            var b = bb.Value; double w = b.Width, h = b.Height;
            var col = Hex(path_.FillColor);
            if (NearWhite(col) || col == "") continue;
            if (b.Right < gridLeft || b.Top > headerY) continue;
            bool rect = !path_.Any(sp => sp.Commands.OfType<UglyToad.PdfPig.Core.PdfSubpath.Line>().Any(l => Math.Abs(l.To.X - l.From.X) > 0.5 && Math.Abs(l.To.Y - l.From.Y) > 0.5));
            if (!rect && w > 2.5 && w < 16 && h > 2.5 && h < 16 && w / h > 0.6 && w / h < 1.6) bars.Add((b.Left, b.Right, (b.Top + b.Bottom) / 2, h, col, true));
            else if (h >= 2 && h <= 25 && w >= 1.5 && w < pw * 0.8) bars.Add((b.Left, b.Right, (b.Top + b.Bottom) / 2, h, col, false));
        }

        // 4) asignar a filas
        var rows = new List<object>(); var used = new HashSet<int>();
        foreach (var l in lines)
        {
            var left = l.ws.Where(w => w.BoundingBox.Right <= gridLeft).ToList();
            var right = l.ws.Where(w => w.BoundingBox.Right > gridLeft).ToList();
            var cells = new List<string>(); var cur = new List<string>(); double lastR = -1;
            foreach (var w in left)
            {
                if (lastR >= 0 && w.BoundingBox.Left - lastR > 9) { cells.Add(string.Join(" ", cur)); cur.Clear(); }
                cur.Add(w.Text); lastR = w.BoundingBox.Right;
            }
            if (cur.Count > 0) cells.Add(string.Join(" ", cur));
            double tol = Math.Max(l.h, 6) * 0.9;
            var mine = bars.Select((b, i) => (b, i)).Where(z => Math.Abs(z.b.y - l.y) <= tol && !used.Contains(z.i)).ToList();
            foreach (var z in mine) used.Add(z.i);
            if (cells.Count == 0 && mine.Count == 0) continue;
            string D(double x) => toDate == null ? Math.Round(x).ToString() : toDate(x).ToString("yyyy-MM-dd");
            rows.Add(new
            {
                y = Math.Round(l.y), x_texto = left.Count > 0 ? Math.Round(left[0].BoundingBox.Left) : (double?)null,
                celdas = cells,
                barras = mine.Where(z => !z.b.diamond).Select(z => new { ini = D(z.b.x0), fin = toDate == null ? D(z.b.x1) : toDate(z.b.x1).AddDays(-0.3).ToString("yyyy-MM-dd"), color = z.b.c }).ToList() is var bl && bl.Count > 0 ? bl : null,
                hitos = mine.Where(z => z.b.diamond).Select(z => new { fecha = D((z.b.x0 + z.b.x1) / 2), color = z.b.c }).ToList() is var dl && dl.Count > 0 ? dl : null,
                etiquetas = right.Count > 0 ? string.Join(" ", right.Select(w => w.Text)) : null,
            });
        }
        return new
        {
            paginas = doc.NumberOfPages, pagina = page, ancho = Math.Round(pw), alto = Math.Round(ph),
            vectorial = bars.Count > 0, escala = mapping, filas = rows,
            barras_sin_fila = bars.Count - used.Count,
            nota = toDate == null ? "No se encontró escala de tiempo legible; las barras van en coordenadas x. Revisa el PDF a la vista." : null,
            palabras = rawWords ? words.Select(w => new { t = w.Text, x = Math.Round(w.BoundingBox.Left), y = Math.Round(w.BoundingBox.Bottom) }) : null,
        };
    });

    internal static string EnsureXlsx(string path)
    {
        if (!File.Exists(path)) throw new Exception("No existe: " + path);
        var ext = Path.GetExtension(path).ToLowerInvariant();
        if (ext is ".xlsx" or ".xlsm") return path;
        // .xls / .csv: convertir con Excel
        var tmp = Path.Combine(Path.GetTempPath(), "msproject-mcp", Path.GetFileNameWithoutExtension(path) + "_" + DateTime.Now.Ticks + ".xlsx");
        Directory.CreateDirectory(Path.GetDirectoryName(tmp)!);
        dynamic xl = Activator.CreateInstance(Type.GetTypeFromProgID("Excel.Application") ?? throw new Exception("Excel no disponible para convertir .xls"))!;
        try { xl.DisplayAlerts = false; var wb = xl.Workbooks.Open(path, ReadOnly: true); wb.SaveAs(tmp, 51); wb.Close(false); }
        finally { xl.Quit(); System.Runtime.InteropServices.Marshal.ReleaseComObject(xl); }
        return tmp;
    }

    static List<List<string>> ReadSheet(string path, string sheet, out string sheetName, out List<string> sheets)
    {
        using var wb = new XLWorkbook(EnsureXlsx(path));
        sheets = wb.Worksheets.Select(w => w.Name).ToList();
        var ws = sheet == "" ? wb.Worksheets.First() : wb.Worksheet(sheet);
        sheetName = ws.Name;
        var used = ws.RangeUsed(); var rows = new List<List<string>>();
        if (used == null) return rows;
        int c0 = used.FirstColumn().ColumnNumber(), c1 = used.LastColumn().ColumnNumber();
        foreach (var r in used.Rows())
        {
            var row = new List<string>();
            for (int c = c0; c <= c1; c++)
            {
                var cell = r.WorksheetRow().Cell(c);
                string v;
                if (cell.DataType == XLDataType.DateTime) v = cell.GetDateTime().ToString("yyyy-MM-dd");
                else if (cell.DataType == XLDataType.Number) v = cell.GetDouble().ToString(CultureInfo.InvariantCulture);
                else v = cell.GetFormattedString().Trim();
                row.Add(v);
            }
            while (row.Count > 0 && row[^1] == "") row.RemoveAt(row.Count - 1);
            rows.Add(row);
        }
        return rows;
    }

    [McpServerTool(Name = "excel_read"), Description("Lee una hoja de Excel (.xlsx, .xls o .csv) en filas compactas (arreglos de texto). Sirve para listas de entregables, trazabilidad o cronogramas en Excel; luego arma la spec para schedule_build.")]
    public static string ExcelRead(string path, string sheet = "", int startRow = 1, int maxRows = 400) => Sta.Run(() =>
    {
        var rows = ReadSheet(path, sheet, out var name, out var sheets);
        var outRows = rows.Skip(startRow - 1).Take(maxRows).Select((r, i) => new { f = startRow + i, v = r }).Where(r => r.v.Count > 0).ToList();
        return new { hojas = sheets, hoja = name, filas_totales = rows.Count, filas = outRows };
    });

    static readonly Regex ItemRx = new(@"^\d{2}(\.\d{2,3})*$");
    static readonly HashSet<string> MoUnits = new(StringComparer.OrdinalIgnoreCase) { "hh", "he", "hm", "h-h", "h-m" };

    static double? Num(string s)
    {
        s = s.Replace(",", "").Trim();
        return double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out var v) ? v : null;
    }

    [McpServerTool(Name = "s10_read"), Description(
        "Lee un presupuesto exportado de S10 Costos y Presupuestos a Excel (hoja de Presupuesto: Item, Descripción, Und., Metrado...) y, opcionalmente, el reporte de Análisis de Costos Unitarios (ACU) con Rendimiento y cuadrillas. " +
        "Devuelve 'tareas' lista para schedule_build: EDT por títulos (nivel según el Item 01.02.03), duración = metrado / (rendimiento x cuadrillas), redondeada hacia arriba, y recursos de mano de obra y equipo con su cuadrilla. " +
        "Revisa la lista (partidas sin rendimiento quedan con duracion_d = 1 y aviso) y agrega vínculos antes de construir. Con encadenar=true enlaza FS las partidas de un mismo título.")]
    public static string S10Read([Description("Excel del presupuesto S10")] string presupuesto, [Description("Excel del ACU S10 (opcional)")] string acu = "",
        string sheetPresupuesto = "", string sheetAcu = "", [Description("Número de cuadrillas trabajando en paralelo")] double cuadrillas = 1,
        [Description("Enlazar FS las partidas de un mismo título")] bool encadenar = false, [Description("Incluir recursos (mano de obra y equipo)")] bool recursos = true) => Sta.Run(() =>
    {
        var rows = ReadSheet(presupuesto, sheetPresupuesto, out _, out _);
        var items = new List<(string item, string desc, string und, double? metrado)>();
        foreach (var r in rows)
        {
            int ci = r.FindIndex(c => ItemRx.IsMatch(c)); if (ci < 0) continue;
            var rest = r.Skip(ci + 1).Where(c => c != "").ToList(); if (rest.Count == 0) continue;
            string desc = rest[0]; string und = ""; double? met = null;
            if (rest.Count > 1 && Num(rest[1]) == null && rest[1].Length <= 6) { und = rest[1]; if (rest.Count > 2) met = Num(rest[2]); }
            items.Add((r[ci], desc, und, met));
        }
        // ACU
        var acuData = new Dictionary<string, (double? rend, string rendUnd, List<(string rec, string und, double cuad)> res)>();
        var warnings = new List<string>();
        if (acu != "")
        {
            var ar = ReadSheet(acu, sheetAcu, out _, out _);
            string? cur = null; string section = "";
            foreach (var r in ar)
            {
                var j = string.Join(" | ", r);
                int pi = r.FindIndex(c => c.StartsWith("Partida", StringComparison.OrdinalIgnoreCase));
                if (pi >= 0) { var code = r.Skip(pi).FirstOrDefault(c => ItemRx.IsMatch(c)); if (code != null) { cur = code; acuData[cur] = (null, "", new()); section = ""; } continue; }
                if (cur == null) continue;
                if (r.Any(c => c.StartsWith("Rendimiento", StringComparison.OrdinalIgnoreCase)))
                {
                    var m = Regex.Match(j, @"MO\.?\s*\|?\s*([\d.,]+)", RegexOptions.IgnoreCase);
                    double? rend = m.Success ? Num(m.Groups[1].Value) : r.Select(Num).FirstOrDefault(v => v > 0);
                    var u = Regex.Match(j, @"([A-Za-z0-9³²]+/D[IÍ]A)", RegexOptions.IgnoreCase);
                    acuData[cur] = (rend, u.Success ? u.Groups[1].Value : "", acuData[cur].res);
                    continue;
                }
                if (r.Count == 1 || r.Count(c => c != "") == 1)
                {
                    var t = r.First(c => c != "").ToLowerInvariant();
                    if (t.StartsWith("mano de obra")) section = "mo"; else if (t.StartsWith("equipo")) section = "eq"; else if (t.StartsWith("material") || t.StartsWith("subcontrato") || t.StartsWith("subpartida")) section = "otro";
                    continue;
                }
                if (section is "mo" or "eq" && recursos)
                {
                    int ui = r.FindIndex(c => MoUnits.Contains(c));
                    if (ui > 0)
                    {
                        var name = r.Take(ui).LastOrDefault(c => c != "" && Num(c) == null) ?? "";
                        var cuad = r.Skip(ui + 1).Select(Num).FirstOrDefault(v => v != null);
                        if (name != "" && cuad != null && cuad > 0) acuData[cur].res.Add((name.Trim(), r[ui], cuad.Value));
                    }
                }
            }
        }
        // a tareas
        var tareas = new List<Dictionary<string, object?>>();
        var lastInParent = new Dictionary<string, string>();
        int sinRend = 0;
        for (int i = 0; i < items.Count; i++)
        {
            var it = items[i];
            int lvl = it.item.Split('.').Length;
            bool isTitle = it.und == "" || it.metrado == null;
            var o = new Dictionary<string, object?> { ["ref"] = it.item, ["nombre"] = it.desc, ["nivel"] = lvl, ["texto1"] = it.item };
            if (!isTitle)
            {
                o["notas"] = $"S10 {it.item}: {it.metrado} {it.und}";
                if (acuData.TryGetValue(it.item, out var a) && a.rend > 0)
                {
                    double d = Math.Max(1, Math.Ceiling(it.metrado!.Value / (a.rend!.Value * cuadrillas)));
                    o["duracion_d"] = d;
                    o["notas"] += $" | Rend. {a.rend} {a.rendUnd} x {cuadrillas} cuadrilla(s) = {d} d";
                    if (recursos && a.res.Count > 0)
                        o["recursos"] = string.Join(";", a.res.Select(x => $"{x.rec}[{Math.Round(x.cuad * cuadrillas * 100)}%]"));
                }
                else { o["duracion_d"] = 1.0; o["aviso"] = "sin rendimiento"; sinRend++; }
                var parent = it.item.Contains('.') ? it.item[..it.item.LastIndexOf('.')] : "";
                if (encadenar && lastInParent.TryGetValue(parent, out var prev)) o["pred"] = prev;
                lastInParent[parent] = it.item;
            }
            tareas.Add(o);
        }
        // títulos sin hijos -> partida de 1 día
        return new
        {
            partidas = tareas.Count(t => t.ContainsKey("duracion_d")), titulos = tareas.Count(t => !t.ContainsKey("duracion_d")),
            acu_leidos = acuData.Count, sin_rendimiento = sinRend,
            nota = acu == "" ? "Sin ACU: todas las partidas quedan en 1 día. Exporta también el reporte de Análisis de Costos Unitarios para calcular duraciones." : null,
            tareas,
        };
    });
}
