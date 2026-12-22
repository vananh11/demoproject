using System.Globalization;
using System.Text;
using FarPoint.Win.Spread;
using GrapeCity.Spreadsheet;
using GrapeCity.Spreadsheet.PivotTables;

namespace WinFormsApp2.SpillProbe
{
  /// <summary>
  /// Runs the scenarios in scenarios.txt against Spread and writes a text dump that can be
  /// diffed with the Excel dump produced by excel_probe.ps1.
  /// Usage: WinFormsApp2.exe --probe <scenarios.txt> <out.txt> [shotDir]
  /// </summary>
  internal static class SpillPivotProbe
  {
    static readonly object[,] SourceData = {
      { "Order no.", "Product", "Country", "Seller", "Amount", "Rating", "Prices" },
      { 1001, "Apples",  "USA",    "Anna",   250, 0.25, 6   },
      { 1002, "Oranges", "USA",    "John",   120, 0.05, 8   },
      { 1003, "Bananas", "Canada", "John",   157, 0.14, 3.5 },
      { 1004, "Grapes",  "USA",    "Sarah",  150, 0.27, 5   },
      { 1005, "Apples",  "Mexico", "Carlos", 270, 0.10, 1.8 }
    };

    public static void Run(string scenarioFile, string outFile, string? shotDir)
    {
      var sb = new StringBuilder();
      using var form = new Form { Width = 1100, Height = 520, StartPosition = FormStartPosition.Manual, Left = 20, Top = 20, Text = "SpillPivotProbe" };
      form.Show();

      foreach (var (name, steps) in Parse(scenarioFile))
      {
        sb.AppendLine("@ " + name);
        var spread = new FpSpread(LegacyBehaviors.None) { Dock = DockStyle.Fill };
        if (spread.Sheets.Count == 0) spread.Sheets.Count = 1;
        spread.ActiveSheetIndex = 0;
        form.Controls.Clear();
        form.Controls.Add(spread);
        form.Text = name;
        IWorkbook wb = spread.AsWorkbook();
        wb.WorkbookSet.CalculationEngine.CalcFeatures = CalcFeatures.All;
        IWorksheet ws = wb.ActiveSheet;
        IPivotTable? pt = null;
        int dumpNo = 0;
        Pump(spread);

        foreach (var step in steps)
        {
          string[] p = step.Split(' ', 2);
          string cmd = p[0];
          string arg = p.Length > 1 ? p[1] : "";
          try
          {
            switch (cmd)
            {
              case "data":
                ws.SetValue(0, 0, SourceData);
                break;
              case "set":
                {
                  var a = arg.Split(' ', 2);
                  ws.Cells[a[0]].Value = double.TryParse(a[1], NumberStyles.Float, CultureInfo.InvariantCulture, out var d) ? d : a[1];
                  break;
                }
              case "f2":
                {
                  var a = arg.Split(' ', 2);
                  ws.Cells[a[0]].Formula2 = a[1];
                  break;
                }
              case "clear": ws.Cells[arg].Clear(ManipulationOptions.Contents); break;
              case "insertrow": ws.Rows[int.Parse(arg) - 1].Insert(); break;
              case "deleterow": ws.Rows[int.Parse(arg) - 1].Delete(); break;
              case "name":
                {
                  var a = arg.Split(' ', 2);
                  wb.Names.Add(a[0], a[1].TrimStart('='));
                  break;
                }
              case "save":
                spread.SaveExcel(Path.Combine(shotDir ?? Path.GetTempPath(), arg), FarPoint.Excel.ExcelSaveFlags.UseOOXMLFormat);
                break;
              case "open":
                spread.OpenExcel(Path.Combine(shotDir ?? Path.GetTempPath(), arg));
                wb = spread.AsWorkbook();
                wb.WorkbookSet.CalculationEngine.CalcFeatures = CalcFeatures.All;
                ws = wb.ActiveSheet;
                pt = ws.PivotTables.Count > 0 ? ws.PivotTables[0] : null;
                break;
              case "use": pt = ws.PivotTables[arg]; break;
              case "cachecheck":
                {
                  static string Top(Exception ex) => $"{ex.GetType().Name} at {ex.StackTrace?.Split('\n')[0].Trim()}";
                  string createRes;
                  try { createRes = wb.PivotCaches.Create(arg) == null ? "null" : "a cache"; }
                  catch (Exception ex) { createRes = "THROWS " + Top(ex); }
                  string canRes;
                  try
                  {
                    bool ok = PivotTableHelper.CanCreatePivotCacheSource((Workbook)wb, arg, out var msg);
                    canRes = $"{ok} msg=[{msg}]";
                  }
                  catch (Exception ex) { canRes = "THROWS " + Top(ex); }
                  sb.AppendLine($"  cachecheck {arg}: Create -> {createRes}; CanCreatePivotCacheSource -> {canRes}");
                  break;
                }
              case "adddata":
                {
                  var added = pt!.AddDataField(pt.PivotFields[arg], "Sum of " + arg, ConsolidationFunction.Sum);
                  sb.AppendLine($"  adddata {arg}: returned {(added == null ? "null" : added.Name)}");
                  break;
                }
              case "info":
                {
                  Pump(spread);
                  static string Names(IPivotFields fs)
                  {
                    var list = new List<string>();
                    for (int k = 0; k < fs.Count; k++) list.Add(fs[k].Name);
                    return string.Join(",", list);
                  }
                  var rows = Names(pt!.RowFields);
                  var pages = Names(pt.PageFields);
                  var datas = Names(pt.DataFields);
                  sb.AppendLine($"  info: rows=[{rows}] pages=[{pages}] data=[{datas}] TR1={Addr(pt.TableRange1)} unspilled={PivotTableHelper.IsUnspilled(pt)}");
                  break;
                }
              case "pivot":
              case "pivotsrc":
              case "pivotn":
                {
                  var a = arg.Split(' ');
                  int i = 0;
                  string ptName = cmd == "pivotn" ? a[i++] : "PT1";
                  string src = cmd == "pivotsrc" ? a[i++] : "A1:G6";
                  string dest = a[i++], rowField = a[i++], dataField = a[i++];
                  pt = wb.PivotCaches.Create(src).CreatePivotTable(ws.Cells[dest], ptName);
                  pt.PivotFields[rowField].Orientation = PivotFieldOrientation.Row;
                  pt.AddDataField(pt.PivotFields[dataField], "Sum of " + dataField, ConsolidationFunction.Sum);
                  break;
                }
              case "orient":
                {
                  var a = arg.Split(' ');
                  pt!.PivotFields[a[0]].Orientation = Enum.Parse<PivotFieldOrientation>(a[1]);
                  break;
                }
              case "hide":
                {
                  var a = arg.Split(' ');
                  pt!.PivotFields[a[0]].PivotItems[a[1]].Visible = false;
                  break;
                }
              case "rowgrand": pt!.RowGrand = arg == "on"; break;
              case "colgrand": pt!.ColumnGrand = arg == "on"; break;
              case "refresh": pt!.PivotCache.Refresh(); break;
              case "calc": wb.WorkbookSet.Calculate(); break;
              case "move":
                {
                  var (mr, mc) = ParseCell(arg);
                  pt!.Location = new WorksheetReference(ws, mr, mc);
                  break;
                }
              case "clearpivot": pt!.TableRange2.Clear(); break;
              case "ranges":
                Pump(spread);
                sb.AppendLine($"  ranges: TR1={Addr(pt?.TableRange1)} TR2={Addr(pt?.TableRange2)}" +
                  (pt == null ? "" : $" unspilled={PivotTableHelper.IsUnspilled(pt)}"));
                break;
              case "fx":
                {
                  Pump(spread);
                  var c = ws.Cells[arg];
                  sb.AppendLine($"  fx {arg}: formula2=[{c.Formula2}] value={Fmt(c.Value)} hasSpill={c.HasSpill}");
                  break;
                }
              case "dump":
                Pump(spread);
                Dump(ws, arg, sb);
                if (shotDir != null) Shot(spread, Path.Combine(shotDir, $"{name.Split(' ')[0]}_{++dumpNo}.png"));
                break;
              default:
                sb.AppendLine("  ? unknown command " + step);
                break;
            }
            Pump(spread);
          }
          catch (Exception ex)
          {
            sb.AppendLine($"  ! {step} -> {ex.GetType().Name}: {ex.Message.Split('\n')[0].Trim()}");
          }
        }
        sb.AppendLine();
      }
      File.WriteAllText(outFile, sb.ToString());
      form.Close();
    }

    static void Pump(FpSpread spread)
    {
      spread.Refresh();
      Application.DoEvents();
    }

    static string Addr(IRange? r) => r == null ? "(null)" : r.Address(false, false);

    static void Dump(IWorksheet ws, string range, StringBuilder sb)
    {
      var (r1, c1, r2, c2) = ParseRange(range);
      sb.AppendLine($"  dump {range}");
      for (int r = r1; r <= r2; r++)
      {
        var cells = new List<string>();
        for (int c = c1; c <= c2; c++) cells.Add(Fmt(ws.Cells[r, c].Value));
        sb.AppendLine($"    {r + 1,3}: " + string.Join(" | ", cells));
      }
    }

    internal static string Fmt(object? v) => v switch
    {
      null => ".",
      string s when s.Length == 0 => ".",
      string s => s,
      double d => d.ToString("R", CultureInfo.InvariantCulture),
      int i => i.ToString(CultureInfo.InvariantCulture),
      bool b => b ? "TRUE" : "FALSE",
      _ => $"{v}<{v.GetType().Name}>"
    };

    static (int, int, int, int) ParseRange(string range)
    {
      var parts = range.Split(':');
      var (r1, c1) = ParseCell(parts[0]);
      var (r2, c2) = parts.Length > 1 ? ParseCell(parts[1]) : (r1, c1);
      return (r1, c1, r2, c2);
    }

    static (int, int) ParseCell(string a)
    {
      int col = 0, i = 0;
      while (i < a.Length && char.IsLetter(a[i])) { col = col * 26 + (char.ToUpperInvariant(a[i]) - 'A' + 1); i++; }
      return (int.Parse(a[i..]) - 1, col - 1);
    }

    static void Shot(Control c, string file)
    {
      var rect = c.RectangleToScreen(c.ClientRectangle);
      using var bmp = new Bitmap(rect.Width, rect.Height);
      using (var g = Graphics.FromImage(bmp)) g.CopyFromScreen(rect.Location, Point.Empty, rect.Size);
      bmp.Save(file);
    }

    static IEnumerable<(string, List<string>)> Parse(string file)
    {
      string? name = null;
      var steps = new List<string>();
      foreach (var raw in File.ReadAllLines(file))
      {
        var line = raw.Trim();
        if (line.Length == 0 || line.StartsWith('#')) continue;
        if (line.StartsWith("@ "))
        {
          if (name != null) yield return (name, steps);
          name = line[2..];
          steps = new List<string>();
        }
        else steps.Add(line);
      }
      if (name != null) yield return (name, steps);
    }
  }
}
