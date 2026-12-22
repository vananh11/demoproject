using FarPoint.Excel;
using FarPoint.Win;
using FarPoint.Win.Spread;
using GrapeCity.Spreadsheet;
using GrapeCity.Spreadsheet.Charts;
using GrapeCity.Spreadsheet.Drawing;
using GrapeCity.Spreadsheet.FormControls;
using GrapeCity.Spreadsheet.PivotTables;
using System.Diagnostics;
using System.Net.WebSockets;
using Color = GrapeCity.Spreadsheet.Color;

namespace WinFormsApp2
{
  public partial class Form1 : Form
  {
    protected IColumnHeader cHeader;
    protected IRowHeader rHeader;
    protected IColumnFooter cFooter;
    public Form1()
    {
      InitializeComponent();
    }

    private void Form1_Load(object sender, EventArgs e)
    {
      //fpSpread1.Sheets.Count = 4;
      //fpSpread1.TabStrip.Editable = true;
      //var STestActiveSheet = fpSpread1.ActiveSheet;
      //fpSpread1.RightToLeft = System.Windows.Forms.RightToLeft.Yes;
      //STestActiveSheet.Cells[0, 0, 5, 0].Text = "Test span cell Test span cell Test span cell";
      //STestActiveSheet.AddSpanCell(0, 0, 4, 4);
      //STestActiveSheet.AddSpanCell(5, 0, 2, STestActiveSheet.ColumnCount);
      //createFilter(new Reference(3, 2, 15, 5));
      //for (int i = 0; i < 7; i++)
      //{
      //  setValue(3 + i, 2, i);
      //  setValue(3 + i, 3, i);
      //}
      //setForeColorCellrange(3, 2, fsColor, instyle);
      //setFillColorCellrange(3, 3, fsColor, instyle);
      //var TestActiveSheet = fpSpread1.AsWorkbook().ActiveSheet;
      //this.Height = this.Height + 300;
      //this.Width = this.Width + 100;
      //fpSpread1.ActiveSheet.Rows[1, 19].Height = 35;
      //TestActiveSheet.Cells[0, 0, 3, 0].Value = "this is the long text in cell and wrap";
      //TestActiveSheet.Cells[4, 0, 7, 0].Value = "abcded\r\n adde\r\nlongtext";
      //TestActiveSheet.Cells[0, 0, 7, 0].WrapText = true;

      //TestActiveSheet.Cells[8, 0, 11, 0].Value = "this is the long text in cell and wrap";
      //TestActiveSheet.Cells[12, 0, 15, 0].Value = "abcded\r\n adde\r\nlongtext";

      //TestActiveSheet.Cells[0, 0, 1, 2].HorizontalAlignment = GrapeCity.Spreadsheet.HorizontalAlignment.CenterAcrossSelection;
      //TestActiveSheet.Cells[4, 0, 5, 2].HorizontalAlignment = GrapeCity.Spreadsheet.HorizontalAlignment.CenterAcrossSelection;

      //TestActiveSheet.Cells[2, 0, 3, 2].HorizontalAlignment = GrapeCity.Spreadsheet.HorizontalAlignment.Fill;
      //TestActiveSheet.Cells[6, 0, 7, 2].HorizontalAlignment = GrapeCity.Spreadsheet.HorizontalAlignment.Fill;


      //TestActiveSheet.Cells[8, 0, 9, 2].HorizontalAlignment = GrapeCity.Spreadsheet.HorizontalAlignment.CenterAcrossSelection;
      //TestActiveSheet.Cells[12, 0, 13, 2].HorizontalAlignment = GrapeCity.Spreadsheet.HorizontalAlignment.CenterAcrossSelection;

      //TestActiveSheet.Cells[10, 0, 11, 2].HorizontalAlignment = GrapeCity.Spreadsheet.HorizontalAlignment.Fill;
      //TestActiveSheet.Cells[14, 0, 15, 2].HorizontalAlignment = GrapeCity.Spreadsheet.HorizontalAlignment.Fill;
      //Assertion.CheckUIAppearance(ActiveSheetGUI.CellsGUI[1, 0, 16, 6].Snapshot(), "image");
      //RangeEnhancedFilterColorIconDialogGUI filterDialog = new RangeEnhancedFilterColorIconDialogGUI(this.FpSpreadGUI, TestFpSpread.ActiveSheet.Cells[1, 1], 0, new int[] { 2, 7 });
      //filterDialog.BeginSubEditorOperation();
      //filterDialog.ClickItem(12);
      //Snapshot ac = filterDialog.Snapshot();
      //filterDialog.CancelButtonClick();
      //System.Object[] results = filterDialog.EndSubEditorOperation();

      //fpSpread1.Reset();
      //addCameraShape();
      //innitdataCameraShapeArea();
      //Snapshot ac1 = ActiveSheetGUI.CellsGUI[0, 0, 12, 6].Snapshot();

      //fpSpread1.Reset();
      //innitdataCameraShapeArea();
      //addCameraShape();
      //Snapshot ac2 = ActiveSheetGUI.CellsGUI[0, 0, 12, 6].Snapshot();
      //var sheet = fpSpread1.ActiveSheet;
      //sheet.Cells[1, 0].Value = "A2";
      //sheet.Cells[1, 1].Value = "B2";
      //sheet.Cells[1, 2].Value = "C2";
      //sheet.Cells[1, 0, 1, 2].BackColor = System.Drawing.Color.Yellow;

      //FarPoint.Win.Spread.DrawingSpace.SpreadCameraShape camera = new FarPoint.Win.Spread.DrawingSpace.SpreadCameraShape();
      //camera.Formula = sheet.SheetName + "!$A$1:$D$3";
      //camera.Location = new Point(0, 120);
      //sheet.AddShape(camera);
      //fpSpread1.RightToLeft = System.Windows.Forms.RightToLeft.Yes;
      //var STestActiveSheet = fpSpread1.ActiveSheet;
      //STestActiveSheet.Cells[0, 0, 5, 0].Text = "Test span cell Test span cell Test span cell";
      //STestActiveSheet.AddSpanCell(0, 0, 4, 4);
      //STestActiveSheet.AddSpanCell(5, 0, 2, STestActiveSheet.ColumnCount);
      //fpSpread1.Features.EnhancedChartEngine = true;
      //fpSpread1.Features.EnhancedShapeEngine = true;
      //fpSpread1.OpenExcel("E:\\pivot.xlsx");
      //fpSpread1.AsWorkbook().PivotCaches[0].Refresh();
      //Form designer = FarPoint.Win.Spread.Design.Designer.SpreadDesigner(fpSpread1);
      //designer.ShowDialog();
      //fpSpread1.OpenExcel("E:\\Stock.xlsx", ExcelOpenFlags.UseOldConditionalFormat);
      //fpSpread1.AsWorkbook().ActiveSheet.ChartObjects[0].Chart.Axes[GrapeCity.Spreadsheet.Charts.AxisType.Category].ReversePlotOrder = true;
      //AddFormControl(100, 100, 100, 200, "");
      //AddFormControl(150, 100, 100, 200, "");
      //SetScrollbar(TestActiveSheet.ScrollBars[0]);
      //IScrollBar expected = TestActiveSheet.ScrollBars[0];
      //IShape shape1 = TestActiveSheet.Shapes[0];
      //IShape shape2 = TestActiveSheet.Shapes[1];
      //TestActiveSheet.Shapes[0].Select();
      //Order_BringToFront
      //ClickSubItems(scrollBarGUI, 6, 0);
      //UIHelper.WaitForUIUpdated(TestFpSpread);
      //Assert.AreEqual(2, shape1.ZOrderPosition);
      //Assert.AreEqual(1, shape2.ZOrderPosition);
      //Order_SendToBack
      //ClickSubItems(scrollBarGUI, 6, 1);
      //UIHelper.WaitForUIUpdated(TestFpSpread);
      //Assert.AreEqual(1, shape1.ZOrderPosition);
      //Assert.AreEqual(2, shape2.ZOrderPosition);
      //Order_BringForward
      //ClickSubItems(scrollBarGUI, 6, 2);
      //UIHelper.WaitForUIUpdated(TestFpSpread);
      //Debug.WriteLine(shape1.ZOrderPosition); //1
      //Debug.WriteLine(shape2.ZOrderPosition); //2
      //Order_SendBackWard
      //ClickSubItems(scrollBarGUI, 6, 3);
      //UIHelper.WaitForUIUpdated(TestFpSpread);
      //Debug.WriteLine(shape1.ZOrderPosition); //2
      //Debug.WriteLine(shape2.ZOrderPosition);  //1
      //TestActiveSheet.SetValue(0, 0, new double[,]
      //{
      //  { 1, 1 },
      //  { 3, 2 },
      //  { 5, 3 },
      //  { 7, 2 },
      //  {9, 3 },
      //  {11, 4 },
      //  {13, 3 },
      //  {15, 4 },
      //  {17, 5 }
      //});
      ////TestActiveSheet.Cells["C3"].Formula = "SUMIF(A1:A4,\">0\")";
      ////TestActiveSheet.Cells["C3"].Select();
      //TestActiveSheet.Cells["A1:B9"].Select();
      //FarPoint.Win.Spread.Dialogs.BuiltInDialogs.ForecastSheet(fpSpread2).Show(this);
      //fpSpread2.BorderCollapse = BorderCollapse.Enhanced;
      //fpSpread2.OpenExcel(@"E:\Column_transparency.xlsx");
      //fpSpread2.AsWorkbook().PivotCaches[0].Refresh();
      ////fpSpread2.Features.EnhancedShapeEngine = true;
      fpSpread2.BorderCollapse = BorderCollapse.Enhanced;
      var TestWorkBook = fpSpread2.AsWorkbook();
      var TestActiveSheet = fpSpread2.AsWorkbook().ActiveSheet;
      TestWorkBook.WorkbookSet.CalculationEngine.CalcFeatures = CalcFeatures.All;
      var data = new object[,] {
        { "Order no.", "Product", "Country", "Seller", "Amount", "Rating", "Prices" },
        { 1001, "Apples",  "USA",    "Anna",   250, 0.25, 6   },
        { 1002, "Oranges", "USA",    "John",   120, 0.05, 8   },
        { 1003, "Bananas", "Canada", "John",   157, 0.14, 3.5 },
        { 1004, "Grapes",  "USA",    "Sarah",  150, 0.27, 5   },
        { 1005, "Apples",  "Mexico", "Carlos", 270, 0.10, 1.8 }
      };
      TestActiveSheet.SetValue(0, 0, data);                        
      var pt = TestWorkBook.PivotCaches.Create("A1:G6").CreatePivotTable(TestActiveSheet.Cells["I1"]);
      pt.PivotFields["Country"].Orientation = PivotFieldOrientation.Row;
      pt.AddDataField(pt.PivotFields["Amount"], "Sum of Amount", ConsolidationFunction.Sum); // trả về null

      //bug Pivot không tự hồi phục khi dynamic array chắn nó bị xóa hoặc co lại.
      TestActiveSheet.Cells["N1"].Value = 3;
      TestActiveSheet.Cells["H7"].Formula2 = "=SEQUENCE(1,N1)";                        // spill ra H7:J7
      pt.PivotFields["Product"].Orientation = PivotFieldOrientation.Row;  // pivot cần I1:J10, đụng I7:J7 nên I1 = #SPILL! (đúng thiết kế)
    }

    private void button1_Click(object sender, EventArgs e)
    {
      //Case 1: xóa công thức spill đang chắn pivot
      var wb = fpSpread2.AsWorkbook();
      wb.ActiveSheet.Cells["H7"].Clear(ManipulationOptions.Contents);
      wb.WorkbookSet.Calculate();
      // Expected: pivot hiện lại ở I1:J10
      // Actual:   I1 vẫn là #SPILL!
      //fpSpread2.AsWorkbook().ActiveSheet.PivotTables[0].PivotCache.Refresh();
    }

    //Case 2: spill co lại, không còn đụng vùng pivot
    private void button2_Click(object sender, EventArgs e)
    {
      var wb = fpSpread2.AsWorkbook();
      wb.ActiveSheet.Cells["N1"].Value = 1;   // H7 chỉ còn 1 ô, I7:J7 đã trống
      wb.WorkbookSet.Calculate();
      // Expected: pivot hiện lại ở I1:J10
      // Actual:   I1 vẫn là #SPILL!
    }
  }
}
