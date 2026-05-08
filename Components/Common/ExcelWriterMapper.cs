using System;
using System.Data;
using System.Configuration;
using System.Web;
using System.Web.Security;
using System.Web.UI;
using System.Web.UI.HtmlControls;
//using System.Web.UI.WebControls;
using System.Web.UI.WebControls.WebParts;



using SoftArtisans.OfficeWriter.ExcelWriter;

namespace Ndb8.Common {
    
    public class ExcelTemplate{

        public SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt;
        private int dataSourceCount;
        private bool ext2 = false;

        public ExcelTemplate() {
            xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            dataSourceCount = 0;
        }

        public void set_DataSource(string dataSourceName, int maxRows, System.Data.DataSet data)
        {
            DataBindingProperties dbp = xlt.CreateDataBindingProperties();
            dbp.MaxRows = maxRows;
            if (dataSourceName.Length == 0) { dataSourceName = "#" + dataSourceCount.ToString(); dataSourceCount++; }
            xlt.BindData(data, dataSourceName, dbp);
        }

        //public void set_DataSource(string dataSourceName, int maxRows, object[,] data)
        //{
        //    if (dataSourceName.Length == 0) { dataSourceName = "#" + dataSourceCount.ToString(); dataSourceCount++; }
        //    xlt.SetDataSource(data, null, dataSourceName);
        //}

        public void set_DataSource(string dataSourceName, int maxRows, object[,] data)
        {
            DataBindingProperties dbp = xlt.CreateDataBindingProperties();
            dbp.MaxRows = maxRows;
            if (dataSourceName.Length == 0) { dataSourceName = "#" + dataSourceCount.ToString(); dataSourceCount++; }
            xlt.BindData(data, null, dataSourceName, dbp);
        }


        public void set_DataSource(string dataSourceName, int maxRows, object cellData) {
            DataBindingProperties dbp = xlt.CreateDataBindingProperties();
            dbp.MaxRows = maxRows;
            xlt.BindCellData(cellData, dataSourceName, dbp );
        }

        public void Open(string templateFileName) {
            xlt.Open(templateFileName);
            if (templateFileName.EndsWith("xlsx"))
                ext2 = true;
        }

        /*public void Process(string fileName, SAProcessMethod  processMethod, int excludeMacro){
            xlt.Process();
        }*/

        public SAExcelApplication Process(string fileName, SAProcessMethod processMethod, int excludMarco) {
           
            xlt.Process();
            SAExcelApplication xla = new SAExcelApplication() ;
            xla.ext = ext2;
            //  xla.wb = xla.xla.Open(xlt);
            xla.Open(xlt);
            return xla;
        }

        //public void save(string templateFileName) {
        //    xlt.Save(string templateFileName);
        //}
    }

    public class SAExcelTemplateDotNet : Ndb8.Common.ExcelTemplate {

    }


    public sealed class SingletonExcelApplication : SoftArtisans.OfficeWriter.ExcelWriter.ExcelApplication {

        static readonly SoftArtisans.OfficeWriter.ExcelWriter.ExcelApplication xla = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelApplication();

        static SingletonExcelApplication() { }
        SingletonExcelApplication() {}

        public static SoftArtisans.OfficeWriter.ExcelWriter.ExcelApplication Instance {
			get {return xla;}
		}
    }

    public class SAExcelApplication{

        public SoftArtisans.OfficeWriter.ExcelWriter.ExcelApplication xla;
        public SoftArtisans.OfficeWriter.ExcelWriter.Workbook wb;
        public bool ext = false;
        
        public SAExcelApplication() {
            xla = SingletonExcelApplication.Instance;// new SoftArtisans.OfficeWriter.ExcelWriter.ExcelApplication();
            wb = null;
           
        }

        protected Workbook WB {
           get { if (wb == null) 
           if(ext)
             wb = xla.Create(ExcelApplication.FileFormat.Xlsx);
   
            else
               wb = xla.Create(ExcelApplication.FileFormat.Xls);
            return wb; 
               }
        }

       

        public SAWorksheets Worksheets {
            get {  return new SAWorksheets(WB.Worksheets);}
        }

        public void Open(string fileName) {
            wb = xla.Open(fileName);
            if (fileName.EndsWith("xlsx"))
                ext = true;
        }

        public void Open(string fileName, bool readOnly) {
            wb = xla.Open(fileName);
            if (fileName.EndsWith("xlsx"))
                ext = true;
        }

        public void Open(SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt) {
            wb = xla.Open(xlt);
           

        }

        public void Save(string fileName, HttpResponse response, SASaveMethod  saveMethod,SAFileFormat contentType){
        
           //if (ext)
           // fileName = fileName.Replace(".xls", ".xlsx");
           //ExcelApplication.FileFormat fmn;
           if(saveMethod == SASaveMethod.saDefault)
                xla.Save(WB,fileName);
           if(saveMethod == SASaveMethod.saOpenInExcel)
              
              if (ext)
                   xla.Save(WB, response, fileName, false);
              else
               {
                   fileName = fileName.Replace(".xlsx", ".xls");
                   xla.Save(WB, response, fileName, false);
               }

            else
                xla.Save(WB, response, fileName, (saveMethod == SASaveMethod.saOpenInPlace) ? true : false);
                
        }

        public void Save(string fileName, SASaveMethod saveMethod, SAFileFormat contentType)
        {

            //if (ext)
            //    fileName = fileName + "x";
            if (saveMethod == SASaveMethod.saDefault)
                xla.Save(WB, fileName);
            

        }

        public SAStyle CreateStyle() {
            return new SAStyle(WB.CreateStyle(), WB.Palette);
        }

        public SAFont CreateFont() {
            return new SAFont(WB.CreateStyle().Font, WB.Palette);
        }

        public void CopyLastSheet() {
            SoftArtisans.OfficeWriter.ExcelWriter.Worksheets currentSheets = WB.Worksheets;
            int currentCount = currentSheets.Count;
            currentSheets.CopySheet(currentSheets[currentCount - 1], currentCount - 1, "Sheet" + (currentCount + 1).ToString());
        }
    }

    public class SAExcelApplicationDotNet:SAExcelApplication  { }
    public class SAExcelApplicationClass : SAExcelApplication { }

    public class SAWorksheet {
        public SoftArtisans.OfficeWriter.ExcelWriter.Worksheet worksheet;


        public SAWorksheet(SoftArtisans.OfficeWriter.ExcelWriter.Worksheet sheet) {
            worksheet = sheet;
        }

        public string Name {
            set { worksheet.Name = value; }
            get { return worksheet.Name; }
        }

        //public Chart IChart
        //{
        //    get { return new Chart(); }
        //}

        public SACells Cells {
            get { return new SACells(worksheet.Cells, worksheet, worksheet.Workbook.Palette); }
        }

        public SAPageSetup PageSetup {
            get { return new SAPageSetup(worksheet.PageSetup); }
        }

        public int ShowGridlines {
            get { return worksheet.ShowGridlines ? 1 : 0; }
            set {
                if (value > 0)
                    worksheet.ShowGridlines = true;
                else
                    worksheet.ShowGridlines = false;
            }
        }

        public int Visible {
            set { worksheet.Visibility = (value > 1) ? SoftArtisans.OfficeWriter.ExcelWriter.Worksheet.SheetVisibility.Visible : SoftArtisans.OfficeWriter.ExcelWriter.Worksheet.SheetVisibility.Hidden; }
        }

        public SAWorksheet Copy() { 
            SoftArtisans.OfficeWriter.ExcelWriter.Worksheets currentSheets = worksheet.Workbook.Worksheets;
            int currentCount = currentSheets.Count;
            currentSheets.CopySheet(worksheet, currentCount, "Sheet" + (currentCount + 1).ToString());
            
            return new SAWorksheet(currentSheets[currentCount]); 
        }

        public void Select() {
            worksheet.Select();
        }

        public void SelectSheet() { worksheet.Select(); }

        public void DeleteRows(int rowIndex, int rowCount) { worksheet.DeleteRows(rowIndex - 1, rowCount); }
    }

    public class SAWorksheets {
        public SoftArtisans.OfficeWriter.ExcelWriter.Worksheets workSheets;
        public SAWorksheets(SoftArtisans.OfficeWriter.ExcelWriter.Worksheets sheets) {
            workSheets = sheets;
        }
        public SAWorksheet this[int position] {
            get { if (workSheets.Count >= position) 
                    return new SAWorksheet(workSheets[position - 1] ); 
                  else 
                    return new SAWorksheet(workSheets.CreateWorksheet("Sheet" + (position+1).ToString()) ); 
            }
        }
        public SAWorksheet this[string name] {
            get { return new SAWorksheet(workSheets[name]); }
        }
        public int Count {
            get { return workSheets.Count; }
        }

        public void Add(string sheetName) {
            workSheets.CreateWorksheet(sheetName);
        }
    }
    
    public class SAFont {
        public SoftArtisans.OfficeWriter.ExcelWriter.Font theFont;
        public SoftArtisans.OfficeWriter.ExcelWriter.Palette thePalette;

        public SAFont(SoftArtisans.OfficeWriter.ExcelWriter.Font owFont, SoftArtisans.OfficeWriter.ExcelWriter.Palette owPalette) {
            theFont = owFont;
            thePalette = owPalette;
        }

        public string Name {
            set { theFont.Name = value; }
            get { return theFont.Name; }
        }
        //public static SAFont operator = (SAFont xlFont) {
        //    return (tp1.Equals(tp2));
        //}

        public int Bold {
            get { return theFont.Bold ? 1 : 0; }
            set { if (value > 0) theFont.Bold = true; else  theFont.Bold = false; }
        }

        public double Size {
            get { return theFont.Size; }
            set { theFont.Size = value; }
        }

        public int Superscript {
            get { return (theFont.ScriptStyle == SoftArtisans.OfficeWriter.ExcelWriter.Font.VerticalPosition.Superscript) ? 1 : 0; }
            set {
                if (value > 0)
                    theFont.ScriptStyle = SoftArtisans.OfficeWriter.ExcelWriter.Font.VerticalPosition.Superscript;
                else
                    theFont.ScriptStyle = SoftArtisans.OfficeWriter.ExcelWriter.Font.VerticalPosition.None;
            }
        }

        public int Subscript {
            get { return (theFont.ScriptStyle == SoftArtisans.OfficeWriter.ExcelWriter.Font.VerticalPosition.Subscript) ? 1 : 0; }
            set {
                if (value > 0)
                    theFont.ScriptStyle = SoftArtisans.OfficeWriter.ExcelWriter.Font.VerticalPosition.Subscript;
                else
                    theFont.ScriptStyle = SoftArtisans.OfficeWriter.ExcelWriter.Font.VerticalPosition.None;
            }
        }

        public int Color {
            set { theFont.Color = MapperUtil.GetOWColor(thePalette,value); }
            get { return MapperUtil.GetWin32Color(theFont.Color); }
        }

        public SoftArtisans.OfficeWriter.ExcelWriter.Font.UnderlineStyle Underline {
            set { theFont.Underline = value; }
            //get { return (theFont.Underline == SoftArtisans.OfficeWriter.ExcelWriter.Font.UnderlineStyle.Single) ? 1 : 0; }
        }

    }





    public class SAStyle {
        public SoftArtisans.OfficeWriter.ExcelWriter.Style theStyle;
        public SoftArtisans.OfficeWriter.ExcelWriter.Palette thePalette;
        public SAStyle(SoftArtisans.OfficeWriter.ExcelWriter.Style owStyle, SoftArtisans.OfficeWriter.ExcelWriter.Palette owPalette) {
            theStyle = owStyle;
            thePalette = owPalette;
        }

        public SAFont Font {
            get { return new SAFont(theStyle.Font,thePalette); }
            set { theStyle.Font.Name = value.theFont.Name; 
                  theStyle.Font.Italic = value.theFont.Italic;
                  theStyle.Font.ScriptStyle = value.theFont.ScriptStyle;
                  theStyle.Font.Size = value.theFont.Size;
                  theStyle.Font.Strikethrough = value.theFont.Strikethrough;
                  theStyle.Font.Underline = value.theFont.Underline;
                }
        }

        public object Number {
            set {
                if (value is System.String) { theStyle.NumberFormat = (string)value; return; }
                if (value is System.Int32) { theStyle.NumberFormat = MapperUtil.GetFormatStringByNumber((int)value); return; }
            }
        }

        public int BackgroundColor {
            set { theStyle.BackgroundColor = MapperUtil.GetOWColor(thePalette, value); }
            get { return MapperUtil.GetWin32Color(theStyle.BackgroundColor); }
        }
        public int WrapText {
            set { if (value > 0) theStyle.WrapText = true; else theStyle.WrapText = false; }
        }

        public SoftArtisans.OfficeWriter.ExcelWriter.Style.HAlign  HorizontalAlignment {
            set { theStyle.HorizontalAlignment = value; }
        }

        public SoftArtisans.OfficeWriter.ExcelWriter.Style.VAlign VerticalAlignment {
            set { theStyle.VerticalAlignment  = value; }
        }

        public void set_BorderLineStyle(SoftArtisans.OfficeWriter.ExcelWriter.Border.Part borders, SoftArtisans.OfficeWriter.ExcelWriter.Border.LineStyle pVal) {
            theStyle.Border[borders].Style = pVal;
        }

        public void set_BorderColor(SoftArtisans.OfficeWriter.ExcelWriter.Border.Part borders, int colorInt) {
            theStyle.Border[borders].Color = MapperUtil.GetOWColor(thePalette, colorInt);
        }


    }

    public class SARange {
        public SoftArtisans.OfficeWriter.ExcelWriter.Area theRange;
        
        public SoftArtisans.OfficeWriter.ExcelWriter.Worksheet theSheet;

        public SARange(SoftArtisans.OfficeWriter.ExcelWriter.Area owArea, SoftArtisans.OfficeWriter.ExcelWriter.Worksheet owSheet) {
            theRange = owArea;
            theSheet = owSheet;
        }

        public SAStyle Style {
            set { theRange.ApplyStyle(value.theStyle); }
        }

        public double RowHeight {
            set { theRange.AllRowsHeight = value; }
        }

        public double ColumnWidth {
            set { theRange.AllColumnWidthsInChars  = value; }
        }

        public object[,] Value {
            set {
                int rowCount = theRange.RowCount; if (value.GetLength(0) < rowCount) rowCount = value.GetLength(0);
                int colCount = theRange.ColumnCount; if (value.GetLength(1) < colCount) colCount = value.GetLength(1);
                for (int i = 0; i < rowCount; i++)
                    for (int j = 0; j < colCount; j++) {
                        Cell theCell = theSheet.Cells[theRange.FirstRow + i, theRange.FirstColumn + j];
                        string theFormula = theSheet.Cells[theRange.FirstRow + i, theRange.FirstColumn + j].Formula;
                        try {
                            theCell.Value = Convert.ToDouble(value[i, j].ToString());
                        }
                        catch {
                            theCell.Value = (value[i,j]==null)?"":value[i, j].ToString();
                        }
                        if (theFormula.Length > 0) theCell.Formula = theFormula;                        
                    }
                    
                   //theRange.ImportData(value);
                 }
            get {
                int rowCount = theRange.RowCount; 
                int colCount = theRange.ColumnCount;

                object[,] rangeValue = new object[rowCount, colCount];
                for (int i = 0; i < rowCount; i++)
                    for (int j = 0; j < colCount; j++)
                        rangeValue[i, j] = theSheet.Cells[theRange.FirstRow + i, theRange.FirstColumn + j].Value;
                return rangeValue;
            }
        }

        public void AutofitHeight() {
            theRange.AutoFitHeight();
        }

        public void MergeCells() {
            
            theRange.MergeCells();
        }

    }

    public class SAFormat{
        public SoftArtisans.OfficeWriter.ExcelWriter.Style theFormat;
        public SoftArtisans.OfficeWriter.ExcelWriter.Palette thePalette;

        public SAFormat(SoftArtisans.OfficeWriter.ExcelWriter.Style owStyle, SoftArtisans.OfficeWriter.ExcelWriter.Palette owPalette) {
            theFormat = owStyle;
            thePalette = owPalette;
        }

        public SAFont Font{
            get {
                return new SAFont(theFormat.Font, thePalette );}
        }

        public string Number{
            set {theFormat.NumberFormat = value;}
        }

        public int BackgroundColor {
            set { theFormat.BackgroundColor = MapperUtil.GetOWColor(thePalette, value); }
            get { return MapperUtil.GetWin32Color(theFormat.BackgroundColor); }
        }

        public int ForegroundColor {
            set { theFormat.ForegroundColor  = MapperUtil.GetOWColor(thePalette, value); }
            get { return MapperUtil.GetWin32Color(theFormat.ForegroundColor); }
        }

        public int WrapText {
            set { theFormat.WrapText = (value >0)?true:false;}
            get { return theFormat.WrapText ? 1 : 0; }
        }

        public SoftArtisans.OfficeWriter.ExcelWriter.Style.HAlign HorizontalAlignment {
            set { theFormat.HorizontalAlignment = value; }
        }

        public SoftArtisans.OfficeWriter.ExcelWriter.Style.VAlign  VerticalAlignment {
            set { theFormat.VerticalAlignment  = value; }
        }

        public SoftArtisans.OfficeWriter.ExcelWriter.Pattern Pattern {
            set { theFormat.Pattern = value; }
        }

        public void set_BorderLineStyle(SoftArtisans.OfficeWriter.ExcelWriter.Border.Part borders,SoftArtisans.OfficeWriter.ExcelWriter.Border.LineStyle pVal) {
            theFormat.Border[borders].Style = pVal;
        }

        public SoftArtisans.OfficeWriter.ExcelWriter.Border.LineStyle get_BorderLineStyle(SoftArtisans.OfficeWriter.ExcelWriter.Border.Part borders) {
            return theFormat.Border[borders].Style;
        }

        public int get_BorderColor(SoftArtisans.OfficeWriter.ExcelWriter.Border.Part borders) {
            return MapperUtil.GetWin32Color(theFormat.Border[borders].Color);
        }

        public void set_BorderColor(SoftArtisans.OfficeWriter.ExcelWriter.Border.Part borders, int colorInt) {
            theFormat.Border[borders].Color = MapperUtil.GetOWColor(thePalette, colorInt);
        }

    }

    public class SAPageSetup {
        public SoftArtisans.OfficeWriter.ExcelWriter.PageSetup thePageSetup;
        public SoftArtisans.OfficeWriter.ExcelWriter.HeaderFooterSection theLeftFooter, theRightFooter, theCenterFooter, theLeftHeader, theRightHeader;

       public SAPageSetup(SoftArtisans.OfficeWriter.ExcelWriter.PageSetup owPageSetup){
           thePageSetup = owPageSetup;
           theLeftFooter = thePageSetup.GetFooter(HeaderFooterSection.Section.Left);
           theRightFooter = thePageSetup.GetFooter(HeaderFooterSection.Section.Right);
           theCenterFooter = thePageSetup.GetFooter(HeaderFooterSection.Section.Center);
           theLeftHeader = thePageSetup.GetHeader(HeaderFooterSection.Section.Left);
           theRightHeader = thePageSetup.GetHeader(HeaderFooterSection.Section.Right);
       }

       public string LeftFooter
       {
           set { theLeftFooter.SetContent(value); }
           get { return theLeftFooter.ToString(); }
       }

       public string RightFooter
       {
           set { theRightFooter.SetContent(value); }
           get { return theRightFooter.ToString(); }
       }

       public string CenterFooter
       {
           set { theCenterFooter.SetContent(value); }
           get { return theCenterFooter.ToString(); }
       }

       public string LeftHeader
       {
           set { theLeftHeader.SetContent(value); }
           get { return theLeftHeader.ToString(); }
       }

       public string RightHeader
       {
           set { theRightHeader.SetContent(value); }
           get { return theRightHeader.ToString(); }
       }
        

       //public string LeftFooter
       //{
       //    set { thePageSetup.LeftFooter = value; }
       //    get { return thePageSetup.LeftFooter; }
       //}

       //public string RightFooter
       //{
       //    set { thePageSetup.RightFooter = value; }
       //    get { return thePageSetup.RightFooter; }
       //}

       //public string CenterFooter
       //{
       //    set { thePageSetup.CenterFooter = value; }
       //    get { return thePageSetup.CenterFooter; }
       //}

       //public string LeftHeader
       //{
       //    set { thePageSetup.LeftHeader = value; }
       //    get { return thePageSetup.LeftHeader; }
       //}

       //public string RightHeader
       //{
       //    set { thePageSetup.RightHeader = value; }
       //    get { return thePageSetup.RightHeader; }
       //}
        
       public double HeaderMargin {
           set { thePageSetup.HeaderMargin = value; }
       }

       public double RightMargin {
           set { thePageSetup.RightMargin = value; }
       }

       public double BottomMargin {
           set { thePageSetup.BottomMargin = value; }
       }

       public double LeftMargin {
           set { thePageSetup.LeftMargin = value; }
       }

       public double FooterMargin {
           set { thePageSetup.FooterMargin = value; }
       }

       public double TopMargin {
           set { thePageSetup.TopMargin = value; }
       }

       public SARange PrintArea {
           set { thePageSetup.PrintArea = value.theRange;}
       }

       public int FitToPagesTall {
           set {  thePageSetup.FitToPagesTall = value;  }
           get {  return thePageSetup.FitToPagesTall; }
       }

       public int FitToPagesWide {
           set { thePageSetup.FitToPagesWide = value; }
           get { return thePageSetup.FitToPagesWide; }
       }

       public SoftArtisans.OfficeWriter.ExcelWriter.PageSetup.PageOrientation Orientation {
           set { thePageSetup.Orientation = value; }
       }

       public void SetPrintTitleColumns(int firstCol, int numCols) {
           thePageSetup.SetPrintTitleColumns(firstCol, numCols);
       }

       public void SetPrintTitleRows(int firstRow, int numRows) {
           thePageSetup.SetPrintTitleColumns(firstRow-1, numRows);
       }
    }

    public class SACell {
        public SoftArtisans.OfficeWriter.ExcelWriter.Cell theCell;
        public SoftArtisans.OfficeWriter.ExcelWriter.Palette thePalette;
        public SACell(SoftArtisans.OfficeWriter.ExcelWriter.Cell owCell, SoftArtisans.OfficeWriter.ExcelWriter.Palette owPalette) {
            theCell = owCell;
            thePalette = owPalette;
        }

        public SAFormat Format {
            get { return new SAFormat(theCell.Style, thePalette); }
            set { theCell.Style = value.theFormat; }
        }

        public void ClearContents() {
            theCell.ClearContent();
        }

        public object Value {
            set {
                //if (value is System.Double) { theCell.Value = (double)value; return; }
                //if (value is System.Int32 ) {theCell.Value = (int)value; return;}
                ////if (value is System.DateTime) { theCell.Value = Convert.ToInt64((DateTime)value); return;}
                //if (value is System.Decimal) { theCell.Value = Convert.ToDouble(value.ToString()); return; }
                //if (value == null) { theCell.Value = ""; return; }

                //string theFormula = theCell.Formula;
                //try {
                //    theCell.Value = Convert.ToDouble(value.ToString());
                //}
                //catch {
                //    theCell.Value = value.ToString();
                //}
                //if (theFormula.Length > 0) theCell.Formula = theFormula;   
                theCell.Value = value;
                }
            get {return (theCell.Value == null)?"":theCell.Value; }
        }

        public string Formula {
            set { theCell.Formula = value; }
            get { return theCell.Formula; }
        }

        public SAStyle Style {
            set { theCell.Style = value.theStyle; }
            get { return new SAStyle(theCell.Style, thePalette);}
        }

    }

    public class SACells {
        public SoftArtisans.OfficeWriter.ExcelWriter.Cells theCells;
        public SoftArtisans.OfficeWriter.ExcelWriter.Worksheet theSheet;
        public SoftArtisans.OfficeWriter.ExcelWriter.Palette thePalette;

        public SACells(SoftArtisans.OfficeWriter.ExcelWriter.Cells owCells,SoftArtisans.OfficeWriter.ExcelWriter.Worksheet owSheet, SoftArtisans.OfficeWriter.ExcelWriter.Palette owPalette ) {
            theCells = owCells;
            theSheet = owSheet;
            thePalette = owPalette;
        }

        public bool PreserveStrings {
            set { }
        }
        public SACell this[int rowNumber, int ColumnNumber] {
            get { return new SACell(theCells[rowNumber-1, ColumnNumber-1],thePalette ); }
        }

        public SACell get_Cell(string cellName) {
            return new SACell(theCells[cellName], thePalette);
        }
        public void MergeCells(int firstRow, int firstCol, int numRows, int numCols) {
            SoftArtisans.OfficeWriter.ExcelWriter.Style cellStyle = theSheet.Cells[firstRow - 1, firstCol - 1].Style;
            if (numRows > 0 && numCols > 0 && firstRow >= 0 && firstCol >= 0) {
                Area mergeArea = theSheet.CreateArea(firstRow - 1, firstCol - 1, numRows, numCols);
                mergeArea.MergeCells();
                mergeArea.SetStyle(cellStyle);
            }
        }

        public SARange get_Range(int firstRow, int firstCol, int numRows, int numCols) {
            return new SARange(theSheet.CreateArea(firstRow-1, firstCol-1, numRows, numCols), theSheet );
        }

        public SARange get_Columns(int firstCol, int numCols){
            return new SARange(theSheet.CreateAreaOfColumns(firstCol-1,numCols), theSheet);
        }

        public SARange get_Rows(int firstRow, int numRows) {
            return new SARange(theSheet.CreateAreaOfRows(firstRow-1, numRows), theSheet);
        }

        public void set_ColumnWidth(int columnIndex, double width) {
            theSheet.CreateAreaOfColumns(columnIndex - 1, 1).AllColumnWidthsInChars = width;//.SetColumnWidthInChars(0, width);
        }

        public void set_RowHeight(int rowIndex, double height) {
            theSheet.CreateAreaOfRows(rowIndex - 1, 1).SetRowHeight(0, height);
        }

        public double get_RowHeight(int rowIndex) {
            return theSheet.GetRowProperties(rowIndex - 1).Height;
        }

        public double StandardHeight
        {
            get { return theSheet.StandardHeight; }
        }

        public void HPageBreak(SACell pagebreakCell) {
            theSheet.InsertHorizontalPageBreak(pagebreakCell.theCell);
        }


    }

    //public class IChart 
    //{
    //    public SoftArtisans.OfficeWriter.ExcelWriter.Chart theChart;
    //    //static readonly SoftArtisans.OfficeWriter.ExcelWriter.Chart xla = new SoftArtisans.OfficeWriter.ExcelWriter.Chart();

    //    public IChart(SoftArtisans.OfficeWriter.ExcelWriter.Chart owChart)
    //    { 
    //        theChart = owChart;
    //    }
        

    //    //public static SoftArtisans.OfficeWriter.ExcelWriter.Chart Instance
    //    //{
    //    //    get { return xla; }
    //    //}
    //}

    #region  constant value mapping

            public enum SAProcessMethod {
                    saProcessDefault,
                    saOpenForScripting,
                    saOpenInExcel,
                    saOpenInPlace,
                    saProcessOpenForScripting,
                    saProcessOpenInPlace
            }

            //openInBrowser
            //public enum  SASaveMethod{
            //    public static bool saDefault= true;
            //    public static bool saOpenInPlace = true;
            //    public static bool saOpenInExcel = false;
            //}


           public enum  SASaveMethod{
                saDefault,
                saOpenInPlace ,
                saOpenInExcel 
            }
            //public enum  SASaveMethod{
            //    public static bool saDefault= true;
            //    public static bool saOpenInPlace = true;
            //    public static bool saOpenInExcel = false;
            //}

            //content Type
            public enum SAFileFormat {
                saFileFormatExcel2000
            }

            //public enum SABorderLineStyle {
            //     sadgThin
            //}

            //public enum SACellBorderIndex {
            //    sabpTop,
            //    sabpBottom ,
            //    sabpLeft,
            //    sabpRight
            //}

            // Horiaontal Allignment
            public sealed class SACellHorizontalAlignment {

                public static SoftArtisans.OfficeWriter.ExcelWriter.Style.HAlign sahaLeft = SoftArtisans.OfficeWriter.ExcelWriter.Style.HAlign.Left;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Style.HAlign sahaCenter = SoftArtisans.OfficeWriter.ExcelWriter.Style.HAlign.Center;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Style.HAlign sahaRight = SoftArtisans.OfficeWriter.ExcelWriter.Style.HAlign.Right;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Style.HAlign sahaJustify = SoftArtisans.OfficeWriter.ExcelWriter.Style.HAlign.Justify;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Style.HAlign sahaGeneral = SoftArtisans.OfficeWriter.ExcelWriter.Style.HAlign.General;
            }

            public sealed class SACellVerticalAlignment{
                public static SoftArtisans.OfficeWriter.ExcelWriter.Style.VAlign savaTop = SoftArtisans.OfficeWriter.ExcelWriter.Style.VAlign.Top;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Style.VAlign savaBottom = SoftArtisans.OfficeWriter.ExcelWriter.Style.VAlign.Bottom;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Style.VAlign savaCenter = SoftArtisans.OfficeWriter.ExcelWriter.Style.VAlign.Center;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Style.VAlign savaJustify = SoftArtisans.OfficeWriter.ExcelWriter.Style.VAlign.Justify;
            }

            public sealed class SABorderLineStyle {
                public static SoftArtisans.OfficeWriter.ExcelWriter.Border.LineStyle sadgThin = SoftArtisans.OfficeWriter.ExcelWriter.Border.LineStyle.Thin;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Border.LineStyle sadgNone = SoftArtisans.OfficeWriter.ExcelWriter.Border.LineStyle.None;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Border.LineStyle sadgDashed = SoftArtisans.OfficeWriter.ExcelWriter.Border.LineStyle.Dashed;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Border.LineStyle sadgDotted = SoftArtisans.OfficeWriter.ExcelWriter.Border.LineStyle.Dotted;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Border.LineStyle sadgThick = SoftArtisans.OfficeWriter.ExcelWriter.Border.LineStyle.Thick;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Border.LineStyle sadgMedium = SoftArtisans.OfficeWriter.ExcelWriter.Border.LineStyle.Medium;
            }

            public sealed class  SACellBorderIndex{
                public static SoftArtisans.OfficeWriter.ExcelWriter.Border.Part sabpTop = SoftArtisans.OfficeWriter.ExcelWriter.Border.Part.Top;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Border.Part sabpBottom = SoftArtisans.OfficeWriter.ExcelWriter.Border.Part.Bottom;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Border.Part sabpLeft = SoftArtisans.OfficeWriter.ExcelWriter.Border.Part.Left;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Border.Part sabpRight = SoftArtisans.OfficeWriter.ExcelWriter.Border.Part.Right;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Border.Part sabpAll = SoftArtisans.OfficeWriter.ExcelWriter.Border.Part.All;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Border.Part sabpOutline = SoftArtisans.OfficeWriter.ExcelWriter.Border.Part.Outline;
            }

            public sealed class SAXlUnderlineStyle{
                public static SoftArtisans.OfficeWriter.ExcelWriter.Font.UnderlineStyle saxlUnderline = SoftArtisans.OfficeWriter.ExcelWriter.Font.UnderlineStyle.Single;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Font.UnderlineStyle saxlSingleUnderline = SoftArtisans.OfficeWriter.ExcelWriter.Font.UnderlineStyle.Single;
            }


            public sealed class SAXlSheetVisibility {
                public static int saxlSheetVeryHidden = 0;
                public static int saxlSheetVisible = 2;
            }

            public sealed class SAXlPageOrientation {
                public static SoftArtisans.OfficeWriter.ExcelWriter.PageSetup.PageOrientation saxlLandscape = SoftArtisans.OfficeWriter.ExcelWriter.PageSetup.PageOrientation.Landscape;
                public static SoftArtisans.OfficeWriter.ExcelWriter.PageSetup.PageOrientation saxlPortrait = SoftArtisans.OfficeWriter.ExcelWriter.PageSetup.PageOrientation.Portrait;
            }

            public sealed class SACellBackgroundPattern {
                public static SoftArtisans.OfficeWriter.ExcelWriter.Pattern saptrnThinDiagonalCrosshatch = SoftArtisans.OfficeWriter.ExcelWriter.Pattern.DiagonalCrosshatch;
                public static SoftArtisans.OfficeWriter.ExcelWriter.Pattern saptrnSolid = SoftArtisans.OfficeWriter.ExcelWriter.Pattern.Solid;
            
            }

            public sealed class MapperUtil{
                public static string GetFormatStringByNumber( int formatNumber){
                    switch (formatNumber) {
                         case 1: return "0"; 
                         case 2: return "0.00"; 
                         case 3: return "#,##0"; 
                         case 4: return "#,##0.00"; 
                         case 5: return "($#,##0_);($#,##0)"; 
                         case 6: return "($#,##0_);($#,##0)"; 
                         case 7: return "($#,##0.00_);($#,##0.00)"; 
                         case 8: return "($#,##0.00_);($#,##0.00)"; 
                         case 9: return "0%"; 
                         case 10: return "0.00%"; 
                         case 11: return "0.00E+00"; 
                         case 12: return "# ?/?"; 
                         case 13: return "# ??/??"; 
                         case 14: return "m/d/yy"; 
                         case 15: return "0.00%"; 
                         case 16: return "d-mmm"; 
                         case 17: return "mmm-yy"; 
                         case 18: return "h:mm AM/PM"; 
                         case 19: return "h:mm:ss AM/PM"; 
                         case 20: return "h:mm"; 
                         case 37: return "(#,##0_);(#,##0)"; 
                         case 38: return "(#,##0_);(#,##0)"; 
                         case 39: return "(#,##0.00_);(#,##0.00)"; 
                         case 40: return "(#,##0.00_);(#,##0.00)"; 
                         case 41: return "_(*#,##0_);_(*(#,##0);_(*:\"-\"_);_(@_)"; 
                         case 42: return "_($*#,##0_);_($*(#,##0);_(*:\"-\"_);_(@_)"; 
                         case 43: return "_(*#,##0.00_);_(*(#,##0.00);_(*\"-\"_);_(@_)"; 
                         case 44: return "_($*#,##0.00_);_($*(#,##0.00);_(*:\"-\"_);_(@_)"; 
                         case 45: return "mm:ss"; 
                         case 46: return "[h]:mm:ss"; 
                         case 47: return "mm:ss.0"; 
                         case 48: return "##0.0E+0"; 
                         case 49: return "@";
                         default: return "General"; 
                    }
                }

                public static Color GetOWColor(Palette palette, int colorInt) {
                    return palette.GetClosestColor(System.Drawing.ColorTranslator.FromWin32(colorInt));
                }

                public static int GetWin32Color(Color owColor) {
                   return System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.FromArgb(owColor.Red, owColor.Green, owColor.Blue));
                }
            }

 








    #endregion

}
