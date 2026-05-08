using System;
using System.Collections.Generic;
using System.Collections;
using System.Linq;
using System.Web;
using Ndb8.Business;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Text;
using System.Data;

namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBKD2aPR: NdbOfficeWriterReport
    {


        #region KDReport data member
        protected KDReportCommon kdReportCommon;
        protected string reportName;
        protected string reportLocationId;
        public int KDS;// added to know worksheet num when report is KDAll
        protected string loc2;//added now for KD21
        protected string ITOname;//added now for KD21
        protected string reportLocationName;
        protected string reportLocationAbbreviation;
        protected int reportTime;
        public string timeList;
        protected int timeNumber = 0;
        protected int displayTimeNumber;
        //public string elementList = "30001,30002,30003,30004,30005,30006,30007,30008";
        public string elementList;
        protected int elementNumber = 8;
        protected string sqlStatement;
        //string[] columnElementMap = {"30001","30002","30003","30004","30005","30006","30007","30008"};
        protected string reportTemplatePath;
        protected int tabIndex = 0;
        protected Hashtable formColumnMap = new Hashtable();
        protected Hashtable formRowMap = new Hashtable();
        protected int titleCellRow = 0;
        protected int titleCellColumn = 0;
        protected int generateTimeCellRow = 0;
        protected int generateTimeCellColumn = 0;
        protected int timeYearCellRow = 0;
        protected int timeYearCellColumn = 0;
        protected int upperDataFirstCellRow = 0;
        protected int upperDataFirstCellColumn = 0;
        protected int lowerDataFirstCellRow = 0;
        protected int lowerDataFirstCellColumn = 0;
        protected int displayTimeNumberCellRow;
        protected int displayTimeNumberCellColumn;

        #endregion

        protected int LocationInId;

        protected string database_name ="";

        public NdbOfficeWriterNDBKD2aPR()
        {
            this.ReportName = "NDBKD2aPR";
            this.database_name = "PRELOAD";
        }
        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {
            if (database_name.Equals("PRELOAD"))
                this.DataBaseName = NdbConstant.DB_PRELOAD;
            if (database_name.Equals("PUBLIC"))
                this.DataBaseName = NdbConstant.DB_PUBLIC;
            
            this.ElementList = "30742,30729,60029,30744,30731,60030,30746,30733,60031,30749,30736,60032,30752,30739,60033,30708,30706,60034";
            
            // CR 2539
            if(this.ReportName == "NDBKD2aPBP"|| this.ReportName == "NDBKD2aPRP")
                this.ElementList = "30742,30729,60029,30744,30731,60030,30746,30733,60031,30749,30736,60032,30754,30753,60053,30758,30757,60059";

            string[] elements = ElementList.Split(',');
            for (int i = 0; i<elements.Length; i++) 
            {
                formColumnMap.Add(elements[i], i);
            }

            string sql = "SELECT RegionId, Name, Shortname from TRegion";
            //DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
            //DataTable dtRegion = dsRegion.Tables[0];

            reportTime = Int32.Parse(TimeIn.Replace(",", ""));

            ExcelApplication xla = new ExcelApplication();
            string templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/NDBKD2a.xlsx";
            if (reportTime==2019) templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/NDBKD2aFY2019.xlsx";

            Workbook xlw=xla.Open(templatePath);

            KDinit();

            this.elementNumber = 18;
            this.titleCellRow = 0;
            //this.titleCellColumn = 0;
            this.titleCellColumn = 6;
            this.generateTimeCellRow = 0;
            this.generateTimeCellColumn = 16;
            this.timeYearCellRow = 5;
            this.timeYearCellColumn = 0;
            this.upperDataFirstCellRow = 6;
            this.upperDataFirstCellColumn = 1;
            this.lowerDataFirstCellRow = 21;
            this.lowerDataFirstCellColumn = 1;
            this.displayTimeNumberCellRow = 19;
            this.displayTimeNumberCellColumn = 0;




            LocationInId = Int32.Parse(LocationIn.Replace(",", ""));

            if (LocationInId > 0)
            {
                //one state
                sql = "SELECT R.RegionId, R.Name, R.Shortname, S.Name, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND S.StateId = " + LocationInId.ToString();
                DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

                xlw.Worksheets[tabIndex].Name = dsState.Tables[0].Rows[0][4].ToString();
                reportLocationName = dsState.Tables[0].Rows[0][3].ToString();

                this.LocationList = LocationInId.ToString();
                NdbQuery ndbQuery = new NdbQuery(this.DataBaseName, this.ElementList, this.timeList, this.LocationList);
                string dataQuery = ndbQuery.Sql + KDReportCommon.sqlTemplate;

                DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, dataQuery);

                int cutoffCYMonth = ndbQuery.NdbDatabase.CYMonthEnd;


                //if(cutoffCYMonth%100>=10) this.displayTimeNumber = (cutoffCYMonth%100) - 9;
                //else this.displayTimeNumber = (cutoffCYMonth%100) + 3;
                int beginCYMonth = (this.reportTime - 1) * 100 + 10;
                this.displayTimeNumber = (cutoffCYMonth / 100 - beginCYMonth / 100) * 12 + (cutoffCYMonth % 100) - (beginCYMonth % 100) + 1;
                if (this.displayTimeNumber > 12) this.displayTimeNumber = 12;

                int previousYear = this.reportTime - 1; //e.g. thisReportYear = 2003 then previousYear = 2002
                int cutoffCYMonthOfPreviousYear = cutoffCYMonth - 100; //e.g. cutOffCYMonth = 200305 then cutoffCYMonthOfPreviousYear = 200205
                NdbQuery ndbQueryFirstYear = new NdbQuery(DataBaseName, this.ElementList, previousYear.ToString(), this.LocationList, cutoffCYMonthOfPreviousYear);
                sqlStatement = ndbQueryFirstYear.Sql + KDReportCommon.sqlTemplate;
                DataSet dsFirstYear = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlStatement);

                object[,] upperRangeArray = new object[KDReportCommon.DATA_BLOCK_ROWS, elementNumber];
                object[,] lowerRangeArray = new object[KDReportCommon.DATA_BLOCK_ROWS, elementNumber];

                foreach (DataTable table in ds.Tables)
                {
                    for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
                    {
                        string elementId = table.Rows[rowIndex][table.Columns["ElementId"]].ToString();
                        string cellValue = table.Rows[rowIndex][table.Columns["CellValue"]].ToString();
                        
                        string timeId = table.Rows[rowIndex][table.Columns["TimeId"]].ToString();
                        string fiscalYear = table.Rows[rowIndex][table.Columns["FiscalYear"]].ToString();
                        if (!formRowMap.ContainsKey(timeId) || !formColumnMap.ContainsKey(elementId)) continue;
                        int row = Convert.ToInt32(formRowMap[timeId].ToString());
                        int col = Convert.ToInt32(formColumnMap[elementId].ToString());

                        if (reportTime > Convert.ToInt32(fiscalYear))
                        {
                            upperRangeArray[row, col] = Convert.ToDouble(cellValue);
                        }
                        else
                        {
                            lowerRangeArray[row, col] = Convert.ToDouble(cellValue);
                        }
                    }
                }
                // compute up to date total lines
                for (int i = 0; i < elementNumber; i++)
                {
                    // copy line 1 total to line 2 total
                    //upperRangeArray[KDReportCommon.DATA_BLOCK_ROWS-1,i] = upperRangeArray[KDReportCommon.DATA_BLOCK_ROWS-2,i];
                    lowerRangeArray[KDReportCommon.DATA_BLOCK_ROWS - 1, i] = lowerRangeArray[KDReportCommon.DATA_BLOCK_ROWS - 2, i];
                }
                foreach (DataTable table in dsFirstYear.Tables)
                {
                    for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
                    {
                        string elementId = table.Rows[rowIndex][table.Columns["ElementId"]].ToString();
                        string cellValue = table.Rows[rowIndex][table.Columns["CellValue"]].ToString();
                        string timeId = table.Rows[rowIndex][table.Columns["TimeId"]].ToString();
                        string fiscalYear = table.Rows[rowIndex][table.Columns["FiscalYear"]].ToString();
                        if (!formRowMap.ContainsKey(timeId) || !formColumnMap.ContainsKey(elementId)) continue;
                        int row = Convert.ToInt32(formRowMap[timeId].ToString()) + 1;
                        int col = Convert.ToInt32(formColumnMap[elementId].ToString());

                        if (reportTime > Convert.ToInt32(fiscalYear))
                        {
                            upperRangeArray[row, col] = Convert.ToDouble(cellValue);
                        }
                        else
                        {
                            lowerRangeArray[row, col] = Convert.ToDouble(cellValue);
                        }
                    }
                }

                // put "--" for null cells
                for (int i = 0; i < KDReportCommon.DATA_BLOCK_ROWS; i++)
                {
                    for (int j = 0; j < elementNumber; j++)
                    {
                        if (upperRangeArray[i, j] == null) upperRangeArray[i, j] = "--";
                        if (lowerRangeArray[i, j] == null) lowerRangeArray[i, j] = "--";
                    }
                }

                // fill the data 
                Area range = xlw.Worksheets[tabIndex].CreateArea(upperDataFirstCellRow, upperDataFirstCellColumn, KDReportCommon.DATA_BLOCK_ROWS, elementNumber);
                range.ImportData(upperRangeArray);
                range = xlw.Worksheets[tabIndex].CreateArea(lowerDataFirstCellRow, lowerDataFirstCellColumn, KDReportCommon.DATA_BLOCK_ROWS, elementNumber);
                range.ImportData(lowerRangeArray);

                // put the location name

                xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Replace("$LOCATION$", reportLocationName);

                // put the database name
                xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Replace("$DATABASENAME$", lookup.GetDatabaseDisplayText(DataBaseName));

                // put generate time
                xlw.Worksheets[tabIndex].Cells[generateTimeCellRow, generateTimeCellColumn].Value = xlw.Worksheets[tabIndex].Cells[generateTimeCellRow, generateTimeCellColumn].Value.ToString().Replace("$CURRENTTIME$", DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));

                // put report time
                xlw.Worksheets[tabIndex].Cells[timeYearCellRow, timeYearCellColumn].Value = xlw.Worksheets[tabIndex].Cells[timeYearCellRow, timeYearCellColumn].Value.ToString().Replace("$FISCALYEAR$", (reportTime - 1).ToString());

                // put display time number
                xlw.Worksheets[tabIndex].Cells[displayTimeNumberCellRow, displayTimeNumberCellColumn].Value = xlw.Worksheets[tabIndex].Cells[displayTimeNumberCellRow, displayTimeNumberCellColumn].Value.ToString().Replace("$MONTH$", (displayTimeNumber).ToString());
                //CR 2547
                if (this.ReportName == "NDBKD2aPBP")
                    xlw.Worksheets[tabIndex].Cells[0, 0].Value = "SNAP-KD2a-Public Data (Note: FY20 +, Excludes P-EBT/Other)";
                if (this.ReportName == "NDBKD2aPRP")
                    xlw.Worksheets[tabIndex].Cells[0, 0].Value = "SNAP-KD2a-Preload Data (Note: FY20 +, Excludes P-EBT/Other)";



            }
            else if (LocationInId < 0)
            {  // one region
                sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + LocationInId;
                DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                int stateCount = dsState.Tables[0].Rows.Count;
                this.tabIndex = 1;
                string statelist="";
               
                //Write data in each sheet
                for (int i = 0; i < stateCount; i++)
                {
                    string currentStateId = dsState.Tables[0].Rows[i][3].ToString();

                    //exclude AS, PR, MP from the regional reports
                    if (currentStateId == "3" || currentStateId == "43" || currentStateId == "75")
                        continue;

                    statelist = statelist + currentStateId + ",";

                    string TabName = dsState.Tables[0].Rows[i][4].ToString();
                    xlw.Worksheets.CopySheet(xlw.Worksheets[0], this.tabIndex, TabName);

                    this.LocationList = currentStateId; //this.LocationList + dsState.Tables[0].Rows[i][3] + ",";
                    generateOneSheet(xlw, dsState.Tables[0].Rows[i][5].ToString(), currentStateId);
                    this.tabIndex++;
                }

                string RegionTabName = dsState.Tables[0].Rows[0][2].ToString();
                xlw.Worksheets.CopySheet(xlw.Worksheets[0], this.tabIndex, RegionTabName);

                if ((LocationInId == -2) || (LocationInId == -7))
                {//locationlist is the state list which exclude the three states
                    this.LocationList = statelist.Remove(statelist.Length - 1);
                }
                else
                    this.LocationList = LocationInId.ToString();

                generateOneSheet(xlw, dsState.Tables[0].Rows[0][1].ToString(), LocationInId.ToString() );

                xlw.Worksheets.Delete(0);
            }
            else 
            {
                //US 
                string allstatelist = "";
                
                sql = "SELECT RegionId from TRegion";
                DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                int regionCount = dsRegion.Tables[0].Rows.Count;
                
                //Leaving the Tab 0 along as the template and delete it at last
                this.tabIndex = 1;

                for (int i = 0; i < regionCount; i++) 
                {
                    // one region
                    string regionId = dsRegion.Tables[0].Rows[i][0].ToString();
                    string regionstatelist = "";

                    //exclude DOD tabs from the US report
                    if (regionId == "-1")
                        continue;

                    sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
                    DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                    int stateCount = dsState.Tables[0].Rows.Count;

                    //For each state, Copy the first sheet(template only) to create a new sheet and write data in
                    for (int j = 0; j < stateCount; j++)
                    {
                        string currentStateId = dsState.Tables[0].Rows[j][3].ToString();
                        //exclude AS, PR, MP from the US reports
                        if (currentStateId == "3" || currentStateId == "43" || currentStateId == "75")
                            continue;

                        allstatelist = allstatelist + currentStateId + ",";
                        regionstatelist = regionstatelist+currentStateId+",";

                        string TabName = dsState.Tables[0].Rows[j][4].ToString();
                        xlw.Worksheets.CopySheet(xlw.Worksheets[0], this.tabIndex, TabName);
                        
                        this.LocationList = currentStateId; //this.LocationList + dsState.Tables[0].Rows[i][3] + ",";
                        generateOneSheet(xlw, dsState.Tables[0].Rows[j][5].ToString(), currentStateId);
                        this.tabIndex++;
                    }

                    //For the regional total
                    string RegionTabName = dsState.Tables[0].Rows[0][2].ToString();
                    xlw.Worksheets.CopySheet(xlw.Worksheets[0], this.tabIndex, RegionTabName);

                    if ((LocationInId == -2) || (LocationInId == -7))
                    {//locationlist is the state list which exclude the three states
                        this.LocationList = regionstatelist.Remove(regionstatelist.Length - 1);
                    }
                    else
                        this.LocationList = regionId;
                    generateOneSheet(xlw, dsState.Tables[0].Rows[0][1].ToString(), regionId);
                    this.tabIndex++;
 
                }

                xlw.Worksheets.CopySheet(xlw.Worksheets[0], this.tabIndex, "US");
                //this.LocationList = "0";
                this.LocationList = allstatelist.Remove(allstatelist.Length -1 );

                generateOneSheet(xlw, "U.S. Summary", "0");

                xlw.Worksheets.Delete(0);
            }

            
            


            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();

            xlt.Open(xla, xlw);
       
            return xlt;
        }

        private void generateOneSheet(Workbook xlw, string LocationName, string tabLocationId) 
        {
            //one sheet
           

            
            reportLocationName = LocationName;


            
            NdbQuery ndbQuery = new NdbQuery(this.DataBaseName, this.ElementList, this.timeList, this.LocationList);
            string dataQuery = ndbQuery.Sql + KDReportCommon.sqlTemplate;
            if ((tabLocationId == "-2") || (tabLocationId == "-7"))
            {
                dataQuery = dataQuery.Replace(@"INSERT INTO @MeasureLocation",
                                              @"INSERT INTO @MeasureLocation
Select T2.ElementId, T2.LocationId, T2.AgencyId, T2.StateId, T2.RegionId, T2.FiscalYear, T2.FiscalQuarter, T2.FiscalMonth, T2.CYMonth, 
T2.ProgramGroupType, T2.ProgramGroup, T2.LookupId, Sum(T2.CellValue) as CellValue,
CASE WHEN SUM(CONVERT(int,IsSystemEstimate)) > 0 THEN 1 ELSE 0 END IsSystemEstimate,
CASE WHEN SUM(CONVERT(int,IsUserEstimate)) > 0 THEN 1 ELSE 0 END IsUserEstimate,
CASE WHEN SUM(CONVERT(int,IsBlend)) > 0 THEN 1 ELSE 0 END IsBlend,
T2.AggregateMethod, T2.IsS10, T2.IsA9
  from (
SELECT T1.ElementId, T1.RegionId as LocationId, NULL AgencyId, NULL StateId, T1.RegionId, T1.FiscalYear, T1.FiscalQuarter, T1.FiscalMonth, T1.CYMonth, 
T1.ProgramGroupType, T1.ProgramGroup, T1.LookupId, Sum(T1.CellValue) as CellValue, T1.IsSystemEstimate, T1.IsUserEstimate, T1.IsBlend,
T1.AggregateMethod, T1.IsS10, T1.IsA9
 FROM
(
");
                dataQuery = dataQuery.Replace(@"DECLARE @MeasureTime table",
                                              @" ) T1
Group BY T1.ElementId, T1.LocationId, T1.AgencyId, T1.StateId, T1.RegionId, T1.FiscalYear, T1.FiscalQuarter, T1.FiscalMonth, T1.CYMonth, 
T1.ProgramGroupType, T1.ProgramGroup, T1.LookupId, T1.IsSystemEstimate, T1.IsUserEstimate, T1.IsBlend,
T1.AggregateMethod, T1.IsS10, T1.IsA9) T2
Group BY T2.ElementId, T2.LocationId, T2.AgencyId, T2.StateId, T2.RegionId, T2.FiscalYear, T2.FiscalQuarter, T2.FiscalMonth, T2.CYMonth, 
T2.ProgramGroupType, T2.ProgramGroup, T2.LookupId, 
T2.AggregateMethod, T2.IsS10, T2.IsA9 
DECLARE @MeasureTime table");
            }
            else if (tabLocationId == "0") 
            {
                dataQuery = dataQuery.Replace(@"INSERT INTO @MeasureLocation",
                                              @"INSERT INTO @MeasureLocation
Select T2.ElementId, T2.LocationId, T2.AgencyId, T2.StateId, T2.RegionId, T2.FiscalYear, T2.FiscalQuarter, T2.FiscalMonth, T2.CYMonth, 
T2.ProgramGroupType, T2.ProgramGroup, T2.LookupId, Sum(T2.CellValue) as CellValue,
CASE WHEN SUM(CONVERT(int,IsSystemEstimate)) > 0 THEN 1 ELSE 0 END IsSystemEstimate,
CASE WHEN SUM(CONVERT(int,IsUserEstimate)) > 0 THEN 1 ELSE 0 END IsUserEstimate,
CASE WHEN SUM(CONVERT(int,IsBlend)) > 0 THEN 1 ELSE 0 END IsBlend,
T2.AggregateMethod, T2.IsS10, T2.IsA9
  from (
SELECT T1.ElementId, 0 as LocationId, NULL AgencyId, NULL StateId, NULL RegionId, T1.FiscalYear, T1.FiscalQuarter, T1.FiscalMonth, T1.CYMonth, 
T1.ProgramGroupType, T1.ProgramGroup, T1.LookupId, Sum(T1.CellValue) as CellValue, T1.IsSystemEstimate, T1.IsUserEstimate, T1.IsBlend,
T1.AggregateMethod, T1.IsS10, T1.IsA9
 FROM
(
");
                dataQuery = dataQuery.Replace(@"DECLARE @MeasureTime table",
                                              @" ) T1
Group BY T1.ElementId, T1.LocationId, T1.AgencyId, T1.StateId, T1.RegionId, T1.FiscalYear, T1.FiscalQuarter, T1.FiscalMonth, T1.CYMonth, 
T1.ProgramGroupType, T1.ProgramGroup, T1.LookupId, T1.IsSystemEstimate, T1.IsUserEstimate, T1.IsBlend,
T1.AggregateMethod, T1.IsS10, T1.IsA9) T2
Group BY T2.ElementId, T2.LocationId, T2.AgencyId, T2.StateId, T2.RegionId, T2.FiscalYear, T2.FiscalQuarter, T2.FiscalMonth, T2.CYMonth, 
T2.ProgramGroupType, T2.ProgramGroup, T2.LookupId,
T2.AggregateMethod, T2.IsS10, T2.IsA9 
DECLARE @MeasureTime table");
            }
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, dataQuery);

            int cutoffCYMonth = ndbQuery.NdbDatabase.CYMonthEnd;


            //if(cutoffCYMonth%100>=10) this.displayTimeNumber = (cutoffCYMonth%100) - 9;
            //else this.displayTimeNumber = (cutoffCYMonth%100) + 3;
            int beginCYMonth = (this.reportTime - 1) * 100 + 10;
            this.displayTimeNumber = (cutoffCYMonth / 100 - beginCYMonth / 100) * 12 + (cutoffCYMonth % 100) - (beginCYMonth % 100) + 1;
            if (this.displayTimeNumber > 12) this.displayTimeNumber = 12;

            int previousYear = this.reportTime - 1; //e.g. thisReportYear = 2003 then previousYear = 2002
            int cutoffCYMonthOfPreviousYear = cutoffCYMonth - 100; //e.g. cutOffCYMonth = 200305 then cutoffCYMonthOfPreviousYear = 200205
            NdbQuery ndbQueryFirstYear = new NdbQuery(DataBaseName, this.ElementList, previousYear.ToString(), this.LocationList, cutoffCYMonthOfPreviousYear);
            sqlStatement = ndbQueryFirstYear.Sql + KDReportCommon.sqlTemplate;
            if ((tabLocationId == "-2") || (tabLocationId == "-7"))
            {
                sqlStatement = sqlStatement.Replace(@"INSERT INTO @MeasureLocation",
                                                              @"INSERT INTO @MeasureLocation
Select T2.ElementId, T2.LocationId, T2.AgencyId, T2.StateId, T2.RegionId, T2.FiscalYear, T2.FiscalQuarter, T2.FiscalMonth, T2.CYMonth, 
T2.ProgramGroupType, T2.ProgramGroup, T2.LookupId, Sum(T2.CellValue) as CellValue, 
CASE WHEN SUM(CONVERT(int,IsSystemEstimate)) > 0 THEN 1 ELSE 0 END IsSystemEstimate,
CASE WHEN SUM(CONVERT(int,IsUserEstimate)) > 0 THEN 1 ELSE 0 END IsUserEstimate,
CASE WHEN SUM(CONVERT(int,IsBlend)) > 0 THEN 1 ELSE 0 END IsBlend,
T2.AggregateMethod, T2.IsS10, T2.IsA9 
  from (
SELECT T1.ElementId, T1.RegionId as LocationId, NULL AgencyId, NULL StateId, T1.RegionId, T1.FiscalYear, T1.FiscalQuarter, T1.FiscalMonth, T1.CYMonth, 
T1.ProgramGroupType, T1.ProgramGroup, T1.LookupId, Sum(T1.CellValue) as CellValue, T1.IsSystemEstimate, T1.IsUserEstimate, T1.IsBlend,
T1.AggregateMethod, T1.IsS10, T1.IsA9 
 FROM
(
");
                sqlStatement = sqlStatement.Replace(@"DECLARE @MeasureTime table",
                                              @" ) T1
Group BY T1.ElementId, T1.LocationId, T1.AgencyId, T1.StateId, T1.RegionId, T1.FiscalYear, T1.FiscalQuarter, T1.FiscalMonth, T1.CYMonth, 
T1.ProgramGroupType, T1.ProgramGroup, T1.LookupId, T1.IsSystemEstimate, T1.IsUserEstimate, T1.IsBlend,
T1.AggregateMethod, T1.IsS10, T1.IsA9) T2
Group BY T2.ElementId, T2.LocationId, T2.AgencyId, T2.StateId, T2.RegionId, T2.FiscalYear, T2.FiscalQuarter, T2.FiscalMonth, T2.CYMonth, 
T2.ProgramGroupType, T2.ProgramGroup, T2.LookupId,
T2.AggregateMethod, T2.IsS10, T2.IsA9

DECLARE @MeasureTime table");
            }
            else if (tabLocationId == "0")
            {
                sqlStatement = sqlStatement.Replace(@"INSERT INTO @MeasureLocation",
                                              @"INSERT INTO @MeasureLocation

Select T2.ElementId, T2.LocationId, T2.AgencyId, T2.StateId, T2.RegionId, T2.FiscalYear, T2.FiscalQuarter, T2.FiscalMonth, T2.CYMonth, 
T2.ProgramGroupType, T2.ProgramGroup, T2.LookupId, Sum(T2.CellValue) as CellValue, 
CASE WHEN SUM(CONVERT(int,IsSystemEstimate)) > 0 THEN 1 ELSE 0 END IsSystemEstimate,
CASE WHEN SUM(CONVERT(int,IsUserEstimate)) > 0 THEN 1 ELSE 0 END IsUserEstimate,
CASE WHEN SUM(CONVERT(int,IsBlend)) > 0 THEN 1 ELSE 0 END IsBlend,
T2.AggregateMethod, T2.IsS10, T2.IsA9
  from (
SELECT T1.ElementId, 0 as LocationId, NULL AgencyId, NULL StateId, NULL RegionId, T1.FiscalYear, T1.FiscalQuarter, T1.FiscalMonth, T1.CYMonth, 
T1.ProgramGroupType, T1.ProgramGroup, T1.LookupId, Sum(T1.CellValue) as CellValue, T1.IsSystemEstimate, T1.IsUserEstimate, T1.IsBlend,
T1.AggregateMethod, T1.IsS10, T1.IsA9
 FROM
(
");
                sqlStatement = sqlStatement.Replace(@"DECLARE @MeasureTime table",
                                              @" ) T1
Group BY T1.ElementId, T1.LocationId, T1.AgencyId, T1.StateId, T1.RegionId, T1.FiscalYear, T1.FiscalQuarter, T1.FiscalMonth, T1.CYMonth, 
T1.ProgramGroupType, T1.ProgramGroup, T1.LookupId, T1.IsSystemEstimate, T1.IsUserEstimate, T1.IsBlend,
T1.AggregateMethod, T1.IsS10, T1.IsA9) T2
Group BY T2.ElementId, T2.LocationId, T2.AgencyId, T2.StateId, T2.RegionId, T2.FiscalYear, T2.FiscalQuarter, T2.FiscalMonth, T2.CYMonth, 
T2.ProgramGroupType, T2.ProgramGroup, T2.LookupId, 
T2.AggregateMethod, T2.IsS10, T2.IsA9 
DECLARE @MeasureTime table");

            }          
            
            DataSet dsFirstYear = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlStatement);

            object[,] upperRangeArray = new object[KDReportCommon.DATA_BLOCK_ROWS, elementNumber];
            object[,] lowerRangeArray = new object[KDReportCommon.DATA_BLOCK_ROWS, elementNumber];

            foreach (DataTable table in ds.Tables)
            {
                for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
                {
                    string elementId = table.Rows[rowIndex][table.Columns["ElementId"]].ToString();
                    string cellValue = table.Rows[rowIndex][table.Columns["CellValue"]].ToString();

                    string timeId = table.Rows[rowIndex][table.Columns["TimeId"]].ToString();
                    string fiscalYear = table.Rows[rowIndex][table.Columns["FiscalYear"]].ToString();
                    if (!formRowMap.ContainsKey(timeId) || !formColumnMap.ContainsKey(elementId)) continue;
                    int row = Convert.ToInt32(formRowMap[timeId].ToString());
                    int col = Convert.ToInt32(formColumnMap[elementId].ToString());

                    if (reportTime > Convert.ToInt32(fiscalYear))
                    {
                        upperRangeArray[row, col] = Convert.ToDouble(cellValue);
                    }
                    else
                    {
                        lowerRangeArray[row, col] = Convert.ToDouble(cellValue);
                    }
                }
            }
            // compute up to date total lines
            for (int i = 0; i < elementNumber; i++)
            {
                // copy line 1 total to line 2 total
                //upperRangeArray[KDReportCommon.DATA_BLOCK_ROWS-1,i] = upperRangeArray[KDReportCommon.DATA_BLOCK_ROWS-2,i];
                lowerRangeArray[KDReportCommon.DATA_BLOCK_ROWS - 1, i] = lowerRangeArray[KDReportCommon.DATA_BLOCK_ROWS - 2, i];
            }
            foreach (DataTable table in dsFirstYear.Tables)
            {
                for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
                {
                    string elementId = table.Rows[rowIndex][table.Columns["ElementId"]].ToString();
                    string cellValue = table.Rows[rowIndex][table.Columns["CellValue"]].ToString();
                    string timeId = table.Rows[rowIndex][table.Columns["TimeId"]].ToString();
                    string fiscalYear = table.Rows[rowIndex][table.Columns["FiscalYear"]].ToString();
                    if (!formRowMap.ContainsKey(timeId) || !formColumnMap.ContainsKey(elementId)) continue;
                    int row = Convert.ToInt32(formRowMap[timeId].ToString()) + 1;
                    int col = Convert.ToInt32(formColumnMap[elementId].ToString());

                    if (reportTime > Convert.ToInt32(fiscalYear))
                    {
                        upperRangeArray[row, col] = Convert.ToDouble(cellValue);
                    }
                    else
                    {
                        lowerRangeArray[row, col] = Convert.ToDouble(cellValue);
                    }
                }
            }

            // put "--" for null cells
            for (int i = 0; i < KDReportCommon.DATA_BLOCK_ROWS; i++)
            {
                for (int j = 0; j < elementNumber; j++)
                {
                    if (upperRangeArray[i, j] == null) upperRangeArray[i, j] = "--";
                    if (lowerRangeArray[i, j] == null) lowerRangeArray[i, j] = "--";
                }
            }

            // fill the data 
            Area range = xlw.Worksheets[tabIndex].CreateArea(upperDataFirstCellRow, upperDataFirstCellColumn, KDReportCommon.DATA_BLOCK_ROWS, elementNumber);
            range.ImportData(upperRangeArray);
            range = xlw.Worksheets[tabIndex].CreateArea(lowerDataFirstCellRow, lowerDataFirstCellColumn, KDReportCommon.DATA_BLOCK_ROWS, elementNumber);
            range.ImportData(lowerRangeArray);

            // put the location name

            xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Replace("$LOCATION$", reportLocationName);

            // put the database name
            xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Replace("$DATABASENAME$", lookup.GetDatabaseDisplayText(DataBaseName));

            // put generate time
            xlw.Worksheets[tabIndex].Cells[generateTimeCellRow, generateTimeCellColumn].Value = xlw.Worksheets[tabIndex].Cells[generateTimeCellRow, generateTimeCellColumn].Value.ToString().Replace("$CURRENTTIME$", DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));

            // put report time
            xlw.Worksheets[tabIndex].Cells[timeYearCellRow, timeYearCellColumn].Value = xlw.Worksheets[tabIndex].Cells[timeYearCellRow, timeYearCellColumn].Value.ToString().Replace("$FISCALYEAR$", (reportTime - 1).ToString());

            // put display time number
            xlw.Worksheets[tabIndex].Cells[displayTimeNumberCellRow, displayTimeNumberCellColumn].Value = xlw.Worksheets[tabIndex].Cells[displayTimeNumberCellRow, displayTimeNumberCellColumn].Value.ToString().Replace("$MONTH$", (displayTimeNumber).ToString());
            //CR 2547
            if (this.ReportName == "NDBKD2aPBP")
                xlw.Worksheets[tabIndex].Cells[0, 0].Value = "SNAP-KD2a-Public Data (Note: FY20 +, Excludes P-EBT/Other)";
            if (this.ReportName == "NDBKD2aPRP")
                xlw.Worksheets[tabIndex].Cells[0, 0].Value = "SNAP-KD2a-Preload Data (Note: FY20 +, Excludes P-EBT/Other)";
        }

        protected void KDinit()
        {
            reportName = ReportName;

            reportLocationId = LocationIn.Replace(",", "");
            loc2 = LocationIn.Replace(",", "");//added for KD21
            reportTime = Int32.Parse(TimeIn.Replace(",", ""));
            kdReportCommon = KDReportCommon.Instance();

            //Revised in PIDB
            //Commented by SZheng 
            //if (reportTime <= 1989) kdReportCommon.KDReportBackYears = 0;
            //else 
            kdReportCommon.KDReportBackYears = 1;

            //initial timeList,fill in two years CYMonth
            for (int year = kdReportCommon.KDReportBackYears; year >= 0; year--)
            {
                int rowIndex = 0;
                string CYMonth;
                for (int month = 10; month <= 12; month++)
                {
                    CYMonth = Convert.ToString((reportTime - year - 1) * 100 + month);
                    timeList += CYMonth + ",";
                    formRowMap.Add(CYMonth, rowIndex++);
                    timeNumber++;
                }
                for (int month = 1; month <= 9; month++)
                {
                    CYMonth = Convert.ToString((reportTime - year) * 100 + month);
                    timeList += CYMonth + ",";
                    formRowMap.Add(CYMonth, rowIndex++);
                    timeNumber++;
                }
                CYMonth = Convert.ToString(reportTime - year);
                //timeList += CYMonth + ",";
                formRowMap.Add(CYMonth, rowIndex++);
                //timeNumber ++;
                timeList += CYMonth;
                //formRowMap.Add(CYMonth,rowIndex++);
                if (year > 0) timeList += ",";
                timeNumber++;
            }

            //compute display time number
            int firstCYMonth = (reportTime - 1) * 100 + 10;
            int lastCYMonth = reportTime * 100 + 9;
            int currentCYMonth = DateTimeConversion.UTCConversion.ConvertUTCToEST().Year * 100 + DateTimeConversion.UTCConversion.ConvertUTCToEST().Month;
            if (currentCYMonth >= firstCYMonth && currentCYMonth <= lastCYMonth)
            {
                if (DateTimeConversion.UTCConversion.ConvertUTCToEST().Month <= 9) displayTimeNumber = DateTimeConversion.UTCConversion.ConvertUTCToEST().Month + 3;
                else displayTimeNumber = DateTimeConversion.UTCConversion.ConvertUTCToEST().Month - 9;
            }
            else
            {
                displayTimeNumber = 12;
            }

            // tempory only for test year end estimated data
            //displayTimeNumber = 12;

            //this.reportLocationName = getLocationName(this.reportLocationId);
        }
        
        
        protected override void GetTimeList()
        {
            
        }

        protected override void GetLocationList()
        {
            
            
        }

    }
}