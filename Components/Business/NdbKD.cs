using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business
{
    /// <summary>
    /// Summary description for NdbKD.
    /// </summary>
    // Singleton class
    public class KDReportCommon
    {
        private static KDReportCommon _instance = null;
        public static KDReportCommon Instance()
        {
            if (_instance == null)
            {
                _instance = new KDReportCommon();
            }
            return _instance;
        }
        public const int PARAM_AREA_ROW_START = 100;
        public const int PARAM_AREA_ROW_END = 200;
        public const int PARAM_AREA_COL_START = 1;
        public const int PARAM_AREA_COL_END = 100;

        public const int PARAM_ELEMENT_NUMBER_CELL_ROW = 100;
        public const int PARAM_ELEMENT_NUMBER_CELL_COL = 2;
        public const int PARAM_ELEMENT_LIST_CELL_ROW = 101;
        public const int PARAM_ELEMENT_LIST_CELL_COL = 2;
        public const int PARAM_TITLE_CELL_ROW_ROW = 102;
        public const int PARAM_TITLE_CELL_ROW_COL = 2;
        public const int PARAM_TITLE_CELL_COL_ROW = 102;
        public const int PARAM_TITLE_CELL_COL_COL = 3;
        public const int PARAM_GENERATE_TIME_CELL_ROW_ROW = 103;
        public const int PARAM_GENERATE_TIME_CELL_ROW_COL = 2;
        public const int PARAM_GENERATE_TIME_CELL_COL_ROW = 103;
        public const int PARAM_GENERATE_TIME_CELL_COL_COL = 3;
        public const int PARAM_TIME_YEAR_CELL_ROW_ROW = 104;
        public const int PARAM_TIME_YEAR_CELL_ROW_COL = 2;
        public const int PARAM_TIME_YEAR_CELL_COL_ROW = 104;
        public const int PARAM_TIME_YEAR_CELL_COL_COL = 3;
        public const int PARAM_UPPER_DATA_FIRST_CELL_ROW_ROW = 105;
        public const int PARAM_UPPER_DATA_FIRST_CELL_ROW_COL = 2;
        public const int PARAM_UPPER_DATA_FIRST_CELL_COL_ROW = 105;
        public const int PARAM_UPPER_DATA_FIRST_CELL_COL_COL = 3;
        public const int PARAM_LOWER_DATA_FIRST_CELL_ROW_ROW = 106;
        public const int PARAM_LOWER_DATA_FIRST_CELL_ROW_COL = 2;
        public const int PARAM_LOWER_DATA_FIRST_CELL_COL_ROW = 106;
        public const int PARAM_LOWER_DATA_FIRST_CELL_COL_COL = 3;
        public const int PARAM_DISPLAY_TIME_NUMBER_CELL_ROW_ROW = 107;
        public const int PARAM_DISPLAY_TIME_NUMBER_CELL_ROW_COL = 2;
        public const int PARAM_DISPLAY_TIME_NUMBER_CELL_COL_ROW = 107;
        public const int PARAM_DISPLAY_TIME_NUMBER_CELL_COL_COL = 3;

        public const int US_LOCATION_ID = 0;
        public const int UPPER_REGION_LOCATION_ID = 0;
        public const int UPPER_STATE_LOCATION_ID = 100;
        public const int DATA_BLOCK_ROWS = 14;

        public int KDReportBackYears = 1;
        // data sql statement template
        public const string sqlTemplate = @"
				SELECT * FROM @MeasureTime
				ORDER BY FiscalYear,IsNull(FiscalQuarter,100),ElementId
			";
        // location sql statement template
        public const string locationRegionSqlTemplate = @"
				SELECT Name as LocationName, Shortname as LocationShortname 
                FROM TRegion WHERE RegionId = $LOCATION$				
			";
        public const string locationStateSqlTemplate = @"
				SELECT Name as LocationName FROM TState WHERE StateId = $LOCATION$				
			";
        public const string locationAgencySqlTemplate = @"
				SELECT Name as LocationName FROM TAgency WHERE AgencyId = '$LOCATION$'				
			";
        //Added newly for KD21 in order to get the sum of non ITO Agencies for State.
        public const string sqlTemplateKd21 = @"
                SELECT  ElementId,StateId, RegionId, TimeId, FiscalYear, FiscalQuarter, FiscalMonth, ProgramGroupType, 
ProgramGroup, LookupId, Sum(CellValue) as CellValue FROM @MeasureTime 
GROUP BY  ElementId, StateId, RegionId, TimeId, FiscalYear, FiscalQuarter, FiscalMonth, ProgramGroupType, ProgramGroup, LookupId
            ";
        //Added to rename the location for ITO
        public const string sqlITOname = @"Select Name from TAgency where AgencyId = $AgencyId$";
        //Added for Kd21 to get the sum of ITO and non-ITo Regional total.
        public const string sqlTemplateKd21RegnonITO = @"SELECT  ElementId, RegionId, TimeId, FiscalYear, FiscalQuarter, FiscalMonth, ProgramGroupType, 
ProgramGroup, LookupId, Sum(CellValue) as CellValue FROM @MeasureTime 
GROUP BY  ElementId, RegionId, TimeId, FiscalYear, FiscalQuarter, FiscalMonth, ProgramGroupType, ProgramGroup, LookupId
            ";
    }

    public class KDReport : NdbReport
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
        protected int tabIndex = 1;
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

        public void setTabIndex(int _tabIndex)
        {
            this.tabIndex = _tabIndex;
        }
        protected void init()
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

            this.reportLocationName = getLocationName(this.reportLocationId);
        }
        public KDReport(string _reportName, int _reportTime, string _reportLocation)
            : base(_reportName, "", _reportLocation, _reportTime.ToString(), "")
        {
        }
        public KDReport()
        {
        }
        override protected void GetTimeList()
        {
        }
        override protected void GetLocationList()
        {
        }

        public static string getLocationName(string locationId)
        {
            string locationName;
            // get location name
            if (Int64.Parse(locationId) == KDReportCommon.US_LOCATION_ID) locationName = "U.S. Summary";
            else
            {
                string locationSqlStatment;
                if (Int64.Parse(locationId) < KDReportCommon.UPPER_REGION_LOCATION_ID)
                {
                    locationSqlStatment = KDReportCommon.locationRegionSqlTemplate;
                }
                else if (Int64.Parse(locationId) < KDReportCommon.UPPER_STATE_LOCATION_ID)
                {
                    locationSqlStatment = KDReportCommon.locationStateSqlTemplate;
                }
                else
                {
                    locationSqlStatment = KDReportCommon.locationAgencySqlTemplate;
                }
                locationSqlStatment = locationSqlStatment.Replace("$LOCATION$", locationId);
                SqlDataReader reader = DataAccess.SqlAccess.ExecuteReader(Ndb8.Common.NdbConfiguration.ConnectionString, CommandType.Text, locationSqlStatment);
                reader.Read();
                locationName = reader["LocationName"].ToString();
            }
            return locationName;
        }


        public virtual void process(SAExcelApplication xlw)
        {
            //initialize all the base paremeters
            init();
            // read in the parameters
            this.elementNumber = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_ELEMENT_NUMBER_CELL_ROW, KDReportCommon.PARAM_ELEMENT_NUMBER_CELL_COL].Value.ToString());
            this.titleCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_TITLE_CELL_ROW_ROW, KDReportCommon.PARAM_TITLE_CELL_ROW_COL].Value.ToString());
            this.titleCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_TITLE_CELL_COL_ROW, KDReportCommon.PARAM_TITLE_CELL_COL_COL].Value.ToString());
            this.generateTimeCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_GENERATE_TIME_CELL_ROW_ROW, KDReportCommon.PARAM_GENERATE_TIME_CELL_ROW_COL].Value.ToString());
            this.generateTimeCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_GENERATE_TIME_CELL_COL_ROW, KDReportCommon.PARAM_GENERATE_TIME_CELL_COL_COL].Value.ToString());
            this.timeYearCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_TIME_YEAR_CELL_ROW_ROW, KDReportCommon.PARAM_TIME_YEAR_CELL_ROW_COL].Value.ToString());
            this.timeYearCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_TIME_YEAR_CELL_COL_ROW, KDReportCommon.PARAM_TIME_YEAR_CELL_COL_COL].Value.ToString());
            this.upperDataFirstCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_UPPER_DATA_FIRST_CELL_ROW_ROW, KDReportCommon.PARAM_UPPER_DATA_FIRST_CELL_ROW_COL].Value.ToString());
            this.upperDataFirstCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_UPPER_DATA_FIRST_CELL_COL_ROW, KDReportCommon.PARAM_UPPER_DATA_FIRST_CELL_COL_COL].Value.ToString());
            this.lowerDataFirstCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_LOWER_DATA_FIRST_CELL_ROW_ROW, KDReportCommon.PARAM_LOWER_DATA_FIRST_CELL_ROW_COL].Value.ToString());
            this.lowerDataFirstCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_LOWER_DATA_FIRST_CELL_COL_ROW, KDReportCommon.PARAM_LOWER_DATA_FIRST_CELL_COL_COL].Value.ToString());
            this.displayTimeNumberCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_DISPLAY_TIME_NUMBER_CELL_ROW_ROW, KDReportCommon.PARAM_DISPLAY_TIME_NUMBER_CELL_ROW_COL].Value.ToString());
            this.displayTimeNumberCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_DISPLAY_TIME_NUMBER_CELL_COL_ROW, KDReportCommon.PARAM_DISPLAY_TIME_NUMBER_CELL_COL_COL].Value.ToString());

            //build the element list and columnMap
            for (int i = 0; i < this.elementNumber; i++)
            {

                string elementId = xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_ELEMENT_LIST_CELL_ROW, KDReportCommon.PARAM_ELEMENT_LIST_CELL_COL + i].Value.ToString();
                this.elementList += elementId;
                if (i < this.elementNumber - 1) this.elementList += ",";
                formColumnMap.Add(elementId, i);
            }

            //retrieve the data
            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, this.timeList, this.reportLocationId);

            //CER 1471
            string ndbQuerySQL;
            if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
                (NdbUser.ShowAnalysisToCurrentMonth()) && (reportName.Equals("KD2") || (reportName.Equals("KDALL") && (tabIndex == 4))))
                ndbQuerySQL = lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql);
            else
                ndbQuerySQL = ndbQuery.Sql;
            sqlStatement = ndbQuerySQL + KDReportCommon.sqlTemplate;

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlStatement);

            int cutoffCYMonth = ndbQuery.NdbDatabase.CYMonthEnd;


            //if(cutoffCYMonth%100>=10) this.displayTimeNumber = (cutoffCYMonth%100) - 9;
            //else this.displayTimeNumber = (cutoffCYMonth%100) + 3;
            int beginCYMonth = (this.reportTime - 1) * 100 + 10;
            this.displayTimeNumber = (cutoffCYMonth / 100 - beginCYMonth / 100) * 12 + (cutoffCYMonth % 100) - (beginCYMonth % 100) + 1;
            if (this.displayTimeNumber > 12) this.displayTimeNumber = 12;

            int previousYear = this.reportTime - 1; //e.g. thisReportYear = 2003 then previousYear = 2002
            int cutoffCYMonthOfPreviousYear = cutoffCYMonth - 100; //e.g. cutOffCYMonth = 200305 then cutoffCYMonthOfPreviousYear = 200205
            NdbQuery ndbQueryFirstYear = new NdbQuery(DataBaseName, this.elementList, previousYear.ToString(), this.reportLocationId, cutoffCYMonthOfPreviousYear);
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
                        upperRangeArray[row, col] = cellValue;
                    }
                    else
                    {
                        lowerRangeArray[row, col] = cellValue;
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
                        upperRangeArray[row, col] = cellValue;
                    }
                    else
                    {
                        lowerRangeArray[row, col] = cellValue;
                    }
                }
            }

            //upperRangeArray for previous Year, lowerRangeArray for the selected Year
            //if (this.reportName.Equals("KD22") || (this.reportName.Equals("KDALL") && KDS == 30))
            if (this.reportName.Equals("KD22") || (this.reportName.Equals("KDALL") && xlw.wb.Worksheets[KDS].Name.Equals("CSFP")))
            {

                int[] tempCountArray = new int[elementNumber];
                double[] tempHighArray = new double[elementNumber];
                double[] tempDisplayArray = new double[elementNumber];
                //reset Total and Total $CutoffMonth$ Months 
                for (int k = 0; k < elementNumber; k++)
                {
                    if (k != 5 & k != 6 & k != 7 & k != 8)
                    {
                        tempCountArray[k] = 0;
                        tempHighArray[k] = 0;
                        tempDisplayArray[k] = 0;

                    }
                }




                //Get Total Value
                for (int j = 0; j < elementNumber; j++)
                {
                    if (j != 5 & j != 6 & j != 7 & j != 8)
                        for (int i = 0; i < KDReportCommon.DATA_BLOCK_ROWS - 2; i++)
                        {
                            if (upperRangeArray[i, j] != null)
                            {
                                tempHighArray[j] = Convert.ToDouble(upperRangeArray[i, j].ToString()) + tempHighArray[j];
                                tempCountArray[j] = tempCountArray[j] + 1;
                            }
                            if (i == this.displayTimeNumber - 1)
                            {
                                tempDisplayArray[j] = tempHighArray[j];
                            }
                        }
                }

                for (int m = 0; m < elementNumber; m++)
                {
                    // copy line 1 total to line 2 total
                    //upperRangeArray[KDReportCommon.DATA_BLOCK_ROWS-1,i] = upperRangeArray[KDReportCommon.DATA_BLOCK_ROWS-2,i];

                    if (m != 5 & m != 6 & m != 7 & m != 8)
                    {
                        upperRangeArray[KDReportCommon.DATA_BLOCK_ROWS - 1, m] = Convert.ToString(tempDisplayArray[m] / this.displayTimeNumber);

                        //CR 2261
                        if (tempDisplayArray[m] / this.displayTimeNumber == 0)
                        {
                            if (tempCountArray[m] == 0)
                                upperRangeArray[KDReportCommon.DATA_BLOCK_ROWS - 1, m] = "--";
                        }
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

            if (this.reportName.Equals("KD2aPEBT") || (this.reportName.Equals("KDALL") && xlw.wb.Worksheets[KDS].Name.Equals("SNAP-$a-PEBT-Other")))
            {
                for (int i = 12; i < 14; i++)
                {
                    for (int j = 0; j < 2; j++)
                    {
                        upperRangeArray[i, j] = "--";
                        lowerRangeArray[i, j] = "--";
                    }
                }
            }


            //mamara
            // put "--" for 0 cells
            for (int i = 0; i < KDReportCommon.DATA_BLOCK_ROWS; i++)
            {
                for (int j = 0; j < elementNumber; j++)
                {
                    //if ((this.reportName == "KDALL" && ((KDS == 2 && j == 8) || (KDS == 41 && j == 6) || KDS == 42)) || (this.reportName == "KD1" && j == 8) || (this.reportName == "KD29c" && j == 6) || (this.reportName == "KD30"))
                    if ((this.reportName == "KDALL" && ((xlw.wb.Worksheets[KDS].Name.Equals("FNS-$") && j == 8) || (xlw.wb.Worksheets[KDS].Name.Equals("USDA-$3") && j == 6) || xlw.wb.Worksheets[KDS].Name.Equals("ARRA-$"))) || (this.reportName == "KD1" && j == 8) || (this.reportName == "KD29c" && j == 6) || (this.reportName == "KD30"))
                    {
                        if ((string)upperRangeArray[i, j] == "0.0000")
                            upperRangeArray[i, j] = "--";

                        if ((string)lowerRangeArray[i, j] == "0.0000") lowerRangeArray[i, j] = "--";
                    }
                }
            }



            // fill the data 
            SARange range = xlw.Worksheets[tabIndex].Cells.get_Range(upperDataFirstCellRow, upperDataFirstCellColumn, KDReportCommon.DATA_BLOCK_ROWS, elementNumber);
            range.Value = upperRangeArray;
            range = xlw.Worksheets[tabIndex].Cells.get_Range(lowerDataFirstCellRow, lowerDataFirstCellColumn, KDReportCommon.DATA_BLOCK_ROWS, elementNumber);
            range.Value = lowerRangeArray;

            /*****************************************************************************************************************************************
             * CR1897: Beginning with FY 2012, set "--" value for "monthly NSA costs" in "Program Cost" section and "Admin" in "Per Person Costs" section*  
             * KD21 report will set "--" value for "Nutrition Services and Administration" in "Program Cost" section and "Admin" in "Per Person
             * Costs" section Starting from FY2012 for each month. However, it will still displays real value in the database for "monthly NSA costs" in "Program Cost" 
             * section and "Admin" in "Per Person Cost " section in the "total" Column. 
             * 
             * When we choose "KDALL" report, the report name will be "KDALL". KDS=29 means the "WIC" tab in "KDALL.xls" excel file
             *****************************************************************************************************************************************/
            //if (this.reportName == "KDALL" && (KDS == 29))
            if (this.reportName == "KDALL" && (xlw.wb.Worksheets[KDS].Name.Equals("WIC")))
            {

                //If report Time year is equal to 2012, we will set "--" value for "Nutrition Services and Administration" in "Program Cost" section and 
                // "Admin" in "Cost Per Person" section for report time year.
                if (reportTime == 2012)
                {
                    //the report time year
                    //for row lowerDatafirstCellRow to row (lowerDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2), it will save the data report time year.
                    for (int i = lowerDataFirstCellRow; i < lowerDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2; i++)
                    {
                        for (int j = 1; j <= 11; j++)
                        {
                            //j=7: "Nutrition Services and Administration" in "Program Cost" section in "WIC" tab of "KDALL.xls" excel file. 
                            //j=11: "Admin" in "Cost Per Person" section in "WIC" tab of "KDALL.xls" excel file. 
                            //We will set "--" for these two columns.

                            if ((j == 7) || (j == 11))
                            {
                                xlw.Worksheets[tabIndex].Cells[i, j].Value = "--";
                            }
                        }
                    }
                }

                //If report Time Year is greater than 2012, we will set "--"  for "Nutrition Services and Administration" in "Program Cost" section and 
                // "Admin" in "Cost Per Person" section for report time year and the year before report time year. 
                else if (reportTime > 2012)
                {
                    //the year before report time year
                    //For row upperDataFirstCellRow to row upperDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2, it will save the data for the year before report time year.

                    for (int i = upperDataFirstCellRow; i < upperDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2; i++)
                    {
                        for (int j = 1; j <= 11; j++)
                        {
                            //j=7: "Nutrition Services and Administration" in "Program Cost" section in "WIC" tab of "KDAll.xls" excel file. 
                            //j=11: "Admin" in "Cost Per Person" section in "WIC" tab of "KDALL.xls" excel file. 
                            //We will set "--" for these two columns. 

                            if ((j == 7) || (j == 11))
                            {
                                xlw.Worksheets[tabIndex].Cells[i, j].Value = "--";
                            }
                        }
                    }
                    //the report time year
                    //For the row lowerDataFirstCellRow to row lowerDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2, it will save the data for the report time year.
                    for (int i = lowerDataFirstCellRow; i < lowerDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2; i++)
                    {
                        for (int j = 1; j <= 11; j++)
                        {
                            //j=7: "Nutrition Services and Administration" in "Program Cost" section  in "WIC" tab of "KDALL.xls" excel file. 
                            //j=11: "Admin" in "Cost Per Person" section in "WIC" tab of "KDALL.xls" excel file. 
                            //We will set "--" for thest two columns. 
                            if ((j == 7) || (j == 11))
                            {
                                xlw.Worksheets[tabIndex].Cells[i, j].Value = "--";
                            }
                        }
                    }
                }
            }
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

            //clean up the parameters fields
            for (int i = KDReportCommon.PARAM_AREA_ROW_START; i <= KDReportCommon.PARAM_AREA_ROW_END; i++)
            {
                for (int j = KDReportCommon.PARAM_AREA_COL_START; j <= KDReportCommon.PARAM_AREA_COL_END; j++)
                {
                    SACell cell = xlw.Worksheets[tabIndex].Cells[i, j];
                    cell.ClearContents();
                }
            }
        }
        public override SAExcelApplication GenerateWorkBook()
        {
            //SAExcelApplicationDotNet xlw = new SAExcelApplicationDotNet();
            SAExcelApplication xlApp = new SAExcelApplication();

            int year = Int32.Parse(TimeIn.Replace(",", ""));

            /*
             * For CR1922 Make dynamic template for keydata reports
             * retrieve the report template file name based on reportid and time period.
             */

            //CR 2198 updated the follow line with new lines for KDALL Admin report template
            //string strTemplateFile = lookup.GetReportTemplate(this.ReportName, year);
            string strTemplateFile;

            if (ReportName == "KDALLADMIN")
                strTemplateFile = lookup.GetReportTemplate("KDALL", year);
            else
                strTemplateFile = lookup.GetReportTemplate(this.ReportName, year);

            //reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".")+"/template/"+this.ReportName+".xls";
            reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + strTemplateFile;
            xlApp.Open(reportTemplatePath, false);
            //xlApp.Worksheets[tabIndex].Name = this.ReportName;
            process(xlApp);
            return xlApp;
        }

    }// end of class KDReport

    public class KD3Report : KDReport
    {
        int dataColumnNumber = 3;
        int dataRowNumber = 10;

        private new void init()
        {

            base.init();
            // build time list
            timeList = "";
            timeNumber = 0;
            for (int year = kdReportCommon.KDReportBackYears; year >= 0; year--)
            {
                timeList += Convert.ToString(reportTime - year);
                if (year > 0) timeList += ",";
                timeNumber++;
            }
            //build element list
            // to do: change to dynamic
            if (reportTime > 2020)
            {
                elementList = "1715, 1717, 1713, 1714, 1716, 1223, 1230, 240706, 240708, 240704, 1739, 1740, 1743, 1737, 1738, 1226, 1233, 240721, 240722, 240718, 59035, 59036, 1104, 1705, 1258, 1265";
                elementNumber = 26;
                this.formRowMap.Clear();
                formRowMap.Add("1715", 0);
                formRowMap.Add("1717", 0);
                formRowMap.Add("1713", 0);
                formRowMap.Add("1714", 1);
                formRowMap.Add("1716", 1);
                formRowMap.Add("1223", 2);
                formRowMap.Add("1230", 2);

                formRowMap.Add("240706", 3);
                formRowMap.Add("240708", 3);
                formRowMap.Add("240704", 3);

                formRowMap.Add("1739", 4);
                formRowMap.Add("1740", 4);
                formRowMap.Add("1743", 4);
                formRowMap.Add("1737", 5);
                formRowMap.Add("1738", 5);
                formRowMap.Add("1226", 6);
                formRowMap.Add("1233", 6);

                formRowMap.Add("240721", 7);
                formRowMap.Add("240722", 7);
                formRowMap.Add("240718", 7);

                formRowMap.Add("59035", 8);
                formRowMap.Add("59036", 8);
                formRowMap.Add("1104", 8);
                formRowMap.Add("1705", 9);
                formRowMap.Add("1258", 10);
                formRowMap.Add("1265", 11);
                this.formColumnMap.Clear();
                formColumnMap.Add("1715", 0);
                formColumnMap.Add("1717", 1);
                formColumnMap.Add("1713", 2);
                formColumnMap.Add("1714", 0);
                formColumnMap.Add("1716", 1);
                formColumnMap.Add("1223", 0);
                formColumnMap.Add("1230", 1);

                formColumnMap.Add("240706", 0);
                formColumnMap.Add("240708", 1);
                formColumnMap.Add("240704", 2);

                formColumnMap.Add("1739", 0);
                formColumnMap.Add("1740", 1);
                formColumnMap.Add("1743", 2);
                formColumnMap.Add("1737", 0);
                formColumnMap.Add("1738", 1);
                formColumnMap.Add("1226", 0);
                formColumnMap.Add("1233", 1);

                formColumnMap.Add("240721", 0);
                formColumnMap.Add("240722", 1);
                formColumnMap.Add("240718", 2);

                formColumnMap.Add("59035", 0);
                formColumnMap.Add("59036", 1);
                formColumnMap.Add("1104", 2);
                formColumnMap.Add("1705", 0);
                formColumnMap.Add("1258", 0);
                formColumnMap.Add("1265", 0);

                this.dataRowNumber = 12;
            }
            else
            {
                elementList = "1715, 1717, 1713, 1714, 1716, 1223, 1230, 1739, 1740, 1743, 1737, 1738, 1226, 1233, 59035, 59036, 1104, 1705, 1258, 1265";
                elementNumber = 20;
                this.formRowMap.Clear();
                formRowMap.Add("1715", 0);
                formRowMap.Add("1717", 0);
                formRowMap.Add("1713", 0);
                formRowMap.Add("1714", 1);
                formRowMap.Add("1716", 1);
                formRowMap.Add("1223", 2);
                formRowMap.Add("1230", 2);
                formRowMap.Add("1739", 3);
                formRowMap.Add("1740", 3);
                formRowMap.Add("1743", 3);
                formRowMap.Add("1737", 4);
                formRowMap.Add("1738", 4);
                formRowMap.Add("1226", 5);
                formRowMap.Add("1233", 5);
                formRowMap.Add("59035", 6);
                formRowMap.Add("59036", 6);
                formRowMap.Add("1104", 6);
                formRowMap.Add("1705", 7);
                formRowMap.Add("1258", 8);
                formRowMap.Add("1265", 9);
                this.formColumnMap.Clear();
                formColumnMap.Add("1715", 0);
                formColumnMap.Add("1717", 1);
                formColumnMap.Add("1713", 2);
                formColumnMap.Add("1714", 0);
                formColumnMap.Add("1716", 1);
                formColumnMap.Add("1223", 0);
                formColumnMap.Add("1230", 1);
                formColumnMap.Add("1739", 0);
                formColumnMap.Add("1740", 1);
                formColumnMap.Add("1743", 2);
                formColumnMap.Add("1737", 0);
                formColumnMap.Add("1738", 1);
                formColumnMap.Add("1226", 0);
                formColumnMap.Add("1233", 1);
                formColumnMap.Add("59035", 0);
                formColumnMap.Add("59036", 1);
                formColumnMap.Add("1104", 2);
                formColumnMap.Add("1705", 0);
                formColumnMap.Add("1258", 0);
                formColumnMap.Add("1265", 0);
            }
        }
        public KD3Report(string _reportName, int _reportTime, string _reportLocation)
            : base(_reportName, _reportTime, _reportLocation)
        {
        }
        public KD3Report()
        {
        }
        public override void process(SAExcelApplication xlw)
        {
            //initialize base parameters
            init();

            // read in the parameters
            this.titleCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_TITLE_CELL_ROW_ROW, KDReportCommon.PARAM_TITLE_CELL_ROW_COL].Value.ToString());
            this.titleCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_TITLE_CELL_COL_ROW, KDReportCommon.PARAM_TITLE_CELL_COL_COL].Value.ToString());
            this.generateTimeCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_GENERATE_TIME_CELL_ROW_ROW, KDReportCommon.PARAM_GENERATE_TIME_CELL_ROW_COL].Value.ToString());
            this.generateTimeCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_GENERATE_TIME_CELL_COL_ROW, KDReportCommon.PARAM_GENERATE_TIME_CELL_COL_COL].Value.ToString());
            this.timeYearCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_TIME_YEAR_CELL_ROW_ROW, KDReportCommon.PARAM_TIME_YEAR_CELL_ROW_COL].Value.ToString());
            this.timeYearCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_TIME_YEAR_CELL_COL_ROW, KDReportCommon.PARAM_TIME_YEAR_CELL_COL_COL].Value.ToString());
            this.upperDataFirstCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_UPPER_DATA_FIRST_CELL_ROW_ROW, KDReportCommon.PARAM_UPPER_DATA_FIRST_CELL_ROW_COL].Value.ToString());
            this.upperDataFirstCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_UPPER_DATA_FIRST_CELL_COL_ROW, KDReportCommon.PARAM_UPPER_DATA_FIRST_CELL_COL_COL].Value.ToString());
            this.lowerDataFirstCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_LOWER_DATA_FIRST_CELL_ROW_ROW, KDReportCommon.PARAM_LOWER_DATA_FIRST_CELL_ROW_COL].Value.ToString());
            this.lowerDataFirstCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_LOWER_DATA_FIRST_CELL_COL_ROW, KDReportCommon.PARAM_LOWER_DATA_FIRST_CELL_COL_COL].Value.ToString());

            // put the location name
            xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Replace("$LOCATION$", reportLocationName);
            xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Replace("$DATABASENAME$", lookup.GetDatabaseDisplayText(DataBaseName));


            // put generate time
            xlw.Worksheets[tabIndex].Cells[generateTimeCellRow, generateTimeCellColumn].Value = xlw.Worksheets[tabIndex].Cells[generateTimeCellRow, generateTimeCellColumn].Value.ToString().Replace("$CURRENTTIME$", DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));

            // put report time
            xlw.Worksheets[tabIndex].Cells[timeYearCellRow, timeYearCellColumn].Value = xlw.Worksheets[tabIndex].Cells[timeYearCellRow, timeYearCellColumn].Value.ToString().Replace("$FISCALYEAR$", (reportTime - 1).ToString());

            //retrieve the data
            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, this.timeList, this.reportLocationId);
            sqlStatement = ndbQuery.Sql + @"
				SELECT * FROM @MeasureTime
				ORDER BY FiscalYear,IsNull(FiscalQuarter,100),ElementId
			";

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlStatement);

            object[,] upperRangeArray = new object[this.dataRowNumber, this.dataColumnNumber];
            object[,] lowerRangeArray = new object[this.dataRowNumber, this.dataColumnNumber];
            foreach (DataTable table in ds.Tables)
            {
                for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
                {
                    string elementId = table.Rows[rowIndex][table.Columns["ElementId"]].ToString();
                    string cellValue = table.Rows[rowIndex][table.Columns["CellValue"]].ToString();
                    string fiscalYear = table.Rows[rowIndex][table.Columns["FiscalYear"]].ToString();
                    if (!formRowMap.ContainsKey(elementId) || !formColumnMap.ContainsKey(elementId)) continue;
                    int row = Convert.ToInt32(formRowMap[elementId].ToString());
                    int col = Convert.ToInt32(formColumnMap[elementId].ToString());

                    if (reportTime > Convert.ToInt32(fiscalYear))
                    {
                        upperRangeArray[row, col] = cellValue;
                    }
                    else
                    {
                        lowerRangeArray[row, col] = cellValue;
                    }
                }
            }

            // put "--" for null cells
            for (int i = 0; i < this.dataRowNumber; i++)
            {
                for (int j = 0; j < this.dataColumnNumber; j++)
                {
                    if (upperRangeArray[i, j] == null) upperRangeArray[i, j] = "--";
                    if (lowerRangeArray[i, j] == null) lowerRangeArray[i, j] = "--";
                }
            }

            //	mamara
            // put "--" for 0 cells

            for (int i = 0; i < KDReportCommon.DATA_BLOCK_ROWS; i++)
            {
                for (int j = 0; j < elementNumber; j++)
                {
                    //if ((this.reportName == "KDALL" && ((KDS == 2 && j == 8) || (KDS == 41 && j == 6) || KDS == 42)) || (this.reportName == "KD1" && j == 8) || (this.reportName == "KD29c" && j == 6) || (this.reportName == "KD30"))
                    if ((this.reportName == "KDALL" && ((xlw.wb.Worksheets[KDS].Name.Equals("FNS-$") && j == 8) || (xlw.wb.Worksheets[KDS].Name.Equals("USDA-$3") && j == 6) || xlw.wb.Worksheets[KDS].Name.Equals("ARRA-$"))) || (this.reportName == "KD1" && j == 8) || (this.reportName == "KD29c" && j == 6) || (this.reportName == "KD30"))
                    {
                        if ((string)upperRangeArray[i, j] == "0") upperRangeArray[i, j] = "--";
                        if ((string)lowerRangeArray[i, j] == "0") lowerRangeArray[i, j] = "--";
                    }
                }
            }

            // fill the data 
            SARange range = xlw.Worksheets[tabIndex].Cells.get_Range(upperDataFirstCellRow, upperDataFirstCellColumn, this.dataRowNumber, this.dataColumnNumber);
            range.Value = upperRangeArray;
            range = xlw.Worksheets[tabIndex].Cells.get_Range(lowerDataFirstCellRow, lowerDataFirstCellColumn, this.dataRowNumber, this.dataColumnNumber);
            range.Value = lowerRangeArray;

            //clean up the parameters fields
            for (int i = KDReportCommon.PARAM_AREA_ROW_START; i <= KDReportCommon.PARAM_AREA_ROW_END; i++)
            {
                for (int j = KDReportCommon.PARAM_AREA_COL_START; j <= KDReportCommon.PARAM_AREA_COL_END; j++)
                {
                    SACell cell = xlw.Worksheets[tabIndex].Cells[i, j];
                    cell.ClearContents();
                }
            }
        }

    }

    public class KD21Report : KDReport
    {
        /*
         * This class is intended for the generation of an individual KD21 report 
         * and not for the KD21 report included in KDAll.
         * 
         * In this class, if the location report criteria selected by the user 
         * is a region, then the resulting Excel file will including:  
         * (1) a worksheet with region totals, and
         * (2) one worksheet with state totals for each state in the selected region.
         * This (2) has been modified now to show the statetotal of all the nonITOs and the ITO(Agencyid like --990--) separately for each state.
         */

        public override void process(SAExcelApplication xlw)
        {
            //initialize all the base paremeters
            base.init();

            // read in the parameters
            this.elementNumber = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_ELEMENT_NUMBER_CELL_ROW, KDReportCommon.PARAM_ELEMENT_NUMBER_CELL_COL].Value.ToString());
            this.titleCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_TITLE_CELL_ROW_ROW, KDReportCommon.PARAM_TITLE_CELL_ROW_COL].Value.ToString());
            this.titleCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_TITLE_CELL_COL_ROW, KDReportCommon.PARAM_TITLE_CELL_COL_COL].Value.ToString());
            this.generateTimeCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_GENERATE_TIME_CELL_ROW_ROW, KDReportCommon.PARAM_GENERATE_TIME_CELL_ROW_COL].Value.ToString());
            this.generateTimeCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_GENERATE_TIME_CELL_COL_ROW, KDReportCommon.PARAM_GENERATE_TIME_CELL_COL_COL].Value.ToString());
            this.timeYearCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_TIME_YEAR_CELL_ROW_ROW, KDReportCommon.PARAM_TIME_YEAR_CELL_ROW_COL].Value.ToString());
            this.timeYearCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_TIME_YEAR_CELL_COL_ROW, KDReportCommon.PARAM_TIME_YEAR_CELL_COL_COL].Value.ToString());
            this.upperDataFirstCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_UPPER_DATA_FIRST_CELL_ROW_ROW, KDReportCommon.PARAM_UPPER_DATA_FIRST_CELL_ROW_COL].Value.ToString());
            this.upperDataFirstCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_UPPER_DATA_FIRST_CELL_COL_ROW, KDReportCommon.PARAM_UPPER_DATA_FIRST_CELL_COL_COL].Value.ToString());
            this.lowerDataFirstCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_LOWER_DATA_FIRST_CELL_ROW_ROW, KDReportCommon.PARAM_LOWER_DATA_FIRST_CELL_ROW_COL].Value.ToString());
            this.lowerDataFirstCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_LOWER_DATA_FIRST_CELL_COL_ROW, KDReportCommon.PARAM_LOWER_DATA_FIRST_CELL_COL_COL].Value.ToString());
            this.displayTimeNumberCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_DISPLAY_TIME_NUMBER_CELL_ROW_ROW, KDReportCommon.PARAM_DISPLAY_TIME_NUMBER_CELL_ROW_COL].Value.ToString());
            this.displayTimeNumberCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_DISPLAY_TIME_NUMBER_CELL_COL_ROW, KDReportCommon.PARAM_DISPLAY_TIME_NUMBER_CELL_COL_COL].Value.ToString());

            //build the element list and columnMap
            for (int i = 0; i < this.elementNumber; i++)
            {
                string elementId = xlw.Worksheets[tabIndex].Cells[KDReportCommon.PARAM_ELEMENT_LIST_CELL_ROW, KDReportCommon.PARAM_ELEMENT_LIST_CELL_COL + i].Value.ToString();
                this.elementList += elementId;
                if (i < this.elementNumber - 1) this.elementList += ",";
                formColumnMap.Add(elementId, i);
            }
            //here when state is selected we need to use the else part inorder to show the nonITO sum for State.
            if (Convert.ToInt64(reportLocationId) <= 0 || reportLocationId.Length > 2)//For US, Region or Agency
                PopulateWorksheet(xlw);
            else
            {
                string loc1 = reportLocationId;
                string locationSqlStatment = KDReportCommon.locationStateSqlTemplate;
                locationSqlStatment = locationSqlStatment.Replace("$LOCATION$", loc1);
                SqlDataReader reader = DataAccess.SqlAccess.ExecuteReader(Ndb8.Common.NdbConfiguration.ConnectionString, CommandType.Text, locationSqlStatment);
                reader.Read();
                reportLocationAbbreviation = reader["LocationName"].ToString();
                reportLocationAbbreviation = (reportLocationAbbreviation == "DOD Army/Air Force") ? "DOD Army" : reportLocationAbbreviation;
                xlw.Worksheets[1].Name = reportLocationAbbreviation;
                string sheetname = xlw.Worksheets[1].Name;
                //DataSet dsnonITO = lookup.GetAgencynonITOList(loc1,Convert.ToString(reportTime));
                //int one = dsnonITO.Tables[0].Rows.Count;
                //if (one>0)
                //{
                //    reportLocationId = "";
                //    for (int k=0;k<dsnonITO.Tables[0].Rows.Count;k++)
                //    {
                //        reportLocationId += dsnonITO.Tables[0].Rows[k][0].ToString();
                //        if(k<dsnonITO.Tables[0].Rows.Count-1) reportLocationId += ",";
                //    }

                //    xlw.Worksheets[tabIndex].ShowGridlines = 0;
                //    PopulateWorksheetNonITO(xlw);
                //}
                //else PopulateWorksheet(xlw);
                PopulateWorksheetNonITO(xlw);
            }


            /*
             * If selected location is a region, generate worksheets for 
             * individual states in the region.
             */
            if (Convert.ToInt64(loc2) < 0)
            {
                /*
                 * Retrieve the region short name and set the region worksheet name to
                 * the region short name.
                 */
                string locationSqlStatment = KDReportCommon.locationRegionSqlTemplate;
                locationSqlStatment = locationSqlStatment.Replace("$LOCATION$", loc2);
                SqlDataReader reader = DataAccess.SqlAccess.ExecuteReader(Ndb8.Common.NdbConfiguration.ConnectionString, CommandType.Text, locationSqlStatment);
                reader.Read();
                reportLocationAbbreviation = reader["LocationShortname"].ToString();
                xlw.Worksheets[1].Name = reportLocationAbbreviation + " Total";

                //Created to get the non ITO Region total
                DataSet dsRegnonITO = lookup.GetAgencynonITOList(loc2, Convert.ToString(reportTime));
                reportLocationId = "";
                for (int k = 0; k < dsRegnonITO.Tables[0].Rows.Count; k++)
                {
                    reportLocationId += dsRegnonITO.Tables[0].Rows[k][0].ToString();
                    if (k < dsRegnonITO.Tables[0].Rows.Count - 1) reportLocationId += ",";
                }
                if (reportLocationId != "")
                {
                    xlw.Worksheets[1].Copy();
                    tabIndex++;

                    xlw.Worksheets[tabIndex].Name = reportLocationAbbreviation + " SA";
                    xlw.Worksheets[tabIndex].ShowGridlines = 0;
                    PopulateWorksheetNonITORegTotal(xlw);//Since nonITO has separate sqlStatement with group by.
                }
                //Created to get the ITO Region Total

                DataSet dsRegITO = lookup.GetITOList(loc2, Convert.ToString(reportTime));
                reportLocationId = "";
                for (int k = 0; k < dsRegITO.Tables[0].Rows.Count; k++)
                {
                    reportLocationId += dsRegITO.Tables[0].Rows[k][0].ToString();
                    if (k < dsRegITO.Tables[0].Rows.Count - 1) reportLocationId += ",";
                }

                if (reportLocationId != "")
                {
                    xlw.Worksheets[1].Copy();
                    tabIndex++;

                    xlw.Worksheets[tabIndex].Name = reportLocationAbbreviation + " ITO";
                    xlw.Worksheets[tabIndex].ShowGridlines = 0;
                    PopulateWorksheetNonITORegTotal(xlw);//Since nonITO has separate sqlStatement with group by.
                }
                /*
                 * Loop thru individual states in the region and generate a worksheet
                 * for each state.
                 */

                DataSet dsState = lookup.GetStateList(Convert.ToInt32(loc2));
                for (int i = 0; i < dsState.Tables[0].Rows.Count; i++)
                {
                    //DataSet dsnonITO = lookup.GetAgencynonITOList(dsState.Tables[0].Rows[i][0].ToString(),Convert.ToString(reportTime));
                    //reportLocationId = "";
                    //for (int k=0;k<dsnonITO.Tables[0].Rows.Count;k++)
                    //{
                    //    reportLocationId += dsnonITO.Tables[0].Rows[k][0].ToString();
                    //    if(k<dsnonITO.Tables[0].Rows.Count-1) reportLocationId += ",";
                    //}
                    reportLocationId = dsState.Tables[0].Rows[i][0].ToString();
                    if (reportLocationId != "")
                    {
                        xlw.Worksheets[1].Copy();
                        tabIndex++;
                        //reportLocationId = dsState.Tables[0].Rows[i][0].ToString();
                        reportLocationName = dsState.Tables[0].Rows[i][1].ToString();
                        reportLocationAbbreviation = dsState.Tables[0].Rows[i][2].ToString();
                        xlw.Worksheets[tabIndex].Name = reportLocationAbbreviation;
                        xlw.Worksheets[tabIndex].ShowGridlines = 0;
                        PopulateWorksheetNonITO(xlw);//Since nonITO has separate sqlStatement with group by.
                    }
                }

                for (int i = 0; i < dsState.Tables[0].Rows.Count; i++)
                {
                    DataSet dsITO = lookup.GetITOList(dsState.Tables[0].Rows[i][0].ToString(), Convert.ToString(reportTime));
                    for (int j = 0; j < dsITO.Tables[0].Rows.Count; j++)
                    {
                        reportLocationId = dsITO.Tables[0].Rows[j][0].ToString();
                        if (reportLocationId != "")
                        {
                            xlw.Worksheets[1].Copy();
                            tabIndex++;
                            reportLocationAbbreviation = dsITO.Tables[0].Rows[j][0].ToString();
                            xlw.Worksheets[tabIndex].Name = reportLocationAbbreviation;

                            string sqlITOname = KDReportCommon.sqlITOname;
                            sqlITOname = sqlITOname.Replace("$AgencyId$", "'" + reportLocationId + "'");
                            SqlDataReader reader1 = DataAccess.SqlAccess.ExecuteReader(Ndb8.Common.NdbConfiguration.ConnectionString, CommandType.Text, sqlITOname);
                            reader1.Read();
                            ITOname = reader1["NAME"].ToString();
                            reportLocationName = ITOname;//To give the ITO name to the ITO in the place of $Location$

                            xlw.Worksheets[tabIndex].ShowGridlines = 0;
                            PopulateWorksheet(xlw);
                        }
                    }
                }
            }
            else if ((Convert.ToInt64(loc2) > 0) && loc2.Length < 3)//For state if ITO
            {
                DataSet dsITO = lookup.GetITOList(loc2, Convert.ToString(reportTime));
                for (int j = 0; j < dsITO.Tables[0].Rows.Count; j++)
                {
                    reportLocationId = dsITO.Tables[0].Rows[j][0].ToString();
                    if (reportLocationId != "")
                    {
                        xlw.Worksheets[1].Copy();
                        tabIndex++;

                        reportLocationAbbreviation = dsITO.Tables[0].Rows[j][0].ToString();
                        xlw.Worksheets[tabIndex].Name = reportLocationAbbreviation;

                        string sqlITOname = KDReportCommon.sqlITOname;
                        sqlITOname = sqlITOname.Replace("$AgencyId$", "'" + reportLocationId + "'");
                        SqlDataReader reader = DataAccess.SqlAccess.ExecuteReader(Ndb8.Common.NdbConfiguration.ConnectionString, CommandType.Text, sqlITOname);
                        reader.Read();
                        ITOname = reader["NAME"].ToString();
                        reportLocationName = ITOname;//To give the ITO name to the ITO in the place of $Location$

                        xlw.Worksheets[tabIndex].ShowGridlines = 0;
                        PopulateWorksheet(xlw);
                    }
                }
            }
        }

        private void PopulateWorksheet(SAExcelApplication xlw)
        {

            //retrieve the data

            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, this.timeList, reportLocationId);
            sqlStatement = ndbQuery.Sql + KDReportCommon.sqlTemplate;
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlStatement);

            int cutoffCYMonth = ndbQuery.NdbDatabase.CYMonthEnd;
            int beginCYMonth = (this.reportTime - 1) * 100 + 10;
            this.displayTimeNumber = (cutoffCYMonth / 100 - beginCYMonth / 100) * 12 + (cutoffCYMonth % 100) - (beginCYMonth % 100) + 1;
            if (this.displayTimeNumber > 12) this.displayTimeNumber = 12;

            int previousYear = this.reportTime - 1; //e.g. thisReportYear = 2003 then previousYear = 2002
            int cutoffCYMonthOfPreviousYear = cutoffCYMonth - 100; //e.g. cutOffCYMonth = 200305 then cutoffCYMonthOfPreviousYear = 200205
            NdbQuery ndbQueryFirstYear = new NdbQuery(DataBaseName, this.elementList, previousYear.ToString(), this.reportLocationId, cutoffCYMonthOfPreviousYear);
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
                        upperRangeArray[row, col] = cellValue;
                    }
                    else
                    {
                        lowerRangeArray[row, col] = cellValue;
                    }
                }
            }
            // compute up to date total lines
            for (int i = 0; i < elementNumber; i++)
            {
                // copy line 1 total to line 2 total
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
                        upperRangeArray[row, col] = cellValue;
                    }
                    else
                    {
                        lowerRangeArray[row, col] = cellValue;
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


            //mamara
            // put "--" for 0 cells

            for (int i = 0; i < KDReportCommon.DATA_BLOCK_ROWS; i++)
            {
                for (int j = 0; j < elementNumber; j++)
                {
                    if ((this.reportName == "KDALL" && ((xlw.wb.Worksheets[KDS].Name.Equals("FNS-$") && j == 8) || (xlw.wb.Worksheets[KDS].Name.Equals("USDA-$3") && j == 6) || xlw.wb.Worksheets[KDS].Name.Equals("ARRA-$"))) || (this.reportName == "KD1" && j == 8) || (this.reportName == "KD29c" && j == 6) || (this.reportName == "KD30"))
                    {
                        if ((string)upperRangeArray[i, j] == "0") upperRangeArray[i, j] = "--";
                        if ((string)lowerRangeArray[i, j] == "0") lowerRangeArray[i, j] = "--";
                    }
                }
            }


            // fill the data 
            SARange range = xlw.Worksheets[tabIndex].Cells.get_Range(upperDataFirstCellRow, upperDataFirstCellColumn, KDReportCommon.DATA_BLOCK_ROWS, elementNumber);
            range.Value = upperRangeArray;
            range = xlw.Worksheets[tabIndex].Cells.get_Range(lowerDataFirstCellRow, lowerDataFirstCellColumn, KDReportCommon.DATA_BLOCK_ROWS, elementNumber);
            range.Value = lowerRangeArray;

            /****************************************************************************************************************************************
            * CR1897: Beginning with FY 2012, set "--" value for "monthly NSA costs" in "Program Cost" section and "Admin" in "Per Person Costs" section*  
            * KD21 report will set "--" for "Nutrition Services and Administration" in "Program Cost" section and "Admin" in "Per Person 
            * Costs" section Starting from FY2012 for each month. However, it will still display the value in the database for "monthly NSA costs" in "Program Cost" 
            * section and "Admin" in "Per Person Costs" section in the "Total" Column. 
            * 
            * This function is for US, Region, State. 
            * 
            ********************************************************************************************************************************************/

            //If report Time year is equal to 2012, we will set "--" for "Nutrition Services and Administration" in "Program Cost" section and 
            // "Admin" in "Cost Per Person" section in the report time year.

            if (reportTime == 2012)
            {
                //reprot time year
                for (int i = lowerDataFirstCellRow; i < lowerDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2; i++)
                {
                    for (int j = 1; j <= 11; j++)
                    {
                        //j=7: "Nutrition Services and Administration" in "Program Cost" section in "KD21.xls" excel file. 
                        //j=11: "Admin" in "Cost Per Person" section in "KD21.xls" excel file. 
                        //We will set "--" for these two columns.

                        if ((j == 7) || (j == 11))
                        {
                            xlw.Worksheets[tabIndex].Cells[i, j].Value = "--";
                        }
                    }
                }
            }

            //If report Time year is greater than 2012, we will set "--" for "Nutrition Services and Administration" in "Program Cost" section and 
            // "Admin" in "Cost Per Person" section in the report time year and the year before the report time year.
            if (reportTime > 2012)
            {

                //the year before report time year
                //UpperDAtaFirstCellRow saves the data for the year before report time year

                for (int i = upperDataFirstCellRow; i < upperDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2; i++)
                {
                    for (int j = 1; j <= 11; j++)
                    {
                        //j=7: "Nutrition Services and Administration" in "Program Cost" section in "KD21.xls" excel file. 
                        //j=11: "Admin" in "Cost Per Person" section in "KD21.xls" excel file. 
                        //We will set "--" for these two columns. 

                        if ((j == 7) || (j == 11))
                        {
                            xlw.Worksheets[tabIndex].Cells[i, j].Value = "--";
                        }
                    }
                }

                //the report time year
                //lowerDataFirstcellRow 
                for (int i = lowerDataFirstCellRow; i < lowerDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2; i++)
                {
                    for (int j = 1; j <= 11; j++)
                    {
                        //j=7: "Nutrition Services and Administration" in "Program Cost" section 
                        //j=11: "Admin" in "Cost Per Person" section 
                        //We will set "--" for these two columns. 

                        if ((j == 7) || (j == 11))
                        {
                            xlw.Worksheets[tabIndex].Cells[i, j].Value = "--";
                        }
                    }
                }
            }

            // put the location name
            if (xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().IndexOf("$LOCATION$") > 0)
            {
                xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Replace("$LOCATION$", reportLocationName);
            }
            else
            {
                int substringIndex = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().IndexOf(" - ");
                xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Substring(0, substringIndex + 3) + reportLocationName;
            }

            // put the database name
            xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Replace("$DATABASENAME$", lookup.GetDatabaseDisplayText(DataBaseName));

            // put generate time
            xlw.Worksheets[tabIndex].Cells[generateTimeCellRow, generateTimeCellColumn].Value = xlw.Worksheets[tabIndex].Cells[generateTimeCellRow, generateTimeCellColumn].Value.ToString().Replace("$CURRENTTIME$", DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));

            // put report time
            xlw.Worksheets[tabIndex].Cells[timeYearCellRow, timeYearCellColumn].Value = xlw.Worksheets[tabIndex].Cells[timeYearCellRow, timeYearCellColumn].Value.ToString().Replace("$FISCALYEAR$", (reportTime - 1).ToString());

            // put display time number
            xlw.Worksheets[tabIndex].Cells[displayTimeNumberCellRow, displayTimeNumberCellColumn].Value = xlw.Worksheets[tabIndex].Cells[displayTimeNumberCellRow, displayTimeNumberCellColumn].Value.ToString().Replace("$MONTH$", (displayTimeNumber).ToString());

            //clean up the parameters fields
            for (int i = KDReportCommon.PARAM_AREA_ROW_START; i <= KDReportCommon.PARAM_AREA_ROW_END; i++)
            {
                for (int j = KDReportCommon.PARAM_AREA_COL_START; j <= KDReportCommon.PARAM_AREA_COL_END; j++)
                {
                    SACell cell = xlw.Worksheets[tabIndex].Cells[i, j];
                    cell.ClearContents();
                }
            }
        }


        private void PopulateWorksheetNonITO(SAExcelApplication xlw)
        {
            //retrieve the data
            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, this.timeList, reportLocationId);
            //sqlStatement = ndbQuery.Sql + KDReportCommon.sqlTemplateKd21;
            sqlStatement = ndbQuery.Sql + KDReportCommon.sqlTemplate;
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlStatement);

            int cutoffCYMonth = ndbQuery.NdbDatabase.CYMonthEnd;
            int beginCYMonth = (this.reportTime - 1) * 100 + 10;
            this.displayTimeNumber = (cutoffCYMonth / 100 - beginCYMonth / 100) * 12 + (cutoffCYMonth % 100) - (beginCYMonth % 100) + 1;
            if (this.displayTimeNumber > 12) this.displayTimeNumber = 12;

            int previousYear = this.reportTime - 1; //e.g. thisReportYear = 2003 then previousYear = 2002
            int cutoffCYMonthOfPreviousYear = cutoffCYMonth - 100; //e.g. cutOffCYMonth = 200305 then cutoffCYMonthOfPreviousYear = 200205
            NdbQuery ndbQueryFirstYear = new NdbQuery(DataBaseName, this.elementList, previousYear.ToString(), this.reportLocationId, cutoffCYMonthOfPreviousYear);
            sqlStatement = ndbQueryFirstYear.Sql + KDReportCommon.sqlTemplateKd21;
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
                        upperRangeArray[row, col] = cellValue;
                    }
                    else
                    {
                        lowerRangeArray[row, col] = cellValue;
                    }
                }
            }
            // compute up to date total lines
            for (int i = 0; i < elementNumber; i++)
            {
                // copy line 1 total to line 2 total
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
                        upperRangeArray[row, col] = cellValue;
                    }
                    else
                    {
                        lowerRangeArray[row, col] = cellValue;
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
            //mamara
            // put "--" for 0 cells

            for (int i = 0; i < KDReportCommon.DATA_BLOCK_ROWS; i++)
            {
                for (int j = 0; j < elementNumber; j++)
                {
                    if ((this.reportName == "KDALL" && ((xlw.wb.Worksheets[KDS].Name.Equals("FNS-$") && j == 8) || (xlw.wb.Worksheets[KDS].Name.Equals("USDA-$3") && j == 6) || xlw.wb.Worksheets[KDS].Name.Equals("ARRA-$"))) || (this.reportName == "KD1" && j == 8) || (this.reportName == "KD29c" && j == 6) || (this.reportName == "KD30"))
                    {
                        if ((string)upperRangeArray[i, j] == "0") upperRangeArray[i, j] = "--";
                        if ((string)lowerRangeArray[i, j] == "0") lowerRangeArray[i, j] = "--";
                    }
                }
            }





            // fill the data 
            SARange range = xlw.Worksheets[tabIndex].Cells.get_Range(upperDataFirstCellRow, upperDataFirstCellColumn, KDReportCommon.DATA_BLOCK_ROWS, elementNumber);
            range.Value = upperRangeArray;
            range = xlw.Worksheets[tabIndex].Cells.get_Range(lowerDataFirstCellRow, lowerDataFirstCellColumn, KDReportCommon.DATA_BLOCK_ROWS, elementNumber);
            range.Value = lowerRangeArray;

            /****************************************************************************************************************************************
            * CR1897: Beginning with FY 2012, set "--" value for "monthly NSA costs" in "Program Cost" section  and "Admin" in "Per Person Costs* section
            * KD21 report will set "--" for "Nutrition Services and Administration" in "Program Cost" section and "Admin" in "Per Person
            * Costs" section Starting from FY2012 for each month. However, it will display the value in the database for "monthly NSA costs" in "Program Cost" section 
            * and "Admin" in "Per Person Costs" section in the "Total" column.             
            *  
            ******************************************************************************************************************************************/

            //If report Time year is equal to 2012, we will set "--" for "Nutrition Services and Administration" in "Program Cost" section and 
            // "Admin" in "Cost Per Person" section in the report time year. 
            if (reportTime == 2012)
            {

                //Report time year
                //For row lowerDataFirstCellRow to row lowerDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2, it will save the data for Report Time year.

                for (int i = lowerDataFirstCellRow; i < lowerDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2; i++)
                {
                    for (int j = 1; j <= 11; j++)
                    {
                        //j=7: "Nutrition Services and Administration" in "Program Cost" section in "KD21.xls" excel file. 
                        //j=11: "Admin" in "Cost Per Person" section in "KD21.xls" excel file. 
                        //We will set "--" for these two columns.

                        if ((j == 7) || (j == 11))
                        {
                            xlw.Worksheets[tabIndex].Cells[i, j].Value = "--";
                        }
                    }
                }
            }


            //If report Time year is greater than 2012, we will set "--" for "Nutrition Services and Administration" in "Program Cost" section and 
            // "Admin" in "Cost Per Person" section for report time year and the year before report time year. 

            else if (reportTime > 2012)
            {
                //the year before report time year
                //for row upperDataFirstCellRow to row upperDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2, it will save the data for the year before report time year.

                for (int i = upperDataFirstCellRow; i < upperDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2; i++)
                {
                    for (int j = 1; j <= 11; j++)
                    {
                        //j=7: "Nutrition Services and Administration" in "Program Cost" section in "KD21.xls" excel file. 
                        //j=11: "Admin" in "Cost Per Person" section in "KD21.xls" excel file. 
                        //We will set "--" for these two columns.

                        if ((j == 7) || (j == 11))
                        {
                            xlw.Worksheets[tabIndex].Cells[i, j].Value = "--";
                        }
                    }
                }

                //report time year
                //for row lowerDataFirstCellRow to row lowerDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2, it will save the data for the year before report time year.

                for (int i = lowerDataFirstCellRow; i < lowerDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2; i++)
                {
                    for (int j = 1; j <= 11; j++)
                    {
                        //j=7: "Nutrition Services and Administration" in "Program Cost" section in "KD21.xls" excel file. 
                        //j=11: "Admin" in "Cost Per Person" section in "KD21.xls" excel file. 
                        //We will set "--" for these two columns.

                        if ((j == 7) || (j == 11))
                        {
                            xlw.Worksheets[tabIndex].Cells[i, j].Value = "--";
                        }
                    }
                }
            }
            // put the location name
            if (xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().IndexOf("$LOCATION$") > 0)
            {
                xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Replace("$LOCATION$", reportLocationName);
            }
            else
            {
                int substringIndex = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().IndexOf(" - ");
                xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Substring(0, substringIndex + 3) + reportLocationName;
            }

            // put the database name
            xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Replace("$DATABASENAME$", lookup.GetDatabaseDisplayText(DataBaseName));

            // put generate time
            xlw.Worksheets[tabIndex].Cells[generateTimeCellRow, generateTimeCellColumn].Value = xlw.Worksheets[tabIndex].Cells[generateTimeCellRow, generateTimeCellColumn].Value.ToString().Replace("$CURRENTTIME$", DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));

            // put report time
            xlw.Worksheets[tabIndex].Cells[timeYearCellRow, timeYearCellColumn].Value = xlw.Worksheets[tabIndex].Cells[timeYearCellRow, timeYearCellColumn].Value.ToString().Replace("$FISCALYEAR$", (reportTime - 1).ToString());

            // put display time number
            xlw.Worksheets[tabIndex].Cells[displayTimeNumberCellRow, displayTimeNumberCellColumn].Value = xlw.Worksheets[tabIndex].Cells[displayTimeNumberCellRow, displayTimeNumberCellColumn].Value.ToString().Replace("$MONTH$", (displayTimeNumber).ToString());

            //clean up the parameters fields
            for (int i = KDReportCommon.PARAM_AREA_ROW_START; i <= KDReportCommon.PARAM_AREA_ROW_END; i++)
            {
                for (int j = KDReportCommon.PARAM_AREA_COL_START; j <= KDReportCommon.PARAM_AREA_COL_END; j++)
                {
                    SACell cell = xlw.Worksheets[tabIndex].Cells[i, j];
                    cell.ClearContents();
                }
            }
        }


        private void PopulateWorksheetNonITORegTotal(SAExcelApplication xlw)
        {
            //retrieve the data
            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, this.timeList, reportLocationId);
            sqlStatement = ndbQuery.Sql + KDReportCommon.sqlTemplateKd21RegnonITO;
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlStatement);

            int cutoffCYMonth = ndbQuery.NdbDatabase.CYMonthEnd;
            int beginCYMonth = (this.reportTime - 1) * 100 + 10;
            this.displayTimeNumber = (cutoffCYMonth / 100 - beginCYMonth / 100) * 12 + (cutoffCYMonth % 100) - (beginCYMonth % 100) + 1;
            if (this.displayTimeNumber > 12) this.displayTimeNumber = 12;

            int previousYear = this.reportTime - 1; //e.g. thisReportYear = 2003 then previousYear = 2002
            int cutoffCYMonthOfPreviousYear = cutoffCYMonth - 100; //e.g. cutOffCYMonth = 200305 then cutoffCYMonthOfPreviousYear = 200205
            NdbQuery ndbQueryFirstYear = new NdbQuery(DataBaseName, this.elementList, previousYear.ToString(), this.reportLocationId, cutoffCYMonthOfPreviousYear);
            sqlStatement = ndbQueryFirstYear.Sql + KDReportCommon.sqlTemplateKd21RegnonITO;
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
                        upperRangeArray[row, col] = cellValue;
                    }
                    else
                    {
                        lowerRangeArray[row, col] = cellValue;
                    }
                }
            }
            // compute up to date total lines
            for (int i = 0; i < elementNumber; i++)
            {
                // copy line 1 total to line 2 total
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
                        upperRangeArray[row, col] = cellValue;
                    }
                    else
                    {
                        lowerRangeArray[row, col] = cellValue;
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

            //mamara
            // put "--" for 0 cells

            for (int i = 0; i < KDReportCommon.DATA_BLOCK_ROWS; i++)
            {
                for (int j = 0; j < elementNumber; j++)
                {
                    if ((this.reportName == "KDALL" && ((xlw.wb.Worksheets[KDS].Name.Equals("FNS-$") && j == 8) || (xlw.wb.Worksheets[KDS].Name.Equals("USDA-$3") && j == 6) || xlw.wb.Worksheets[KDS].Name.Equals("ARRA-$"))) || (this.reportName == "KD1" && j == 8) || (this.reportName == "KD29c" && j == 6) || (this.reportName == "KD30"))
                    {
                        if ((string)upperRangeArray[i, j] == "0") upperRangeArray[i, j] = "--";
                        if ((string)lowerRangeArray[i, j] == "0") lowerRangeArray[i, j] = "--";
                    }
                }
            }


            // fill the data 
            SARange range = xlw.Worksheets[tabIndex].Cells.get_Range(upperDataFirstCellRow, upperDataFirstCellColumn, KDReportCommon.DATA_BLOCK_ROWS, elementNumber);
            range.Value = upperRangeArray;
            range = xlw.Worksheets[tabIndex].Cells.get_Range(lowerDataFirstCellRow, lowerDataFirstCellColumn, KDReportCommon.DATA_BLOCK_ROWS, elementNumber);
            range.Value = lowerRangeArray;

            /******************************************************************************************************************************************************
            * CR1897: Beginning with FY 2012, set "--" value for "monthly NSA costs" in "program Cost" section and "Admin" in "per person costs" section. 
            * KD21 report will display "--" for "Nutrition Services and Administration" in "Program Cost" section and "Admin" in "Cost Per Person" section
            * Starting from FY2012 for each month. However, it will display the value in the database for "monthly NSA costs" in "program Cost" section and "Admin" 
            * in "per person costs" section in the "Total" column. 
            * 
            *********************************************************************************************************************************************************/


            //If report Time year is equals to 2012, we will set "--"  for "Nutrtion Services and Administration" in "Program Cost" section and 
            //"Admin" in "Cost Per Person" section in the report time year. 

            if (reportTime == 2012)
            {
                //Report time year
                //For row lowerDataFirstCellRow to row lowerDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2, it will save the data for report time year.

                for (int i = lowerDataFirstCellRow; i < lowerDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2; i++)
                {
                    for (int j = 1; j <= 11; j++)
                    {
                        //j=7: "Nutrition Services and Administration" in "Program Cost" section in "KD21.xls" excel file. 
                        //j=11: "Admin" in "Cost Per Person" section in "KD21.xls" excel file. 
                        //We will set "--" for these two columns.

                        if ((j == 7) || (j == 11))
                        {
                            xlw.Worksheets[tabIndex].Cells[i, j].Value = "--";
                        }
                    }
                }
            }

            //If report Time year is greater than 2012, we will set "--" for "Nutrition Services and Administration" in "Program Cost" section and 
            // "Admin" in "Cost Per Person" section for report time year and the year before report time year.
            else if (reportTime > 2012)
            {
                //the year before report time year
                //for row upperDataFirstCellRow to row upperDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2, it will save the data for the year before report time year.

                for (int i = upperDataFirstCellRow; i < upperDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2; i++)
                {
                    for (int j = 1; j <= 11; j++)
                    {
                        //j=7: "Nutrition Services and Administration" in "Program Cost" section in "KD21.xls" excel file. 
                        //j=11: "Admin" in "Cost Per Person" section in "KD21.xls" excel file. 
                        //We will set "--" for these two columns.

                        if ((j == 7) || (j == 11))
                        {
                            xlw.Worksheets[tabIndex].Cells[i, j].Value = "--";
                        }
                    }
                }

                //Report time year.
                // For row lowerDataFirstCellRow to row lowerDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2, it will save the data for report time year.

                for (int i = lowerDataFirstCellRow; i < lowerDataFirstCellRow + KDReportCommon.DATA_BLOCK_ROWS - 2; i++)
                {
                    for (int j = 1; j <= 11; j++)
                    {
                        //j=7: "Nutrition Services and Administration" in "Program Cost" section in "KD21.xls" excel file. 
                        //j=11: "Admin" in "Cost Per Person" section in "KD21.xls" excel file. 
                        //We will set "--" for these two columns.

                        if ((j == 7) || (j == 11))
                        {
                            xlw.Worksheets[tabIndex].Cells[i, j].Value = "--";
                        }
                    }
                }
            }

            // put the location name
            if (xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().IndexOf("$LOCATION$") > 0)
            {
                xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Replace("$LOCATION$", reportLocationName);
            }
            else
            {
                int substringIndex = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().IndexOf(" - ");
                xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Substring(0, substringIndex + 3) + reportLocationName;
            }

            // put the database name
            xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Replace("$DATABASENAME$", lookup.GetDatabaseDisplayText(DataBaseName));

            // put generate time
            xlw.Worksheets[tabIndex].Cells[generateTimeCellRow, generateTimeCellColumn].Value = xlw.Worksheets[tabIndex].Cells[generateTimeCellRow, generateTimeCellColumn].Value.ToString().Replace("$CURRENTTIME$", DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));

            // put report time
            xlw.Worksheets[tabIndex].Cells[timeYearCellRow, timeYearCellColumn].Value = xlw.Worksheets[tabIndex].Cells[timeYearCellRow, timeYearCellColumn].Value.ToString().Replace("$FISCALYEAR$", (reportTime - 1).ToString());

            // put display time number
            xlw.Worksheets[tabIndex].Cells[displayTimeNumberCellRow, displayTimeNumberCellColumn].Value = xlw.Worksheets[tabIndex].Cells[displayTimeNumberCellRow, displayTimeNumberCellColumn].Value.ToString().Replace("$MONTH$", (displayTimeNumber).ToString());

            //clean up the parameters fields
            for (int i = KDReportCommon.PARAM_AREA_ROW_START; i <= KDReportCommon.PARAM_AREA_ROW_END; i++)
            {
                for (int j = KDReportCommon.PARAM_AREA_COL_START; j <= KDReportCommon.PARAM_AREA_COL_END; j++)
                {
                    SACell cell = xlw.Worksheets[tabIndex].Cells[i, j];
                    cell.ClearContents();
                }
            }
        }

    }


    /// <summary>
    /// The class is created by Francis Zhu on Sept.11 2007 to complete the CER1421
    /// The CER is about making the column of Admin.Expenses in KD22 (CSFP) and KD23(FDPIR) look consistently, meaning 
    /// that, if the fiscal year is complete, list only the total in September row of that year without any data in other quarter, and,
    /// if the fiscal year is imcomplete, list all the data in its corresponding month.
    /// </summary>
    /// obsolete - Per CR 2407, Carolyn asked to show quarterly value for Admin expenses Pai - 2019/06/05
    public class KD23Report : KDReport
    {
        public KD23Report()
        {
        }
        public override void process(SAExcelApplication xlw)
        {
            base.process(xlw);
            UpdateKD23(xlw);
        }

        public void UpdateKD23(SAExcelApplication xlw)
        {
            int rowNum = 12;
            int colNum = 1;

            object[,] cleanRangeArray = new object[rowNum, colNum];

            for (int i = 0; i < rowNum; i++)
            {
                for (int j = 0; j < colNum; j++)
                {
                    cleanRangeArray[i, j] = "--";
                }
            }

            if (isCompleteFY(reportTime - 1))
            {
                xlw.Worksheets[tabIndex].Cells.get_Range(7, 6, rowNum, colNum).Value = cleanRangeArray;
                xlw.Worksheets[tabIndex].Cells[18, 6].Value = xlw.Worksheets[tabIndex].Cells[19, 6].Value;
            }
            if (isCompleteFY(reportTime))
            {

                xlw.Worksheets[tabIndex].Cells.get_Range(22, 6, rowNum, colNum).Value = cleanRangeArray;
                xlw.Worksheets[tabIndex].Cells[33, 6].Value = xlw.Worksheets[tabIndex].Cells[34, 6].Value;
            }
        }

        private bool isCompleteFY(int rptTime)
        {
            DateTime currentTime = Convert.ToDateTime(DateTimeConversion.UTCConversion.ConvertUTCToEST());
            DateTime benchmarkDate = Convert.ToDateTime(("03/01"));


            if ((currentTime < benchmarkDate))
            {
                if (rptTime <= currentTime.Year - 2)
                {
                    return true;
                }
                else
                {
                    return false;
                }
            }
            else
            {
                if (rptTime <= currentTime.Year - 1)
                {
                    return true;
                }
                else
                {
                    return false;
                }
            }
        }
    }

    public class KDALLCoverSheet : KDReport
    {
        public KDALLCoverSheet(string _reportName, int _reportTime, string _reportLocation)
            : base(_reportName, _reportTime, _reportLocation)
        {
            titleCellRow = 8;
            titleCellColumn = 1;
            generateTimeCellRow = 9;
            generateTimeCellColumn = 1;
            timeYearCellRow = 10;
            timeYearCellColumn = 1;
        }
        public override void process(SAExcelApplication xlw)
        {
            init();
            // put the location name
            xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Replace("$LOCATION$", reportLocationName);
            xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Replace("$FISCALYEAR$", reportTime.ToString());
            xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow, titleCellColumn].Value.ToString().Replace("$LASTFISCALYEAR$", (reportTime - 1).ToString());

            // put generate time
            xlw.Worksheets[tabIndex].Cells[generateTimeCellRow, generateTimeCellColumn].Value = xlw.Worksheets[tabIndex].Cells[generateTimeCellRow, generateTimeCellColumn].Value.ToString().Replace("$CURRENTTIME$", DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));

            // put the database name
            xlw.Worksheets[tabIndex].Cells[generateTimeCellRow, generateTimeCellColumn].Value = xlw.Worksheets[tabIndex].Cells[generateTimeCellRow, generateTimeCellColumn].Value.ToString().Replace("$DATABASENAME$", lookup.GetDatabaseDisplayText(DataBaseName));


            // put report time
            //xlw.Worksheets[tabIndex].Cells[timeYearCellRow,timeYearCellColumn].Value = xlw.Worksheets[tabIndex].Cells[timeYearCellRow,timeYearCellColumn].Value.ToString().Replace("$CURRENTMONTH$",DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM yyyy"));
            DataSet ds = lookup.GetDataBaseUpdateTime(DataBaseName);
            string EndMonth = ds.Tables[0].Rows[0][1].ToString();
            EndMonth = EndMonth.Replace("01/", "January ");
            EndMonth = EndMonth.Replace("02/", "February ");
            EndMonth = EndMonth.Replace("03/", "March ");
            EndMonth = EndMonth.Replace("04/", "April ");
            EndMonth = EndMonth.Replace("05/", "May ");
            EndMonth = EndMonth.Replace("06/", "June ");
            EndMonth = EndMonth.Replace("07/", "July ");
            EndMonth = EndMonth.Replace("08/", "August ");
            EndMonth = EndMonth.Replace("09/", "September ");
            EndMonth = EndMonth.Replace("10/", "October ");
            EndMonth = EndMonth.Replace("11/", "November ");
            EndMonth = EndMonth.Replace("12/", "December ");
            xlw.Worksheets[tabIndex].Cells[timeYearCellRow, timeYearCellColumn].Value = xlw.Worksheets[tabIndex].Cells[timeYearCellRow, timeYearCellColumn].Value.ToString().Replace("$CURRENTMONTH$", EndMonth);
        }
    }

    public class KDALLReport : NdbReport
    {
        struct WorkSheet
        {
            internal string name;
            internal int tabIndex;
            // "data" = data report
            // "static" = static sheet no dynamic data
            // "cover" = cover sheet
            internal string type;
        }
        string reportName;
        string reportLocationId;
        string reportLocationName;
        int reportTime;
        string reportTemplatePath;

        WorkSheet[] worksheets;
        int worksheetNumber;

        void init()
        {
            reportName = ReportName;
            reportLocationId = LocationIn.Replace(",", "");
            reportTime = Int32.Parse(TimeIn.Replace(",", ""));

            //this.reportTemplatePath = pageBase+"/template/"+this.reportName+".xls"; 
            /*
             * CR1922 Make dynamic template for keydata reports
             * retrieve the report template file name based on the reportid and time period             
             */

            //CR 2198 updated the follow line with new lines for KDALL Admin report
            //string strTemplateFile = lookup.GetReportTemplate(this.ReportName, reportTime);
            string strTemplateFile;

            if (ReportName == "KDALLADMIN")
                strTemplateFile = lookup.GetReportTemplate("KDALL", reportTime);
            else
                strTemplateFile = lookup.GetReportTemplate(this.ReportName, reportTime);


            //this.reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".")+"/template/"+this.reportName+".xls";
            this.reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + strTemplateFile;
            this.reportLocationName = KDReport.getLocationName(reportLocationId);

            if (this.reportTime > 2025)     //CR 2716
            {
                this.worksheetNumber = 44;
                this.worksheets = new WorkSheet[worksheetNumber];
                worksheets[0].name = "KDALL"; worksheets[0].type = "cover"; worksheets[0].tabIndex = 1;
                worksheets[1].name = "Toc"; worksheets[1].type = "static"; worksheets[1].tabIndex = 2;
                worksheets[2].name = "KD1"; worksheets[2].type = "data"; worksheets[2].tabIndex = 3;
                worksheets[3].name = "KD2"; worksheets[3].type = "data"; worksheets[3].tabIndex = 4;
                worksheets[4].name = "KD2a"; worksheets[4].type = "data"; worksheets[4].tabIndex = 5;

                worksheets[5].name = "KD2b"; worksheets[5].type = "data"; worksheets[5].tabIndex = 6;
                worksheets[6].name = "KD3"; worksheets[6].type = "data"; worksheets[6].tabIndex = 7;
                worksheets[7].name = "KD4"; worksheets[7].type = "data"; worksheets[7].tabIndex = 8;
                worksheets[8].name = "KD5"; worksheets[8].type = "data"; worksheets[8].tabIndex = 9;
                worksheets[9].name = "KD6"; worksheets[9].type = "data"; worksheets[9].tabIndex = 10;
                worksheets[10].name = "KD7"; worksheets[10].type = "data"; worksheets[10].tabIndex = 11;
                worksheets[11].name = "KD8"; worksheets[11].type = "data"; worksheets[11].tabIndex = 12;
                worksheets[12].name = "KD9"; worksheets[12].type = "data"; worksheets[12].tabIndex = 13;
                worksheets[13].name = "KD10"; worksheets[13].type = "data"; worksheets[13].tabIndex = 14;
                worksheets[14].name = "KD11"; worksheets[14].type = "data"; worksheets[14].tabIndex = 15;
                worksheets[15].name = "KD12"; worksheets[15].type = "data"; worksheets[15].tabIndex = 16;
                worksheets[16].name = "KD13a"; worksheets[16].type = "data"; worksheets[16].tabIndex = 17;
                worksheets[17].name = "KD13b"; worksheets[17].type = "data"; worksheets[17].tabIndex = 18;
                worksheets[18].name = "KD13c"; worksheets[18].type = "data"; worksheets[18].tabIndex = 19;
                worksheets[19].name = "KD13d"; worksheets[19].type = "data"; worksheets[19].tabIndex = 20;
                worksheets[20].name = "KD14"; worksheets[20].type = "data"; worksheets[20].tabIndex = 21;
                worksheets[21].name = "KD15a"; worksheets[21].type = "data"; worksheets[21].tabIndex = 22;
                worksheets[22].name = "KD15b"; worksheets[22].type = "data"; worksheets[22].tabIndex = 23;
                worksheets[23].name = "KD15c"; worksheets[23].type = "data"; worksheets[23].tabIndex = 24;
                worksheets[24].name = "KD15d"; worksheets[24].type = "data"; worksheets[24].tabIndex = 25;
                worksheets[25].name = "KD16a"; worksheets[25].type = "data"; worksheets[25].tabIndex = 26;
                worksheets[26].name = "KD16b"; worksheets[26].type = "data"; worksheets[26].tabIndex = 27;
                worksheets[27].name = "KD16c"; worksheets[27].type = "data"; worksheets[27].tabIndex = 28;
                worksheets[28].name = "KD17"; worksheets[28].type = "data"; worksheets[28].tabIndex = 29;
                worksheets[29].name = "KD18"; worksheets[29].type = "data"; worksheets[29].tabIndex = 30;
                worksheets[30].name = "KD19"; worksheets[30].type = "data"; worksheets[30].tabIndex = 31;
                worksheets[31].name = "KD20"; worksheets[31].type = "data"; worksheets[31].tabIndex = 32;
                worksheets[32].name = "KD21"; worksheets[32].type = "data"; worksheets[32].tabIndex = 33;
                worksheets[33].name = "KD22"; worksheets[33].type = "data"; worksheets[33].tabIndex = 34;
                worksheets[34].name = "KD23"; worksheets[34].type = "data"; worksheets[34].tabIndex = 35;
                worksheets[35].name = "KD25a"; worksheets[35].type = "data"; worksheets[35].tabIndex = 36;
                worksheets[36].name = "KD25b"; worksheets[36].type = "data"; worksheets[36].tabIndex = 37;
                worksheets[37].name = "KD26"; worksheets[37].type = "data"; worksheets[37].tabIndex = 38;
                worksheets[38].name = "KD27a"; worksheets[38].type = "data"; worksheets[38].tabIndex = 39;
                worksheets[39].name = "KD27b"; worksheets[39].type = "data"; worksheets[39].tabIndex = 40;
                worksheets[40].name = "KD28"; worksheets[40].type = "data"; worksheets[40].tabIndex = 41;
                worksheets[41].name = "KD29a"; worksheets[41].type = "data"; worksheets[41].tabIndex = 42;
                worksheets[42].name = "KD29b"; worksheets[42].type = "data"; worksheets[42].tabIndex = 43;
                worksheets[43].name = "KD29c"; worksheets[43].type = "data"; worksheets[43].tabIndex = 44;
            }
            else if (this.reportTime > 2023)     //CR 2686
            {
                this.worksheetNumber = 45;
                this.worksheets = new WorkSheet[worksheetNumber];
                worksheets[0].name = "KDALL"; worksheets[0].type = "cover"; worksheets[0].tabIndex = 1;
                worksheets[1].name = "Toc"; worksheets[1].type = "static"; worksheets[1].tabIndex = 2;
                worksheets[2].name = "KD1"; worksheets[2].type = "data"; worksheets[2].tabIndex = 3;
                worksheets[3].name = "KD2"; worksheets[3].type = "data"; worksheets[3].tabIndex = 4;
                worksheets[4].name = "KD2a"; worksheets[4].type = "data"; worksheets[4].tabIndex = 5;
                worksheets[5].name = "KD2aPEBT"; worksheets[5].type = "data"; worksheets[5].tabIndex = 6;
                worksheets[6].name = "KD2b"; worksheets[6].type = "data"; worksheets[6].tabIndex = 7;
                worksheets[7].name = "KD3"; worksheets[7].type = "data"; worksheets[7].tabIndex = 8;
                worksheets[8].name = "KD4"; worksheets[8].type = "data"; worksheets[8].tabIndex = 9;
                worksheets[9].name = "KD5"; worksheets[9].type = "data"; worksheets[9].tabIndex = 10;
                worksheets[10].name = "KD6"; worksheets[10].type = "data"; worksheets[10].tabIndex = 11;
                worksheets[11].name = "KD7"; worksheets[11].type = "data"; worksheets[11].tabIndex = 12;
                worksheets[12].name = "KD8"; worksheets[12].type = "data"; worksheets[12].tabIndex = 13;
                worksheets[13].name = "KD9"; worksheets[13].type = "data"; worksheets[13].tabIndex = 14;
                worksheets[14].name = "KD10"; worksheets[14].type = "data"; worksheets[14].tabIndex = 15;
                worksheets[15].name = "KD11"; worksheets[15].type = "data"; worksheets[15].tabIndex = 16;
                worksheets[16].name = "KD12"; worksheets[16].type = "data"; worksheets[16].tabIndex = 17;
                worksheets[17].name = "KD13a"; worksheets[17].type = "data"; worksheets[17].tabIndex = 18;
                worksheets[18].name = "KD13b"; worksheets[18].type = "data"; worksheets[18].tabIndex = 19;
                worksheets[19].name = "KD13c"; worksheets[19].type = "data"; worksheets[19].tabIndex = 20;
                worksheets[20].name = "KD13d"; worksheets[20].type = "data"; worksheets[20].tabIndex = 21;
                worksheets[21].name = "KD14"; worksheets[21].type = "data"; worksheets[21].tabIndex = 22;
                worksheets[22].name = "KD15a"; worksheets[22].type = "data"; worksheets[22].tabIndex = 23;
                worksheets[23].name = "KD15b"; worksheets[23].type = "data"; worksheets[23].tabIndex = 24;
                worksheets[24].name = "KD15c"; worksheets[24].type = "data"; worksheets[24].tabIndex = 25;
                worksheets[25].name = "KD15d"; worksheets[25].type = "data"; worksheets[25].tabIndex = 26;
                worksheets[26].name = "KD16a"; worksheets[26].type = "data"; worksheets[26].tabIndex = 27;
                worksheets[27].name = "KD16b"; worksheets[27].type = "data"; worksheets[27].tabIndex = 28;
                worksheets[28].name = "KD16c"; worksheets[28].type = "data"; worksheets[28].tabIndex = 29;
                worksheets[29].name = "KD17"; worksheets[29].type = "data"; worksheets[29].tabIndex = 30;
                worksheets[30].name = "KD18"; worksheets[30].type = "data"; worksheets[30].tabIndex = 31;
                worksheets[31].name = "KD19"; worksheets[31].type = "data"; worksheets[31].tabIndex = 32;
                worksheets[32].name = "KD20"; worksheets[32].type = "data"; worksheets[32].tabIndex = 33;
                worksheets[33].name = "KD21"; worksheets[33].type = "data"; worksheets[33].tabIndex = 34;
                worksheets[34].name = "KD22"; worksheets[34].type = "data"; worksheets[34].tabIndex = 35;
                worksheets[35].name = "KD23"; worksheets[35].type = "data"; worksheets[35].tabIndex = 36;
                worksheets[36].name = "KD25a"; worksheets[36].type = "data"; worksheets[36].tabIndex = 37;
                worksheets[37].name = "KD25b"; worksheets[37].type = "data"; worksheets[37].tabIndex = 38;
                worksheets[38].name = "KD26"; worksheets[38].type = "data"; worksheets[38].tabIndex = 39;
                worksheets[39].name = "KD27a"; worksheets[39].type = "data"; worksheets[39].tabIndex = 40;
                worksheets[40].name = "KD27b"; worksheets[40].type = "data"; worksheets[40].tabIndex = 41;
                worksheets[41].name = "KD28"; worksheets[41].type = "data"; worksheets[41].tabIndex = 42;
                worksheets[42].name = "KD29a"; worksheets[42].type = "data"; worksheets[42].tabIndex = 43;
                worksheets[43].name = "KD29b"; worksheets[43].type = "data"; worksheets[43].tabIndex = 44;
                worksheets[44].name = "KD29c"; worksheets[44].type = "data"; worksheets[44].tabIndex = 45;
            }
            else if (this.reportTime > 2019)     //CR 2492
            {
                this.worksheetNumber = 44;
                this.worksheets = new WorkSheet[worksheetNumber];
                worksheets[0].name = "KDALL"; worksheets[0].type = "cover"; worksheets[0].tabIndex = 1;
                worksheets[1].name = "Toc"; worksheets[1].type = "static"; worksheets[1].tabIndex = 2;
                worksheets[2].name = "KD1"; worksheets[2].type = "data"; worksheets[2].tabIndex = 3;
                worksheets[3].name = "KD2"; worksheets[3].type = "data"; worksheets[3].tabIndex = 4;
                worksheets[4].name = "KD2a"; worksheets[4].type = "data"; worksheets[4].tabIndex = 5;
                worksheets[5].name = "KD2aPEBT"; worksheets[5].type = "data"; worksheets[5].tabIndex = 6;
                worksheets[6].name = "KD2b"; worksheets[6].type = "data"; worksheets[6].tabIndex = 7;
                worksheets[7].name = "KD3"; worksheets[7].type = "data"; worksheets[7].tabIndex = 8;
                worksheets[8].name = "KD4"; worksheets[8].type = "data"; worksheets[8].tabIndex = 9;
                worksheets[9].name = "KD5"; worksheets[9].type = "data"; worksheets[9].tabIndex = 10;
                worksheets[10].name = "KD6"; worksheets[10].type = "data"; worksheets[10].tabIndex = 11;
                worksheets[11].name = "KD7"; worksheets[11].type = "data"; worksheets[11].tabIndex = 12;
                worksheets[12].name = "KD8"; worksheets[12].type = "data"; worksheets[12].tabIndex = 13;
                worksheets[13].name = "KD9"; worksheets[13].type = "data"; worksheets[13].tabIndex = 14;
                worksheets[14].name = "KD10"; worksheets[14].type = "data"; worksheets[14].tabIndex = 15;
                worksheets[15].name = "KD11"; worksheets[15].type = "data"; worksheets[15].tabIndex = 16;
                worksheets[16].name = "KD12"; worksheets[16].type = "data"; worksheets[16].tabIndex = 17;
                worksheets[17].name = "KD13a"; worksheets[17].type = "data"; worksheets[17].tabIndex = 18;
                worksheets[18].name = "KD13b"; worksheets[18].type = "data"; worksheets[18].tabIndex = 19;
                worksheets[19].name = "KD13c"; worksheets[19].type = "data"; worksheets[19].tabIndex = 20;
                worksheets[20].name = "KD13d"; worksheets[20].type = "data"; worksheets[20].tabIndex = 21;
                worksheets[21].name = "KD14"; worksheets[21].type = "data"; worksheets[21].tabIndex = 22;
                worksheets[22].name = "KD15a"; worksheets[22].type = "data"; worksheets[22].tabIndex = 23;
                worksheets[23].name = "KD15b"; worksheets[23].type = "data"; worksheets[23].tabIndex = 24;
                worksheets[24].name = "KD15c"; worksheets[24].type = "data"; worksheets[24].tabIndex = 25;
                worksheets[25].name = "KD15d"; worksheets[25].type = "data"; worksheets[25].tabIndex = 26;
                worksheets[26].name = "KD16a"; worksheets[26].type = "data"; worksheets[26].tabIndex = 27;
                worksheets[27].name = "KD16b"; worksheets[27].type = "data"; worksheets[27].tabIndex = 28;
                worksheets[28].name = "KD17"; worksheets[28].type = "data"; worksheets[28].tabIndex = 29;
                worksheets[29].name = "KD18"; worksheets[29].type = "data"; worksheets[29].tabIndex = 30;
                worksheets[30].name = "KD19"; worksheets[30].type = "data"; worksheets[30].tabIndex = 31;
                worksheets[31].name = "KD20"; worksheets[31].type = "data"; worksheets[31].tabIndex = 32;
                worksheets[32].name = "KD21"; worksheets[32].type = "data"; worksheets[32].tabIndex = 33;
                worksheets[33].name = "KD22"; worksheets[33].type = "data"; worksheets[33].tabIndex = 34;
                worksheets[34].name = "KD23"; worksheets[34].type = "data"; worksheets[34].tabIndex = 35;
                worksheets[35].name = "KD25a"; worksheets[35].type = "data"; worksheets[35].tabIndex = 36;
                worksheets[36].name = "KD25b"; worksheets[36].type = "data"; worksheets[36].tabIndex = 37;
                worksheets[37].name = "KD26"; worksheets[37].type = "data"; worksheets[37].tabIndex = 38;
                worksheets[38].name = "KD27a"; worksheets[38].type = "data"; worksheets[38].tabIndex = 39;
                worksheets[39].name = "KD27b"; worksheets[39].type = "data"; worksheets[39].tabIndex = 40;
                worksheets[40].name = "KD28"; worksheets[40].type = "data"; worksheets[40].tabIndex = 41;
                worksheets[41].name = "KD29a"; worksheets[41].type = "data"; worksheets[41].tabIndex = 42;
                worksheets[42].name = "KD29b"; worksheets[42].type = "data"; worksheets[42].tabIndex = 43;
                worksheets[43].name = "KD29c"; worksheets[43].type = "data"; worksheets[43].tabIndex = 44;
            }
            else if (this.reportTime > 2018)     //CR 2424
            {
                this.worksheetNumber = 43;
                this.worksheets = new WorkSheet[worksheetNumber];
                worksheets[0].name = "KDALL"; worksheets[0].type = "cover"; worksheets[0].tabIndex = 1;
                worksheets[1].name = "Toc"; worksheets[1].type = "static"; worksheets[1].tabIndex = 2;
                worksheets[2].name = "KD1"; worksheets[2].type = "data"; worksheets[2].tabIndex = 3;
                worksheets[3].name = "KD2"; worksheets[3].type = "data"; worksheets[3].tabIndex = 4;
                worksheets[4].name = "KD2a"; worksheets[4].type = "data"; worksheets[4].tabIndex = 5;
                worksheets[5].name = "KD2b"; worksheets[5].type = "data"; worksheets[5].tabIndex = 6;
                worksheets[6].name = "KD3"; worksheets[6].type = "data"; worksheets[6].tabIndex = 7;
                worksheets[7].name = "KD4"; worksheets[7].type = "data"; worksheets[7].tabIndex = 8;
                worksheets[8].name = "KD5"; worksheets[8].type = "data"; worksheets[8].tabIndex = 9;
                worksheets[9].name = "KD6"; worksheets[9].type = "data"; worksheets[9].tabIndex = 10;
                worksheets[10].name = "KD7"; worksheets[10].type = "data"; worksheets[10].tabIndex = 11;
                worksheets[11].name = "KD8"; worksheets[11].type = "data"; worksheets[11].tabIndex = 12;
                worksheets[12].name = "KD9"; worksheets[12].type = "data"; worksheets[12].tabIndex = 13;
                worksheets[13].name = "KD10"; worksheets[13].type = "data"; worksheets[13].tabIndex = 14;
                worksheets[14].name = "KD11"; worksheets[14].type = "data"; worksheets[14].tabIndex = 15;
                worksheets[15].name = "KD12"; worksheets[15].type = "data"; worksheets[15].tabIndex = 16;
                worksheets[16].name = "KD13a"; worksheets[16].type = "data"; worksheets[16].tabIndex = 17;
                worksheets[17].name = "KD13b"; worksheets[17].type = "data"; worksheets[17].tabIndex = 18;
                worksheets[18].name = "KD13c"; worksheets[18].type = "data"; worksheets[18].tabIndex = 19;
                worksheets[19].name = "KD13d"; worksheets[19].type = "data"; worksheets[19].tabIndex = 20;
                worksheets[20].name = "KD14"; worksheets[20].type = "data"; worksheets[20].tabIndex = 21;
                worksheets[21].name = "KD15a"; worksheets[21].type = "data"; worksheets[21].tabIndex = 22;
                worksheets[22].name = "KD15b"; worksheets[22].type = "data"; worksheets[22].tabIndex = 23;
                worksheets[23].name = "KD15c"; worksheets[23].type = "data"; worksheets[23].tabIndex = 24;
                worksheets[24].name = "KD15d"; worksheets[24].type = "data"; worksheets[24].tabIndex = 25;
                worksheets[25].name = "KD16a"; worksheets[25].type = "data"; worksheets[25].tabIndex = 26;
                worksheets[26].name = "KD16b"; worksheets[26].type = "data"; worksheets[26].tabIndex = 27;
                worksheets[27].name = "KD17"; worksheets[27].type = "data"; worksheets[27].tabIndex = 28;
                worksheets[28].name = "KD18"; worksheets[28].type = "data"; worksheets[28].tabIndex = 29;
                worksheets[29].name = "KD19"; worksheets[29].type = "data"; worksheets[29].tabIndex = 30;
                worksheets[30].name = "KD20"; worksheets[30].type = "data"; worksheets[30].tabIndex = 31;
                worksheets[31].name = "KD21"; worksheets[31].type = "data"; worksheets[31].tabIndex = 32;
                worksheets[32].name = "KD22"; worksheets[32].type = "data"; worksheets[32].tabIndex = 33;
                worksheets[33].name = "KD23"; worksheets[33].type = "data"; worksheets[33].tabIndex = 34;
                worksheets[34].name = "KD25a"; worksheets[34].type = "data"; worksheets[34].tabIndex = 35;
                worksheets[35].name = "KD25b"; worksheets[35].type = "data"; worksheets[35].tabIndex = 36;
                worksheets[36].name = "KD26"; worksheets[36].type = "data"; worksheets[36].tabIndex = 37;
                worksheets[37].name = "KD27a"; worksheets[37].type = "data"; worksheets[37].tabIndex = 38;
                worksheets[38].name = "KD27b"; worksheets[38].type = "data"; worksheets[38].tabIndex = 39;
                worksheets[39].name = "KD28"; worksheets[39].type = "data"; worksheets[39].tabIndex = 40;
                worksheets[40].name = "KD29a"; worksheets[40].type = "data"; worksheets[40].tabIndex = 41;
                worksheets[41].name = "KD29b"; worksheets[41].type = "data"; worksheets[41].tabIndex = 42;
                worksheets[42].name = "KD29c"; worksheets[42].type = "data"; worksheets[42].tabIndex = 43;
            }
            else if (this.reportTime > 2015)     //CR 2199
            {
                this.worksheetNumber = 42;
                this.worksheets = new WorkSheet[worksheetNumber];
                worksheets[0].name = "KDALL"; worksheets[0].type = "cover"; worksheets[0].tabIndex = 1;
                worksheets[1].name = "Toc"; worksheets[1].type = "static"; worksheets[1].tabIndex = 2;
                worksheets[2].name = "KD1"; worksheets[2].type = "data"; worksheets[2].tabIndex = 3;
                worksheets[3].name = "KD2"; worksheets[3].type = "data"; worksheets[3].tabIndex = 4;
                worksheets[4].name = "KD2a"; worksheets[4].type = "data"; worksheets[4].tabIndex = 5;
                worksheets[5].name = "KD3"; worksheets[5].type = "data"; worksheets[5].tabIndex = 6;
                worksheets[6].name = "KD4"; worksheets[6].type = "data"; worksheets[6].tabIndex = 7;
                worksheets[7].name = "KD5"; worksheets[7].type = "data"; worksheets[7].tabIndex = 8;
                worksheets[8].name = "KD6"; worksheets[8].type = "data"; worksheets[8].tabIndex = 9;
                worksheets[9].name = "KD7"; worksheets[9].type = "data"; worksheets[9].tabIndex = 10;
                worksheets[10].name = "KD8"; worksheets[10].type = "data"; worksheets[10].tabIndex = 11;
                worksheets[11].name = "KD9"; worksheets[11].type = "data"; worksheets[11].tabIndex = 12;
                worksheets[12].name = "KD10"; worksheets[12].type = "data"; worksheets[12].tabIndex = 13;
                worksheets[13].name = "KD11"; worksheets[13].type = "data"; worksheets[13].tabIndex = 14;
                worksheets[14].name = "KD12"; worksheets[14].type = "data"; worksheets[14].tabIndex = 15;
                worksheets[15].name = "KD13a"; worksheets[15].type = "data"; worksheets[15].tabIndex = 16;
                worksheets[16].name = "KD13b"; worksheets[16].type = "data"; worksheets[16].tabIndex = 17;
                worksheets[17].name = "KD13c"; worksheets[17].type = "data"; worksheets[17].tabIndex = 18;
                worksheets[18].name = "KD13d"; worksheets[18].type = "data"; worksheets[18].tabIndex = 19;
                worksheets[19].name = "KD14"; worksheets[19].type = "data"; worksheets[19].tabIndex = 20;
                worksheets[20].name = "KD15a"; worksheets[20].type = "data"; worksheets[20].tabIndex = 21;
                worksheets[21].name = "KD15b"; worksheets[21].type = "data"; worksheets[21].tabIndex = 22;
                worksheets[22].name = "KD15c"; worksheets[22].type = "data"; worksheets[22].tabIndex = 23;
                worksheets[23].name = "KD15d"; worksheets[23].type = "data"; worksheets[23].tabIndex = 24;
                worksheets[24].name = "KD16a"; worksheets[24].type = "data"; worksheets[24].tabIndex = 25;
                worksheets[25].name = "KD16b"; worksheets[25].type = "data"; worksheets[25].tabIndex = 26;
                worksheets[26].name = "KD17"; worksheets[26].type = "data"; worksheets[26].tabIndex = 27;
                worksheets[27].name = "KD18"; worksheets[27].type = "data"; worksheets[27].tabIndex = 28;
                worksheets[28].name = "KD19"; worksheets[28].type = "data"; worksheets[28].tabIndex = 29;
                worksheets[29].name = "KD20"; worksheets[29].type = "data"; worksheets[29].tabIndex = 30;
                worksheets[30].name = "KD21"; worksheets[30].type = "data"; worksheets[30].tabIndex = 31;
                worksheets[31].name = "KD22"; worksheets[31].type = "data"; worksheets[31].tabIndex = 32;
                worksheets[32].name = "KD23"; worksheets[32].type = "data"; worksheets[32].tabIndex = 33;
                worksheets[33].name = "KD25a"; worksheets[33].type = "data"; worksheets[33].tabIndex = 34;
                worksheets[34].name = "KD25b"; worksheets[34].type = "data"; worksheets[34].tabIndex = 35;
                worksheets[35].name = "KD26"; worksheets[35].type = "data"; worksheets[35].tabIndex = 36;
                worksheets[36].name = "KD27a"; worksheets[36].type = "data"; worksheets[36].tabIndex = 37;
                worksheets[37].name = "KD27b"; worksheets[37].type = "data"; worksheets[37].tabIndex = 38;
                worksheets[38].name = "KD28"; worksheets[38].type = "data"; worksheets[38].tabIndex = 39;
                worksheets[39].name = "KD29a"; worksheets[39].type = "data"; worksheets[39].tabIndex = 40;
                worksheets[40].name = "KD29b"; worksheets[40].type = "data"; worksheets[40].tabIndex = 41;
                worksheets[41].name = "KD29c"; worksheets[41].type = "data"; worksheets[41].tabIndex = 42;

            }
            else if (this.reportTime > 2014)
            {
                this.worksheetNumber = 43;
                this.worksheets = new WorkSheet[worksheetNumber];
                worksheets[0].name = "KDALL"; worksheets[0].type = "cover"; worksheets[0].tabIndex = 1;
                worksheets[1].name = "Toc"; worksheets[1].type = "static"; worksheets[1].tabIndex = 2;
                worksheets[2].name = "KD1"; worksheets[2].type = "data"; worksheets[2].tabIndex = 3;
                worksheets[3].name = "KD2"; worksheets[3].type = "data"; worksheets[3].tabIndex = 4;
                worksheets[4].name = "KD2a"; worksheets[4].type = "data"; worksheets[4].tabIndex = 5;
                worksheets[5].name = "KD3"; worksheets[5].type = "data"; worksheets[5].tabIndex = 6;
                worksheets[6].name = "KD4"; worksheets[6].type = "data"; worksheets[6].tabIndex = 7;
                worksheets[7].name = "KD5"; worksheets[7].type = "data"; worksheets[7].tabIndex = 8;
                worksheets[8].name = "KD6"; worksheets[8].type = "data"; worksheets[8].tabIndex = 9;
                worksheets[9].name = "KD7"; worksheets[9].type = "data"; worksheets[9].tabIndex = 10;
                worksheets[10].name = "KD8"; worksheets[10].type = "data"; worksheets[10].tabIndex = 11;
                worksheets[11].name = "KD9"; worksheets[11].type = "data"; worksheets[11].tabIndex = 12;
                worksheets[12].name = "KD10"; worksheets[12].type = "data"; worksheets[12].tabIndex = 13;
                worksheets[13].name = "KD11"; worksheets[13].type = "data"; worksheets[13].tabIndex = 14;
                worksheets[14].name = "KD12"; worksheets[14].type = "data"; worksheets[14].tabIndex = 15;
                worksheets[15].name = "KD13a"; worksheets[15].type = "data"; worksheets[15].tabIndex = 16;
                worksheets[16].name = "KD13b"; worksheets[16].type = "data"; worksheets[16].tabIndex = 17;
                worksheets[17].name = "KD13c"; worksheets[17].type = "data"; worksheets[17].tabIndex = 18;
                worksheets[18].name = "KD13d"; worksheets[18].type = "data"; worksheets[18].tabIndex = 19;
                worksheets[19].name = "KD14"; worksheets[19].type = "data"; worksheets[19].tabIndex = 20;
                worksheets[20].name = "KD15a"; worksheets[20].type = "data"; worksheets[20].tabIndex = 21;
                worksheets[21].name = "KD15b"; worksheets[21].type = "data"; worksheets[21].tabIndex = 22;
                worksheets[22].name = "KD15c"; worksheets[22].type = "data"; worksheets[22].tabIndex = 23;
                worksheets[23].name = "KD15d"; worksheets[23].type = "data"; worksheets[23].tabIndex = 24;
                worksheets[24].name = "KD16a"; worksheets[24].type = "data"; worksheets[24].tabIndex = 25;
                worksheets[25].name = "KD16b"; worksheets[25].type = "data"; worksheets[25].tabIndex = 26;
                worksheets[26].name = "KD17"; worksheets[26].type = "data"; worksheets[26].tabIndex = 27;
                worksheets[27].name = "KD18"; worksheets[27].type = "data"; worksheets[27].tabIndex = 28;
                worksheets[28].name = "KD19"; worksheets[28].type = "data"; worksheets[28].tabIndex = 29;
                worksheets[29].name = "KD20"; worksheets[29].type = "data"; worksheets[29].tabIndex = 30;
                worksheets[30].name = "KD21"; worksheets[30].type = "data"; worksheets[30].tabIndex = 31;
                worksheets[31].name = "KD22"; worksheets[31].type = "data"; worksheets[31].tabIndex = 32;
                worksheets[32].name = "KD23"; worksheets[32].type = "data"; worksheets[32].tabIndex = 33;
                worksheets[33].name = "KD25a"; worksheets[33].type = "data"; worksheets[33].tabIndex = 34;
                worksheets[34].name = "KD25b"; worksheets[34].type = "data"; worksheets[34].tabIndex = 35;
                worksheets[35].name = "KD26"; worksheets[35].type = "data"; worksheets[35].tabIndex = 36;
                worksheets[36].name = "KD27a"; worksheets[36].type = "data"; worksheets[36].tabIndex = 37;
                worksheets[37].name = "KD27b"; worksheets[37].type = "data"; worksheets[37].tabIndex = 38;
                worksheets[38].name = "KD28"; worksheets[38].type = "data"; worksheets[38].tabIndex = 39;
                worksheets[39].name = "KD29a"; worksheets[39].type = "data"; worksheets[39].tabIndex = 40;
                worksheets[40].name = "KD29b"; worksheets[40].type = "data"; worksheets[40].tabIndex = 41;
                worksheets[41].name = "KD29c"; worksheets[41].type = "data"; worksheets[41].tabIndex = 42;
                worksheets[42].name = "KD30"; worksheets[42].type = "data"; worksheets[42].tabIndex = 43;
            }
            else
            {
                this.worksheetNumber = 42;
                this.worksheets = new WorkSheet[worksheetNumber];
                worksheets[0].name = "KDALL"; worksheets[0].type = "cover"; worksheets[0].tabIndex = 1;
                worksheets[1].name = "Toc"; worksheets[1].type = "static"; worksheets[1].tabIndex = 2;
                worksheets[2].name = "KD1"; worksheets[2].type = "data"; worksheets[2].tabIndex = 3;
                worksheets[3].name = "KD2"; worksheets[3].type = "data"; worksheets[3].tabIndex = 4;
                worksheets[4].name = "KD3"; worksheets[4].type = "data"; worksheets[4].tabIndex = 5;
                worksheets[5].name = "KD4"; worksheets[5].type = "data"; worksheets[5].tabIndex = 6;
                worksheets[6].name = "KD5"; worksheets[6].type = "data"; worksheets[6].tabIndex = 7;
                worksheets[7].name = "KD6"; worksheets[7].type = "data"; worksheets[7].tabIndex = 8;
                worksheets[8].name = "KD7"; worksheets[8].type = "data"; worksheets[8].tabIndex = 9;
                worksheets[9].name = "KD8"; worksheets[9].type = "data"; worksheets[9].tabIndex = 10;
                worksheets[10].name = "KD9"; worksheets[10].type = "data"; worksheets[10].tabIndex = 11;
                worksheets[11].name = "KD10"; worksheets[11].type = "data"; worksheets[11].tabIndex = 12;
                worksheets[12].name = "KD11"; worksheets[12].type = "data"; worksheets[12].tabIndex = 13;
                worksheets[13].name = "KD12"; worksheets[13].type = "data"; worksheets[13].tabIndex = 14;
                worksheets[14].name = "KD13a"; worksheets[14].type = "data"; worksheets[14].tabIndex = 15;
                worksheets[15].name = "KD13b"; worksheets[15].type = "data"; worksheets[15].tabIndex = 16;
                worksheets[16].name = "KD13c"; worksheets[16].type = "data"; worksheets[16].tabIndex = 17;
                worksheets[17].name = "KD13d"; worksheets[17].type = "data"; worksheets[17].tabIndex = 18;
                worksheets[18].name = "KD14"; worksheets[18].type = "data"; worksheets[18].tabIndex = 19;
                worksheets[19].name = "KD15a"; worksheets[19].type = "data"; worksheets[19].tabIndex = 20;
                worksheets[20].name = "KD15b"; worksheets[20].type = "data"; worksheets[20].tabIndex = 21;
                worksheets[21].name = "KD15c"; worksheets[21].type = "data"; worksheets[21].tabIndex = 22;
                worksheets[22].name = "KD15d"; worksheets[22].type = "data"; worksheets[22].tabIndex = 23;
                worksheets[23].name = "KD16a"; worksheets[23].type = "data"; worksheets[23].tabIndex = 24;
                worksheets[24].name = "KD16b"; worksheets[24].type = "data"; worksheets[24].tabIndex = 25;
                worksheets[25].name = "KD17"; worksheets[25].type = "data"; worksheets[25].tabIndex = 26;
                worksheets[26].name = "KD18"; worksheets[26].type = "data"; worksheets[26].tabIndex = 27;
                worksheets[27].name = "KD19"; worksheets[27].type = "data"; worksheets[27].tabIndex = 28;
                worksheets[28].name = "KD20"; worksheets[28].type = "data"; worksheets[28].tabIndex = 29;
                worksheets[29].name = "KD21"; worksheets[29].type = "data"; worksheets[29].tabIndex = 30;
                worksheets[30].name = "KD22"; worksheets[30].type = "data"; worksheets[30].tabIndex = 31;
                worksheets[31].name = "KD23"; worksheets[31].type = "data"; worksheets[31].tabIndex = 32;
                worksheets[32].name = "KD25a"; worksheets[32].type = "data"; worksheets[32].tabIndex = 33;
                worksheets[33].name = "KD25b"; worksheets[33].type = "data"; worksheets[33].tabIndex = 34;
                worksheets[34].name = "KD26"; worksheets[34].type = "data"; worksheets[34].tabIndex = 35;
                worksheets[35].name = "KD27a"; worksheets[35].type = "data"; worksheets[35].tabIndex = 36;
                worksheets[36].name = "KD27b"; worksheets[36].type = "data"; worksheets[36].tabIndex = 37;
                worksheets[37].name = "KD28"; worksheets[37].type = "data"; worksheets[37].tabIndex = 38;
                worksheets[38].name = "KD29a"; worksheets[38].type = "data"; worksheets[38].tabIndex = 39;
                worksheets[39].name = "KD29b"; worksheets[39].type = "data"; worksheets[39].tabIndex = 40;
                worksheets[40].name = "KD29c"; worksheets[40].type = "data"; worksheets[40].tabIndex = 41;
                worksheets[41].name = "KD30"; worksheets[41].type = "data"; worksheets[41].tabIndex = 42;
            }
        }
        public KDALLReport()
        {
        }
        public KDALLReport(string _reportName, int _reportTime, string _reportLocation)
            : base(_reportName, "", _reportLocation, _reportTime.ToString(), "")
        {
        }
        public override SAExcelApplication GenerateWorkBook()
        {
            init();
            SAExcelApplication xlApp = new SAExcelApplication();
            xlApp.Open(reportTemplatePath, false);
            for (int i = 0; i < worksheetNumber; i++)
            {

                if (worksheets[i].type == "data")
                {
                    KDReport report;
                    if (worksheets[i].name == "KD3")
                    {
                        report = new KD3Report();
                    }
                    else
                    {
                        report = new KDReport();
                    }
                    report.ReportName = ReportName;
                    report.DataBaseName = DataBaseName;
                    report.TimeIn = TimeIn;
                    report.LocationIn = LocationIn;
                    report.ElementList = ElementList;
                    report.setTabIndex(worksheets[i].tabIndex);
                    report.NdbUser = NdbUser;		//CER 1471
                    report.KDS = i;
                    report.process(xlApp);


                }
                else if (worksheets[i].type == "cover")
                {
                    KDReport report = new KDALLCoverSheet(worksheets[i].name, this.reportTime, this.reportLocationId);
                    report.ReportName = ReportName;
                    report.DataBaseName = DataBaseName;
                    report.TimeIn = TimeIn;
                    report.LocationIn = LocationIn;
                    report.ElementList = ElementList;
                    report.setTabIndex(worksheets[i].tabIndex);
                    report.NdbUser = NdbUser;		//CER 1471
                    report.process(xlApp);
                }
            }
            //if the reportTime is greater than 2004, we will delete KD7 table (CR1927)
            if (reportTime > 2004)
                xlApp.wb.Worksheets.Delete("NSLP-CS");
            //else if (reportTime > 2004)
            //    xlApp.wb.Worksheets.Delete("KD7");

            //CR 2198 added to method to repleace final report where work "PRELOAD" to "PUBLIC"
            if (reportName == "KDALLADMIN")
                ChangePreloadToPublic(xlApp);

            //CR 2424
            if (reportTime > 2018)
                if (!(reportLocationId.Equals("0") || reportLocationId.Equals("-7") || (reportLocationId.Length >= 2 && reportLocationId.Substring(0, 2).Equals("43"))))
                {
                    xlApp.wb.Worksheets.Delete("NAP-$b");
                    if (reportTime > 2019)
                        xlApp.Worksheets[2].DeleteRows(7, 1);
                    else
                        xlApp.Worksheets[2].DeleteRows(6, 1);
                }

            return xlApp;
        }
        override protected void GetTimeList()
        {
        }
        override protected void GetLocationList()
        {
        }

        //CR 2198 added for replace wording in report where show "PRELOAD" to "PUBLIC"
        protected virtual void ChangePreloadToPublic(SAExcelApplication xlApp)
        {
            string cellValue = "";

            for (int i = 1; i <= xlApp.Worksheets.Count; i++)
            {
                for (int row = 1; row < 10; row++)
                {
                    for (int column = 1; column < 2; column++)
                    {
                        cellValue = xlApp.Worksheets[i].Cells[row, column].Value.ToString();

                        if (cellValue.Contains("PRELOAD"))
                            if (i == 1)
                                xlApp.Worksheets[i].Cells[row, column].Value = cellValue.Replace("PRELOAD", "PUBLIC");
                            else
                                xlApp.Worksheets[i].Cells[row, column].Value = cellValue.Replace("PRELOAD -", "-PUBLIC");

                        ////remove date from report title
                        //if (i != 2)
                        //{
                        //    for (int k = 1; k < 20; k++)
                        //        if (xlApp.Worksheets[i].Cells[1, k].Value.ToString() == DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"))
                        //        {
                        //            xlApp.Worksheets[i].Cells[1, k].Value = "";
                        //            break;
                        //        }
                        //}
                    }
                }
            }
        }

    } // end of class KDALLReport

    public class KD2Report : NdbReport
    {
        struct WorkSheet
        {
            internal string name;
            internal int tabIndex;
            // "data" = data report
            // "static" = static sheet no dynamic data
            // "cover" = cover sheet
            internal string type;
        }
        string reportName;
        string reportLocationId;
        string reportLocationName;
        int reportTime;
        string reportTemplatePath;

        WorkSheet[] worksheets;
        int worksheetNumber;

        void init()
        {
            reportName = ReportName;
            reportLocationId = LocationIn.Replace(",", "");
            reportTime = Int32.Parse(TimeIn.Replace(",", ""));

            //this.reportTemplatePath = pageBase+"/template/"+this.reportName+".xls"; 
            /*
             * CR1922 Make dynamic template for keydata reports
             * retrieve the report template file name based on the reportid and time period             
             */

            string strTemplateFile = lookup.GetReportTemplate(this.ReportName, reportTime);

            //this.reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".")+"/template/"+this.reportName+".xls";
            this.reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + strTemplateFile;
            this.reportLocationName = KDReport.getLocationName(reportLocationId);
            if (this.reportTime > 2014)
            {
                this.worksheetNumber = 2;
                this.worksheets = new WorkSheet[worksheetNumber];
                worksheets[0].name = "KD2"; worksheets[0].type = "data"; worksheets[0].tabIndex = 1;
                worksheets[1].name = "KD2a"; worksheets[1].type = "data"; worksheets[1].tabIndex = 2;
            }
            else
            {
                this.worksheetNumber = 1;
                this.worksheets = new WorkSheet[worksheetNumber];
                worksheets[0].name = "KD2"; worksheets[0].type = "data"; worksheets[0].tabIndex = 1;
            }

        }
        public KD2Report()
        {
        }
        public KD2Report(string _reportName, int _reportTime, string _reportLocation)
            : base(_reportName, "", _reportLocation, _reportTime.ToString(), "")
        {
        }
        public override SAExcelApplication GenerateWorkBook()
        {




            init();
            SAExcelApplication xlApp = new SAExcelApplication();
            xlApp.Open(reportTemplatePath, false);

            for (int i = 0; i < worksheetNumber; i++)
            {


                KDReport report;
                report = new KDReport();

                report.ReportName = ReportName;
                report.DataBaseName = DataBaseName;
                report.TimeIn = TimeIn;
                report.LocationIn = LocationIn;
                report.ElementList = ElementList;
                report.setTabIndex(worksheets[i].tabIndex);
                report.NdbUser = NdbUser;		//CER 1471
                report.KDS = i;
                report.process(xlApp);
            }


            return xlApp;

        }


        override protected void GetTimeList()
        {
        }
        override protected void GetLocationList()
        {
        }
    }
}