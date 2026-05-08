using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {
	/// <summary>
	/// Summary description for NdbKD.
	/// </summary>
	// Singleton class
	public class KDAllFYReportCommon{
		private static KDAllFYReportCommon _instance = null;
		public static KDAllFYReportCommon Instance() {
			if(_instance == null){
				_instance = new KDAllFYReportCommon();
			}
			return _instance;
		}
		
		public const int PARAM_AREA_ROW_START = 600;
		public const int PARAM_AREA_ROW_END = 700;
		public const int PARAM_AREA_COL_START = 1;
		public const int PARAM_AREA_COL_END = 100;
		
		public const int PARAM_ELEMENT_NUMBER_CELL_ROW = 600;
		public const int PARAM_ELEMENT_NUMBER_CELL_COL = 2;
		public const int PARAM_ELEMENT_LIST_CELL_ROW = 601;
		public const int PARAM_ELEMENT_LIST_CELL_COL = 2;
		public const int PARAM_TITLE_CELL_ROW_ROW = 602;
		public const int PARAM_TITLE_CELL_ROW_COL = 2;
		public const int PARAM_TITLE_CELL_COL_ROW = 602;
		public const int PARAM_TITLE_CELL_COL_COL = 3;
		public const int PARAM_GENERATE_TIME_CELL_ROW_ROW = 603;
		public const int PARAM_GENERATE_TIME_CELL_ROW_COL = 2;
		public const int PARAM_GENERATE_TIME_CELL_COL_ROW = 603;
		public const int PARAM_GENERATE_TIME_CELL_COL_COL = 3;
		public const int PARAM_TIME_YEAR_CELL_ROW_ROW = 604;
		public const int PARAM_TIME_YEAR_CELL_ROW_COL = 2;
		public const int PARAM_TIME_YEAR_CELL_COL_ROW = 604;
		public const int PARAM_TIME_YEAR_CELL_COL_COL = 3;
		public const int PARAM_UPPER_DATA_FIRST_CELL_ROW_ROW = 605;
		public const int PARAM_UPPER_DATA_FIRST_CELL_ROW_COL = 2;
		public const int PARAM_UPPER_DATA_FIRST_CELL_COL_ROW = 605;
		public const int PARAM_UPPER_DATA_FIRST_CELL_COL_COL = 3;
		public const int PARAM_LOWER_DATA_FIRST_CELL_ROW_ROW = 606;
		public const int PARAM_LOWER_DATA_FIRST_CELL_ROW_COL = 2;
		public const int PARAM_LOWER_DATA_FIRST_CELL_COL_ROW = 606;
		public const int PARAM_LOWER_DATA_FIRST_CELL_COL_COL = 3;
		public const int PARAM_DISPLAY_TIME_NUMBER_CELL_ROW_ROW = 607;
		public const int PARAM_DISPLAY_TIME_NUMBER_CELL_ROW_COL = 2;
		public const int PARAM_DISPLAY_TIME_NUMBER_CELL_COL_ROW = 607;
		public const int PARAM_DISPLAY_TIME_NUMBER_CELL_COL_COL = 3;

		public const int US_LOCATION_ID = 0;
		public const int UPPER_REGION_LOCATION_ID = 0;
		public const int UPPER_STATE_LOCATION_ID = 100;
		public const int DATA_BLOCK_ROWS = 12;//changed now for the new change 14 to 12.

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

	public class KDAllFYReport: NdbReport {
		#region KDAllFYReport data member 
		protected KDAllFYReportCommon kdReportCommon;
		protected string reportName;
		protected string reportLocationId;
		protected ArrayList SAArray = new ArrayList();
		protected ArrayList SAArraynew = new ArrayList();
		protected DataView dv;
		protected int row1,col, fiscalYear;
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
		protected int startyear;
		new protected int FiscalYear;
		protected int value1 = 6;

		#endregion

		public void setTabIndex(int _tabIndex){
			this.tabIndex = _tabIndex;
		}
		protected void init(){
			reportName = ReportName;
			reportLocationId = LocationIn.Replace(",","");
			loc2 = LocationIn.Replace(",","");//added for KD21
			//reportTime = Int32.Parse(TimeIn.Replace(",",""));
			kdReportCommon = KDAllFYReportCommon.Instance();

			/*if (reportTime <= 1989) kdReportCommon.KDReportBackYears = 0;
			else kdReportCommon.KDReportBackYears = 1;*/
			//Get the cut off month
			string cutoffCYMonth = lookup.GetNdbCutOffTime(DataBaseName).ToString();
			if ((Convert.ToInt32(cutoffCYMonth.Substring(4,2))) > 9)
				FiscalYear = Convert.ToInt32(cutoffCYMonth.Substring(0,4)) + 1;
			else FiscalYear = Convert.ToInt32(cutoffCYMonth.Substring(0,4));
            //Comment this line to test it 
            startyear = FiscalYear - 1989;

            if (reportName == "ARRAWebTR")
                startyear = FiscalYear - 2009;

			//startyear=FiscalYear-NdbConstant.DB_EXTENDYEAR; 
            reportTime = FiscalYear;

			//SAArraynew.Add

			//initial timeList,fill in two years CYMonth
			for(int year = startyear; year>=0;year--) {
				int rowIndex = 0;
				string CYMonth;
                for (int month = 10; month <= 12; month++)
                {
                    CYMonth = Convert.ToString((reportTime - year - 1) * 100 + month);
                    timeList += CYMonth + ",";
                    formRowMap.Add(CYMonth, rowIndex++);
                    timeNumber++;
                }

				for(int month = 1; month <= 9;month++){
					CYMonth = Convert.ToString((reportTime -year)*100+month);
					timeList += CYMonth + ",";
					formRowMap.Add(CYMonth,rowIndex++);
					timeNumber ++;
				}				
			}

			//compute display time number
			int firstCYMonth = (reportTime-1)*100+10;
			int lastCYMonth = reportTime*100+9;
			int currentCYMonth = DateTimeConversion.UTCConversion.ConvertUTCToEST().Year*100+DateTimeConversion.UTCConversion.ConvertUTCToEST().Month;
			if(currentCYMonth >= firstCYMonth && currentCYMonth <= lastCYMonth){
				if(DateTimeConversion.UTCConversion.ConvertUTCToEST().Month<=9) displayTimeNumber = DateTimeConversion.UTCConversion.ConvertUTCToEST().Month + 3;
				else displayTimeNumber = DateTimeConversion.UTCConversion.ConvertUTCToEST().Month - 9;
			}
			else{
				displayTimeNumber = 12;
			}

			// tempory only for test year end estimated data
			//displayTimeNumber = 12;

			this.reportLocationName = getLocationName (this.reportLocationId);
		}
		public KDAllFYReport(string _reportName,int _reportTime,string _reportLocation):base(_reportName,"",_reportLocation,_reportTime.ToString(),"") {
		}
		public KDAllFYReport(){
		}
		override protected void GetTimeList(){
		}
		override protected void GetLocationList() {
		}

		public static string getLocationName(string locationId){
			string locationName;
			// get location name
			if(Int64.Parse(locationId)==KDAllFYReportCommon.US_LOCATION_ID) locationName = "U.S. Summary";
			else{
				string locationSqlStatment;
				if(Int64.Parse(locationId)<KDAllFYReportCommon.UPPER_REGION_LOCATION_ID){
					locationSqlStatment = KDAllFYReportCommon.locationRegionSqlTemplate;
				}
				else if(Int64.Parse(locationId)<KDAllFYReportCommon.UPPER_STATE_LOCATION_ID){
					locationSqlStatment = KDAllFYReportCommon.locationStateSqlTemplate;
				}
				else{
					locationSqlStatment = KDAllFYReportCommon.locationAgencySqlTemplate;
				}
				locationSqlStatment = locationSqlStatment.Replace("$LOCATION$",locationId);
				SqlDataReader reader = DataAccess.SqlAccess.ExecuteReader(Ndb8.Common.NdbConfiguration.ConnectionString,CommandType.Text, locationSqlStatment);
				reader.Read();
				locationName = reader["LocationName"].ToString();
			}
			return locationName;
		}
		
		public virtual void process(SAExcelApplication xlw){
			//initialize all the base paremeters
			init();
			// read in the parameters
			this.elementNumber = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_ELEMENT_NUMBER_CELL_ROW,KDAllFYReportCommon.PARAM_ELEMENT_NUMBER_CELL_COL].Value.ToString());
			this.titleCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_TITLE_CELL_ROW_ROW,KDAllFYReportCommon.PARAM_TITLE_CELL_ROW_COL].Value.ToString());
			this.titleCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_TITLE_CELL_COL_ROW,KDAllFYReportCommon.PARAM_TITLE_CELL_COL_COL].Value.ToString());
			this.generateTimeCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_GENERATE_TIME_CELL_ROW_ROW,KDAllFYReportCommon.PARAM_GENERATE_TIME_CELL_ROW_COL].Value.ToString());
			this.generateTimeCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_GENERATE_TIME_CELL_COL_ROW,KDAllFYReportCommon.PARAM_GENERATE_TIME_CELL_COL_COL].Value.ToString());
			this.timeYearCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_TIME_YEAR_CELL_ROW_ROW,KDAllFYReportCommon.PARAM_TIME_YEAR_CELL_ROW_COL].Value.ToString());
			this.timeYearCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_TIME_YEAR_CELL_COL_ROW,KDAllFYReportCommon.PARAM_TIME_YEAR_CELL_COL_COL].Value.ToString());
			this.upperDataFirstCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_UPPER_DATA_FIRST_CELL_ROW_ROW,KDAllFYReportCommon.PARAM_UPPER_DATA_FIRST_CELL_ROW_COL].Value.ToString());
			this.upperDataFirstCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_UPPER_DATA_FIRST_CELL_COL_ROW,KDAllFYReportCommon.PARAM_UPPER_DATA_FIRST_CELL_COL_COL].Value.ToString());
			this.lowerDataFirstCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_LOWER_DATA_FIRST_CELL_ROW_ROW,KDAllFYReportCommon.PARAM_LOWER_DATA_FIRST_CELL_ROW_COL].Value.ToString());
			this.lowerDataFirstCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_LOWER_DATA_FIRST_CELL_COL_ROW,KDAllFYReportCommon.PARAM_LOWER_DATA_FIRST_CELL_COL_COL].Value.ToString());
			this.displayTimeNumberCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_DISPLAY_TIME_NUMBER_CELL_ROW_ROW,KDAllFYReportCommon.PARAM_DISPLAY_TIME_NUMBER_CELL_ROW_COL].Value.ToString());
			this.displayTimeNumberCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_DISPLAY_TIME_NUMBER_CELL_COL_ROW,KDAllFYReportCommon.PARAM_DISPLAY_TIME_NUMBER_CELL_COL_COL].Value.ToString());

			//build the element list and columnMap
			for(int i=0;i<this.elementNumber;i++){
				string elementId = xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_ELEMENT_LIST_CELL_ROW,KDAllFYReportCommon.PARAM_ELEMENT_LIST_CELL_COL+i].Value.ToString();
				this.elementList += elementId;
				if(i<this.elementNumber-1) this.elementList += ",";
				formColumnMap.Add(elementId,i);
			}
			object[,] upperRangeArray = new object[KDAllFYReportCommon.DATA_BLOCK_ROWS,elementNumber];

			//retrieve the data
			NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, this.timeList, this.reportLocationId);
			sqlStatement = ndbQuery.Sql + KDAllFYReportCommon.sqlTemplate;
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlStatement);
			//CategorizeFiscalYear(ds);
            //int one =  SAArray.Count;
			//added now to get all the years in the arraylist
			GetAllFiscalyears(reportTime);
			for (int i = 0; i < startyear+1; i++)
			{
				ds.Tables[0].DefaultView.RowFilter = "FiscalYear = '" + SAArraynew[i].ToString() + "'";
				dv = ds.Tables[0].DefaultView;
				foreach (DataRowView row in dv)
				{
					string elementId = row["ElementId"].ToString();
					string cellValue = row["CellValue"].ToString();
					string timeId = row["TimeId"].ToString();
					string fiscalYear1 = row["FiscalYear"].ToString();
					fiscalYear = Convert.ToInt32(fiscalYear1);
					if(!formRowMap.ContainsKey(timeId)||!formColumnMap.ContainsKey(elementId)) continue;
					row1 = Convert.ToInt32(formRowMap[timeId].ToString());
					col = Convert.ToInt32(formColumnMap[elementId].ToString());

                    /****************************************************************************************************************************************************
                      * CR1897: Beginning with FY 2012, set "--" value for "monthly NSA costs" in "Program Cost" section and "Admin" in "Per Person Costs" section*  
                      * KD21 report will display "--" value for "Nutrition Services and Administration" in "Program Cost" section and "Admin" in "Per Person
                      * Costs" section Starting from FY2012 for each month. However, it will display the value in the database for "montly NSA cost" in "Program cost" section 
                     * and "Admin" in "Per Person costs" section for the "Total" column. The good thing is that in KDALLALLFY, it does not have "Total" column.  
                      ***************************************************************************************************************************************************/

                    /*
                     * When we choose the KDALLALLFY, the report name will be "KDALLALLFY". KDS=29 means the "WIC" tab in "KDALLALLFY.xls" excel file.
                     */ 
                    if (this.reportName.ToUpper().Equals("KDALLALLFY") && KDS==29)
                    {

                        //If report Time Year is greater than or equal to 2012, we will set "--" value for "Nutrition Services and Administration" in "Program Cost" section and 
                        // "Admin" in "Cost Per Person" section. 
                        if (fiscalYear >= 2012)
                        {
                            //Col 5: "Nutrition Services and Administration" in "Program Cost" section in "WIC" tab of "KDALLALLFY.xls".
                            //col 9: " Admin" in "Cost Per Person" section in "WIC" tab of "KDALLALLFY.xls".  
                            //We will set null value for these two columns. For null cell We will set "--" in the end. 

                            if (col == 5 || col == 9)
                            {
                                upperRangeArray[row1, col] = null;
                            }
                            else
                            {
                                upperRangeArray[row1, col] = cellValue;
                            }
                        }
                        else
                        {
                            upperRangeArray[row1, col] = cellValue;
                        }
                    }
                    else 
                    {
					  upperRangeArray[row1,col] = cellValue;											
                    }
				}
				// put "--" for null cells
				for(int k=0;k<KDAllFYReportCommon.DATA_BLOCK_ROWS;k++)
				{
					for(int j=0;j<elementNumber;j++)
					{
						if(upperRangeArray[k,j]==null) upperRangeArray[k,j]="--";						
					}
				}

				//mamara CER1608
				// put "--" for 0 cells
				for(int it=0;it<KDAllFYReportCommon.DATA_BLOCK_ROWS;it++)
				{
					for(int j=0;j<elementNumber;j++)
					{
						if((this.reportName =="KD1AllFY" && j==8) || ( this.reportName =="KD29cAllFY" && j==6) || (this.reportName=="KD30AllFY" ) || (KDS==2 &&  j==8)||(KDS==41 && j==6)|| KDS==42)						
						{
							if((string)upperRangeArray[it,j]=="0") upperRangeArray[it,j]="--";
							//if((string)lowerRangeArray[i,j]=="0") lowerRangeArray[i,j]="--";
						}
					}
				}
				
				xlw.Worksheets[tabIndex].Cells[value1,1].Value = "FY " + SAArraynew[i].ToString();
				SARange range = xlw.Worksheets[tabIndex].Cells.get_Range(upperDataFirstCellRow,upperDataFirstCellColumn,500,elementNumber);				
				range.Value = upperRangeArray;
				value1 = value1+13;
				upperDataFirstCellRow = upperDataFirstCellRow+13;//To increment the rows to populate next year.
				//In order to clear the Array after one year.
				for(int k=0;k<KDAllFYReportCommon.DATA_BLOCK_ROWS;k++)
				{
					for(int j=0;j<elementNumber;j++)
					{
						upperRangeArray[k,j]= null;					
					}
				}
				//sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,c3,26);
				
				
			}
			//xlw.Worksheets[tabIndex].Cells[timeYearCellRow,timeYearCellColumn].Value = xlw.Worksheets[tabIndex].Cells[timeYearCellRow,timeYearCellColumn].Value.ToString().Replace("$FISCALYEAR$",(reportTime-1).ToString());
			int cutoffCYMonth = ndbQuery.NdbDatabase.CYMonthEnd;
						
			int beginCYMonth = (this.reportTime-1)*100+10;
			this.displayTimeNumber = (cutoffCYMonth/100 - beginCYMonth/100)*12 + (cutoffCYMonth%100) - (beginCYMonth%100) +1;
			if(this.displayTimeNumber>12) this.displayTimeNumber=12;			

			// put the location name
			xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value.ToString().Replace("$LOCATION$",reportLocationName);

			// put the database name
			xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value.ToString().Replace("$DATABASENAME$",lookup.GetDatabaseDisplayText(DataBaseName));

			// put generate time
			xlw.Worksheets[tabIndex].Cells[generateTimeCellRow,generateTimeCellColumn].Value = xlw.Worksheets[tabIndex].Cells[generateTimeCellRow,generateTimeCellColumn].Value.ToString().Replace("$CURRENTTIME$",DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));

			// put report time//need to comment
			//nowxlw.Worksheets[tabIndex].Cells[timeYearCellRow,timeYearCellColumn].Value = xlw.Worksheets[tabIndex].Cells[timeYearCellRow,timeYearCellColumn].Value.ToString().Replace("$FISCALYEAR$",(reportTime-1).ToString());

			// put display time number
			//nowxlw.Worksheets[tabIndex].Cells[displayTimeNumberCellRow,displayTimeNumberCellColumn].Value = xlw.Worksheets[tabIndex].Cells[displayTimeNumberCellRow,displayTimeNumberCellColumn].Value.ToString().Replace("$MONTH$",(displayTimeNumber).ToString());

			//clean up the parameters fields
			for(int i=KDAllFYReportCommon.PARAM_AREA_ROW_START;i<=KDAllFYReportCommon.PARAM_AREA_ROW_END;i++){
				for(int j=KDAllFYReportCommon.PARAM_AREA_COL_START;j<=KDAllFYReportCommon.PARAM_AREA_COL_END;j++){
					SACell cell = xlw.Worksheets[tabIndex].Cells[i,j];
					cell.ClearContents();
				}
			}
			SAPageSetup pagesetup = xlw.Worksheets[tabIndex].PageSetup;
			pagesetup.PrintArea = xlw.Worksheets[tabIndex].Cells.get_Range(1,1,upperDataFirstCellRow,elementNumber+2);							
			pagesetup.CenterFooter = "&8Page &P of &N";
			pagesetup.SetPrintTitleRows(1,5);//For repeating header for each sheet.

            if (this.ReportName == "ARRAWebTR")
            {
                xlw.Worksheets[1].Cells[2, 1].Value = "Web Table Report: ARRA Web Tables Report -- All Programs 1/";

                //clear the last months without have data filled in
                for (int i = (5 + startyear * 13 + 2 + cutoffCYMonth - beginCYMonth + 1); i <= (5 + startyear * 13 + 2 + cutoffCYMonth - beginCYMonth + 1 + 12); i++)
                {
                    for (int j = 1; j <= 12; j++)
                        xlw.Worksheets[tabIndex].Cells[i, j].ClearContents();
                }
            }
		}
        protected void CategorizeFiscalYear(DataSet ds)
		{
			DataTable dt = ds.Tables[0];
			string fiscalYear;

			SAArray.Clear();

			for (int i = 0; i < dt.Rows.Count; i++)
			{
				fiscalYear = dt.Rows[i]["FiscalYear"].ToString();
				if (!SAArray.Contains(fiscalYear))
					SAArray.Add(fiscalYear);
			}
		}
	    
		protected void GetAllFiscalyears(int reportTime)
		{
			SAArraynew.Clear();
           //Comment this line 
		   //Commented by SZheng 
 		 //for (int i = 1989; i < reportTime+1; i++)

		  //Add new line to support the additional report from 1980-1988
		 // Commented by SZheng
            //for (int i=1989;i<reportTime+1;i++)
            for (int i = (ReportName == "ARRAWebTR"? 2009 : 1989); i < reportTime + 1; i++)
			{			
				SAArraynew.Add(i);
			}
		}

		public override SAExcelApplication GenerateWorkBook(){
			//SAExcelApplicationDotNet xlw = new SAExcelApplicationDotNet();
			SAExcelApplication xlApp = new SAExcelApplication();
            //reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".")+"/template/"+this.ReportName+".xls";
            if (ReportName == "ARRAWebTR")
            {
                this.DataBaseName = "PRELOAD";
                reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/KD30AllFY.xlsx";
            }
            else
                reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this.ReportName + ".xlsx";
            
            xlApp.Open(reportTemplatePath,false);
			//xlApp.Worksheets[tabIndex].Name = this.ReportName;
			process(xlApp);
			return xlApp;
		}

	}// end of class KDReport
		
	public class KD3AllFYReport : KDAllFYReport
	{
		int dataColumnNumber = 3;
		int dataRowNumber = 10;
		int jump=0;

		private new void init()
		{

			base.init();
			// build time list
			timeList = "";
			timeNumber = 0;
			
			string cutoffCYMonth = lookup.GetNdbCutOffTime(DataBaseName).ToString();

			if ((Convert.ToInt32(cutoffCYMonth.Substring(4,2))) > 9)
			{
				FiscalYear = Convert.ToInt32(cutoffCYMonth.Substring(0,4)) + 1;
			}
			else{ FiscalYear = Convert.ToInt32(cutoffCYMonth.Substring(0,4));}
            
			//Comment this line to test it 

			startyear = FiscalYear - 1989;

			//startyear=FiscalYear-NdbConstant.DB_EXTENDYEAR; 
				
			reportTime = FiscalYear;
			for ( int t=0; t<=startyear; t++)
			{
				//Comment this line
				//Commented by SZheng 

				timeList += Convert.ToString(1989+t);

				//Add a new line
				//Commented by SZheng 
                //timeList += Convert.ToString(NdbConstant.DB_EXTENDYEAR+t);
				if(startyear >0 ) timeList += ",";
				timeNumber ++;
			}


			//build element list
			// to do: change to dynamic
			elementList = "1715, 1717, 1713, 1714, 1716, 1223, 1230, 1739, 1740, 1743, 1737, 1738, 1226, 1233, 59035, 59036, 1104, 1705, 1258, 1265";
			elementNumber = 20;
			this.formRowMap.Clear();
			formRowMap.Add("1715",0);
			formRowMap.Add("1717",0);
			formRowMap.Add("1713",0);
			formRowMap.Add("1714",1);
			formRowMap.Add("1716",1);
			formRowMap.Add("1223",2);
			formRowMap.Add("1230",2);
			formRowMap.Add("1739",3);
			formRowMap.Add("1740",3);
			formRowMap.Add("1743",3);
			formRowMap.Add("1737",4);
			formRowMap.Add("1738",4);
			formRowMap.Add("1226",5);
			formRowMap.Add("1233",5);
			formRowMap.Add("59035",6);
			formRowMap.Add("59036",6);
			formRowMap.Add("1104",6);
			formRowMap.Add("1705",7);
			formRowMap.Add("1258",8);
			formRowMap.Add("1265",9);
			this.formColumnMap.Clear();
			formColumnMap.Add("1715",0);
			formColumnMap.Add("1717",1);
			formColumnMap.Add("1713",2);
			formColumnMap.Add("1714",0);
			formColumnMap.Add("1716",1);
			formColumnMap.Add("1223",0);
			formColumnMap.Add("1230",1);
			formColumnMap.Add("1739",0);
			formColumnMap.Add("1740",1);
			formColumnMap.Add("1743",2);
			formColumnMap.Add("1737",0);
			formColumnMap.Add("1738",1);
			formColumnMap.Add("1226",0);
			formColumnMap.Add("1233",1);
			formColumnMap.Add("59035",0);
			formColumnMap.Add("59036",1);
			formColumnMap.Add("1104",2);
			formColumnMap.Add("1705",0);
			formColumnMap.Add("1258",0);
			formColumnMap.Add("1265",0);
		}
		public KD3AllFYReport(string _reportName,int _reportTime,string _reportLocation):base( _reportName, _reportTime, _reportLocation)
		{
		}
		public KD3AllFYReport()
		{
		}
		public override void process(SAExcelApplication xlw)
		{
			//initialize base parameters
			init();

			// read in the parameters
			this.titleCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_TITLE_CELL_ROW_ROW,KDAllFYReportCommon.PARAM_TITLE_CELL_ROW_COL].Value.ToString());
			this.titleCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_TITLE_CELL_COL_ROW,KDAllFYReportCommon.PARAM_TITLE_CELL_COL_COL].Value.ToString());
			this.generateTimeCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_GENERATE_TIME_CELL_ROW_ROW,KDAllFYReportCommon.PARAM_GENERATE_TIME_CELL_ROW_COL].Value.ToString());
			this.generateTimeCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_GENERATE_TIME_CELL_COL_ROW,KDAllFYReportCommon.PARAM_GENERATE_TIME_CELL_COL_COL].Value.ToString());
			this.timeYearCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_TIME_YEAR_CELL_ROW_ROW,KDAllFYReportCommon.PARAM_TIME_YEAR_CELL_ROW_COL].Value.ToString());
			this.timeYearCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_TIME_YEAR_CELL_COL_ROW,KDAllFYReportCommon.PARAM_TIME_YEAR_CELL_COL_COL].Value.ToString());
			this.upperDataFirstCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_UPPER_DATA_FIRST_CELL_ROW_ROW,KDAllFYReportCommon.PARAM_UPPER_DATA_FIRST_CELL_ROW_COL].Value.ToString());
			this.upperDataFirstCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_UPPER_DATA_FIRST_CELL_COL_ROW,KDAllFYReportCommon.PARAM_UPPER_DATA_FIRST_CELL_COL_COL].Value.ToString());
			this.lowerDataFirstCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_LOWER_DATA_FIRST_CELL_ROW_ROW,KDAllFYReportCommon.PARAM_LOWER_DATA_FIRST_CELL_ROW_COL].Value.ToString());
			this.lowerDataFirstCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_LOWER_DATA_FIRST_CELL_COL_ROW,KDAllFYReportCommon.PARAM_LOWER_DATA_FIRST_CELL_COL_COL].Value.ToString());

			// put the location name
			xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value.ToString().Replace("$LOCATION$",reportLocationName);
			xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value.ToString().Replace("$DATABASENAME$",lookup.GetDatabaseDisplayText(DataBaseName));


			// put generate time
			xlw.Worksheets[tabIndex].Cells[generateTimeCellRow,generateTimeCellColumn].Value = xlw.Worksheets[tabIndex].Cells[generateTimeCellRow,generateTimeCellColumn].Value.ToString().Replace("$CURRENTTIME$",DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));

			// put report time
			//xlw.Worksheets[tabIndex].Cells[timeYearCellRow,timeYearCellColumn].Value = xlw.Worksheets[tabIndex].Cells[timeYearCellRow,timeYearCellColumn].Value.ToString().Replace("$FISCALYEAR$",(reportTime-1).ToString());

			//retrieve the data
			NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, this.timeList, this.reportLocationId);
			//sqlStatement = ndbQuery.Sql + KDAllFYReportCommon.sqlTemplate;
			sqlStatement = ndbQuery.Sql + @"
				SELECT * FROM @MeasureTime
				ORDER BY FiscalYear asc,IsNull(FiscalQuarter,100),ElementId
			";

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlStatement);
				
			object[,] upperRangeArray = new object[this.dataRowNumber,this.dataColumnNumber];
						
			foreach(DataTable table in ds.Tables)
			{
				for(int rowIndex = 0;rowIndex < table.Rows.Count;rowIndex++) 
				{
					string elementId = table.Rows[rowIndex][table.Columns["ElementId"]].ToString();
					string cellValue = table.Rows[rowIndex][table.Columns["CellValue"]].ToString();
					string fiscalYear = table.Rows[rowIndex][table.Columns["FiscalYear"]].ToString();
					if(!formRowMap.ContainsKey(elementId)||!formColumnMap.ContainsKey(elementId)) continue;
					int row = Convert.ToInt32(formRowMap[elementId].ToString());
					int col = Convert.ToInt32(formColumnMap[elementId].ToString());

					if(rowIndex==0)
					{
						upperRangeArray[row,col] = cellValue;}
					else
					{
						if( rowIndex>0 && (ds.Tables[0].Rows[rowIndex]["FiscalYear"].ToString().Trim()==ds.Tables[0].Rows[rowIndex-1]["FiscalYear"].ToString().Trim()))
						{
							upperRangeArray[row,col] = cellValue;
							upperDataFirstCellRow=7+jump;

							xlw.Worksheets[tabIndex].Cells[upperDataFirstCellRow-1,timeYearCellColumn].Value = "FY " + table.Rows[rowIndex][table.Columns["FiscalYear"]].ToString();
							
							
							
							xlw.Worksheets[tabIndex].Cells[upperDataFirstCellRow,2].Value = "National School Lunch Program";
							xlw.Worksheets[tabIndex].Cells[upperDataFirstCellRow,3].Value = "Total Schools and RCCI's";
							xlw.Worksheets[tabIndex].Cells[upperDataFirstCellRow+1,3].Value = "Schools";
							xlw.Worksheets[tabIndex].Cells[upperDataFirstCellRow+2,3].Value = "Res. Child Care Institutions";
							
							xlw.Worksheets[tabIndex].Cells[upperDataFirstCellRow+3,2].Value = "School Breakfest Program";
							xlw.Worksheets[tabIndex].Cells[upperDataFirstCellRow+3,3].Value = "Total Schools and RCCI's";
							xlw.Worksheets[tabIndex].Cells[upperDataFirstCellRow+4,3].Value = "Schools";
							xlw.Worksheets[tabIndex].Cells[upperDataFirstCellRow+5,3].Value = "Res. Child Care Institutions";

							xlw.Worksheets[tabIndex].Cells[upperDataFirstCellRow+6,2].Value = "Commodity Schools";
							xlw.Worksheets[tabIndex].Cells[upperDataFirstCellRow+6,3].Value = "Commodity Schools";

							xlw.Worksheets[tabIndex].Cells[upperDataFirstCellRow+7,2].Value = "Special Milk Program ";
							xlw.Worksheets[tabIndex].Cells[upperDataFirstCellRow+7,3].Value = "Schools & Res. Child Care Inst.";
							xlw.Worksheets[tabIndex].Cells[upperDataFirstCellRow+8,3].Value = "Non-Res. Child Care Inst.";
							xlw.Worksheets[tabIndex].Cells[upperDataFirstCellRow+9,3].Value = "Summer Camps (July)";
							

							// put "--" for null cells
							for(int i=0;i<this.dataRowNumber;i++)
							{
								for(int j=0;j<this.dataColumnNumber;j++)
								{
									if(  upperRangeArray[i,j]==null ) upperRangeArray[i,j]="--";
								}
							}


							//mamara CER 1608
							// put "--" for 0 cells
							for(int it=0;it<KDAllFYReportCommon.DATA_BLOCK_ROWS;it++)
							{
								for(int j=0;j<elementNumber;j++)
								{
									if((this.reportName =="KD1AllFY" && j==8) || ( this.reportName =="KD29cAllFY" && j==6) || (this.reportName=="KD30AllFY" ) || (KDS==2 &&  j==8)||(KDS==41 && j==6)|| KDS==42)						
									{		
										if((string)upperRangeArray[it,j]=="0") upperRangeArray[it,j]="--";
										//if((string)lowerRangeArray[i,j]=="0") lowerRangeArray[i,j]="--";
									}
								}
							}



							SARange range = xlw.Worksheets[tabIndex].Cells.get_Range(upperDataFirstCellRow,upperDataFirstCellColumn,this.dataRowNumber,this.dataColumnNumber);
							range.Value = upperRangeArray;}

						if( rowIndex>0 && (ds.Tables[0].Rows[rowIndex]["FiscalYear"].ToString().Trim()!=ds.Tables[0].Rows[rowIndex-1]["FiscalYear"].ToString().Trim()))
						{							
							//Clearing out the upperRangeArray 
							for ( int rowc=0; rowc<10;rowc++)
							{
								for (int colc=0;colc<3;colc++)
								{
									upperRangeArray[rowc,colc]=null; 
								}
							}
							jump= jump+11;
							upperRangeArray[row,col] = cellValue;
							
						}
					}

				}
			}

			
			//clean up the parameters fields
			for(int i=KDAllFYReportCommon.PARAM_AREA_ROW_START;i<=KDAllFYReportCommon.PARAM_AREA_ROW_END;i++)
			{
				for(int j=KDAllFYReportCommon.PARAM_AREA_COL_START;j<=KDAllFYReportCommon.PARAM_AREA_COL_END;j++)
				{
					SACell cell = xlw.Worksheets[tabIndex].Cells[i,j];
					cell.ClearContents();
				}
			}
			for ( int i=upperDataFirstCellRow+10;i<=600;i++)
			{
				SACell cell = xlw.Worksheets[tabIndex].Cells[i,7];
				cell.ClearContents();

			}

			SAPageSetup pagesetup = xlw.Worksheets[tabIndex].PageSetup;
			pagesetup.PrintArea = xlw.Worksheets[tabIndex].Cells.get_Range(1,1,upperDataFirstCellRow+11,8);				
			pagesetup.CenterFooter = "&8Page &P of &N";
			pagesetup.SetPrintTitleRows(1,5);//For repeating header for each sheet.
		}

	}

	public class KD21AllFYReport : KDAllFYReport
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
			this.elementNumber = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_ELEMENT_NUMBER_CELL_ROW,KDAllFYReportCommon.PARAM_ELEMENT_NUMBER_CELL_COL].Value.ToString());
			this.titleCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_TITLE_CELL_ROW_ROW,KDAllFYReportCommon.PARAM_TITLE_CELL_ROW_COL].Value.ToString());
			this.titleCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_TITLE_CELL_COL_ROW,KDAllFYReportCommon.PARAM_TITLE_CELL_COL_COL].Value.ToString());
			this.generateTimeCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_GENERATE_TIME_CELL_ROW_ROW,KDAllFYReportCommon.PARAM_GENERATE_TIME_CELL_ROW_COL].Value.ToString());
			this.generateTimeCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_GENERATE_TIME_CELL_COL_ROW,KDAllFYReportCommon.PARAM_GENERATE_TIME_CELL_COL_COL].Value.ToString());
			this.timeYearCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_TIME_YEAR_CELL_ROW_ROW,KDAllFYReportCommon.PARAM_TIME_YEAR_CELL_ROW_COL].Value.ToString());
			this.timeYearCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_TIME_YEAR_CELL_COL_ROW,KDAllFYReportCommon.PARAM_TIME_YEAR_CELL_COL_COL].Value.ToString());
			this.upperDataFirstCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_UPPER_DATA_FIRST_CELL_ROW_ROW,KDAllFYReportCommon.PARAM_UPPER_DATA_FIRST_CELL_ROW_COL].Value.ToString());
			this.upperDataFirstCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_UPPER_DATA_FIRST_CELL_COL_ROW,KDAllFYReportCommon.PARAM_UPPER_DATA_FIRST_CELL_COL_COL].Value.ToString());
			this.lowerDataFirstCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_LOWER_DATA_FIRST_CELL_ROW_ROW,KDAllFYReportCommon.PARAM_LOWER_DATA_FIRST_CELL_ROW_COL].Value.ToString());
			this.lowerDataFirstCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_LOWER_DATA_FIRST_CELL_COL_ROW,KDAllFYReportCommon.PARAM_LOWER_DATA_FIRST_CELL_COL_COL].Value.ToString());
			this.displayTimeNumberCellRow = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_DISPLAY_TIME_NUMBER_CELL_ROW_ROW,KDAllFYReportCommon.PARAM_DISPLAY_TIME_NUMBER_CELL_ROW_COL].Value.ToString());
			this.displayTimeNumberCellColumn = Convert.ToInt32(xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_DISPLAY_TIME_NUMBER_CELL_COL_ROW,KDAllFYReportCommon.PARAM_DISPLAY_TIME_NUMBER_CELL_COL_COL].Value.ToString());

			//build the element list and columnMap
			for(int i=0;i<this.elementNumber;i++)
			{
				string elementId = xlw.Worksheets[tabIndex].Cells[KDAllFYReportCommon.PARAM_ELEMENT_LIST_CELL_ROW,KDAllFYReportCommon.PARAM_ELEMENT_LIST_CELL_COL+i].Value.ToString();
				this.elementList += elementId;
				if(i<this.elementNumber-1) this.elementList += ",";
				formColumnMap.Add(elementId,i);
			}
			//here when state is selected we need to use the else part inorder to show the nonITO sum for State.
			if (Convert.ToInt32(reportLocationId) <= 0 || reportLocationId.Length > 2)//For US, Region or Agency
				PopulateWorksheet(xlw);
			else
			{
				string loc1 = reportLocationId;
				string locationSqlStatment = KDAllFYReportCommon.locationStateSqlTemplate;
				locationSqlStatment = locationSqlStatment.Replace("$LOCATION$", loc1);
				SqlDataReader reader = DataAccess.SqlAccess.ExecuteReader(Ndb8.Common.NdbConfiguration.ConnectionString,CommandType.Text, locationSqlStatment);
				reader.Read();
				reportLocationAbbreviation = reader["LocationName"].ToString();
				reportLocationAbbreviation = (reportLocationAbbreviation == "DOD Army/Air Force")? "DOD Army":reportLocationAbbreviation;
				xlw.Worksheets[1].Name = reportLocationAbbreviation;
				string sheetname = xlw.Worksheets[1].Name;
				DataSet dsnonITO = lookup.GetAgencynonITOList(loc1,Convert.ToString(reportTime));
				int one = dsnonITO.Tables[0].Rows.Count;
				if (one>0)
				{
					reportLocationId = "";
					for (int k=0;k<dsnonITO.Tables[0].Rows.Count;k++)
					{
						reportLocationId += dsnonITO.Tables[0].Rows[k][0].ToString();
						if(k<dsnonITO.Tables[0].Rows.Count-1) reportLocationId += ",";
					}
												
					xlw.Worksheets[tabIndex].ShowGridlines = 0;
					PopulateWorksheetNonITO(xlw);
				}
				else PopulateWorksheet(xlw);
			}


			/*
			 * If selected location is a region, generate worksheets for 
			 * individual states in the region.
			 */
			if (Convert.ToInt32(loc2) < 0)
			{
				/*
				 * Retrieve the region short name and set the region worksheet name to
				 * the region short name.
				 */
				string locationSqlStatment = KDAllFYReportCommon.locationRegionSqlTemplate;
				locationSqlStatment = locationSqlStatment.Replace("$LOCATION$", loc2);
				SqlDataReader reader = DataAccess.SqlAccess.ExecuteReader(Ndb8.Common.NdbConfiguration.ConnectionString,CommandType.Text, locationSqlStatment);
				reader.Read();
				reportLocationAbbreviation = reader["LocationShortname"].ToString();
				xlw.Worksheets[1].Name = reportLocationAbbreviation + " Total";
				
				//Created to get the non ITO Region total
				DataSet dsRegnonITO = lookup.GetAgencynonITOListx(loc2,Convert.ToString(reportTime));
				reportLocationId = "";
				for (int k=0;k<dsRegnonITO.Tables[0].Rows.Count;k++)
				{
					reportLocationId += dsRegnonITO.Tables[0].Rows[k][0].ToString();
					if(k<dsRegnonITO.Tables[0].Rows.Count-1) reportLocationId += ",";
				}
				if (reportLocationId != "")
				{	
					xlw.Worksheets[1].Copy();
					tabIndex++;	
					for(int ii=6; ii<=599;ii++)
					{
						for(int jj=2;jj<=11;jj++)
						{
							SACell cell = xlw.Worksheets[tabIndex].Cells[ii,jj];
							cell.ClearContents();
						}
					}
									
					xlw.Worksheets[tabIndex].Name = reportLocationAbbreviation + " SA";
					xlw.Worksheets[tabIndex].ShowGridlines = 0;
					PopulateWorksheetNonITORegTotal(xlw);//Since nonITO has separate sqlStatement with group by.
				}
				//Created to get the ITO Region Total
				
				DataSet dsRegITO = lookup.GetITOListx(loc2,Convert.ToString(reportTime));
				reportLocationId = "";
				for (int k=0;k<dsRegITO.Tables[0].Rows.Count;k++)
				{
					reportLocationId += dsRegITO.Tables[0].Rows[k][0].ToString();
					if(k<dsRegITO.Tables[0].Rows.Count-1) reportLocationId += ",";
				}

				if (reportLocationId != "")				
				{
					xlw.Worksheets[1].Copy();
					tabIndex++;
					for(int ii=6;ii<=599;ii++)
					{
						for(int jj=2;jj<=11;jj++)
						{
							SACell cell = xlw.Worksheets[tabIndex].Cells[ii,jj];
							cell.ClearContents();
						}
					}
				
					xlw.Worksheets[tabIndex].Name = reportLocationAbbreviation + " ITO";
					xlw.Worksheets[tabIndex].ShowGridlines = 0;
					PopulateWorksheetNonITORegTotal(xlw);//Since nonITO has separate sqlStatement with group by.
				}
				/*
				 * Loop thru individual states in the region and generate a worksheet
				 * for each state.
				 */
				
				DataSet dsState = lookup.GetStateList(Convert.ToInt32(loc2));
				for (int i=0; i<dsState.Tables[0].Rows.Count; i++)
				{
					DataSet dsnonITO = lookup.GetAgencynonITOListx(dsState.Tables[0].Rows[i][0].ToString(),Convert.ToString(reportTime));
					reportLocationId = "";
					for (int k=0;k<dsnonITO.Tables[0].Rows.Count;k++)
					{
						reportLocationId += dsnonITO.Tables[0].Rows[k][0].ToString();
						if(k<dsnonITO.Tables[0].Rows.Count-1) reportLocationId += ",";
					}
					if (reportLocationId != "")		
					{
						xlw.Worksheets[1].Copy();

						tabIndex++;
						for(int ii=6;ii<=599;ii++)
						{
							for(int jj=2;jj<=11;jj++)
							{
								SACell cell = xlw.Worksheets[tabIndex].Cells[ii,jj];
								cell.ClearContents();
							}
						}
						//reportLocationId = dsState.Tables[0].Rows[i][0].ToString();
						reportLocationName = dsState.Tables[0].Rows[i][1].ToString();
						reportLocationAbbreviation = dsState.Tables[0].Rows[i][2].ToString();
						xlw.Worksheets[tabIndex].Name = reportLocationAbbreviation;
						xlw.Worksheets[tabIndex].ShowGridlines = 0;
						PopulateWorksheetNonITO(xlw);//Since nonITO has separate sqlStatement with group by.
					}
				}

				for (int i=0;i<dsState.Tables[0].Rows.Count;i++)
				{
					DataSet dsITO = lookup.GetITOListx(dsState.Tables[0].Rows[i][0].ToString(),Convert.ToString(reportTime));
					for (int j=0;j<dsITO.Tables[0].Rows.Count;j++)
					{
						reportLocationId = dsITO.Tables[0].Rows[j][0].ToString();
						if (reportLocationId != "")	
						{
							xlw.Worksheets[1].Copy();
							tabIndex++;
							for(int ii=6;ii<=599;ii++)
							{
								for(int jj=2;jj<=11;jj++)
								{
									SACell cell = xlw.Worksheets[tabIndex].Cells[ii,jj];
									cell.ClearContents();
								}
							}
							reportLocationAbbreviation = dsITO.Tables[0].Rows[j][0].ToString();
							xlw.Worksheets[tabIndex].Name = reportLocationAbbreviation;
						
							string sqlITOname = KDAllFYReportCommon.sqlITOname;
							sqlITOname = sqlITOname.Replace("$AgencyId$","'" + reportLocationId + "'");
							SqlDataReader reader1 = DataAccess.SqlAccess.ExecuteReader(Ndb8.Common.NdbConfiguration.ConnectionString,CommandType.Text, sqlITOname);
							reader1.Read();
							ITOname = reader1["NAME"].ToString();
							reportLocationName = ITOname;//To give the ITO name to the ITO in the place of $Location$

							xlw.Worksheets[tabIndex].ShowGridlines = 0;
							PopulateWorksheet(xlw); 
						}
					}
				}
			}
			else if ((Convert.ToInt32(loc2) > 0) && loc2.Length < 3)//For state if ITO
			{
				DataSet dsITO = lookup.GetITOListx(loc2,Convert.ToString(reportTime));
				for (int j=0;j<dsITO.Tables[0].Rows.Count;j++)
				{
					reportLocationId = dsITO.Tables[0].Rows[j][0].ToString();
					if (reportLocationId != "")	
					{
						xlw.Worksheets[1].Copy();
						tabIndex++;
						for(int ii=6;ii<=599;ii++)
						{
							for(int jj=2;jj<=11;jj++)
							{
								SACell cell = xlw.Worksheets[tabIndex].Cells[ii,jj];
								cell.ClearContents();
							}
						}
						
						reportLocationAbbreviation = dsITO.Tables[0].Rows[j][0].ToString();
						xlw.Worksheets[tabIndex].Name = reportLocationAbbreviation;

						string sqlITOname = KDAllFYReportCommon.sqlITOname;
						sqlITOname = sqlITOname.Replace("$AgencyId$","'" + reportLocationId + "'");
						SqlDataReader reader = DataAccess.SqlAccess.ExecuteReader(Ndb8.Common.NdbConfiguration.ConnectionString,CommandType.Text, sqlITOname);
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
			
			upperDataFirstCellRow = 7;	//reset
			value1 = 6;
				
			//retrieve the data
			NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, this.timeList, reportLocationId);
			sqlStatement = ndbQuery.Sql + KDAllFYReportCommon.sqlTemplate;
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlStatement);
			CategorizeFiscalYear(ds);

			object[,] upperRangeArray = new object[KDAllFYReportCommon.DATA_BLOCK_ROWS,elementNumber];
			int one =  SAArray.Count;
			GetAllFiscalyears(reportTime);
			for (int i = 0; i < startyear+1; i++)
			{
				ds.Tables[0].DefaultView.RowFilter = "FiscalYear = '" + SAArraynew[i].ToString() + "'";
				dv = ds.Tables[0].DefaultView;
				foreach (DataRowView row in dv)
				{
					string elementId = row["ElementId"].ToString();
					string cellValue = row["CellValue"].ToString();
					string timeId = row["TimeId"].ToString();
					string fiscalYear1 = row["FiscalYear"].ToString();
					fiscalYear = Convert.ToInt32(fiscalYear1);
					if(!formRowMap.ContainsKey(timeId)||!formColumnMap.ContainsKey(elementId)) continue;
					row1 = Convert.ToInt32(formRowMap[timeId].ToString());
					col = Convert.ToInt32(formColumnMap[elementId].ToString());

                    /*********************************************************************************************************************************************************
                     * CR1897: Beginning with FY 2012, set "--" value ofr "monthly NSA costs" in "Program Cost" section and "Admin" in "Per Person Costs" section*  
                     * KD21 report does not display the values of "Nutrition Services and Administration" in "Program Cost" section and "Admin" in "Per Person 
                     * Costs" section Starting from FY2012 for each month. However, it will display  the value in the database ofr "monthly NSA costs" in "Program Cost" section 
                     * and "Admin" in "Per Person Costs" section for the "Total" column. The good thing is that in KD21ALLFY report, it does not have "Total" column. 
                     *               
                     ***********************************************************************************************************************************************************/

                    //If report Time year is greater than or equal to 2012, we will set "--" value ofr "Nutrition Services and Administration" in "Program Cost" section and 
                    // "Admin" in "Cost Per Person" section for report time year.

                    if (fiscalYear >= 2012)
                    {
                        //Col 5: "Nutrition Services and Administration" in "Program Cost" section in "KD21ALLFY.xls" excel file. 
                        //col 9: "Admin" in "Cost Per Person" section in "KD21ALLFY.xls" excel file. 
                        //we will set null value for these two columns and for null cell we will set "--" in the end. 
                        if (col == 5 || col == 9)
                        {
                            upperRangeArray[row1, col] = null;
                        }
                        else
                        {
                            upperRangeArray[row1, col] = cellValue;
                        }
                    }
                    else
                    {
                        upperRangeArray[row1, col] = cellValue;
                    }
				}
				// put "--" for null cells
				for(int k=0;k<KDAllFYReportCommon.DATA_BLOCK_ROWS;k++)
				{
					for(int j=0;j<elementNumber;j++)
					{
						if(upperRangeArray[k,j]==null) upperRangeArray[k,j]="--";						
					}
				}


				//mamara CER 1608
				// put "--" for 0 cells
				for(int it=0;it<KDAllFYReportCommon.DATA_BLOCK_ROWS;it++)
				{
					for(int j=0;j<elementNumber;j++)
					{
						if((this.reportName =="KD1AllFY" && j==8) || ( this.reportName =="KD29cAllFY" && j==6) || (this.reportName=="KD30AllFY" ) || (KDS==2 &&  j==8)||(KDS==41 && j==6)|| KDS==42)						
						{						
							if((string)upperRangeArray[it,j]=="0") upperRangeArray[it,j]="--";
							//if((string)lowerRangeArray[i,j]=="0") lowerRangeArray[i,j]="--";
						}
					}
				}
				


				xlw.Worksheets[tabIndex].Cells[value1,1].Value = "FY " + SAArraynew[i].ToString();
				SARange range = xlw.Worksheets[tabIndex].Cells.get_Range(upperDataFirstCellRow,upperDataFirstCellColumn,500,elementNumber);				
				range.Value = upperRangeArray;
				value1 = value1+13;
				upperDataFirstCellRow = upperDataFirstCellRow+13;//To increment the rows to populate next year.

				//In order to clear the Array after one year.
				for(int k=0;k<KDAllFYReportCommon.DATA_BLOCK_ROWS;k++)
				{
					for(int j=0;j<elementNumber;j++)
					{
						upperRangeArray[k,j]= null;					
					}
				}
				//sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,c3,26);
				
				
			}
			
			int cutoffCYMonth = ndbQuery.NdbDatabase.CYMonthEnd;
			int beginCYMonth = (this.reportTime-1)*100+10;
			this.displayTimeNumber = (cutoffCYMonth/100 - beginCYMonth/100)*12 + (cutoffCYMonth%100) - (beginCYMonth%100) +1;
			if(this.displayTimeNumber>12) this.displayTimeNumber=12;
			// put the location name
			xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value.ToString().Replace("$LOCATION$",reportLocationName);

			// put the database name
			xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value.ToString().Replace("$DATABASENAME$",lookup.GetDatabaseDisplayText(DataBaseName));

			// put generate time
			xlw.Worksheets[tabIndex].Cells[generateTimeCellRow,generateTimeCellColumn].Value = xlw.Worksheets[tabIndex].Cells[generateTimeCellRow,generateTimeCellColumn].Value.ToString().Replace("$CURRENTTIME$",DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));			

			//clean up the parameters fields
			for(int i=KDAllFYReportCommon.PARAM_AREA_ROW_START;i<=KDAllFYReportCommon.PARAM_AREA_ROW_END;i++)
			{
				for(int j=KDAllFYReportCommon.PARAM_AREA_COL_START;j<=KDAllFYReportCommon.PARAM_AREA_COL_END;j++)
				{
					SACell cell = xlw.Worksheets[tabIndex].Cells[i,j];
					cell.ClearContents();
				}
			}
			SAPageSetup pagesetup = xlw.Worksheets[tabIndex].PageSetup;
			pagesetup.PrintArea = xlw.Worksheets[tabIndex].Cells.get_Range(1,1,upperDataFirstCellRow,elementNumber+1);				
			pagesetup.CenterFooter = "&8Page &P of &N";
			pagesetup.SetPrintTitleRows(1,5);//For repeating header for each sheet.
		}
		
	
		private void PopulateWorksheetNonITO(SAExcelApplication xlw)
		{
			upperDataFirstCellRow = 7;
			value1 = 6;
			//retrieve the data
			NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, this.timeList, reportLocationId);
			sqlStatement = ndbQuery.Sql + KDAllFYReportCommon.sqlTemplateKd21;
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlStatement);
			CategorizeFiscalYear(ds);

			object[,] upperRangeArray = new object[KDAllFYReportCommon.DATA_BLOCK_ROWS,elementNumber];
			int one =  SAArray.Count;
			GetAllFiscalyears(reportTime);
			for (int i = 0; i < startyear+1; i++)
			{
				ds.Tables[0].DefaultView.RowFilter = "FiscalYear = '" + SAArraynew[i].ToString() + "'";
				dv = ds.Tables[0].DefaultView;
				foreach (DataRowView row in dv)
				{
					string elementId = row["ElementId"].ToString();
					string cellValue = row["CellValue"].ToString();
					string timeId = row["TimeId"].ToString();
					string fiscalYear1 = row["FiscalYear"].ToString();
					fiscalYear = Convert.ToInt32(fiscalYear1);
					if(!formRowMap.ContainsKey(timeId)||!formColumnMap.ContainsKey(elementId)) continue;
					row1 = Convert.ToInt32(formRowMap[timeId].ToString());
					col = Convert.ToInt32(formColumnMap[elementId].ToString());

                    /****************************************************************************************************************************************************
                     * CR1897: Beginning with FY 2012, set "--" value for "monthly NSA costs" in "Program Cost" section and "Admin" in "Per Person Costs" section*  
                     * KD21 report will set "--" value for "Nutrition Services and Administration" in "Program Cost" section  and "Admin" in "Cost Per Person" Starting 
                     * from FY2012 for each month. However, it will display the value in the database for "monthly NSA costs" in "Program Cost" section and "Admin" in 
                     * "Per Person Costs" section for the "Total" column. The good thing is that in KD21ALLFY, it does not have "Total" column.
                     *                      
                     *****************************************************************************************************************************************************/

                    //If report Time Year is greater than or equal to 2012, we will set "--" value for "Nutrition Services and Administration" in "Program Cost" section and 
                    // "Admin" in "Cost Per Person" section in the report time year. 

                    if (fiscalYear >= 2012)
                    {
                        //Col 5: "Nutrition Services and Administration" in  "Program Cost" section in "KD21ALLFY.xls" excel file.
                        //col 9: "Admin" in "Cost Per Person" section in "KD21ALLFY.xls" excel file. 
                        //We will set null value for these two columns. For null cell we will set "--" in the end.
                        if (col == 5 || col == 9)
                        {
                            upperRangeArray[row1, col] = null;
                        }
                        else
                        {
                            upperRangeArray[row1, col] = cellValue;
                        }
                    }
                   
                    else
                    {
                        upperRangeArray[row1, col] = cellValue;
                    }										
				}
				// put "--" for null cells
				for(int k=0;k<KDAllFYReportCommon.DATA_BLOCK_ROWS;k++)
				{
					for(int j=0;j<elementNumber;j++)
					{
						if(upperRangeArray[k,j]==null) upperRangeArray[k,j]="--";						
					}
				}


				//mamara CER 1608
				// put "--" for 0 cells
				for(int it=0;it<KDAllFYReportCommon.DATA_BLOCK_ROWS;it++)
				{
					for(int j=0;j<elementNumber;j++)
					{
						if((this.reportName =="KD1AllFY" && j==8) || ( this.reportName =="KD29cAllFY" && j==6) || (this.reportName=="KD30AllFY" ) || (KDS==2 &&  j==8)||(KDS==41 && j==6)|| KDS==42)						
						{
							if((string)upperRangeArray[it,j]=="0") upperRangeArray[it,j]="--";
							//if((string)lowerRangeArray[i,j]=="0") lowerRangeArray[i,j]="--";
						}
					}
				}

				xlw.Worksheets[tabIndex].Cells[value1,1].Value = "FY " + SAArraynew[i].ToString();
				SARange range = xlw.Worksheets[tabIndex].Cells.get_Range(upperDataFirstCellRow,upperDataFirstCellColumn,500,elementNumber);				
				range.Value = upperRangeArray;
				value1 = value1+13;
				upperDataFirstCellRow = upperDataFirstCellRow+13;//To increment the rows to populate next year.
				//In order to clear the Array after one year.
				for(int k=0;k<KDAllFYReportCommon.DATA_BLOCK_ROWS;k++)
				{
					for(int j=0;j<elementNumber;j++)
					{
						upperRangeArray[k,j]= null;					
					}
				}
				//sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,c3,26);
				
			}
			
			int cutoffCYMonth = ndbQuery.NdbDatabase.CYMonthEnd;
			int beginCYMonth = (this.reportTime-1)*100+10;
			this.displayTimeNumber = (cutoffCYMonth/100 - beginCYMonth/100)*12 + (cutoffCYMonth%100) - (beginCYMonth%100) +1;
			if(this.displayTimeNumber>12) this.displayTimeNumber=12;
			// put the location name
			xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value.ToString().Replace("$LOCATION$",reportLocationName);

			// put the database name
			xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value.ToString().Replace("$DATABASENAME$",lookup.GetDatabaseDisplayText(DataBaseName));

			// put generate time
			xlw.Worksheets[tabIndex].Cells[generateTimeCellRow,generateTimeCellColumn].Value = xlw.Worksheets[tabIndex].Cells[generateTimeCellRow,generateTimeCellColumn].Value.ToString().Replace("$CURRENTTIME$",DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			
			//clean up the parameters fields
			for(int i=KDAllFYReportCommon.PARAM_AREA_ROW_START;i<=KDAllFYReportCommon.PARAM_AREA_ROW_END;i++)
			{
				for(int j=KDAllFYReportCommon.PARAM_AREA_COL_START;j<=KDAllFYReportCommon.PARAM_AREA_COL_END;j++)
				{
					SACell cell = xlw.Worksheets[tabIndex].Cells[i,j];
					cell.ClearContents();
				}
			}
			SAPageSetup pagesetup = xlw.Worksheets[tabIndex].PageSetup;
			pagesetup.PrintArea = xlw.Worksheets[tabIndex].Cells.get_Range(1,1,upperDataFirstCellRow,elementNumber+1);				
			pagesetup.CenterFooter = "&8Page &P of &N";
			pagesetup.SetPrintTitleRows(1,5);//For repeating header for each sheet.

		}

		
		private void PopulateWorksheetNonITORegTotal(SAExcelApplication xlw)
		{
			upperDataFirstCellRow = 7;
			value1 = 6;
			//retrieve the data
			NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, this.timeList, reportLocationId);
			sqlStatement = ndbQuery.Sql + KDAllFYReportCommon.sqlTemplateKd21RegnonITO;
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlStatement);
			CategorizeFiscalYear(ds);
			object[,] upperRangeArray = new object[KDAllFYReportCommon.DATA_BLOCK_ROWS,elementNumber];
			int one =  SAArray.Count;
			GetAllFiscalyears(reportTime);
			for (int i = 0; i < startyear+1; i++)
			{
				ds.Tables[0].DefaultView.RowFilter = "FiscalYear = '" + SAArraynew[i].ToString() + "'";
				dv = ds.Tables[0].DefaultView;
				foreach (DataRowView row in dv)
				{
					string elementId = row["ElementId"].ToString();
					string cellValue = row["CellValue"].ToString();
					string timeId = row["TimeId"].ToString();
					string fiscalYear1 = row["FiscalYear"].ToString();
					fiscalYear = Convert.ToInt32(fiscalYear1);
					if(!formRowMap.ContainsKey(timeId)||!formColumnMap.ContainsKey(elementId)) continue;
					row1 = Convert.ToInt32(formRowMap[timeId].ToString());
					col = Convert.ToInt32(formColumnMap[elementId].ToString());

                    /**************************************************************************************************************************************************
                     * CR1897: Beginning with FY 2012, set "--" value for "monthly NSA costs" in "Program Cost" Section and "Admin" in "per person costs" section*  
                     * KD21 report will display "--" value for "Nutrition Services and Administration" in  "Program Cost" section and "Admin" in "Cost Per
                     * Person" section Starting from FY2012 for each month. However, it will display the value in the database for "monthly NSA costs" in "Program Cost" 
                     * Section and "Admin" in "per person costs" for the "Total" column. The good thing is that in KD21ALLFY it does not have "Total" column. 
                     *                      
                    ****************************************************************************************************************************************************/

                    //If report Time year is greater than or equal to 2012, we will set "--" value for "Nutrition Services and Administration" in "Program Cost" section and 
                    // "Admin" in "Cost Per Person" section in the report time year.
                    if (fiscalYear >= 2012)
                    {
                        //Col 5: "Nutrition Services and Administration" in "Program Cost" section in "KD21ALLFY.xls" excel file. 
                        //col 9: "Admin" in "Cost Per Person" section in "KD21ALLFY.xls" excel file. 
                        //We will set null value for these two columns. For null cell we will set "--"  in  the end.

                        if (col == 5 || col == 9)
                        {
                            upperRangeArray[row1, col] = null;
                        }
                        else
                        {
                            upperRangeArray[row1, col] = cellValue;
                        }
                    }
                   
                    else
                    {
                        upperRangeArray[row1, col] = cellValue;
                    }										
				}
				
				
				// put "--" for null cells
				for(int k=0;k<KDAllFYReportCommon.DATA_BLOCK_ROWS;k++)
				{
					for(int j=0;j<elementNumber;j++)
					{
						if(upperRangeArray[k,j]==null) upperRangeArray[k,j]="--";						
					}
				}

				//mamara CER 1608
				// put "--" for 0 cells
				for(int it=0;it<KDAllFYReportCommon.DATA_BLOCK_ROWS;it++)
				{
					for(int j=0;j<elementNumber;j++)
					{
						if((this.reportName =="KD1AllFY" && j==8) || ( this.reportName =="KD29cAllFY" && j==6) || (this.reportName=="KD30AllFY" ) || (KDS==2 &&  j==8)||(KDS==41 && j==6)|| KDS==42)						
						{
							if((string)upperRangeArray[it,j]=="0") upperRangeArray[it,j]="--";
							//if((string)lowerRangeArray[i,j]=="0") lowerRangeArray[i,j]="--";
						}
					}
				}

				xlw.Worksheets[tabIndex].Cells[value1,1].Value = "FY " + SAArraynew[i].ToString();
				SARange range = xlw.Worksheets[tabIndex].Cells.get_Range(upperDataFirstCellRow,upperDataFirstCellColumn,500,elementNumber);				
				range.Value = upperRangeArray;
				value1 = value1+13;
				upperDataFirstCellRow = upperDataFirstCellRow+13;//To increment the rows to populate next year.
				//In order to clear the Array after one year.
				for(int k=0;k<KDAllFYReportCommon.DATA_BLOCK_ROWS;k++)
				{
					for(int j=0;j<elementNumber;j++)
					{
						upperRangeArray[k,j]= null;					
					}
				}
				//sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,c3,26);
				
				
			}

			int cutoffCYMonth = ndbQuery.NdbDatabase.CYMonthEnd;
			int beginCYMonth = (this.reportTime-1)*100+10;
			this.displayTimeNumber = (cutoffCYMonth/100 - beginCYMonth/100)*12 + (cutoffCYMonth%100) - (beginCYMonth%100) +1;
			if(this.displayTimeNumber>12) this.displayTimeNumber=12;
			// put the location name
			xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value.ToString().Replace("$LOCATION$",reportLocationName);

			// put the database name
			xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value.ToString().Replace("$DATABASENAME$",lookup.GetDatabaseDisplayText(DataBaseName));

			// put generate time
			xlw.Worksheets[tabIndex].Cells[generateTimeCellRow,generateTimeCellColumn].Value = xlw.Worksheets[tabIndex].Cells[generateTimeCellRow,generateTimeCellColumn].Value.ToString().Replace("$CURRENTTIME$",DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
		

			//clean up the parameters fields
			for(int i=KDAllFYReportCommon.PARAM_AREA_ROW_START;i<=KDAllFYReportCommon.PARAM_AREA_ROW_END;i++)
			{
				for(int j=KDAllFYReportCommon.PARAM_AREA_COL_START;j<=KDAllFYReportCommon.PARAM_AREA_COL_END;j++)
				{
					SACell cell = xlw.Worksheets[tabIndex].Cells[i,j];
					cell.ClearContents();
				}
			}
			SAPageSetup pagesetup = xlw.Worksheets[tabIndex].PageSetup;
			pagesetup.PrintArea = xlw.Worksheets[tabIndex].Cells.get_Range(1,1,upperDataFirstCellRow,elementNumber+1);				
			pagesetup.CenterFooter = "&8Page &P of &N";
			pagesetup.SetPrintTitleRows(1,5);//For repeating header for each sheet.

			
		}

	}

	/// <summary>
	/// The class is created by Francis Zhu on Sept.11 2007 to complete the CER1421
	/// The CER is about making the column of Admin.Expenses in KD22 (CSFP) and KD23(FDPIR) look consistently, meaning 
	/// that, if the fiscal year is complete, list only the total in September row of that year without any data in other quarter, and,
	/// if the fiscal year is imcomplete, list all the data in its corresponding month.
	/// </summary>
	public class KD23AllFYReport : KDAllFYReport
	{
		public KD23AllFYReport()
		{
		}
		public override void process(SAExcelApplication xlw)
		{	
			base.process(xlw);
			UpdateKD23AllFY(xlw);
		}
		
		public void UpdateKD23AllFY(SAExcelApplication xlw)
		{			
			int rowNum = 12;
			int colNum = 1;
			int counter = 0;
			double totalNum;

			int beginningYear = 1989;
            			
			object[,] cleanRangeArray = new object[rowNum,colNum];
			
			for(int i = 0; i < rowNum; i++)
			{
				for(int j = 0;j < colNum; j++)
				{
					cleanRangeArray[i,j]="--";					
				}
			}
			
			for (int i = 0; i < startyear + 1; i++)
			{	
				if (isCompleteFY(beginningYear+i))
				{
					totalNum = getTotal(xlw, 9+rowNum*i+counter);
					xlw.Worksheets[tabIndex].Cells.get_Range(7+rowNum*i+counter,6,rowNum,colNum).Value = cleanRangeArray;
					xlw.Worksheets[tabIndex].Cells[18+rowNum*i+counter,6].Value = totalNum ;
				}
				counter = counter + 1;
			}
				
		}

		private double getTotal(SAExcelApplication xlw, int startRow)
		{
			double totalAmount, firstQtr, secondQtr, thirdQtr, fourthQtr;
			string firstQtrData = xlw.Worksheets[tabIndex].Cells[startRow,6].Value.ToString();
			string secondQtrData = xlw.Worksheets[tabIndex].Cells[startRow+3,6].Value.ToString();
			string thirdQtrData = xlw.Worksheets[tabIndex].Cells[startRow+6,6].Value.ToString();
			string fourthQtrData = xlw.Worksheets[tabIndex].Cells[startRow+9,6].Value.ToString();
			double.TryParse(firstQtrData, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.CurrentCulture, out firstQtr);
			double.TryParse(secondQtrData, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.CurrentCulture, out secondQtr);
			double.TryParse(thirdQtrData, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.CurrentCulture, out thirdQtr);
			double.TryParse(fourthQtrData, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.CurrentCulture, out fourthQtr);
			
			
			totalAmount = firstQtr + secondQtr + thirdQtr + fourthQtr;

			return totalAmount;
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

	public class KDALLAllFYCoverSheet : KDAllFYReport
	{
		public KDALLAllFYCoverSheet(string _reportName,int _reportTime,string _reportLocation):base( _reportName, _reportTime, _reportLocation){
			titleCellRow = 8;
			titleCellColumn = 1;
			generateTimeCellRow = 9;
			generateTimeCellColumn = 1;
			timeYearCellRow = 10;
			timeYearCellColumn = 1;
		}
		public override void process(SAExcelApplication xlw){
			init();
			// put the location name
			xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value.ToString().Replace("$LOCATION$",reportLocationName);
			//need to be modified
			xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value.ToString().Replace("$FISCALYEAR$",reportTime.ToString());

			xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value = xlw.Worksheets[tabIndex].Cells[titleCellRow,titleCellColumn].Value.ToString().Replace("$LASTFISCALYEAR$","1989");

			// put generate time
			xlw.Worksheets[tabIndex].Cells[generateTimeCellRow,generateTimeCellColumn].Value = xlw.Worksheets[tabIndex].Cells[generateTimeCellRow,generateTimeCellColumn].Value.ToString().Replace("$CURRENTTIME$",DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));

			// put the database name
			xlw.Worksheets[tabIndex].Cells[generateTimeCellRow,generateTimeCellColumn].Value = xlw.Worksheets[tabIndex].Cells[generateTimeCellRow,generateTimeCellColumn].Value.ToString().Replace("$DATABASENAME$",lookup.GetDatabaseDisplayText(DataBaseName));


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
			xlw.Worksheets[tabIndex].Cells[timeYearCellRow,timeYearCellColumn].Value = xlw.Worksheets[tabIndex].Cells[timeYearCellRow,timeYearCellColumn].Value.ToString().Replace("$CURRENTMONTH$",EndMonth);
		}
	}

	public class KDALLAllFYReport:NdbReport{
		struct WorkSheet {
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

		void init(){
			reportName = ReportName;
			reportLocationId = LocationIn.Replace(",","");
			reportTime = 0;

			//this.reportTemplatePath = pageBase+"/template/"+this.reportName+".xls";
			this.reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".")+"/template/"+this.reportName+".xlsx";
			this.reportLocationName = KDAllFYReport.getLocationName(reportLocationId);
                this.worksheetNumber = 44;
                this.worksheets = new WorkSheet[worksheetNumber];
                worksheets[0].name = "KDALLAllFY"; worksheets[0].type = "cover"; worksheets[0].tabIndex = 1;
                worksheets[1].name = "Toc"; worksheets[1].type = "static"; worksheets[1].tabIndex = 2;
                worksheets[2].name = "KD1AllFY"; worksheets[2].type = "data"; worksheets[2].tabIndex = 3;
                worksheets[3].name = "KD2AllFY"; worksheets[3].type = "data"; worksheets[3].tabIndex = 4;
                worksheets[4].name = "KD2aAllFY"; worksheets[4].type = "data"; worksheets[4].tabIndex = 5;
                worksheets[5].name = "KD3AllFY"; worksheets[5].type = "data"; worksheets[5].tabIndex = 6;
                worksheets[6].name = "KD4AllFY"; worksheets[6].type = "data"; worksheets[6].tabIndex = 7;
                worksheets[7].name = "KD5AllFY"; worksheets[7].type = "data"; worksheets[7].tabIndex = 8;
                worksheets[8].name = "KD6AllFY"; worksheets[8].type = "data"; worksheets[8].tabIndex = 9;
                worksheets[9].name = "KD7AllFY"; worksheets[9].type = "data"; worksheets[9].tabIndex = 10;
                worksheets[10].name = "KD8AllFY"; worksheets[10].type = "data"; worksheets[10].tabIndex = 11;
                worksheets[11].name = "KD9AllFY"; worksheets[11].type = "data"; worksheets[11].tabIndex = 12;
                worksheets[12].name = "KD10AllFY"; worksheets[12].type = "data"; worksheets[12].tabIndex = 13;
                worksheets[13].name = "KD11AllFY"; worksheets[13].type = "data"; worksheets[13].tabIndex = 14;
                worksheets[14].name = "KD12AllFY"; worksheets[14].type = "data"; worksheets[14].tabIndex = 15;
                worksheets[15].name = "KD13aAllFY"; worksheets[15].type = "data"; worksheets[15].tabIndex = 16;
                worksheets[16].name = "KD13bAllFY"; worksheets[16].type = "data"; worksheets[16].tabIndex = 17;
                worksheets[17].name = "KD13cAllFY"; worksheets[17].type = "data"; worksheets[17].tabIndex = 18;
                worksheets[18].name = "KD13dAllFY"; worksheets[18].type = "data"; worksheets[18].tabIndex = 19;
                worksheets[19].name = "KD14AllFY"; worksheets[19].type = "data"; worksheets[19].tabIndex = 20;
                worksheets[20].name = "KD15aAllFY"; worksheets[20].type = "data"; worksheets[20].tabIndex = 21;
                worksheets[21].name = "KD15bAllFY"; worksheets[21].type = "data"; worksheets[21].tabIndex = 22;
                worksheets[22].name = "KD15cAllFY"; worksheets[22].type = "data"; worksheets[22].tabIndex = 23;
                worksheets[23].name = "KD15dAllFY"; worksheets[23].type = "data"; worksheets[23].tabIndex = 24;
                worksheets[24].name = "KD16allFY"; worksheets[24].type = "data"; worksheets[24].tabIndex = 25;
                worksheets[25].name = "KD16bAllFY"; worksheets[25].type = "data"; worksheets[25].tabIndex = 26;
                worksheets[26].name = "KD17AllFY"; worksheets[26].type = "data"; worksheets[26].tabIndex = 27;
                worksheets[27].name = "KD18AllFY"; worksheets[27].type = "data"; worksheets[27].tabIndex = 28;
                worksheets[28].name = "KD19AllFY"; worksheets[28].type = "data"; worksheets[28].tabIndex = 29;
                worksheets[29].name = "KD20AllFY"; worksheets[29].type = "data"; worksheets[29].tabIndex = 30;
                worksheets[30].name = "KD21AllFY"; worksheets[30].type = "data"; worksheets[30].tabIndex = 31;
                worksheets[31].name = "KD22AllFY"; worksheets[31].type = "data"; worksheets[31].tabIndex = 32;
                worksheets[33].name = "KD23AllFY"; worksheets[33].type = "data"; worksheets[33].tabIndex = 33;
                worksheets[34].name = "KD25aAllFY"; worksheets[34].type = "data"; worksheets[34].tabIndex = 34;
                worksheets[35].name = "KD25bAllFY"; worksheets[35].type = "data"; worksheets[35].tabIndex = 35;
                worksheets[36].name = "KD26AllFY"; worksheets[36].type = "data"; worksheets[36].tabIndex = 36;
                worksheets[37].name = "KD27aAllFY"; worksheets[37].type = "data"; worksheets[37].tabIndex = 37;
                worksheets[38].name = "KD27bAllFY"; worksheets[38].type = "data"; worksheets[38].tabIndex = 38;
                worksheets[39].name = "KD28AllFY"; worksheets[39].type = "data"; worksheets[39].tabIndex = 39;
                worksheets[40].name = "KD29AAllFY"; worksheets[40].type = "data"; worksheets[40].tabIndex = 40;
                worksheets[41].name = "KD29BAllFY"; worksheets[41].type = "data"; worksheets[41].tabIndex = 41;
                worksheets[42].name = "KD29cAllFY"; worksheets[42].type = "data"; worksheets[42].tabIndex = 42;
                worksheets[43].name = "KD30AllFY"; worksheets[43].type = "data"; worksheets[43].tabIndex = 43;
          

		}
		public KDALLAllFYReport(){
		}
		public KDALLAllFYReport(string _reportName,int _reportTime,string _reportLocation):base(_reportName,"",_reportLocation,_reportTime.ToString(),""){
		}
		public override SAExcelApplication GenerateWorkBook(){
			init();
			//SAExcelApplicationDotNet xlw = new SAExcelApplicationDotNet();
			SAExcelApplication xlApp = new SAExcelApplication();
			xlApp.Open(reportTemplatePath,false);
			for(int i = 0; i < worksheetNumber; i++){
				if(worksheets[i].type == "data"){
					KDAllFYReport report;
					if(worksheets[i].name == "KD3AllFY")
					{
						report = new KD3AllFYReport();
					}
					else
					{ 
						report = new KDAllFYReport();
					}
					report.ReportName = ReportName;
					report.DataBaseName = DataBaseName;
					report.TimeIn = TimeIn;
					report.LocationIn = LocationIn;
					report.ElementList = ElementList;
					report.setTabIndex(worksheets[i].tabIndex);
					report.KDS=i;
					report.process(xlApp);
				}
				else if(worksheets[i].type == "cover"){
					KDAllFYReport report = new KDALLAllFYCoverSheet(worksheets[i].name,this.reportTime,this.reportLocationId);
					report.ReportName = ReportName;
					report.DataBaseName = DataBaseName;
					report.TimeIn = TimeIn;
					report.LocationIn = LocationIn;
					report.ElementList = ElementList;
					report.setTabIndex(worksheets[i].tabIndex);
					report.process(xlApp);
				}
			}
			return xlApp;
		}
		override protected void GetTimeList(){
		}
		override protected void GetLocationList() {
		}

	} // end of class KDALLReport 

    public class KD2AllFYReport : NdbReport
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
            reportTime = 0;

            //this.reportTemplatePath = pageBase+"/template/"+this.reportName+".xls";
            this.reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this.reportName + ".xlsx";
            this.reportLocationName = KDAllFYReport.getLocationName(reportLocationId);
            this.worksheetNumber = 2;
            this.worksheets = new WorkSheet[worksheetNumber];
            worksheets[0].name = "KD2AllFY"; worksheets[0].type = "data"; worksheets[0].tabIndex = 1;
            worksheets[1].name = "KD2aAllFY"; worksheets[1].type = "data"; worksheets[1].tabIndex = 2;


        }
        public KD2AllFYReport()
        {
        }
        public KD2AllFYReport(string _reportName, int _reportTime, string _reportLocation)
            : base(_reportName, "", _reportLocation, _reportTime.ToString(), "")
        {
        }
        public override SAExcelApplication GenerateWorkBook()
        {
            init();
            //SAExcelApplicationDotNet xlw = new SAExcelApplicationDotNet();
            SAExcelApplication xlApp = new SAExcelApplication();
            xlApp.Open(reportTemplatePath, false);

            for (int i = 0; i < worksheetNumber; i++)
            {


                KDAllFYReport report;
                report = new KDAllFYReport();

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
