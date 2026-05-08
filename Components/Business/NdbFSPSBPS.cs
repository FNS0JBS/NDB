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
	/// FSP Canned Report: KD2 Summary
	/// </summary>
	public class NdbFSPSBPS: NdbReport
	{
		#region KDReport data member 
		
		private int FIRST_DATA_ROW =6;//FIRST_DATA_ROW is the starting position to fill in the data 
		private int BLOCK_LENGTH =14;
		private int BLOCK_GAP = 2;
		private int BLOCK_COLUMN_NUMBER = 6; //The total Column Number is 6 in the output report

		private string selectSql = " SELECT * FROM @MeasureTime WHERE RegionId = -8 ORDER BY StateId, RegionId "
			+   " SELECT * FROM @MeasureTime WHERE RegionId = -7 ORDER BY StateId, RegionId "
			+   " SELECT * FROM @MeasureTime WHERE RegionId = -6 ORDER BY StateId, RegionId "
			+    " SELECT * FROM @MeasureTime WHERE RegionId = -5 ORDER BY StateId, RegionId "
			+    " SELECT * FROM @MeasureTime WHERE RegionId = -4 ORDER BY StateId, RegionId "
			+    " SELECT * FROM @MeasureTime WHERE RegionId = -3 ORDER BY StateId, RegionId "
			+    " SELECT * FROM @MeasureTime WHERE RegionId = -2 ORDER BY StateId, RegionId "
			+    " SELECT * FROM @MeasureTime WHERE LocationId = 0 ";

		private string[] locationName= {"NERO", "MARO","SERO","MWRO","SWRO","MPRO","WRO","US Summary"};

		//formColumnMap stores elementIDs 
		private Hashtable formColumnMap = new Hashtable(); 
		//formRowMap stores Timelist(Oct,Nov,Dec,...,Sept
		private Hashtable formRowMap = new Hashtable(); 
		private SAStyle totalLineStyle;
		private SAStyle locationLineStyle;
		private string timeStr;

		#endregion

		public NdbFSPSBPS() 
		{
			this.ReportName = "FSPSBPS";
		}


		protected void init()
		{

            if (Convert.ToInt16(this.TimeIn.Substring(0, 4)) > 2014)
            {
                this.ElementList = "30011, 30006, 30711, 30710, 60034";
                BuildMap15();
            }
            else
            /*
             * 30708: Part Households Actual/Final
             * 30706: Part People Actual/Final
             * 30703: SNAP Avg. State Agency Benefit per Household 
             * 30702: SNAP Avg. State Agency Benefit per Person
             * 60023: SNAP Actual Issuance
             */
            {
                this.ElementList = "30708,30706,30703,30702,60023";
                BuildMap();
            }
			lookup = new Lookup();
		}

		public override SAExcelApplication GenerateWorkBook()
		{
			SAExcelApplication xlApp = new SAExcelApplication();
            //xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPSBPS.xls",false);
            if (this.ReportName.Equals("FSPSBPS"))
            {
                xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPSBPS.xlsx", false);
            }
            // CR2150 Requirement (Public Use Canned Report). Only show 5 elements.
            else 
            {
                xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPSBPSPreload.xlsx", false);
            }
			totalLineStyle = xlApp.CreateStyle();
			totalLineStyle.Font.Bold = 1;
			totalLineStyle.Font.Size = 8;
			totalLineStyle.Number = 3;
			totalLineStyle.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			totalLineStyle.set_BorderLineStyle(SACellBorderIndex.sabpTop,SABorderLineStyle.sadgThin);


			locationLineStyle = xlApp.CreateStyle();
			locationLineStyle.Font.Bold = 1;
			//locationLineStyle.Font.Size = 10;
			locationLineStyle.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
			locationLineStyle.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);


			process(xlApp);
			return xlApp;
		}


		/*
		 * Initialize the elementIDs and put them into hashTable
		 * and get all data for these elementIDS in public databases
		 * and fill in them into excel file
		 */ 
		protected void process(SAExcelApplication xlw)
		{
			//initialize base parameters
			init();

			DataSet AllData= GetAllData();

			for ( int i= -8; i <-1; i++)
				bindRegion(xlw.Worksheets[i+9], i,AllData.Tables[8+i]);

			int startRow = FIRST_DATA_ROW;
			bindDataBlock(xlw.Worksheets[8], ref startRow, AllData.Tables[7].Select(), locationName[7]);
			writeNote(xlw.Worksheets[8],startRow);

		}

       /*
		* Get All cellvalue for elementIDs:30708,30706,30703,3070260023 during the time period for all the states, regions and US.
		*/ 
		protected DataSet GetAllData()
		{
            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.ElementList, this.TimeList, this.LocationList, lookup.GetReportCutOffTime(ReportName, DataBaseName));
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ndbQuery.Sql + selectSql);
		}


		/*
		 * for every region, we will fill in the data to every state and the region.
		 */ 
		protected void bindRegion(SAWorksheet ws, int regionId, DataTable table)
		{

			DataSet stateList = lookup.GetStateList(regionId);
	
			int startRow  = FIRST_DATA_ROW;
			int pageBreakCount = 0;
			for(int rowIndex = 0;rowIndex < stateList.Tables[0].Rows.Count;rowIndex++) 
			{
				string stateId = stateList.Tables[0].Rows[rowIndex]["StateId"].ToString();
				string stateName = stateList.Tables[0].Rows[rowIndex]["Name"].ToString();
				DataRow[] stateData = table.Select("locationId = '" + stateId +"'");
				pageBreakCount +=bindDataBlock(ws, ref startRow, stateData,stateName);
				if ((pageBreakCount % 2)== 0) ws.Cells.HPageBreak(ws.Cells[startRow-1,1]);
			}
	
			DataRow[] regionData = table.Select("locationId = '" + regionId.ToString()+"'");
			pageBreakCount =bindDataBlock(ws, ref startRow, regionData,locationName[regionId+8]);
			writeNote(ws,startRow);
		}
                                                                        
                                           
		protected int bindDataBlock(SAWorksheet ws, ref int StartRow, DataRow[] data, string locationName)
		{

			// fill in location 	
			ws.Cells[StartRow,1].Value=locationName;

			// return if there is no data
			if (data.Length <=0)
			{
				ws.Cells[StartRow+1,1].Value = " No data found.";
				ws.Cells[StartRow+1,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
				ws.Cells[StartRow,1].Style= locationLineStyle;
				StartRow += (2+BLOCK_GAP);
				return 0;
			}
			
			// fill in data to Array
			object[,] dataArray = new object[BLOCK_LENGTH-1,BLOCK_COLUMN_NUMBER];
			for(int rowIndex = 0;rowIndex < data.Length;rowIndex++) 
			{
				string elementId = data[rowIndex]["ElementId"].ToString();
				string cellValue = data[rowIndex]["CellValue"].ToString();
				string timeId = data[rowIndex]["TimeId"].ToString();
				if(!formRowMap.ContainsKey(timeId)||!formColumnMap.ContainsKey(elementId)) continue;
				int col = -1+ Convert.ToInt32(formColumnMap[elementId].ToString());
				int row = -1+ Convert.ToInt32(formRowMap[timeId].ToString());
				dataArray[row,col] = cellValue;
			}

			/*
			 * set format for given report 
			 */ 

			cleanDataArray(ref dataArray);

			// fill in the data to the sheet
			SARange range = ws.Cells.get_Range(StartRow+1,1,BLOCK_LENGTH-1,BLOCK_COLUMN_NUMBER);
			range.Value = dataArray;
			// format the total line
			SARange boldRange = ws.Cells.get_Range(StartRow+BLOCK_LENGTH-1,1,1,BLOCK_COLUMN_NUMBER);
			boldRange.Style = totalLineStyle;
            ws.Cells[StartRow + BLOCK_LENGTH - 1, 5].theCell.Style.NumberFormat = "#,##0.00";
            ws.Cells[StartRow + BLOCK_LENGTH - 1, 4].theCell.Style.NumberFormat = "#,##0.00";
			ws.Cells[StartRow+BLOCK_LENGTH-1,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
			// format the location line
			ws.Cells[StartRow,1].Style= locationLineStyle;

			StartRow += (BLOCK_LENGTH + BLOCK_GAP);
			return 1;
		}

       /*
		* DataArray includes 13 cellvalues in every column (Oct,Nov,....Sept and Total) 
		*/ 

		protected void cleanDataArray(ref object[,] dataArray)
		{

			// put "--" for null cells
			for(int i=0;i<BLOCK_LENGTH-1;i++)
				for(int j=1;j<BLOCK_COLUMN_NUMBER;j++)
					if(dataArray[i,j]==null) dataArray[i,j]="--";

			// put timeId
			string thisYear = this.TimeIn.Split(new Char[]{','})[0];
			string prevYear = (Convert.ToInt32(thisYear)-1).ToString();
			dataArray[0,0] = "Oct "+ prevYear;
			dataArray[1,0] = "Nov " + prevYear;
			dataArray[2,0] = "Dec " + prevYear;
			dataArray[3,0] = "Jan " + thisYear;
			dataArray[4,0] = "Feb " + thisYear;
			dataArray[5,0] = "Mar " + thisYear;
			dataArray[6,0] = "Apr " + thisYear;
			dataArray[7,0] = "May " + thisYear;
			dataArray[8,0] = "Jun " + thisYear;
			dataArray[9,0] = "Jul " + thisYear;
			dataArray[10,0] = "Aug " + thisYear;
			dataArray[11,0] = "Sep " + thisYear;
			dataArray[12,0] = "Total";

		}


		protected void writeNote(SAWorksheet ws, int startRow)
		{

			ws.Cells[startRow,1].Value = "1. FNS-388 data. Totals are averaged.";
			ws.Cells[startRow+1,1].Value = "ALL DATA SUBJECT TO REVISION";
			ws.Cells[startRow+1,1].Format.Font.Bold=1;
		
				
			for(int i = 0; i<=3; i++)
				ws.Cells[startRow+i,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;

			//			ws.Cells[2,1].Value = "FSP KD2 Summary, Fiscal Year " + timeStr;
			ws.Cells[2,1].Value = "SNAP Monthly State Participation and Benefit Summary, Fiscal Year " + timeStr;
			ws.Cells[1,6].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
		}


		/*		 
			 * Put 30708: Part Households Actual/Final in the column 2
			 * put 30706: Part People Actual/Final in the column 3
			 * put 30703: SNAP Avg. State Agency Benefit per Household in the column 4
			 * put 30702: SNAP Avg. State Agency Benefit per Person in the column 5
			 * put 60023: SNAP Actual Issuance in the column 6	 	
		 */ 
		protected void BuildMap()
		{
			formColumnMap.Clear();
			formColumnMap.Add("30708",2);
			formColumnMap.Add("30706",3);
			formColumnMap.Add("30703",4);
			formColumnMap.Add("30702",5);
			formColumnMap.Add("60023",6);			
		}

        protected void BuildMap15()
        {
            formColumnMap.Clear();
            formColumnMap.Add("30011", 2);
            formColumnMap.Add("30006", 3);
            formColumnMap.Add("30711", 4);
            formColumnMap.Add("30710", 5);
            formColumnMap.Add("60034", 6);
        }


		/*
		 * get time from Oct until sept and put them into formRowMap hashtalbe
		 */
 
		protected override void GetTimeList() 
		{
			timeStr = this.TimeIn.Split(new Char[]{','})[0];
			int    timeId = Convert.ToInt32(timeStr.ToString());
			int    cyMonth = 0;
			formRowMap.Clear();
			for ( int i = 1; i <=12;i++)
			{
				cyMonth = (i<=3)? ((timeId-1)*100+(9+i)):(timeId*100+(i-3));
				this.TimeList += cyMonth.ToString() + ",";
				formRowMap.Add(cyMonth.ToString(), i);
			}
			this.TimeList  += timeStr;
			formRowMap.Add(timeStr,13);
		}

          /*
		   * Get states from every region
		   */ 

		protected override void GetLocationList() 
		{
			this.LocationList = lookup.GetStateByRegion(-8) + lookup.GetStateByRegion(-7) +lookup.GetStateByRegion(-6) 
				+lookup.GetStateByRegion(-5) +lookup.GetStateByRegion(-4) +lookup.GetStateByRegion(-3) +lookup.GetStateByRegion(-2) 
				+"-8,-7,-6,-5,-4,-3,-2,0";
		}

	}
}