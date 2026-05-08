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
	/// FSP Canned Report: KD2 Summary
	/// </summary>
	public class NdbOfficeWriterNDBFSPKD2 : NdbOfficeWriterReport{
		#region KDReport data member 

		private int FIRST_DATA_ROW =5;
		private int BLOCK_LENGTH =14;
		private int BLOCK_GAP = 2;
		private int BLOCK_COLUMN_NUMBER = 10;

		private string selectSql = " SELECT * FROM @MeasureTime WHERE RegionId = -8 ORDER BY StateId, RegionId "
			+   " SELECT * FROM @MeasureTime WHERE RegionId = -7 ORDER BY StateId, RegionId "
			+   " SELECT * FROM @MeasureTime WHERE RegionId = -6 ORDER BY StateId, RegionId "
			+    " SELECT * FROM @MeasureTime WHERE RegionId = -5 ORDER BY StateId, RegionId "
			+    " SELECT * FROM @MeasureTime WHERE RegionId = -4 ORDER BY StateId, RegionId "
			+    " SELECT * FROM @MeasureTime WHERE RegionId = -3 ORDER BY StateId, RegionId "
			+    " SELECT * FROM @MeasureTime WHERE RegionId = -2 ORDER BY StateId, RegionId "
			+    " SELECT * FROM @MeasureTime WHERE LocationId = 0 ";

		private string[] locationName= {"NERO", "MARO","SERO","MWRO","SWRO","MPRO","WRO","US Summary"};

		private Hashtable formColumnMap = new Hashtable(); 
		private Hashtable formRowMap = new Hashtable(); 

		private Style totalLineStyle;
		private Style locationLineStyle;
		private string timeStr;
        private Workbook wb;

		#endregion

		public NdbOfficeWriterNDBFSPKD2() {
			this.ReportName = "FSP KD2 Summary";
		}


		protected void init(){
			this.ElementList = "30708,30706,30702,60023,59126,113521,59043,55002,60002";
			BuildMap();
			lookup = new Lookup();
		}

		public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook(){
			ExcelApplication xlApp = new ExcelApplication();
            
            wb=xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPKD2.xlsx");

			totalLineStyle = wb.CreateStyle();
			totalLineStyle.Font.Bold = true;
			totalLineStyle.Font.Size = 8;
            totalLineStyle.Border[Border.Part.Top].Style = Border.LineStyle.Thin;
            totalLineStyle.HorizontalAlignment = Style.HAlign.Right;
            

            locationLineStyle = wb.CreateStyle();
			locationLineStyle.Font.Bold = true;
			locationLineStyle.Font.Size = 10;
			locationLineStyle.HorizontalAlignment = Style.HAlign.Left;
			locationLineStyle.BackgroundColor = wb.Palette.GetClosestColor(System.Drawing.Color.LightGray);

            wb.Worksheets.CopySheet(wb.Worksheets[0], 8, "Template");
            process(wb);
            wb.Worksheets.Delete(8);
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt2 = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt2.Open(xlApp, wb);
            xlt2.Process();
            return xlt2;
        }


		protected void process(Workbook xlw){
			//initialize base parameters
			init();

			DataSet AllData= GetAllData();

			for ( int i= -8; i <-1; i++)
				bindRegion(xlw.Worksheets[i+8], i,AllData.Tables[8+i]);

			int startRow = FIRST_DATA_ROW;
			bindDataBlock(xlw.Worksheets[7], ref startRow, AllData.Tables[7].Select(), locationName[7]);
			writeNote(xlw.Worksheets[7],startRow);

		}


		protected DataSet GetAllData(){
			NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.ElementList, this.TimeList, this.LocationList,lookup.GetReportCutOffTime("FSPKD2",DataBaseName) );
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ndbQuery.Sql + selectSql);
		}


		protected void bindRegion(Worksheet ws, int regionId, DataTable table){

			DataSet stateList = lookup.GetStateList(regionId);
	
			int startRow  = FIRST_DATA_ROW;
			int pageBreakCount = 0;
			for(int rowIndex = 0;rowIndex < stateList.Tables[0].Rows.Count;rowIndex++) {
				string stateId = stateList.Tables[0].Rows[rowIndex]["StateId"].ToString();
				string stateName = stateList.Tables[0].Rows[rowIndex]["Name"].ToString();
				DataRow[] stateData = table.Select("locationId = '" + stateId +"'");
				pageBreakCount +=bindDataBlock(ws, ref startRow, stateData,stateName);
				if ((pageBreakCount % 2)== 0) ws.InsertHorizontalPageBreak(ws.Cells[startRow-1,1]);
			}
	
			DataRow[] regionData = table.Select("locationId = '" + regionId.ToString()+"'");
			pageBreakCount =bindDataBlock(ws, ref startRow, regionData,locationName[regionId+8]);
			writeNote(ws,startRow);
		}


		protected int bindDataBlock(Worksheet ws, ref int StartRow, DataRow[] data, string locationName){

			// fill location 	
			ws.Cells[StartRow,0].Value=locationName;

			// return if there is no data
			if (data.Length <=0){
				ws.Cells[StartRow+1,0].Value = " No data found.";
				ws.Cells[StartRow+1,0].Style.HorizontalAlignment = Style.HAlign.Left;
				ws.Cells[StartRow,0].Style= locationLineStyle;
				StartRow += (2+BLOCK_GAP);
				return 0;
			}
			
			// fill data to Array
			object[,] dataArray = new object[BLOCK_LENGTH-1,BLOCK_COLUMN_NUMBER];
			for(int rowIndex = 0;rowIndex < data.Length;rowIndex++) {
				string elementId = data[rowIndex]["ElementId"].ToString();
				decimal cellValue = Convert.ToDecimal(data[rowIndex]["CellValue"]);
				string timeId = data[rowIndex]["TimeId"].ToString();
				if(!formRowMap.ContainsKey(timeId)||!formColumnMap.ContainsKey(elementId)) continue;
				int col = -1+ Convert.ToInt32(formColumnMap[elementId].ToString());
				int row = -1+ Convert.ToInt32(formRowMap[timeId].ToString());
				dataArray[row,col] = cellValue;
			}

			cleanDataArray(ref dataArray);

            
            Area range = ws.CreateArea(StartRow+1,0,BLOCK_LENGTH-1,BLOCK_COLUMN_NUMBER);
			range.ImportData(dataArray);

            //CR 2396
            if (timeStr == "2019")
            {
                CharacterRun characterRun = ws.Cells[StartRow + 4, 0].GetCharacters(9);
                characterRun.Font.ScriptStyle = Font.VerticalPosition.Superscript;
                characterRun = ws.Cells[StartRow + 5, 0].GetCharacters(9);
                characterRun.Font.ScriptStyle = Font.VerticalPosition.Superscript;
            }

            // format the total line
            Area boldRange = ws.CreateArea(StartRow+BLOCK_LENGTH-1,0,1,BLOCK_COLUMN_NUMBER);
			boldRange.ApplyStyle(totalLineStyle);
            
            // format the location line
			ws.Cells[StartRow,0].Style= locationLineStyle;

			StartRow += (BLOCK_LENGTH + BLOCK_GAP);
			return 1;
		}


		protected void cleanDataArray(ref object[,] dataArray){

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

            //CR 2396
            if (thisYear == "2019")
            {
                dataArray[3, 0] = dataArray[3, 0] + " /7";
                dataArray[4, 0] = dataArray[4, 0] + " /7";
            }
        }


		protected void writeNote(Worksheet ws, int startRow){

            ws.Cells[startRow, 0].Value = "Footnotes:";
            ws.Cells[startRow, 0].Style.HorizontalAlignment = Style.HAlign.Left;
            Area ar1 = ws.CreateArea(startRow+1, 0, 1, BLOCK_COLUMN_NUMBER);
            ar1.SetRowHeight(0, 145);
            ar1.MergeCells();
            ws.Cells[startRow+1, 0].Style.WrapText = true;
            ws.Cells[startRow+1, 0].Style.HorizontalAlignment = Style.HAlign.Left;
            ws.Cells[startRow + 1, 0].Style.VerticalAlignment = Style.VAlign.Top;

            ws.Cells[startRow+1,0].Value = @"1. FNS-388 data. Totals are averaged.
2. FNS-388/250 data for FY 1992 and FNS-388/46 for FY 1993 and beyond. Starting April 2009, ARRA SNAP Issuance was 15.27% of total issuance in FY 2009; 16.38% of total issuance in FY 2010; 16.55% of total issuance in FY 2011, and 10.95% of total issuance in FY 2012; 7.79% of total issuance in FY 2013;  for FY 2014, it was 100% of total issuance from October 1-15 and 7.05% of total issuance from October 16-31 in FY 2014.
3. SF-269/SF-425 data are reported quarterly.
4. Prior to FY 2011, Nutrition Education expenditures were included in State Administrative Expenses. 
5. Includes Other Costs (e.g., Benefit and Retailer Redemption and Monitoring, Payment Accuracy, EBT Systems, Program Evaluation and Modernization, Program Access, Health and Nutrition Pilot Projects.)
6. Supplemental Nutrition Assistance Program (SNAP) formerly known as the Food Stamp Program (prior to FY 2009).
";
            //ws.Cells[startRow + 1, 0].Value = "2. FNS-388/250 data for FY 1992 and FNS-388/46 for FY 1993 and beyond.  Starting April 2009, ARRA SNAP Issuance was 15.27% of total issuance in FY 2009;";
            //ws.Cells[startRow + 2, 0].Value = "16.38% of total issuance in FY 2010; 16.55% of total issuance in FY 2011; 10.95% of total issuance in FY 2012.";
            //ws.Cells[startRow + 3, 0].Value = "3. SF-269/SF-425 data are reported quarterly.";
            //ws.Cells[startRow + 4, 0].Value = "4. Prior to FY 2011, Nutrition Education expenditures were included in State Administrative Expenses.";
            //ws.Cells[startRow + 5, 0].Value = "5. Includes Other Costs (e.g., Benefit and Retailer Redemption and Monitoring, Payment Accuracy,";
            //ws.Cells[startRow + 6, 0].Value = "EBT systems, Program Evaluation and Modernization, Program Access, Health and Nutrition Pilot Projects.)";
            //ws.Cells[startRow + 7, 0].Value = "6. Supplemental Nutrition Assistance Program (SNAP) formerly known as the Food Stamp Program (prior to FY 2009).";
            
				
//			for(int i = 0; i<=7; i++)
//				ws.Cells[startRow+i,1].Style.HorizontalAlignment = Style.HAlign.Left;

            //CR 2396
            if (timeStr == "2019")
            {
                ws.Cells[startRow + 1, 0].Value += @"7. Due to the partial Federal government shutdown, most of the February 2019 SNAP benefits were issued early in the month of January 2019.  This was done to ensure SNAP recipients would receive their February 2019 benefits in a timely manner.  As a result, January 2019's benefits will show a significant increase over the previous month and February 2019's benefits will show significantly less than January 2019.  ";
            }

            ws.Cells["A2"].Value = "SNAP KD2 Summary, Fiscal Year " + timeStr;
			ws.Cells["J1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
		}


		protected void BuildMap(){
			formColumnMap.Clear();
			formColumnMap.Add("30708",2);
			formColumnMap.Add("30706",3);
			formColumnMap.Add("30702",4);
			formColumnMap.Add("60023",5);
			formColumnMap.Add("59126",6);
            formColumnMap.Add("113521",7);
			formColumnMap.Add("59043",8);
			formColumnMap.Add("55002",9);
			formColumnMap.Add("60002",10);
		}


		protected override void GetTimeList() {
			timeStr = this.TimeIn.Split(new Char[]{','})[0];
			int    timeId = Convert.ToInt32(timeStr.ToString());
			int    cyMonth = 0;
			formRowMap.Clear();
			for ( int i = 1; i <=12;i++){
				cyMonth = (i<=3)? ((timeId-1)*100+(9+i)):(timeId*100+(i-3));
				this.TimeList += cyMonth.ToString() + ",";
				formRowMap.Add(cyMonth.ToString(), i);
			}
			this.TimeList  += timeStr;
			formRowMap.Add(timeStr,13);
		}


		protected override void GetLocationList() {
			this.LocationList = lookup.GetStateByRegion(-8) + lookup.GetStateByRegion(-7) +lookup.GetStateByRegion(-6) 
				+lookup.GetStateByRegion(-5) +lookup.GetStateByRegion(-4) +lookup.GetStateByRegion(-3) +lookup.GetStateByRegion(-2) 
				+"-8,-7,-6,-5,-4,-3,-2,0";
		}



/*


//			for ( int i= -8; i <-1; i++)
//				bindRegion(xlw.Worksheets[i+9], i);
//		
//	
//			DataSet USData= GetData("0");
//			int startRow = FIRST_DATA_ROW;
//			bindDataBlock2(xlw.Worksheets[8], ref startRow, USData, KDReport.getLocationName("0"));



		protected void bindRegion(SAWorksheet ws, int regionId){

			DataSet stateList = lookup.GetStateList(regionId);
	
			int startRow  = FIRST_DATA_ROW;
			int pageBreakCount = 0;
			for(int rowIndex = 0;rowIndex < stateList.Tables[0].Rows.Count;rowIndex++) {
				string stateId = stateList.Tables[0].Rows[rowIndex]["StateId"].ToString();
				string stateName = stateList.Tables[0].Rows[rowIndex]["Name"].ToString();
				DataSet stateData = GetData(stateId);
				pageBreakCount +=bindDataBlock(ws, ref startRow, stateData,stateName);
				if ((pageBreakCount % 2)== 0) ws.Cells.HPageBreak(ws.Cells[startRow-1,1]);
			}
	
			DataSet regionData =  GetData(regionId.ToString());
			pageBreakCount =bindDataBlock(ws, ref startRow, regionData,KDReport.getLocationName(regionId.ToString()));
			writeNote(ws,startRow);
		}


		protected int bindDataBlock(SAWorksheet ws, ref int StartRow, DataSet ds, string locationName){

			// fill location 	
			ws.Cells[StartRow,1].Value=locationName;

			// return if there is no data
			if (ds.Tables[0].Rows.Count <=0){
				ws.Cells[StartRow+1,1].Value = " No data found.";
				ws.Cells[StartRow+1,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
				ws.Cells[StartRow,1].Format.Font.Bold =1;
				ws.Cells[StartRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
				ws.Cells[StartRow,1].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);
				StartRow += (2+BLOCK_GAP);
			return 0;
			}
			
			// fill data to Array
			object[,] dataArray = new object[BLOCK_LENGTH-1,BLOCK_COLUMN_NUMBER];
			DataTable table = ds.Tables[0];
			for(int rowIndex = 0;rowIndex < table.Rows.Count;rowIndex++) {
				string elementId = table.Rows[rowIndex]["ElementId"].ToString();
				string cellValue = table.Rows[rowIndex]["CellValue"].ToString();
				string timeId = table.Rows[rowIndex]["TimeId"].ToString();
				if(!formRowMap.ContainsKey(timeId)||!formColumnMap.ContainsKey(elementId)) continue;
				int col = -1+ Convert.ToInt32(formColumnMap[elementId].ToString());
				int row = -1+ Convert.ToInt32(formRowMap[timeId].ToString());
				dataArray[row,col] = cellValue;
			}

			cleanDataArray(ref dataArray);

			// fill the data to the sheet
			SARange range = ws.Cells.get_Range(StartRow+1,1,BLOCK_LENGTH-1,BLOCK_COLUMN_NUMBER);
			range.Value = dataArray;
			// format the total line
			SARange boldRange = ws.Cells.get_Range(StartRow+BLOCK_LENGTH-1,1,1,BLOCK_COLUMN_NUMBER);
			boldRange.Style = totalLineStyle;
			ws.Cells[StartRow+BLOCK_LENGTH-1,4].Format.Number = 4;
			ws.Cells[StartRow+BLOCK_LENGTH-1,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
			// format the location line
			ws.Cells[StartRow,1].Format.Font.Bold =1;
			ws.Cells[StartRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
			ws.Cells[StartRow,1].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);


			StartRow += (BLOCK_LENGTH + BLOCK_GAP);
			return 1;
		}

		protected DataSet GetData(string locationId){
			NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.ElementList, this.TimeList, locationId);
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ndbQuery.Sql + "SELECT * FROM @MeasureTime");
		}




*/


	}
}
