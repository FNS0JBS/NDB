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


	public class NdbEARSPM : NdbReport {

		private string[] locationName= {"NERO", "MARO","SERO","MWRO","SWRO","MPRO","WRO","U.S."};

		protected Hashtable formColumnMap = new Hashtable(); 
		protected Hashtable formRowMap = new Hashtable(); 

		protected string locationId;
		protected int sheetNumber;
		protected string regionHeader, stateHeader, iaHeader;
		protected DataView allData;

		protected int timeTitleColumnIndex, yearTitleColumnIndex, startRow, startColumn, chartStartRow, chartEndRow, noDataNoteRow;
		protected string fiscalYearTitle, dateTitle, timeTitle;


		public NdbEARSPM() {
			Init();
			BuildMap();
			lookup = new Lookup();
			sheetNumber = 0;
			regionHeader = ""; stateHeader= ""; iaHeader="";
		}

		
		protected void Init() {
			this.ReportName = "EARS Performance Measures";
			this.TemplateFileName = "EARSPM.xlsx";
			timeTitleColumnIndex=4;
			yearTitleColumnIndex=1;
//			chartStartRow=27;
//			chartEndRow = 47;
//			noDataNoteRow = 6;
		}

		protected override void GetTimeList() {
			this.TimeList = this.TimeIn.Split(new Char[]{','})[0]+"09,";
		}

		
		protected override void GetLocationList() {
			locationId = this.LocationIn.Split(new Char[]{','})[0];
		}
		
		protected void BuildMap() {
			
			startRow = 13; startColumn = 2; int columnStep = 1;

			formColumnMap.Add("75007", startColumn+columnStep*1); formRowMap.Add("75007",startRow+2);
			formColumnMap.Add("75012", startColumn+columnStep*1); formRowMap.Add("75012",startRow+3);
			formColumnMap.Add("75017", startColumn+columnStep*1); formRowMap.Add("75017",startRow+4);
			
			formColumnMap.Add("75131", startColumn+columnStep*1); formRowMap.Add("75131",startRow+34);
//			formColumnMap.Add("75012", startColumn+columnStep*1); formRowMap.Add("75012",startRow+35);
			formColumnMap.Add("75133", startColumn+columnStep*1); formRowMap.Add("75133",startRow+36);
			
			formColumnMap.Add("75178", startColumn+columnStep*1); formRowMap.Add("75178",startRow+66);
			formColumnMap.Add("75179", startColumn+columnStep*1); formRowMap.Add("75179",startRow+67);
			formColumnMap.Add("75180", startColumn+columnStep*1); formRowMap.Add("75180",startRow+68);
		}

		
		
		protected void ProcessChart(SAWorksheet sheet, int dataCount) {
//			if (dataCount < 1) HideChart(sheet);
		}

	
		public override SAExcelApplication GenerateWorkBook() {
			locationId = this.LocationIn.Split(new Char[]{','})[0];

			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this.TemplateFileName,false);

			fiscalYearTitle = "Fiscal Year " + this.TimeIn.Substring(0,4);
			dateTitle = "DATE: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			timeTitle = "TIME: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

			allData = new DataView(GetAllData().Tables[0]);

			long type = Convert.ToInt64(locationId);
			if(type == 0)
				SetUS();
			else if (type < 0) 
				SetRegion(locationId); 
			else if (type < 100)
				SetState(locationId);
			else
				SetAgency(locationId);

			for (int i = sheetNumber+1;i<= xlApp.Worksheets.Count;i++){
                xlApp.Worksheets[i].Visible = 1;
			}
			return xlApp;
		}

		
		private void SetUS() { 
			for (int i = -8; i<= -2; i++) 
				SetRegion(i.ToString()); 

			regionHeader = "U.S.";
			SetSheet("0");
		} 
		
		
		private void SetRegion(string regionId) {	
			regionHeader = "Region: " + locationName[Convert.ToInt32(regionId)+8];
			DataTable dtStates = lookup.GetStateList(Convert.ToInt32(regionId)).Tables[0];
			for (int index = 0; index < dtStates.Rows.Count; index++) {
				string stateId = dtStates.Rows[index][0].ToString();
				if (stateId.Equals("3") || stateId.Equals("14")|| stateId.Equals("75")) continue;
				stateHeader = "State: " + dtStates.Rows[index][2].ToString();
				iaHeader = "";
				SetSheet(dtStates.Rows[index][0].ToString());
			}
			
			stateHeader= ""; 
			SetSheet(regionId);
		} 

		private void SetState(string stateId) {
			DataTable stateInfo = lookup.GetStateInfo(stateId).Tables[0];
			regionHeader = "Region: " + stateInfo.Rows[0][5];
			stateHeader = "State: " + stateInfo.Rows[0][2];

			DataTable dtIAs = lookup.GetEARSAgency(stateId).Tables[0];
			for (int index = 0; index < dtIAs.Rows.Count; index++) {
				iaHeader = "IA: " + dtIAs.Rows[index][0].ToString();
				SetSheet(dtIAs.Rows[index][0].ToString());
			}

			iaHeader = "";
			SetSheet(stateId);
		}


		private void SetAgency(string agencyId) {
			DataTable agencyInfo = lookup.GetAgencyInfo(agencyId).Tables[0];
			regionHeader = "Region: " + agencyInfo.Rows[0]["RegionName"];
			stateHeader = "State: " + agencyInfo.Rows[0]["StateName"];
			iaHeader = "IA: " + agencyId;

			SetSheet(agencyId);
		}

		
		private void SetSheet(string locationId) {
			SAWorksheet sheet = createOneSheet(locationId);
			BindData(sheet, locationId);
			CalcData(sheet);
		}
		
		
		protected void BindData(SAWorksheet sheet, string locationId) {
			allData.RowFilter = "";
			allData.RowFilter = "locationId ='" + locationId+ "'";
			foreach (DataRowView row in allData) {
				string elementId = row["ElementId"].ToString();
				string cellValue = row["Value"].ToString();
				if(!formRowMap.ContainsKey(elementId)||!formColumnMap.ContainsKey(elementId)) continue;
				int colIndex = Convert.ToInt32(formColumnMap[elementId].ToString());
				int rowIndex = Convert.ToInt32(formRowMap[elementId].ToString());
                if (!cellValue.Equals(""))
				    sheet.Cells[rowIndex,colIndex].Value = Convert.ToDecimal(cellValue);
			}
//			if (allData.Count<1) {
//				sheet.Cells[noDataNoteRow,1].Value  = "No data found.";
//				sheet.Cells[noDataNoteRow,1].Format.Font.Bold = 2;
//				sheet.Cells[noDataNoteRow,1].Format.Font.Color = 255;
//			}
//			ProcessChart(sheet, allData.Count);
		}
	
		private void CalcData(SAWorksheet sheet){
			Decimal totValue = 0;
            Decimal value1 = 0;
            Decimal value2 = 0; ; 
			
			if(!sheet.Cells[startRow+4, startColumn+1].Value.ToString().Equals(""))
                totValue = Convert.ToDecimal(sheet.Cells[startRow + 4, startColumn + 1].Value.ToString());
            if (!sheet.Cells[startRow + 2, startColumn + 1].Value.ToString().Equals(""))
                value1 = Convert.ToDecimal(sheet.Cells[startRow + 2, startColumn + 1].Value.ToString());
            if (!sheet.Cells[startRow + 3, startColumn + 1].Value.ToString().Equals(""))
                value2 = Convert.ToDecimal(sheet.Cells[startRow + 3, startColumn + 1].Value.ToString());
			if(totValue != 0){
				sheet.Cells[startRow+2, startColumn+2].Value = value1/totValue;
				sheet.Cells[startRow+3, startColumn+2].Value = value2/totValue;
				sheet.Cells[startRow+4, startColumn+2].Value = 1;
				sheet.Cells[13, 2].Value = "Direct Education Participants = " + (value1/totValue).ToString("P2");
			} else{
				sheet.Cells[20,1].Value  = "No data found.";
				sheet.Cells[20,1].Format.Font.Bold = 2;
				sheet.Cells[20,1].Format.Font.Color = 255;
				sheet.Cells[13, 2].Value = "Direct Education Participants = 0.00%";
			}

            if (!sheet.Cells[startRow + 36, startColumn + 1].Value.ToString().Equals(""))
                totValue = Convert.ToDecimal(sheet.Cells[startRow + 36, startColumn + 1].Value);
            else
                totValue = 0;
            if (!sheet.Cells[startRow+34, startColumn+1].Value.ToString().Equals(""))
                value1 = Convert.ToDecimal(sheet.Cells[startRow + 34, startColumn + 1].Value);
			if(totValue > 0){
				value2 = totValue - value1;
				sheet.Cells[startRow+35, startColumn+1].Value = value2;
				sheet.Cells[startRow+34, startColumn+2].Value = value1/totValue;
				sheet.Cells[startRow+35, startColumn+2].Value = value2/totValue;
				sheet.Cells[startRow+36, startColumn+2].Value = 1;
//				sheet.Cells[startRow+72, 2].Value = "Benefits to ALL Persons Reached by SNAP-Ed Social Marketing = " + sheet.Cells[startRow+74, startColumn+2].Value;
				sheet.Cells[45, 2].Value = "Benefits to ALL Persons Reached by SNAP-Ed Social Marketing = " + (value1/totValue).ToString("P2");
			} else{
				sheet.Cells[52,1].Value  = "No data found.";
				sheet.Cells[52,1].Format.Font.Bold = 2;
				sheet.Cells[52,1].Format.Font.Color = 255;
				sheet.Cells[45, 2].Value = "Benefits to ALL Persons Reached by SNAP-Ed Social Marketing = 0.00%";
			}

            if (!sheet.Cells[startRow + 68, startColumn + 1].Value.ToString().Equals(""))
                totValue = Convert.ToDecimal(sheet.Cells[startRow + 68, startColumn + 1].Value);
            else
                totValue = 0;
            if (!sheet.Cells[startRow + 66, startColumn + 1].Value.ToString().Equals(""))
                value1 = Convert.ToDecimal(sheet.Cells[startRow + 66, startColumn + 1].Value);
            if (!sheet.Cells[startRow + 67, startColumn + 1].Value.ToString().Equals(""))
                value2 = Convert.ToDecimal(sheet.Cells[startRow + 67, startColumn + 1].Value);
			if(totValue != 0){
				sheet.Cells[startRow+66, startColumn+2].Value = value1/totValue;
				sheet.Cells[startRow+67, startColumn+2].Value = value2/totValue;
				sheet.Cells[startRow+68, startColumn+2].Value = 1.00;
			} else{
				sheet.Cells[84,1].Value  = "No data found.";
				sheet.Cells[84,1].Format.Font.Bold = 2;
				sheet.Cells[84,1].Format.Font.Color = 255;
			}

		}
//		protected virtual void ProcessChart(SAWorksheet sheet, int dataCount) {
//		}

		protected void HideChart(SAWorksheet sheet) {
			for (int i = chartStartRow; i<=chartEndRow; i++)
				sheet.Cells.set_RowHeight(i,0);
		}

		
		private SAWorksheet createOneSheet(string locationId) {
			sheetNumber++; 
			SAWorksheet sheet = xlApp.Worksheets[sheetNumber]; 
			SetupPage(sheet,locationId);
			return sheet; 
		}	
		
		
		private void SetupPage(SAWorksheet sheet,string locationId) {
			sheet.Cells[9,yearTitleColumnIndex].Value = fiscalYearTitle;
			sheet.Cells[1,8].Value = dateTitle;
			sheet.Cells[2,8].Value = timeTitle;
//			sheet.Cells[1,timeTitleColumnIndex].Value = dateTitle;
//			sheet.Cells[2,timeTitleColumnIndex].Value = timeTitle;
//			sheet.Cells("H1").Value = dateTitle;
//			sheet.Cells("H2").Value = timeTitle;
			sheet.Cells[2,1].Value = regionHeader;
			sheet.Cells[3,1].Value = stateHeader;
			sheet.Cells[4,1].Value = iaHeader;
			sheet.Name = (iaHeader=="")?((stateHeader=="")?regionHeader.Replace("Region: ", ""):stateHeader.Replace("State: ", "")):locationId;
			SetEARSFooter(sheet);
		}


		public void SetEARSFooter(SAWorksheet sheet) {
			sheet.PageSetup.LeftFooter = FOOTER_LEFT;
			sheet.PageSetup.CenterFooter = FOOTER_CENTER;
			sheet.PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
		}

		
		protected DataSet GetAllData() {

			StringBuilder sql = new StringBuilder(
			@"
SELECT ElementId, AgencyId AS LocationId, SUM(CellValue) AS Value FROM S1..TMeasure075
WHERE ElementId IN (75178, 75179, 75180, 75007, 75012, 75017, 75131, 75133) AND FiscalYear = $FiscalYear$
GROUP BY ElementId,  AgencyId

UNION ALL

SELECT ElementId,  CAST(StateId AS varchar(10)) AS LocationId, SUM(CellValue) AS Value FROM S1..TMeasure075
WHERE ElementId IN (75178, 75179, 75180, 75007, 75012, 75017, 75131, 75133) AND FiscalYear = $FiscalYear$
GROUP BY ElementId,  StateId

UNION ALL

SELECT ElementId,  CAST(RegionId AS varchar(10))  AS LocationId, SUM(CellValue) AS Value FROM S1..TMeasure075
WHERE ElementId IN (75178, 75179, 75180, 75007, 75012, 75017, 75131, 75133) AND FiscalYear = $FiscalYear$
GROUP BY ElementId,  RegionId

UNION ALL

SELECT ElementId,  '0' AS LocationId, SUM(CellValue) AS Value FROM S1..TMeasure075
WHERE ElementId IN (75178, 75179, 75180, 75007, 75012, 75017, 75131, 75133) AND FiscalYear = $FiscalYear$
GROUP BY ElementId
"
				);

			sql.Replace("$FiscalYear$", this.TimeList.Substring(0,4));
			return	SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
		}

	}

}

