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


	public class NdbEARSR178 : NdbReport{



		private string[] locationName= {"NERO", "MARO","SERO","MWRO","SWRO","MPRO","WRO","U.S."};

		protected Hashtable formColumnMap = new Hashtable(); 
		protected Hashtable formRowMap = new Hashtable(); 

		protected string locationId;
		protected int sheetNumber;
		protected string regionHeader, stateHeader, iaHeader;
		protected DataView allData;

		protected int timeTitleColumnIndex, yearTitleColumnIndex, chartStartRow, chartEndRow, noDataNoteRow;
		protected string fiscalYearTitle, dateTitle, timeTitle;


		public NdbEARSR178() {
			Init();
			BuildMap();
			lookup = new Lookup();
			sheetNumber = 0;
			regionHeader = ""; stateHeader= ""; iaHeader="";
		}

		
		protected virtual void Init(){
		}


		
		protected virtual void BuildMap(){
			formColumnMap.Clear(); formRowMap.Clear();
			
		}

		
		protected override void GetTimeList() {
			this.TimeList = this.TimeIn.Split(new Char[]{','})[0]+"09,";
		}

		
		protected override void GetLocationList() {
			locationId = this.LocationIn.Split(new Char[]{','})[0];
			long type = Convert.ToInt64(locationId);
			if(type == 0)
				_locationList = lookup.GetStateByRegion(-8) + lookup.GetStateByRegion(-7) +lookup.GetStateByRegion(-6) 
					+lookup.GetStateByRegion(-5) +lookup.GetStateByRegion(-4) +lookup.GetStateByRegion(-3) +lookup.GetStateByRegion(-2) 
					+"-8,-7,-6,-5,-4,-3,-2,0";
			else if (type < 0) 
				_locationList = lookup.GetStateByRegion(Convert.ToInt32(locationId))+type.ToString();
			else if (type < 100)
				_locationList= GetIAListByState(locationId.ToString()) + locationId.ToString(); ////// to be modified to retrieve IA 
			else
				_locationList = locationId.ToString();
				
			_locationList= _locationList.Replace(",14,", ",");
			_locationList = _locationList.Replace(",3,", ",");
			_locationList = _locationList.Replace(",75,", ",");

		}


		protected virtual string GetIAListByState(string stateId){
			string agencyList = "";

			DataTable dtIAs = lookup.GetEARSAgency(stateId).Tables[0];
			for (int index = 0; index < dtIAs.Rows.Count; index++){
				agencyList += dtIAs.Rows[index][0].ToString() + ",";
			}
			
			return agencyList;
		}

		
		public override SAExcelApplication GenerateWorkBook() {
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this.TemplateFileName,false);

			fiscalYearTitle = "Fiscal Year " + this.TimeIn.Substring(0,4);
			dateTitle = "DATE: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			timeTitle = "TIME: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

			allData = new DataView(GetAllData().Tables[0]);

			long type = Convert.ToInt64(locationId);
			if(type == 0)
				PutUS();
			else if (type < 0) 
				PutRegion(locationId); 
			else if (type < 100)
				PutState(locationId);
			else
				PutAgency(locationId);

			for (int i = sheetNumber+1;i<= xlApp.Worksheets.Count;i++)
				xlApp.Worksheets[i].Visible = SAXlSheetVisibility.saxlSheetVeryHidden;
			return xlApp;
		}

		
		private void PutUS() { 
			for (int i = -8; i<= -2; i++) 
				PutRegion(i.ToString()); 

			regionHeader = "U.S.";
			PutBlock("0");
		} 
		
		
		private void PutRegion(string regionId) {	
			regionHeader = "Region: " + locationName[Convert.ToInt32(regionId)+8];
			DataTable dtStates = lookup.GetStateList(Convert.ToInt32(regionId)).Tables[0];
			for (int index = 0; index < dtStates.Rows.Count; index++){
				string stateId = dtStates.Rows[index][0].ToString();
				if (stateId.Equals("3") || stateId.Equals("14")|| stateId.Equals("75")) continue;
				stateHeader = "State: " + dtStates.Rows[index][2].ToString();
				iaHeader = "";
				PutBlock(dtStates.Rows[index][0].ToString());
			}
			
			stateHeader= ""; 
			PutBlock(regionId);
		} 

		private void PutState(string stateId){
			DataTable stateInfo = lookup.GetStateInfo(stateId).Tables[0];
			regionHeader = "Region: " + stateInfo.Rows[0][5];
			stateHeader = "State: " + stateInfo.Rows[0][2];

			DataTable dtIAs = lookup.GetEARSAgency(stateId).Tables[0];
			for (int index = 0; index < dtIAs.Rows.Count; index++){
				iaHeader = "IA: " + dtIAs.Rows[index][0].ToString();
				PutBlock(dtIAs.Rows[index][0].ToString());
			}

			iaHeader = "";
			PutBlock(stateId);
		}


		private void PutAgency(string agencyId){
			DataTable agencyInfo = lookup.GetAgencyInfo(agencyId).Tables[0];
			regionHeader = "Region: " + agencyInfo.Rows[0]["RegionName"];
			stateHeader = "State: " + agencyInfo.Rows[0]["StateName"];
			iaHeader = "IA: " + agencyId;

			PutBlock(agencyId);
		}

		
		private void PutBlock(string locationId){
			SAWorksheet sheet = createOneSheet(locationId);
			BindData(sheet, locationId);
		}
		
		
		protected virtual void BindData(SAWorksheet sheet, string locationId){
			allData.RowFilter = "";
			allData.RowFilter = "locationId ='" + locationId+ "'";
			foreach (DataRowView row in allData){
				string elementId = row["ElementId"].ToString();
				string cellValue = row["CellValue"].ToString();
				if(!formRowMap.ContainsKey(elementId)||!formColumnMap.ContainsKey(elementId)) continue;
				int colIndex = Convert.ToInt32(formColumnMap[elementId].ToString());
				int rowIndex = Convert.ToInt32(formRowMap[elementId].ToString());
				sheet.Cells[rowIndex,colIndex].Value = Convert.ToDecimal(cellValue);
			}
			if (allData.Count<1) {
				sheet.Cells[noDataNoteRow,1].Value  = "No data found.";
				sheet.Cells[noDataNoteRow,1].Format.Font.Bold = 2;
				sheet.Cells[noDataNoteRow,1].Format.Font.Color = 255;
			}
			ProcessChart(sheet, allData.Count);
		}

		protected virtual void ProcessChart(SAWorksheet sheet, int dataCount){
		}

		protected void HideChart(SAWorksheet sheet){
			for (int i = chartStartRow; i<=chartEndRow; i++)
				sheet.Cells.set_RowHeight(i,0);
		}

		
		private SAWorksheet createOneSheet(string locationId) {
			sheetNumber++; 
			SAWorksheet sheet = xlApp.Worksheets[sheetNumber]; 
			SetupPage(sheet,locationId);
			return sheet; 
		}	
		
		
		private void SetupPage(SAWorksheet sheet,string locationId){
			sheet.Cells[4,yearTitleColumnIndex].Value = fiscalYearTitle;
			sheet.Cells[1,timeTitleColumnIndex].Value = dateTitle;
			sheet.Cells[2,timeTitleColumnIndex].Value = timeTitle;
			sheet.Cells[2,1].Value = regionHeader;
			sheet.Cells[3,1].Value = stateHeader;
			sheet.Cells[4,1].Value = iaHeader;
			sheet.Name = (iaHeader=="")?((stateHeader=="")?regionHeader.Replace("Region: ", ""):stateHeader.Replace("State: ", "")):locationId;
			SetEARSFooter(sheet);
		}


		public void SetEARSFooter(SAWorksheet sheet) {
//			sheet.PageSetup.LeftFooter = FOOTER_LEFT;
//			sheet.PageSetup.CenterFooter = FOOTER_CENTER;
//			sheet.PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
		}

		
		protected virtual DataSet GetAllData(){
			this.ElementList = GetElementList();
			NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.ElementList, this.TimeList, this.LocationList,lookup.GetReportCutOffTime("EARSR1",DataBaseName) );
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ndbQuery.Sql + "    SELECT ElementId, LocationId, AgencyId, StateId, RegionId, LookupId, CellValue FROM @MeasureTime" );
		}

		protected virtual string GetElementList(){
			return "";
		}

		protected virtual string GetTempDataSql(){
			return "";
		}


		protected virtual string GetFinalSql(){

			StringBuilder sqlCount = new StringBuilder(GetTempDataSql());
			sqlCount.Replace("$FiscalYear$", this.TimeList.Substring(0,4));
			sqlCount.Append(@"    INSERT INTO @MeasureTime ");
			
			sqlCount.Append(GetCellValueEachLocationLevel(true,false,false));
			sqlCount.Append(" UNION ");
			sqlCount.Append(GetCellValueEachLocationLevel(false,true,false));
			sqlCount.Append(" UNION ");
			sqlCount.Append(GetCellValueEachLocationLevel(false,false,true));
			sqlCount.Append(" UNION ");
			sqlCount.Append(GetCellValueEachLocationLevel(false,false,false));

			sqlCount.Replace("$LocationString$", this.LocationList);
			return sqlCount.ToString();
		}


		protected virtual string GetCellValueEachLocationLevel(bool isAgency, bool isState, bool isRegion){
			StringBuilder  sql = new StringBuilder(@"
				SELECT M.ElementId AS ElementId, $LocationId$ AS LocationId, $AgencyId$ As AgencyId, $StateId$ As StateId, $RegionId$ As RegionId, TimeId, M.FiscalYear FiscalYear, M.FiscalQuarter FiscalQuarter, M.FiscalMonth FiscalMonth, 
					M.ProgramGroupType, M.ProgramGroup,  M.LookupId, 
					SUM(CellValue) CellValue,  
					0 As IsSystemEstimate,
					0 As IsUserEstimate,
					0 As IsBlend
				FROM @MeasureTemp M INNER JOIN FSplitLocationString('$LocationString$') E ON CAST($LocationId$ AS VARCHAR(15)) = E.LocationId
				GROUP BY M.ElementId, $AgencyGroup$ $StateGroup$ $RegionGroup$ M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.TimeId, M.ProgramGroupType, M.ProgramGroup,  M.LookupId
			");
			string locationId = isAgency?"M.AgencyId":(isState?"M.StateId":(isRegion?"M.RegionId":"'0'"));
			sql.Replace("$LocationId$", locationId);
			sql.Replace("$AgencyId$", isAgency?"M.AgencyId":"NULL");
			sql.Replace("$StateId$", isState?"M.StateId":"NULL");
			sql.Replace("$RegionId$", isRegion?"M.RegionId":"NULL");
			sql.Replace("$AgencyGroup$", isAgency?"M.AgencyId,":" ");
			sql.Replace("$StateGroup$", isState?"M.StateId,":" ");
			sql.Replace("$RegionGroup$", isRegion?"M.RegionId,":" ");
		
			return sql.ToString();
		}

	}


	public class NdbEARSR1 : NdbEARSR178{

		protected override void Init(){
			this.ReportName = "EARS R1";
			this.TemplateFileName = "EARSR1.xlsx";
			timeTitleColumnIndex=8;
			yearTitleColumnIndex=2;
			chartStartRow=27;
			chartEndRow = 58;
			noDataNoteRow = 5;
		}


		
		protected override void BuildMap(){
			
			base.BuildMap();
			
			int startRow = 6; int startColumn = 1; int columnStep = 2;
			
			formColumnMap.Add("75502", startColumn+columnStep*1); formRowMap.Add("75502",startRow+1);
			formColumnMap.Add("75512", startColumn+columnStep*2); formRowMap.Add("75512",startRow+1);
			formColumnMap.Add("75522", startColumn+columnStep*3); formRowMap.Add("75522",startRow+1);

			formColumnMap.Add("75501", startColumn+columnStep*1); formRowMap.Add("75501",startRow+2);
			formColumnMap.Add("75511", startColumn+columnStep*2); formRowMap.Add("75511",startRow+2);
			formColumnMap.Add("75521", startColumn+columnStep*3); formRowMap.Add("75521",startRow+2);

			formColumnMap.Add("75504", startColumn+columnStep*1); formRowMap.Add("75504",startRow+5);
			formColumnMap.Add("75514", startColumn+columnStep*2); formRowMap.Add("75514",startRow+5);
			formColumnMap.Add("75524", startColumn+columnStep*3); formRowMap.Add("75524",startRow+5);

			formColumnMap.Add("75503", startColumn+columnStep*1); formRowMap.Add("75503",startRow+6);
			formColumnMap.Add("75513", startColumn+columnStep*2); formRowMap.Add("75513",startRow+6);
			formColumnMap.Add("75523", startColumn+columnStep*3); formRowMap.Add("75523",startRow+6);

			formColumnMap.Add("75506", startColumn+columnStep*1); formRowMap.Add("75506",startRow+9);
			formColumnMap.Add("75516", startColumn+columnStep*2); formRowMap.Add("75516",startRow+9);
			formColumnMap.Add("75526", startColumn+columnStep*3); formRowMap.Add("75526",startRow+9);

			formColumnMap.Add("75505", startColumn+columnStep*1); formRowMap.Add("75505",startRow+10);
			formColumnMap.Add("75515", startColumn+columnStep*2); formRowMap.Add("75515",startRow+10);
			formColumnMap.Add("75525", startColumn+columnStep*3); formRowMap.Add("75525",startRow+10);

			formColumnMap.Add("75508", startColumn+columnStep*1); formRowMap.Add("75508",startRow+13);
			formColumnMap.Add("75518", startColumn+columnStep*2); formRowMap.Add("75518",startRow+13);
			formColumnMap.Add("75528", startColumn+columnStep*3); formRowMap.Add("75528",startRow+13);

			formColumnMap.Add("75507", startColumn+columnStep*1); formRowMap.Add("75507",startRow+14);
			formColumnMap.Add("75517", startColumn+columnStep*2); formRowMap.Add("75517",startRow+14);
			formColumnMap.Add("75527", startColumn+columnStep*3); formRowMap.Add("75527",startRow+14);

			formColumnMap.Add("75007", startColumn+columnStep*1); formRowMap.Add("75007",startRow+17);
			formColumnMap.Add("75012", startColumn+columnStep*2); formRowMap.Add("75012",startRow+17);
			formColumnMap.Add("75017", startColumn+columnStep*3); formRowMap.Add("75017",startRow+17);

//			formColumnMap.Add("75510", startColumn+5); formRowMap.Add("75510",32);
//			formColumnMap.Add("75509", startColumn+6); formRowMap.Add("75509",32);
//
//			formColumnMap.Add("75520", startColumn+5); formRowMap.Add("75520",33);
//			formColumnMap.Add("75519", startColumn+6); formRowMap.Add("75519",33);
//
//			formColumnMap.Add("75530", startColumn+5); formRowMap.Add("75530",34);
//			formColumnMap.Add("75529", startColumn+6); formRowMap.Add("75529",34);

			formColumnMap.Add("75510", startColumn+1); formRowMap.Add("75510",55);
			formColumnMap.Add("75509", startColumn+2); formRowMap.Add("75509",55);

			formColumnMap.Add("75520", startColumn+1); formRowMap.Add("75520",56);
			formColumnMap.Add("75519", startColumn+2); formRowMap.Add("75519",56);

			formColumnMap.Add("75530", startColumn+1); formRowMap.Add("75530",57);
			formColumnMap.Add("75529", startColumn+2); formRowMap.Add("75529",57);
		}

		
		
		protected override void ProcessChart(SAWorksheet sheet, int dataCount) {
			if (dataCount < 1) HideChart(sheet);
		}


		protected override string GetElementList(){
			return "75007,75012,75017,75501,75502,75503,75504,75505,75506,75507,75508,75509,75510,75511,75512,75513,75514,75515,75516,75517,75518,75519,75520,75521,75522,75523,75524,75525,75526,75527,75528,75529,75530,";
		}
	}
}

