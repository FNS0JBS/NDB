using System;
using System.Data;
using System.Collections;
using System.Text;
using System.Data.SqlClient;
using System.Web;

using Ndb8.Business.Query;
using Ndb8.Common;
using Ndb8.DataAccess;
using SoftArtisans.OfficeWriter.ExcelWriter;



namespace Ndb8.Business
{

	public class NdbSNCT004R1: NdbReport{

		protected int sheetNumber, endMonth;
		protected DataView allData;

		protected string FYHeader, dateTitle, timeTitle,locationId, regionHeader, stateHeader, tabName;
		private string[] regionName= {"Northeast","Mid-Atlantic","Southeast","Midwest","Southwest","Mountain Plains","Western", "", "National"};
		private string[] regionShortName= {"NERO","MARO","SERO","MWRO","SWRO","MPRO","WRO"};
		private string[] monthName= {"January","February","March","April","May","June","July","August","September","October","November","December"};
		string errorString = "There are no data for the selected criteria.";
		public const string Note1 = "This report is based in part on preliminary data submitted by agencies. Users " + 
			"should anticipate changes in future reports as agencies finalize monthly data.";
		public const string Note2 = "* ESTIMATED -- Prior Month Data used for one or more Indian Reservations.";


		public NdbSNCT004R1() {
			lookup = new Lookup();
			sheetNumber = 0;
			this.DataBaseName = NdbConstant.DB_PRELOAD;
		}

		
		public override SAExcelApplication GenerateWorkBook() {

			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNCT004R1.xlsx",false);

			dateTitle = "DATE: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			timeTitle = "TIME: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");
			GetLocationList();
			allData = new DataView(GetAllData().Tables[0]);

			long type = (locationId=="X")?0:Convert.ToInt64(locationId);
			if(locationId=="X")
				PutUS();
			else 
				PutBlock(type);

			if (sheetNumber >=1)
			{
				xlApp.Worksheets[1].Visible = SAXlSheetVisibility.saxlSheetVeryHidden;
				xlApp.Worksheets[2].SelectSheet();
			}
			return xlApp;
		}

		
		private void PutUS() { 
			for (int i = -8; i<= -2; i++) 
				PutBlock(i); 

			regionHeader = "U.S.";
			PutBlock(0);
		} 


		private void SetupLocationHeader(int locationType){

			if (locationType>0 && locationType < 99) return;
			
			regionHeader="";
			stateHeader="";
			tabName= "";
			

			if (locationType == 0) {regionHeader = "National Total"; tabName = "US"; return;}
			if (locationType < 0)  {regionHeader = "Region: " + regionName[Convert.ToInt32(locationType)+8];
									tabName = regionShortName[Convert.ToInt32(locationType)+8];
									return;}

		}
		
		
		private void SetupOneBlock(SAWorksheet sheet, int startRow, string locationId ){


			long locationType = Convert.ToInt64(locationId);
			
			if (locationType <= 0 )
				sheet.Cells[startRow,1].Value  = "Total: " + regionName[locationType+8] + ((locationType==0)?"":" Region"); 
			else if ( locationType < 999)
				sheet.Cells[startRow,1].Value  = "Total: " + lookup.GetStateInfo(locationId).Tables[0].Rows[0][1].ToString();
			else{
				DataTable agencyInfo = lookup.GetAgencyInfo(locationId).Tables[0];
				sheet.Cells[startRow,1].Value  = agencyInfo.Rows[0]["StateName"] + " - " + agencyInfo.Rows[0]["Name"];
				sheet.Cells[startRow,10].Value  = "AgencyId:       " + locationId;
			}
				
			sheet.Cells[startRow,1].Format.Font.Bold = 2;
			sheet.Cells[startRow,10].Format.Font.Bold = 2;
			sheet.Cells[startRow+1,1].Value  = "HH Cert";
			sheet.Cells[startRow+2,1].Value  = "HH Part";
			sheet.Cells[startRow+3,1].Value  = "People Part";
			sheet.Cells[startRow+4,1].Value  = "People % Chg";

		}

		private void PutBlock(long locationType){
			if (locationId == "X") {
				allData.RowFilter = "";
				allData.RowFilter = ((locationType==0)?"locationId ='":"regionId ='") + locationType+ "'";
				if ( allData.Count < 1) return;
				xlApp.Worksheets[1].Copy(); 
				sheetNumber++; 
			}
			SAWorksheet sheet = xlApp.Worksheets[sheetNumber+1];

			int blockCount = 0; 
			string prevLocationId = "";
			int rowIndex = 0;
			int columnIndex = 0;
			if (allData.Count< 1) 
				sheet.Cells[9,1].Value  = errorString;
			else{
				foreach (DataRowView row in allData){
					string elementId = row["ElementId"].ToString();
					string recordLocationId = row["locationId"].ToString();
					string cellValue = row["CellValue"].ToString();
					bool flaged = (Convert.ToInt32(row["IsSystemEstimate"].ToString())>0)? true:false;

					if (!recordLocationId.Equals(prevLocationId)) { prevLocationId =recordLocationId; blockCount++; SetupOneBlock(sheet, 9+(blockCount-1)*5, recordLocationId); }
					columnIndex  = 2+ 2*(Convert.ToInt32(row["FiscalMonth"].ToString())-1);
					rowIndex = (Convert.ToInt32(elementId) -16000) + (9+(blockCount-1)*5);
					sheet.Cells[rowIndex,columnIndex].Value = Convert.ToDecimal(cellValue);
					if (flaged) sheet.Cells[rowIndex,columnIndex+1].Value = "*";
				}

				sheet.Cells[12+blockCount*5,1].Value = Note1;
				sheet.Cells[11+blockCount*5,1].Value = Note2;
			}
			sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,13+(blockCount*5),26);
			SetupLocationHeader(Convert.ToInt32(locationType));
			SetupPage(sheet);
		}


		private void SetupPage(SAWorksheet sheet){
			sheet.Cells[4,11].Value = FYHeader;
			sheet.Cells[1,26].Value = dateTitle;
			sheet.Cells[2,26].Value = timeTitle;
			sheet.Cells[3,1].Value = regionHeader;
			sheet.Cells[2,1].Value = stateHeader;
			sheet.Name= tabName;
			sheet.ShowGridlines = 0;
			SetFooter(sheet);
		}


		public void SetFooter(SAWorksheet sheet) {
			sheet.PageSetup.HeaderMargin = 0.25;
			sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only. Not Authorized for Release.";
			sheet.PageSetup.LeftFooter = "&8Source: National Data Bank (NDB), USDA/Food and Nutrition Service";
			sheet.PageSetup.RightFooter = "&8Page &P of &N";
	}

		
		protected virtual string GetElementList(){
			return "16001,16002,16003,";
		}

		protected override void GetTimeList() {
			int cutoff = lookup.GetReportCutOffTime("SNCT004R1", this.DataBaseName);
			int tempTime = Convert.ToInt32(this.TimeIn.Split(new Char[]{','})[0]);
			tempTime = (tempTime > 9999)? tempTime:tempTime*100+9;

			endMonth = (tempTime>cutoff)? cutoff:tempTime;
			int countMonth = endMonth %100;
			countMonth = (countMonth >= 10)?(countMonth-9):(countMonth+3);

			_timeList = lookup.GetCYMonthList(endMonth, (0-countMonth+1));
			FYHeader = "FISCAL YEAR : " + lookup.GetFiscalYear(endMonth) + " THRU : " + (endMonth/100).ToString() + " " + monthName[(endMonth%100)-1];
		}

		
		protected override void GetLocationList() {

			locationId = this.LocationIn.Split(new Char[]{','})[0];
			long type = (locationId =="X")?0:Convert.ToInt64(locationId);

			if(locationId == "X"){
				for ( int i = -8; i<= -2;i++)
					_locationList += lookup.GetStateByRegion(i) + GetAgencyList(i.ToString()) + i.ToString()+",";
				_locationList +="0";
			}
			else if (type < 0) 
				_locationList = lookup.GetStateByRegion(Convert.ToInt32(locationId))+GetAgencyList(locationId) + type.ToString()+",0";
			else if (type >0 && type < 100){
				DataTable stateInfo = lookup.GetStateInfo(locationId).Tables[0];
				regionHeader = "Region: " + regionName[Convert.ToInt32(stateInfo.Rows[0][3].ToString())+8];
				stateHeader = "State: " + stateInfo.Rows[0][1].ToString();
				tabName = stateInfo.Rows[0][2].ToString();
				_locationList= GetAgencyList(locationId.ToString()) + locationId.ToString()+","+ stateInfo.Rows[0][3].ToString()+",0"; 
				}
			else
				_locationList = locationId.ToString();

		}


		protected string GetAgencyList(string locationId){
			StringBuilder sql = new StringBuilder(@"
					SELECT APFW.AgencyId
					FROM TAgency_Program_FormWhen APFW 
						INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId
						INNER JOIN TState ST ON A.StateId = ST.StateId
					WHERE APFW.ProgramId = 'FDPIR' AND APFW.FormId = '152' AND $CYMonthEnd$ <= APFW.CYMonthEnd AND ST.$ID$ = $LocationId$
				");
			sql = sql.Replace("$CYMonthEnd$", endMonth.ToString());
			sql = sql.Replace("$LocationId$", locationId);
			sql = sql.Replace("$ID$", ((Convert.ToInt32(locationId) <0)?"RegionId":"StateId"));
			DataTable dtAgency= (SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString())).Tables[0];

			string agencyList = "";
			for (int index = 0; index < dtAgency.Rows.Count; index++){
				agencyList += dtAgency.Rows[index][0].ToString() + ",";
			}
			return agencyList;
		}

		protected DataSet GetAllData(){
			this.ElementList = GetElementList();
			NdbQuery ndbQuery = new NdbQuery(this.DataBaseName, this.ElementList, this.TimeList, this.LocationList );
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ndbQuery.Sql + "    SELECT ElementId, FiscalMonth, LocationId, AgencyId, StateId, RegionId, LookupId, CellValue, IsSystemEstimate FROM @MeasureTime ORDER BY ISNULL(RegionId,0), ISNULL(StateId,99), ISNULL(AgencyId, 9999999)" );
		}
	}
}
