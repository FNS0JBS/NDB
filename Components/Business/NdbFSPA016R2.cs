using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbFSPA016R2 : NdbReport {
		const int WORKSHEET_COUNT = 50;
		const string BENEFIT_TYPE_NONCOUPON_TOTALS = "Noncoupon Issuance Totals";
		const string BENEFIT_TYPE_COUPON_NONCOUPON_TOTALS = "Coupon & Noncoupon Totals";
		const string LOCATION_TYPE_US = "National Total";


		protected string[] timeArray;
		protected string[] projectArray;
		int reportYear, MonthCount;
		string CYMonthStart, CYMonthEnd, sqlTime, sqlLocation, ProgramIdList;
		DataSet dsCoupon, dsNonCoupon;
		int WorksheetMaxCount, worksheetCount;
		string[] WorksheetNames;
		object[]  emptyData1 = new object[12];
		object[,] emptyData2 = new object[1,12];


		public NdbFSPA016R2() 
		{
			this.ReportName = "FSPA016R2";
			for (int i=0; i<12; i++) 
			{
				emptyData1[i] = "";
				emptyData2[0, i] = "";
			}
		}

		public override SAExcelApplication GenerateWorkBook() {
			string sql, Region, State, WorksheetName;
			string emptyRegion = "", emptyState = "", emptyProgram = "";
			int timeStrYear, timeStrMonth;

			sql = "SELECT RegionId, Name, Shortname from TRegion";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			DataTable dtRegion = dsRegion.Tables[0];


			string FYHeader = "";
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			string projectStr = this.ProjectIn;
			timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));
			if (timeStr.Length == 4)
			{
				string cutoff = lookup.GetReportCutOffTime("FSPA007R3", NdbConstant.DB_ANALYSIS).ToString();
				int cutoffYear = Convert.ToInt32(cutoff.Substring(0,4));
				int cutoffMonth = Convert.ToInt32(cutoff.Substring(4));
				int cutoffFY = cutoffYear;
				if (cutoffMonth >= 10) cutoffFY++;

				reportYear = timeStrYear;

				if (reportYear == cutoffFY)
				{
					/*
					 * If the report year is the current fiscal year,
					 * then run report up to the current cutoff month.
					 */
					CYMonthStart = (reportYear-1) + "10";
					CYMonthEnd = cutoff;
					if (10 <= cutoffMonth)
						MonthCount = cutoffMonth - 9;
					else
						MonthCount = cutoffMonth + 3;
					DateTime dt = new DateTime(cutoffYear, cutoffMonth, 1);
					FYHeader = "FISCAL YEAR TO DATE (" + dt.ToString("MMM").ToUpper() + " " + cutoffYear.ToString() + ") TOTALS";
				}
				else
				{
					/*
					 * If the report year is prior to the current fiscal year,
					 * then run report for all 12 months.
					 */
					CYMonthStart = (reportYear-1) + "10";
					CYMonthEnd = reportYear + "09";
					MonthCount = 12;
					FYHeader = "FISCAL YEAR TO DATE (SEP " + reportYear.ToString() + ") TOTALS";
				}
			}
			else if (timeStr.Length == 6)
			{
				timeStrMonth = Convert.ToInt32(timeStr.Substring(4,2));
				if (10 <= timeStrMonth)
				{
					reportYear = timeStrYear + 1;
					CYMonthStart = timeStrYear + "10";
					MonthCount = timeStrMonth - 9;
				}
				else
				{
					reportYear = timeStrYear;
					CYMonthStart = (reportYear-1) + "10";
					MonthCount = timeStrMonth + 3;
				}
				CYMonthEnd = timeStr;
				DateTime dt = new DateTime(timeStrYear, timeStrMonth, 1);
				FYHeader = "FISCAL YEAR TO DATE (" + dt.ToString("MMM yyyy").ToUpper() + ") TOTALS";
			}
			sqlTime = "CYMONTH BETWEEN '" + CYMonthStart + "' AND '" + CYMonthEnd + "'";

			GetProjectList();
			if (this.ProjectIn.IndexOf("ALL") >= 0)
				emptyProgram = "Program:  ALL";
			else
				emptyProgram = GetProgramDescription(projectArray[0].ToString());


			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA016R2.xlsx", false);


			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			if (locationStr == "X")
			{
				/******************************************
				 * ALL - include States, Regions, and US
				 *****************************************/
				WorksheetMaxCount = 500;
				WorksheetNames = new string [WorksheetMaxCount];
				emptyRegion = "Location:  ALL";
				emptyState = "";

				for (int i=0; i<dtRegion.Rows.Count; i++)
				{
					string RegionId = dtRegion.Rows[i][0].ToString();
					Region = "Region:  " + dtRegion.Rows[i][1].ToString();

					//
					//	State Total
					//
					sql = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + RegionId;
					SqlDataReader drState = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql);
					while (drState.Read())
					{
						string StateId = drState[0].ToString();
						sqlLocation = "StateId = " + StateId;
						WorksheetName = drState[2].ToString();
						State = "State:  " + drState[1].ToString();
						dsCoupon = GetProgramsByBenefitType(true, StateId, CYMonthStart, CYMonthEnd);
						dsNonCoupon = GetProgramsByBenefitType(false, StateId, CYMonthStart, CYMonthEnd);
						BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
					}
					
					//
					//	Regional Total
					//
					sqlLocation = "RegionId = " + RegionId;
					WorksheetName = dtRegion.Rows[i][2].ToString();
					State = "";
					dsCoupon = GetProgramsByBenefitType(true, RegionId, CYMonthStart, CYMonthEnd);
					dsNonCoupon = GetProgramsByBenefitType(false, RegionId, CYMonthStart, CYMonthEnd);
					BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
				}
				
				
				//
				// US Total
				//
				sqlLocation = "";
				WorksheetName = "US";
				Region = LOCATION_TYPE_US;
				State = "";
				dsCoupon = GetProgramsByBenefitType(true, "0", CYMonthStart, CYMonthEnd);
				dsNonCoupon = GetProgramsByBenefitType(false, "0", CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
			}
			else if (locationStr == "0")
			{
				/**********
				 * US
				 *********/
				WorksheetMaxCount = 50;
				WorksheetNames = new string [WorksheetMaxCount];

				sqlLocation = "";
				WorksheetName = "US";
				Region = LOCATION_TYPE_US;
				emptyRegion = Region;
				State = "";
				emptyState = State;
				dsCoupon = GetProgramsByBenefitType(true, "0", CYMonthStart, CYMonthEnd);
				dsNonCoupon = GetProgramsByBenefitType(false, "0", CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
			}
			else if (Convert.ToInt32(locationStr) < 0) 
			{
				/**********
				 * Region
				 *********/
				WorksheetMaxCount = 250;
				WorksheetNames = new string [WorksheetMaxCount];
				Region = GetRegionName(dtRegion, locationStr);
				Region = "Region:  " + Region.Replace(" Region", "");
				emptyRegion = Region;
				emptyState = "";

				//
				//	Process individual states within the selected region
				//
				sql = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + locationStr;
				SqlDataReader drState = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				while (drState.Read())
				{
					string StateId = drState[0].ToString();
					sqlLocation = "StateId = " + StateId;
					State = "State:  " + drState[1].ToString();
					WorksheetName = drState[2].ToString();
					dsCoupon = GetProgramsByBenefitType(true, StateId, CYMonthStart, CYMonthEnd);
					dsNonCoupon = GetProgramsByBenefitType(false, StateId, CYMonthStart, CYMonthEnd);
					BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
				}


				//
				//  Region Total
				//
				sqlLocation = "RegionId = " + locationStr;
				WorksheetName = GetRegionShortName(dtRegion, locationStr);
				State = "";
				dsCoupon = GetProgramsByBenefitType(true, locationStr, CYMonthStart, CYMonthEnd);
				dsNonCoupon = GetProgramsByBenefitType(false, locationStr, CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);

			
				//
				// US Total
				//
				sqlLocation = "";
				WorksheetName = "US";
				Region = LOCATION_TYPE_US;
				State = "";
				dsCoupon = GetProgramsByBenefitType(true, "0", CYMonthStart, CYMonthEnd);
				dsNonCoupon = GetProgramsByBenefitType(false, "0", CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
			}
			else if (Convert.ToInt32(locationStr) > 0)
			{
				/**********
				 * State
				 *********/
				WorksheetMaxCount = 50;
				WorksheetNames = new string [WorksheetMaxCount];

				//
				//	Process the selected individual state
				//
				sqlLocation = "StateId = " + locationStr;
				sql = "SELECT R.RegionId, R.Name, R.Shortname, S.Name, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND S.StateId = " + locationStr;
				DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				string RegionId = dsState.Tables[0].Rows[0][0].ToString();
				Region = dsState.Tables[0].Rows[0][1].ToString();
				Region = "Region:  " + Region.Replace(" Region", "");
				emptyRegion = Region;
				string RegionShortname = dsState.Tables[0].Rows[0][2].ToString();
				State = "State:  " + dsState.Tables[0].Rows[0][3].ToString();
				emptyState = State;
				WorksheetName = dsState.Tables[0].Rows[0][4].ToString();
				dsCoupon = GetProgramsByBenefitType(true, locationStr, CYMonthStart, CYMonthEnd);
				dsNonCoupon = GetProgramsByBenefitType(false, locationStr, CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);

				//
				//	Region Total
				//
				sqlLocation = "RegionId = " + RegionId;
				WorksheetName = RegionShortname;
				State = "";
				dsCoupon = GetProgramsByBenefitType(true, RegionId, CYMonthStart, CYMonthEnd);
				dsNonCoupon = GetProgramsByBenefitType(false, RegionId, CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);


				//
				// US Total
				//
				sqlLocation = "";
				WorksheetName = "US";
				Region = LOCATION_TYPE_US;
				State = "";
				dsCoupon = GetProgramsByBenefitType(true, "0", CYMonthStart, CYMonthEnd);
				dsNonCoupon = GetProgramsByBenefitType(false, "0", CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
			}


//			for (int i = worksheetCount+1; i <= WORKSHEET_COUNT; i++)
//			{
//				BindEmptyData();
//			}
//
//			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);

			/*
			 * Assign sequential numbers (1)...(n) to Excel worksheets having the location 
			 * (i.e. region or state) name
			 */
			int index = 0;
			for (int i = 1; i < WorksheetMaxCount-1; i++)
			{
				if (WorksheetNames[i] != null)
				{
					if (WorksheetNames[i] == WorksheetNames[i+1])
					{
						index++;
						WorksheetNames[i] += " (" + index.ToString() + ")";
						if ((i+1) == (WorksheetMaxCount-1))
						{
							index++;
							WorksheetNames[i+1] += " (" + index.ToString() + ")";
						}
					}
					else
					{
						if ((i > 1) && (WorksheetNames[i-1].IndexOf(WorksheetNames[i]) >= 0))
						{
							index++;
							WorksheetNames[i] += " (" + index.ToString() + ")";
						}
						index = 0;
					}
				}
				else break;
			}

			if (worksheetCount == 0)
			{
				SAWorksheet sheet = xlApp.Worksheets[1];
				sheet.Cells[2,1].Value = emptyRegion;
				sheet.Cells[3,1].Value = emptyState;
				sheet.Cells[4,1].Value = emptyProgram;
//				sheet.Cells[3,5].Value = "FOOD STAMP DATA FOR FISCAL YEAR " + reportYear.ToString();
				sheet.Cells[3,5].Value = "SUPPLEMENTAL NUTRITION ASSISTANCE DATA FOR FISCAL YEAR " + reportYear.ToString();
				sheet.Cells[4,5].Value = FYHeader;
				sheet.Cells[1,21].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,21].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				int BorderColor = sheet.Cells[11,1].Format.get_BorderColor(SACellBorderIndex.sabpBottom); 
				for (int row=7; row<=26; row++)
					for (int col=1; col<=21; col++)
					{
						sheet.Cells[row, col].ClearContents();
						sheet.Cells[row, col].Format.set_BorderLineStyle(SACellBorderIndex.sabpOutline, SABorderLineStyle.sadgNone);
					}
				for (int col=1; col<=21; col++)
				{
					sheet.Cells[6, col].Format.set_BorderColor(SACellBorderIndex.sabpBottom, BorderColor);
					sheet.Cells[6, col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgMedium);
				}
				sheet.Cells[8,1].Format.Font.Size = 8;
				sheet.Cells[8,1].Value = "No data found for the selected criteria";
				sheet.Cells[8,1].Format.WrapText = 0;
			}
			else
			{
				for (int i=1; i<=worksheetCount; i++)
				{
					SAWorksheet sheet = xlApp.Worksheets[i];
//					sheet.Name = WorksheetNames[i];
					sheet.Name = WorksheetNames[i].Replace(".", "-");
					sheet.PageSetup.HeaderMargin = 0.25;
					sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
					sheet.PageSetup.LeftFooter = FOOTER_LEFT;
					sheet.PageSetup.CenterFooter = FOOTER_CENTER;
//					sheet.PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
//					sheet.Cells[1,1].Value = xlApp.Worksheets[1].Cells[1,1].Value.ToString().Replace("$DATABASENAME$",lookup.GetDatabaseDisplayText(DataBaseName));
//					for (int j=26; j<=36; j++)
//					{
//						sheet.Cells[j,11].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgNone);
//					}
				}


//				for (int i=worksheetCount+1; i<=WORKSHEET_COUNT; i++)
//				{
//					xlApp.Worksheets[i].Visible = SAXlSheetVisibility.saxlSheetHidden;
//				}
			}

			return xlApp;
		}

		private void BindByBenefitType(string sqlTime, string sqlLocation, 
			                           string WorksheetName, string FYHeader, 
			                           string Region, string State)
		{
			DataRow dr;
			string sqlBenefitType, BenefitType, ProgramId;//, LOC;
			string WorksheetName2;
			string CouponProgIdListActual = "", CouponProgIdListAll = "";
			string NonCouponProgIdListActual = "", NonCouponProgIdListAll = "";
			int CouponReportCount = 0, NonCouponReportCount = 0;
			bool ProgramIdMatch, CouponProgIdMatch = false, NonCouponProgIdMatch = false;


			/*
			 * Retrieve data for Food Stamp (Coupon) Benefit Type (FS)
			 * 
			 * dsCoupon contains all Coupon ProgramID(s) that are applicable
			 * for the selected location and time.  
			 */
			for (int i=0; i < dsCoupon.Tables[0].Rows.Count; i++)
			{
				dr = dsCoupon.Tables[0].Rows[i];
				ProgramId = dr[0].ToString();
				CouponProgIdListAll += "'" + ProgramId + "',";
				

				/*
				 * Loop thru applicable Coupon ProgramID(s) and 
				 * generate data for those that have been selected.
				 */
				ProgramIdMatch = false;
				if (this.ProjectIn.IndexOf("ALL") >= 0)
					ProgramIdMatch = true;
				else
				{
					for (int j=0; j<projectArray.Length; j++)
						if (ProgramId == projectArray[j].ToString())
						{
							ProgramIdMatch = true;
							break;
						}
				}

				CouponProgIdMatch |= ProgramIdMatch;

				if (ProgramIdMatch)
				{
					sqlBenefitType = "ProgramId = '" + ProgramId + "'";
					BenefitType = dr[1].ToString();
					WorksheetName2 = WorksheetName + " (" + ProgramId.Substring(4) + ")";
//***
//*** Disable LOC 
//***
//					if (State != "")
//					{
//						string StateId = sqlLocation.Substring(sqlLocation.Length-2);
//						LOC = GetLetterOfCredit(StateId, ProgramId);
//					}
//					else
//						LOC = "";
//***
//*** END Disable LOC
//***
					//if (BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId, LOC))
					if (BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId))
					{
						CouponReportCount++;
						CouponProgIdListActual += "'" + ProgramId + "',";
					}
				}
			}
			/*
			 * Retrieve data for Non-Coupon Benefit Types (CA, EB, FP)
			 * 
			 * dsNonCoupon contains all NonCoupon ProgramID(s) that are applicable
			 * for the selected location and time.  
			 */
			for (int i=0; i < dsNonCoupon.Tables[0].Rows.Count; i++)
			{
				dr = dsNonCoupon.Tables[0].Rows[i];
				ProgramId = dr[0].ToString();
				NonCouponProgIdListAll += "'" + ProgramId + "',";

				/*
				 * Loop thru applicable NonCoupon ProgramID(s) and 
				 * generate data for those that have been selected.
				 */
				ProgramIdMatch = false;
				if (this.ProjectIn.IndexOf("ALL") >= 0)
					ProgramIdMatch = true;
				else
				{
					for (int j=0; j<projectArray.Length; j++)
						if (ProgramId == projectArray[j].ToString())
						{
							ProgramIdMatch = true;
							break;
						}
				}

				NonCouponProgIdMatch |= ProgramIdMatch;

				if (ProgramIdMatch)
				{
					sqlBenefitType = "ProgramId = '" + dr[0].ToString() + "'";
					BenefitType = dr[1].ToString();
					WorksheetName2 = WorksheetName + " (" + ProgramId.Substring(4) + ")";
//***
//*** Disable LOC
//***
//					if (State != "")
//					{
//						string StateId = sqlLocation.Substring(sqlLocation.Length-2);
//						LOC = GetLetterOfCredit(StateId, ProgramId);
//					}
//					else
//						LOC = "";
//***
//*** END Disable LOC
//***

					//if (BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId, LOC))
					if (BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId))
					{
						NonCouponReportCount++;
						NonCouponProgIdListActual += "'" + ProgramId + "',";
					}
				}
			}


			// Remove trailing comma
			if (CouponProgIdListAll != "")
				CouponProgIdListAll = CouponProgIdListAll.Substring(0, CouponProgIdListAll.Length-1);
			if (CouponProgIdListActual != "")
				CouponProgIdListActual = CouponProgIdListActual.Substring(0, CouponProgIdListActual.Length-1);
			if (NonCouponProgIdListAll != "")
				NonCouponProgIdListAll = NonCouponProgIdListAll.Substring(0, NonCouponProgIdListAll.Length-1);
			if (NonCouponProgIdListActual != "")
				NonCouponProgIdListActual = NonCouponProgIdListActual.Substring(0, NonCouponProgIdListActual.Length-1);


			if (State != "")
			{
				/*
				 * Generating NonCoupon and Coupon+NonCoupon reports for a state
				 * 
				 * If more than one individual Non-Coupon Benefit Type is applicable, 
				 * retrieve data for combined Non-Coupon totals
				 */
				if (NonCouponReportCount > 1)
				{
					ProgramId = "";
					sqlBenefitType = "ProgramId IN (" + NonCouponProgIdListActual + ") ";
					BenefitType = BENEFIT_TYPE_NONCOUPON_TOTALS;
					WorksheetName2 = WorksheetName + " (Noncoupon)";
					//BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId, "");
					BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId);
				}
				/*
				 * If both Coupon and Non-Coupon Benefit Types are applicable, 
				 * retrieve data for this combination.
				 */
				if ((CouponReportCount > 0) && (NonCouponReportCount > 0))
				{
					ProgramId = "";
					sqlBenefitType = "ProgramId IN (" + CouponProgIdListActual + "," + NonCouponProgIdListActual + ") ";
					BenefitType = BENEFIT_TYPE_COUPON_NONCOUPON_TOTALS;
					WorksheetName2 = WorksheetName + " (Coupont+Noncoupon)";
					//BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId, "");
					BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId);
				}
			}
			else
			{
				/*
				 * Generating NonCoupon and Coupon+NonCoupon reports for a region or US level
				 * 
				 * If more than one individual Non-Coupon Benefit Type is applicable, 
				 * retrieve data for combined Non-Coupon totals
				 */
				if (dsNonCoupon.Tables[0].Rows.Count > 1)
				{
					ProgramId = "";
					sqlBenefitType = "ProgramId IN (" + NonCouponProgIdListAll + ") ";
					BenefitType = BENEFIT_TYPE_NONCOUPON_TOTALS;
					WorksheetName2 = WorksheetName + " (Noncoupon)";
					//BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId, "");
					BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId);
				}
				/*
				 * If both Coupon and Non-Coupon Benefit Types are applicable, 
				 * retrieve data for this combination.
				 */
				if ((dsCoupon.Tables[0].Rows.Count > 0) && (dsNonCoupon.Tables[0].Rows.Count > 0))
				{
					ProgramId = "";
					sqlBenefitType = "ProgramId IN (" + CouponProgIdListAll + "," + NonCouponProgIdListAll + ") ";
					BenefitType = BENEFIT_TYPE_COUPON_NONCOUPON_TOTALS;
					WorksheetName2 = WorksheetName + " (Coupont+Noncoupon)";
					//BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId, "");
					BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId);
				}			
			}
		}

		
//***
//*** Disable LOC
//***
//		private bool BindData(string sqlBenefitType, string sqlTime, string sqlLocation, 
//			                  string WorksheetName, string FYHeader, string Region, 
//			                  string State, string BenefitType, string ProgramId, string LOC)
//***
//*** END Disable LOC
//***
		private bool BindData(string sqlBenefitType, string sqlTime, string sqlLocation, 
			                  string WorksheetName, string FYHeader, string Region, 
							  string State, string BenefitType, string ProgramId)
		{
			/*
			 * FNS-46 Issuance
			 */
			string sqlSR1 = "SELECT CYM.CYMonth, CYM.MonthYear, " +
				//"CASE WHEN M.CellValue IS NULL THEN '0' ELSE ABS(M.CellValue) END, M.CellValue " +
				"ISNULL(M.CellValue, 0), M.CellValue " +
				"FROM (SELECT CYMonth, SUBSTRING(Description,1,3)+' '+CONVERT(VARCHAR(4),CalendarYear) AS MonthYear " + 
				"FROM TCYMonth WHERE " + sqlTime + ") CYM LEFT JOIN " +
				"(SELECT CYMonth, SUM(CellValue) AS CellValue " +
				"FROM $DB$..TMeasure032 WHERE " + sqlTime + " AND " + 
				"ElementId IN (32015,32016,32017,32018,32019,32020) AND " + 
				"IsSystemEstimate = 0 AND IsUserEstimate = 0 AND " + sqlBenefitType;
			if (sqlLocation != "") 	
				sqlSR1 += " AND " + sqlLocation;
			sqlSR1 += " GROUP BY CYMonth) M ON CYM.CYMonth = M.CYMonth ORDER BY CYM.CYMonth";
			sqlSR1 = sqlSR1.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			
//			/*
//			 * Active 46 Points
//			 */
//			string sqlSR3;
//			if (WorksheetName == "US")
//			{
//				sqlSR3 = "SELECT DISTINCT CYM.CYMonth, ISNULL(S1.ActivePoints, 0) " +
//						 "FROM (" +
//					     "SELECT CYMonth FROM TCYMonth WHERE " + sqlTime + 
//					     ") CYM " +
//					     "LEFT JOIN (" + 
//						 "SELECT T.CYMonth, COUNT(*) AS ActivePoints " +
//						 "FROM TCYMonth T " +
//						 "CROSS JOIN TAgency_Program_FormWhen APFW " +
//						 "WHERE APFW.FormId = '46' " +
//					     "AND APFW." + sqlBenefitType + " " +
//						 "AND T.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd " +
//						 "AND T." + sqlTime +
//					     "GROUP BY T.CYMonth" +
//						 ") S1 ON CYM.CYMonth = S1.CYMonth " +
//						 "ORDER BY CYM.CYMonth";
//			}
//			else
//			{
//				sqlSR3 = "SELECT DISTINCT CYM.CYMonth, ISNULL(S1.ActivePoints, 0) " +
//						 "FROM (" +
//						 "SELECT CYMonth FROM TCYMonth WHERE " + sqlTime + 
//						 ") CYM " +
//						 "LEFT JOIN (" + 
//						 "SELECT T.CYMonth, COUNT(*) AS ActivePoints " +
//						 "FROM TCYMonth T " +
//						 "CROSS JOIN TAgency_Program_FormWhen APFW " +
//					     "INNER JOIN TAgency A ON A.AgencyId = APFW.AgencyId " +
//					     "INNER JOIN TState S ON A.StateId = S.StateId " +
//						 "WHERE APFW.FormId = '46' " +
//						 "AND APFW." + sqlBenefitType + " " +
//						 "AND T.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd " +
//						 "AND T." + sqlTime + " " +
//					     "AND S." + sqlLocation + " " +		//<---
//						 "GROUP BY T.CYMonth" +
//						 ") S1 ON CYM.CYMonth = S1.CYMonth " +
//						 "ORDER BY CYM.CYMonth";
//			}
//
//
//			/*
//			 * Reports in System
//			 */
//			string sqlSR4;
//			if (WorksheetName == "US")
//			{
//				sqlSR4 = "SELECT DISTINCT CYM.CYMonth, ISNULL(S3.ActivePoints, 0) " +
//						 "FROM " +
//						 "(SELECT CYMonth FROM TCYMonth WHERE " + sqlTime + ") CYM " +
//						 "LEFT JOIN " +
//					     "(SELECT CYMonth, COUNT(*) AS ActivePoints " +
//					      "FROM (" +
//						        "SELECT DISTINCT S1.CYMonth, S1.ProgramId, S1.AgencyId " +
//						        "FROM (" +
//						              "SELECT T.CYMonth, APFW.ProgramId, APFW.AgencyId " +
//						              "FROM TCYMonth T " +
//						              "CROSS JOIN TAgency_Program_FormWhen APFW " +
//						              "WHERE APFW.FormId = '46' " +
//						              "AND APFW." + sqlBenefitType + " " +
//						              "AND T.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd " +
//						              "AND T." + sqlTime + 
//						              ") S1 " +
//						              "LEFT JOIN TMeasure32 M32 " +
//						              "ON S1.AgencyId = M32.AgencyId " +
//						              "AND S1.CYMonth = M32.CYMonth " +
//						              "AND S1.ProgramId = M32.ProgramId " +
//						              "AND M32.ElementId BETWEEN 32001 AND 32110 " +
//						        "WHERE M32.ElementId IS NOT NULL " +
//						        ") S2 " +
//					      "GROUP BY S2.CYMonth " +
//					     ") S3 ON CYM.CYMonth = S3.CYMonth " +
//						 "ORDER BY CYM.CYMonth";
//			}
//			else
//			{
//				sqlSR4 = "SELECT DISTINCT CYM.CYMonth, ISNULL(S3.ActivePoints, 0) " +
//					"FROM " +
//					"(SELECT CYMonth FROM TCYMonth WHERE " + sqlTime + ") CYM " +
//					"LEFT JOIN " +
//					"(SELECT CYMonth, COUNT(*) AS ActivePoints " +
//					"FROM (" +
//					"SELECT DISTINCT S1.CYMonth, S1.ProgramId, S1.AgencyId " +
//					"FROM (" +
//					"SELECT T.CYMonth, APFW.ProgramId, APFW.AgencyId " +
//					"FROM TCYMonth T " +
//					"CROSS JOIN TAgency_Program_FormWhen APFW " +
//					"WHERE APFW.FormId = '46' " +
//					"AND APFW." + sqlBenefitType + " " +
//					"AND T.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd " +
//					"AND T." + sqlTime + 
//					") S1 " +
//					"LEFT JOIN TMeasure32 M32 " +
//					"ON S1.AgencyId = M32.AgencyId " +
//					"AND S1.CYMonth = M32.CYMonth " +
//					"AND S1.ProgramId = M32.ProgramId " +
//					"AND M32.ElementId BETWEEN 32001 AND 32110 " +
//					"INNER JOIN TAgency A ON A.AgencyId = S1.AgencyId " +	//<---
//					"INNER JOIN TState S ON A.StateId = S.StateId " +		//<---
//					"WHERE M32.ElementId IS NOT NULL " +
//					"AND S." + sqlLocation + " " +							//<---
//					") S2 " +
//					"GROUP BY S2.CYMonth " +
//					") S3 ON CYM.CYMonth = S3.CYMonth " +
//					"ORDER BY CYM.CYMonth";
//			}


			/*
			 * FNS-46/388 Maximum Issuance
			 */
			string sqlSR5 = "SELECT CYM.CYMonth, NULL, ISNULL(M.CellValue, '0'), M.CellValue " +
					  "FROM (SELECT CYMonth FROM TCYMonth WHERE " + sqlTime + ") CYM LEFT JOIN " +
					  "(SELECT CYMonth, SUM(CellValue) AS CellValue " +
					  "FROM $DB$..TMeasure060 WHERE " + sqlTime + " AND " + 
					  "ElementId = 60001 AND " + 
				      "IsSystemEstimate = 0 AND IsUserEstimate = 0 AND " + sqlBenefitType;
			if (sqlLocation != "")
				sqlSR5 += " AND " + sqlLocation;
			sqlSR5 += " GROUP BY CYMonth) M ON CYM.CYMonth = M.CYMonth ORDER BY CYM.CYMonth";
			sqlSR5 = sqlSR5.Replace("$DB$", SqlAccess.SqlDB_Analysis);


			/*
			 * FNS-388 People and Households
			 */
			string sqlSR = "SELECT CYM.CYMonth, CYM.Month, ISNULL(M.CellValue, '0'), M.CellValue " +
				"FROM (SELECT CYMonth, UPPER(SUBSTRING(Description,1,3)) AS Month " + 
				"FROM TCYMonth WHERE " + sqlTime + ") CYM LEFT JOIN " +
				"(SELECT CYMonth, SUM(CellValue) AS CellValue " +
				"FROM $DB$..TMeasure030 WHERE " + sqlTime + " AND " + 
				"ElementId = $ElementId$ AND " + 
				"IsSystemEstimate = 0 AND IsUserEstimate = 0 AND " + sqlBenefitType;
			if (sqlLocation != "") 	
				sqlSR += " AND " + sqlLocation;
			sqlSR += " GROUP BY CYMonth) M ON CYM.CYMonth = M.CYMonth ORDER BY CYM.CYMonth";
			sqlSR = sqlSR.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			string sqlSR6 = sqlSR.Replace("$ElementId$", "30006");
			string sqlSR7 = sqlSR.Replace("$ElementId$", "30011");


			DataSet dataSR1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR1);
			DataSet dataSR5 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR5);
			DataSet dataSR6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR6);
			DataSet dataSR7 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR7);

			if (!(IsDatasetNull(dataSR1) && IsDatasetNull(dataSR5)  &&	
				IsDatasetNull(dataSR6) && IsDatasetNull(dataSR7)))
			{
				bool isLocationUS = (WorksheetName.Substring(0,2) == "US");
				DataSet dataSR3 = lookup.GetActive46ReportingPoints(isLocationUS, sqlTime, sqlBenefitType, sqlLocation);
				DataSet dataSR4 = lookup.Get46ReportsInSystem(SqlAccess.SqlDB_Analysis, isLocationUS, sqlTime, sqlBenefitType, sqlLocation);

				worksheetCount++;
				WorksheetNames[worksheetCount] = WorksheetName;
				SAWorksheet sheet = createOneSheet();


				/*
				 * Issuance
				 */
				double Col3, Col4;
				double totalIssuance = 0, totalPercentAccepted = 0, totalActivePoints = 0, totalInSystem = 0;
				double totalMaximumIssuance = 0, totalPeople = 0, totalHouseholds = 0;
				int countPeople = 0, countHouseholds = 0;
				object[] dataAR2 = new object[12];
				for (int i=0; i<MonthCount; i++)
				{
					totalIssuance += Convert.ToDouble(dataSR1.Tables[0].Rows[i][2]);

					Col3 = Convert.ToDouble(dataSR3.Tables[0].Rows[i][1]);
					Col4 = Convert.ToDouble(dataSR4.Tables[0].Rows[i][1]);
					//----------------------------------------------------------
					if (Col3 == 0)
					{
						dataAR2[i] = "0";
					}
					else
					{
						dataAR2[i] = Convert.ToDecimal((Col4/Col3)*100);
					}
					totalActivePoints += Col3;
					totalInSystem += Col4;

					totalMaximumIssuance += Convert.ToDouble(dataSR5.Tables[0].Rows[i][2]);

					if (dataSR6.Tables[0].Rows[i][3] != DBNull.Value)
					{
						totalPeople += Convert.ToDouble(dataSR6.Tables[0].Rows[i][2]);
						countPeople++;
					}

					if (dataSR7.Tables[0].Rows[i][3] != DBNull.Value)
					{
						totalHouseholds += Convert.ToDouble(dataSR7.Tables[0].Rows[i][2]);
						countHouseholds++;
					}
				}
				if (totalActivePoints > 0) totalPercentAccepted = (totalInSystem / totalActivePoints) * 100;
				if (countPeople > 0)       totalPeople /= countPeople;
				if (countHouseholds > 0)   totalHouseholds /= countHouseholds;	


				// Report Header
				sheet.Cells[2,1].Value = Region;
				sheet.Cells[3,1].Value = State;
//				sheet.Cells[4,1].Value = BenefitType;
				sheet.Cells[4,1].Value = "Program: " + ConvertDisplay.SwitchDisplay(ProgramId.ToString(), 0, "ProgramId").Replace("SNAP-", "");
					//				sheet.Cells[3,5].Value = "FOOD STAMP DATA FOR FISCAL YEAR " + reportYear.ToString();
					sheet.Cells[3,5].Value = "SUPPLEMENTAL NUTRITION ASSISTANCE DATA FOR FISCAL YEAR " + reportYear.ToString();
				sheet.Cells[4,5].Value = FYHeader;
				sheet.Cells[1,21].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,21].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
//***
//*** Disable LOC
//***
//				if (LOC != "")
//					sheet.Cells[4,21].Value = "LOC:  " + LOC;
//				else
//					sheet.Cells[4,21].Value = "";
//***
//*** END Disable LOC
//***

				string footnote;
				switch(BenefitType)
				{
					case BENEFIT_TYPE_COUPON_NONCOUPON_TOTALS:
						sheet.Cells[8,15].Value = "1/";
						footnote = "1/   Includes total benefits for state coupon issuance and benefits issuance for noncoupon projects (SSI, EBT, WRI AND PCO).";
						break;
					case BENEFIT_TYPE_NONCOUPON_TOTALS:
						sheet.Cells[8,15].Value = "2/";
						footnote = "2/   Includes total benefits for EBT operational and demonstration projects (SSI, EBT, WRI, and PCO).";
						break;
					default:
						sheet.Cells[8,15].Value = "";
						footnote = "";
						break;
				}

				for (int i=0; i<dataSR1.Tables[0].Rows.Count; i++)
				{
					sheet.Cells[12+i,1].Value = dataSR1.Tables[0].Rows[i][1];
					sheet.Cells[12+i,2].Value = dataSR1.Tables[0].Rows[i][2];
				}
				for (int i=0; i<dataAR2.Length; i++)
				{
					sheet.Cells[12+i,5].Value = dataAR2[i];
				}
				for (int i=0; i<dataSR3.Tables[0].Rows.Count; i++)
				{
					sheet.Cells[12+i,8].Value = dataSR3.Tables[0].Rows[i][1];
				}
				for (int i=0; i<dataSR4.Tables[0].Rows.Count; i++)
				{
					sheet.Cells[12+i,11].Value = dataSR4.Tables[0].Rows[i][1];
				}
				for (int i=0; i<dataSR5.Tables[0].Rows.Count; i++)
				{
					sheet.Cells[12+i,14].Value = dataSR5.Tables[0].Rows[i][2];
				}
				for (int i=0; i<dataSR6.Tables[0].Rows.Count; i++)
				{
					sheet.Cells[12+i,17].Value = dataSR6.Tables[0].Rows[i][2];
				}
				for (int i=0; i<dataSR7.Tables[0].Rows.Count; i++)
				{
					sheet.Cells[12+i,20].Value = dataSR7.Tables[0].Rows[i][2];
				}
				sheet.Cells[24,2].Value = totalIssuance;
				sheet.Cells[24,5].Value = totalPercentAccepted;
				sheet.Cells[24,8].Value = totalActivePoints;
				sheet.Cells[24,11].Value = totalInSystem;
				sheet.Cells[24,14].Value = totalMaximumIssuance;
				sheet.Cells[24,17].Value = totalPeople;
				sheet.Cells[24,20].Value = totalHouseholds;
				sheet.Cells[28,1].Value = footnote;

				return true;
			}
			else if (Region == LOCATION_TYPE_US)
			{
				/*
				 * At US level, generate a report with all zeros if 
				 * a program/project is applicable but no data exists.
				 */
				worksheetCount++;
				WorksheetNames[worksheetCount] = WorksheetName;
				SAWorksheet sheet = createOneSheet();
				
				// Report Header
				sheet.Cells[2,1].Value = Region;
				sheet.Cells[3,1].Value = State;
				sheet.Cells[4,1].Value = BenefitType;
//				sheet.Cells[3,5].Value = "FOOD STAMP DATA FOR FISCAL YEAR " + reportYear.ToString();
				sheet.Cells[3,5].Value = "SUPPLEMENTAL NUTRITION ASSISTANCE DATA FOR FISCAL YEAR " + reportYear.ToString();
				sheet.Cells[4,5].Value = FYHeader;
				sheet.Cells[1,21].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,21].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
//***
//*** Disable LOC
//***
//				if (LOC != "")
//					sheet.Cells[4,21].Value = "LOC:  " + LOC;
//				else
//					sheet.Cells[4,21].Value = "";
//***
//*** END Disable LOC
//***


				// Footnote marker for FNS-46 Maximum Issuance column
				sheet.Cells[8,15].Value = "";


				for (int i=0; i<dataSR1.Tables[0].Rows.Count; i++)
				{
					sheet.Cells[12+i,1].Value = dataSR1.Tables[0].Rows[i][1];
					sheet.Cells[12+i,2].Value = "0";
					sheet.Cells[12+i,5].Value = "0";
					sheet.Cells[12+i,8].Value = "0";
					sheet.Cells[12+i,11].Value = "0";
					sheet.Cells[12+i,14].Value = "0";
					sheet.Cells[12+i,17].Value = "0";
					sheet.Cells[12+i,20].Value = "0";
				}
				sheet.Cells[24,2].Value = "0";
				sheet.Cells[24,5].Value = "0";
				sheet.Cells[24,8].Value = "0";
				sheet.Cells[24,11].Value = "0";
				sheet.Cells[24,14].Value = "0";
				sheet.Cells[24,17].Value = "0";
				sheet.Cells[24,20].Value = "0";
				sheet.Cells[28,1].Value = "";

				return true;
			}
			else
				return false;
		}

		private void BindEmptyData()
		{
			for (int i = 1; i <= 8; i++)   
				xlw.set_DataSource("", 65000, "");
			xlw.set_DataSource("", 65000, emptyData2);
			xlw.set_DataSource("", 65000, emptyData1);
			for (int i = 11; i <= 15; i++)
				xlw.set_DataSource("", 65000, emptyData2);
			for (int i = 16; i <= 23; i++)  
				xlw.set_DataSource("", 65000, emptyData1);
		}


		private string GetRegionName(DataTable dtRegion, string RegionId)
		{
			string RegionName = "";

			if (dtRegion.Rows.Count > 0)
			{
				for (int i=0; i<dtRegion.Rows.Count; i++)
				{
					if (dtRegion.Rows[i][0].ToString() == RegionId)
					{
						RegionName = dtRegion.Rows[i][1].ToString();
						break;
					}
				}
			}

			return RegionName;
		}

		private string GetRegionShortName(DataTable dtRegion, string RegionId)
		{
			string Name = "";

			if (dtRegion.Rows.Count > 0)
			{
				for (int i=0; i<dtRegion.Rows.Count; i++)
				{
					if (dtRegion.Rows[i][0].ToString() == RegionId)
					{
						Name = dtRegion.Rows[i][2].ToString();
						break;
					}
				}
			}

			return Name;
		}

		private DataSet GetProgramsByBenefitType(bool IsCoupon, string LocationId, string CYMonthStart, string CYMonthEnd)
		{
			string sql, sqlBenefitType;
			string sqlProgramIdList = "";
			
			if (IsCoupon)
				sqlBenefitType = "BenefitId = 'FS'";
			else
				sqlBenefitType = "BenefitId IN ('CA','EB','FP')";

			if (ProgramIdList != "")
				sqlProgramIdList = " AND P.ProgramId IN (" + ProgramIdList + ")";

			if (Convert.ToInt32(LocationId) > 0)	// State
			{
				sql = "SELECT DISTINCT APFW.ProgramId, P.Description " +
					"FROM TAgency_Program_FormWhen APFW, TAgency A, " +
					"TProgram P, TCYMonth CYM " +
					"WHERE APFW.AgencyId = A.AgencyId " +
					"AND APFW.ProgramId = P.ProgramId " +
					"AND P." + sqlBenefitType + " " +
					"AND A.StateId = " + LocationId + " " +
					"AND APFW.FormId IN ('46', '388') " +
					"AND APFW.ProgramId <> 'FSP.46' " +
					"AND CYM.CYMonth BETWEEN '" + CYMonthStart + "' AND '" + CYMonthEnd + "' " +
					"AND CYM.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd"; //+
					//sqlProgramIdList;
			}
			else if (Convert.ToInt32(LocationId) < 0)	// Region
			{
				sql = "SELECT DISTINCT APFW.ProgramId, P.Description " +
					"FROM TAgency_Program_FormWhen APFW, TAgency A, " +
					"TProgram P, TState S, TCYMonth CYM " +
					"WHERE APFW.AgencyId = A.AgencyId " +
					"AND APFW.ProgramId = P.ProgramId " +
					"AND P." + sqlBenefitType + " " +
					"AND A.StateId = S.StateId " +
					"AND S.RegionId = " + LocationId + " " +
					"AND APFW.FormId IN ('46', '388') " +
					"AND APFW.ProgramId <> 'FSP.46' " +
					"AND CYM.CYMonth BETWEEN '" + CYMonthStart + "' AND '" + CYMonthEnd + "' " +
					"AND CYM.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd"; //+ 
					//sqlProgramIdList;
			}
			else
			{
				sql = "SELECT DISTINCT APFW.ProgramId, P.Description " +
					"FROM TAgency_Program_FormWhen APFW, TAgency A, " +
					"TProgram P, TCYMonth CYM " +
					"WHERE APFW.AgencyId = A.AgencyId " +
					"AND APFW.ProgramId = P.ProgramId " +
					"AND P." + sqlBenefitType + " " +
					"AND APFW.FormId IN ('46', '388') " +
					"AND APFW.ProgramId <> 'FSP.46' " +
					"AND CYM.CYMonth BETWEEN '" + CYMonthStart + "' AND '" + CYMonthEnd + "' " +
					"AND CYM.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd"; //+
					//sqlProgramIdList;
			}

			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		private bool IsDatasetNull(DataSet ds)
		{
			bool hasData = false; 

			for (int i=0; i<ds.Tables[0].Rows.Count; i++)
			{
				//check the original CellValue column for NULL value
				if (ds.Tables[0].Rows[i][3] != DBNull.Value)
				{
					hasData = true;
					break;
				}
			}

			return !hasData;
		}

		private SAWorksheet createOneSheet() 
		{

			if (worksheetCount > 1 ) 
				xlApp.Worksheets[worksheetCount-1].Copy(); 
			
			SAWorksheet sheet = xlApp.Worksheets[worksheetCount]; 
			sheet.ShowGridlines = 0;

			return sheet; 
		}


		/*
		 * This function returns a list of ProgramIDs that is the equivalent of
		 * all the benefit types and/or projects selected on the Project Tab.
		 * ProgramIDs are surrounded by single quotes (to conform to SQL syntax) and
		 * delimited by commas.
		 */
		private void GetProjectList()
		{
			if (this.ProjectIn.IndexOf("ALL") >= 0)
			{
				projectArray = null;
				ProgramIdList =  "";
			}
			else
			{
				string benefitIdList = "";
				string[] projArray = this.ProjectIn.Split(new Char[]{','});
				for (int i=0; i<projArray.Length; i++)
				{
					if (projArray[i].Length == 2)
					{
						benefitIdList += "'" + projArray[i] + "',";	
					}
					else if (projArray[i].Length > 0)
					{
						ProgramIdList += "'" + projArray[i] + "',";
					}
				}

				// Remove trailing comma
				if (ProgramIdList != "") ProgramIdList = ProgramIdList.Substring(0, ProgramIdList.Length - 1);

				// Union selected ProgramIDs with all ProgramIDs of selected benefit types
				if (benefitIdList != "")
				{
					benefitIdList = benefitIdList.Substring(0, benefitIdList.Length - 1);

					string sql = "SELECT BenefitId, ProgramId " +
						"FROM TProgram " +
						"WHERE BenefitId IN (" + benefitIdList + ") ";
					if (ProgramIdList != "")
						sql += "OR ProgramId IN (" + ProgramIdList + ") ";
					sql += "ORDER BY BenefitId, ProgramId";
					DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
					ProgramIdList = "";
					projectArray = new string[ds.Tables[0].Rows.Count];
					for (int i=0; i<ds.Tables[0].Rows.Count; i++)
					{
						projectArray[i] = ds.Tables[0].Rows[i][1].ToString();
						ProgramIdList += "'" + ds.Tables[0].Rows[i][1].ToString() + "',";
					}
					// Remove trailing comma
					ProgramIdList = ProgramIdList.Substring(0, ProgramIdList.Length - 1);
				}
				else
				{
					projectArray = new string[projArray.Length-1];
					for (int i=0; i<projectArray.Length; i++)
						projectArray[i] = projArray[i];
				}
			}		
		}

//		private string GetLetterOfCredit(string StateId, string ProgramId)
//		{
//			string sql = "SELECT DISTINCT LOC.LetterOfCreditNumber, COUNT(*) AS Count " +
//				         "FROM TLetterOfCredit LOC INNER JOIN TAgency_Program_FormWhen APFW ON " +
//                              "LOC.AgencyId = APFW.AgencyId " +
//                              "INNER JOIN TAgency A ON LOC.AgencyId = A.AgencyID " +
//                         "WHERE A.StateId = " + StateId + " " +
//                         "AND LOC.ProgramId = '" + ProgramId + "' " +
//                         "AND APFW.FormId IN ('46', '388') " +
//                         "AND APFW.ProgramId <> 'FSP.46' " +
//		 				 "AND '" + CYMonthStart + "' BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd " +
//						 "AND '" + CYMonthEnd + "' BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd " + 
//		 				 "AND '" + CYMonthStart + "' BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd " +
//						 "AND '" + CYMonthEnd + "' BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd " + 
//						 "GROUP BY LOC.LetterOfCreditNumber " +
//						 "ORDER BY Count DESC";
//
//			SqlDataReader dr = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql);
//
//			if (dr.HasRows)
//			{
//				dr.Read();
//				return dr[0].ToString();
//			}
//			else
//				return "";
//		}


		private string GetProgramDescription(string ProgramId)
		{
			string sql = "SELECT Description from TProgram WHERE ProgramId = '" + ProgramId + "'";
			SqlDataReader dr = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql);

			if (dr.HasRows)
			{
				dr.Read();
				return dr[0].ToString();
			}
			else
				return "";
		}


		protected override void GetTimeList() 
		{
//			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
//			string reportHeader = timeStr;
//			int reportYear = Convert.ToInt32(reportHeader.Substring(0,4));
//
//			timeArray = new string[DataColumnNumber];
//			timeList = "";
//			for(int i=0;i<DataColumnNumber;i++){
//				timeArray[i] = reportHeader.Replace(reportYear.ToString(), (reportYear-5+i).ToString());
//				timeList += timeArray[i] + "," ;
//			}
//
//			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}


		protected override void GetLocationList() {
//			//this.LocationList = "0";
//			string[] locationIn = this.LocationIn.Split(new Char[] {','});
//			this.LocationList = locationIn[0].ToString();
		}
	}
}