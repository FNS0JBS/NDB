using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbFSPA012R2 : NdbReport {
		const string BENEFIT_TYPE_NONCOUPON_TOTALS = "Noncoupon Issuance Totals";
		const string BENEFIT_TYPE_COUPON_NONCOUPON_TOTALS = "Coupon & Noncoupon Totals";

		new Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();

		//int DataColumnNumber = 6;
		//string timeList;
		protected string[] timeArray;
		protected string[] projectArray;
		int reportYear, MonthCount;
		string CYMonthStart, CYMonthEnd, sqlTime, sqlLocation, ProgramIdList;
		DataSet dsCoupon, dsNonCoupon;
		int WorksheetMaxCount, worksheetCount;
		string[] WorksheetNames;
		object[]  emptyData1 = new object[12];
		object[,] emptyData2 = new object[1,12];


		public NdbFSPA012R2() 
		{
			this.ReportName = "FSPA012R2";
			for (int i=0; i<12; i++) 
			{
				emptyData1[i] = "";
				emptyData2[0, i] = "";
			}
		}

		public override SAExcelApplication GenerateWorkBook() {
			string sql, Region, State,WorksheetName;// StateAbbr, 
			string emptyRegion = "", emptyState = "", emptyProgram = "";
			int timeStrYear, timeStrMonth;

//			string sql = "SELECT B.BenefitId, P.ProgramId, P.Description " +
//				         "FROM TBenefit B INNER JOIN TProgram P ON B.BenefitId = P.BenefitId " +
//				         "WHERE B.BenefitId = 'FS' " +
//				         "ORDER BY B.BenefitId";
//			dsCoupon = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
//			sql = "SELECT B.BenefitId, P.ProgramId, P.Description " +
// 				  "FROM TBenefit B INNER JOIN TProgram P ON B.BenefitId = P.BenefitId " +
//				  "WHERE B.BenefitId <> 'FS' " +
//				  "ORDER BY B.BenefitId";
//			dsNonCoupon = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			sql = "SELECT RegionId, Name, Shortname from TRegion";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			DataTable dtRegion = dsRegion.Tables[0];


			string FYHeader = "";
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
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
					FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU " + dt.ToString("MMM").ToUpper() + " " + cutoffYear.ToString();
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
					FYHeader = "FISCAL YEAR " + reportYear.ToString() + "   THRU: SEP " + reportYear.ToString();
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
				FYHeader = "FISCAL YEAR " + reportYear.ToString() + "   THRU: " + dt.ToString("MMM yyyy").ToUpper();
			}
			sqlTime = "CYMONTH BETWEEN '" + CYMonthStart + "' AND '" + CYMonthEnd + "'";

			GetProjectList();
			if (this.ProjectIn.IndexOf("ALL") >= 0)
				emptyProgram = "Program:  ALL";
			else
				emptyProgram = GetProgramDescription(projectArray[0].ToString());


			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA012R2.xlsx", false);


			/*
			 * SQL for FNS-388 Estimated Issuance columns
			 */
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
				Region = "National Total";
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
				Region = "National Total";
				emptyRegion = Region;
				State = "";
				emptyState = "";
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
				Region = "National Total";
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
				Region = "National Total";
				State = "";
				dsCoupon = GetProgramsByBenefitType(true, "0", CYMonthStart, CYMonthEnd);
				dsNonCoupon = GetProgramsByBenefitType(false, "0", CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
			}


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
				sheet.Cells[3,9].Value = FYHeader;
				sheet.Cells[1,21].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,21].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				sheet.Cells[4,20].Value = "";
				sheet.Cells[4,21].Value = "";
				for (int row=6; row<=40; row++)
					for (int col=1; col<=22; col++)
					{
						sheet.Cells[row, col].Value = "";
					}
				for (int col=1; col<=22; col++)
				{
					sheet.Cells[7, col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgNone);				
				}
				for (int row=20; row<=40; row++)
					for (int col=1; col<=22; col++)
					{
						sheet.Cells[row, col].Format.set_BorderLineStyle(SACellBorderIndex.sabpOutline, SABorderLineStyle.sadgNone);
					}
				sheet.Cells[7,1].Value = "No data found for the selected criteria";
				sheet.Cells[7,1].Format.WrapText = 0;

				sheet.PageSetup.HeaderMargin = 0.25;
				sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
				sheet.PageSetup.LeftFooter = FOOTER_LEFT;
				sheet.PageSetup.CenterFooter = FOOTER_CENTER;
				//sheet.PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
			}
			else
			{
				for (int i=1; i<=worksheetCount; i++)
				{
					SAWorksheet sheet = xlApp.Worksheets[i];
					sheet.Name = WorksheetNames[i];
					sheet.PageSetup.HeaderMargin = 0.25;
					sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
					sheet.PageSetup.LeftFooter = FOOTER_LEFT;
					sheet.PageSetup.CenterFooter = FOOTER_CENTER;
					//sheet.PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
				}
			}

			return xlApp;
		}

		private void BindByBenefitType(string sqlTime, string sqlLocation, 
			                      string WorksheetName, string FYHeader, 
			                      string Region, string State)
		{
			string sqlBenefitType, BenefitType, ProgramId;//, LOC;
			string WorksheetName2;
			string CouponProgIdList, NonCouponProgIdList;
			DataRow dr;
			bool ProgramIdMatch;
			
//			couponReportCount = 0;
//			nonCouponReportCount = 0;
			CouponProgIdList = "";
			NonCouponProgIdList = "";

			/*
			 * Retrieve data for Food Stamp (Coupon) Benefit Type (FS)
			 * 
			 * dsCoupon contains all Coupon ProgramID(s) that are applicable
			 * for the selected location and time.  
			 */
			for (int i=0; i<dsCoupon.Tables[0].Rows.Count; i++)
			{
				dr = dsCoupon.Tables[0].Rows[i];
				ProgramId = dr[0].ToString();
				CouponProgIdList += "'" + ProgramId + "',";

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
				if (ProgramIdMatch)
				{
					//ProgramId = dr[0].ToString();
					sqlBenefitType = "ProgramId = '" + ProgramId + "'";
					//CouponProgIdList += "'" + ProgramId + "',";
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
//					BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId, LOC);
//***
//*** END Disable LOC
//***
					BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId);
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
				NonCouponProgIdList += "'" + ProgramId + "',";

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
//					BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId, LOC);
//***
//*** END Disable LOC
//***
					BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId);
				}
			}


			// Remove trailing comma
			if (CouponProgIdList != "")
				CouponProgIdList = CouponProgIdList.Substring(0, CouponProgIdList.Length-1);
			if (NonCouponProgIdList != "")
				NonCouponProgIdList = NonCouponProgIdList.Substring(0, NonCouponProgIdList.Length-1);


			/*
			 * If more than one individual Non-Coupon Benefit Type is applicable, retrieve data for 
			 * combined Non-Coupon totals
			 */
			//if (nonCouponReportCount > 1)
			if (dsNonCoupon.Tables[0].Rows.Count > 1)
			{
				ProgramId = "";
				//sqlBenefitType = "ProgramId IN (SELECT ProgramId FROM TProgram WHERE BenefitID IN ('CA','EB','FP')) ";
				sqlBenefitType = "ProgramId IN (" + NonCouponProgIdList + ") ";
				BenefitType = BENEFIT_TYPE_NONCOUPON_TOTALS;
				WorksheetName2 = WorksheetName + " (Noncoupon)";
				//BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId, "");
				BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId);
			}
			/*
			 * If both Coupon and Non-Coupon Benefit Types are applicable, retrieve data for this combination.
			 */
			//if ((couponReportCount > 0) && (nonCouponReportCount > 0))
			if ((dsCoupon.Tables[0].Rows.Count > 0) && (dsNonCoupon.Tables[0].Rows.Count > 0))
			{
				ProgramId = "";
				//sqlBenefitType = "ProgramId IN (SELECT ProgramId FROM TProgram WHERE BenefitID IN ('CA','EB','FP','FS')) ";
				sqlBenefitType = "ProgramId IN (" + CouponProgIdList + "," + NonCouponProgIdList + ") ";
				BenefitType = BENEFIT_TYPE_COUPON_NONCOUPON_TOTALS;
				WorksheetName2 = WorksheetName + " (Coupont+Noncoupon)";
				//BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId, "");
				BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, FYHeader, Region, State, BenefitType, ProgramId);
			}
		}


//***
//*** Disable LOC
//***
//		private bool BindData(string sqlBenefitType, string sqlTime, string sqlLocation, 
//							  string WorksheetName, string FYHeader, string Region, 
//							  string State, string BenefitType, string ProgramId, string LOC)
//***
//*** END Disable LOC
//***
		private bool BindData(string sqlBenefitType, string sqlTime, string sqlLocation, 
							  string WorksheetName, string FYHeader, string Region, 
							  string State, string BenefitType, string ProgramId)
			{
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
			//------------------------------------------------------------------------------------
			string sqlSR1 = sqlSR.Replace("$ElementId$", "30001");
			string sqlSR2 = sqlSR.Replace("$ElementId$", "30002");
			string sqlSR3 = sqlSR.Replace("$ElementId$", "30003");
			//------------------------------------------------------------------------------------
			string sqlSR8 = sqlSR.Replace("$ElementId$", "30004");
			string sqlSR9 = sqlSR.Replace("$ElementId$", "30005");
			string sqlSR10 = sqlSR.Replace("$ElementId$", "30006");
			string sqlSR13 = sqlSR.Replace("$ElementId$", "30009");
			string sqlSR14 = sqlSR.Replace("$ElementId$", "30010");
			string sqlSR15 = sqlSR.Replace("$ElementId$", "30011");


			/*
			 * SQL for FNs-46 Data columns
			 */
			string sqlSR4 = "SELECT CYM.CYMonth, CYM.MonthYear, " +
				"CASE WHEN M.CellValue IS NULL THEN '0' ELSE ABS(M.CellValue) END, M.CellValue " +
				"FROM (SELECT CYMonth, SUBSTRING(Description,1,3)+' '+CONVERT(VARCHAR(4),CalendarYear) AS MonthYear " + 
				"FROM TCYMonth WHERE " + sqlTime + ") CYM LEFT JOIN " +
				"(SELECT CYMonth, SUM(CellValue) AS CellValue " +
				"FROM $DB$..TMeasure032 WHERE " + sqlTime + " AND " + 
				"ElementId IN (32015,32016,32017,32018,32019,32020) AND " + sqlBenefitType;
			//"ElementId IN (32015,32016,32017,32018,32019,32020) AND " +
			//"ProgramId IN (SELECT ProgramId FROM TProgram WHERE BenefitID IN ('CA','EB','FP')) ";
			//"ProgramId IN (SELECT ProgramId FROM TProgram WHERE BenefitID IN ('CA','EB','FP','FS')) ";
			if (sqlLocation != "") 	
				sqlSR4 += " AND " + sqlLocation;
			sqlSR4 += " GROUP BY CYMonth) M ON CYM.CYMonth = M.CYMonth ORDER BY CYM.CYMonth";
			sqlSR4 = sqlSR4.Replace("$DB$", SqlAccess.SqlDB_Analysis);


			// Issuance
			DataSet dataSR1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR1);
			DataSet dataSR2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR2);
			DataSet dataSR3 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR3);
			DataSet dataSR4 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR4);
			// Participation - People
			DataSet dataSR8 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR8);
			DataSet dataSR9 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR9);
			DataSet dataSR10 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR10);
			// Participation - Households
			DataSet dataSR13 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR13);
			DataSet dataSR14 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR14);
			DataSet dataSR15 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR15);

//			if (!(IsDatasetNull(dataSR1)  && IsDatasetNull(dataSR2)  &&	IsDatasetNull(dataSR3) &&
//				IsDatasetNull(dataSR4)  && IsDatasetNull(dataSR8)  &&	IsDatasetNull(dataSR9) &&
//				IsDatasetNull(dataSR10) && IsDatasetNull(dataSR13) && IsDatasetNull(dataSR14) &&
//				IsDatasetNull(dataSR15)))
//			{
			worksheetCount++;
//			WorksheetNames[worksheetCount] = WorksheetName;
			WorksheetNames[worksheetCount] = WorksheetName.Replace(".", "-");
			SAWorksheet sheet = createOneSheet();

			/*
			 * Issuance
			 */
			double Col1, Col2, Col3, Col4, Percentage;
			double issuance388OriginalTotal = 0, issuance388RevisedTotal = 0, issuance3882ndPrecedingTotal = 0, issuance46FinalTotal = 0;
			double issuancePercentOrigToFin = 0, issuancePercentRevToFin = 0, issuancePercent2ndToFin = 0;
			int issuance388OriginalMonthCount = 0, issuance388RevisedMonthCount = 0, issuance3882ndPrecedingMonthCount = 0, issuance46FinalMonthCount = 0;
			int issuancePercentOrigToFinMonthCount = 0, issuancePercentRevToFinMonthCount = 0, issuancePercent2ndToFinMonthCount = 0;
			object[] dataAR5 = new object[MonthCount];
			object[] dataAR6 = new object[MonthCount];
			object[] dataAR7 = new object[MonthCount];
			for (int i=0; i<MonthCount; i++)
			{
				Col1 = Convert.ToDouble(dataSR1.Tables[0].Rows[i][2]);
				Col2 = Convert.ToDouble(dataSR2.Tables[0].Rows[i][2]);
				Col3 = Convert.ToDouble(dataSR3.Tables[0].Rows[i][2]);
				Col4 = Convert.ToDouble(dataSR4.Tables[0].Rows[i][2]);
				//----------------------------------------------------------
				if (Col1 == 0)
				{
					dataAR5[i] = "0";
				}
				else
				{
					if (Col4 == 0)
						dataAR5[i]= "0";
					else
					{
						//Percentage = ((Col4 - Col1)/Col1)*100;
                        Percentage = ((Col4 - Col1) / Col1);
						dataAR5[i] = Percentage;
						issuancePercentOrigToFin += Math.Abs(Percentage);
						issuancePercentOrigToFinMonthCount++;
					}
					issuance388OriginalMonthCount++;
				}
				if (Col2 == 0)
					dataAR6[i] = "0";
				else
				{
					if (Col4 == 0)
						dataAR6[i] = "0";
					else
					{
						//Percentage = ((Col4 - Col2)/Col2)*100;
                        Percentage = ((Col4 - Col2) / Col2);
						dataAR6[i] = Percentage;
						issuancePercentRevToFin += Math.Abs(Percentage);
						issuancePercentRevToFinMonthCount++;
					}
					issuance388RevisedMonthCount++;
				}
				if (Col3 == 0)
					dataAR7[i] = "0";
				else
				{
					if (Col4 == 0)
						dataAR7[i] = "0";
					else
					{
						//Percentage = ((Col4 - Col3)/Col3)*100;
                        Percentage = ((Col4 - Col3) / Col3);
						dataAR7[i] = Percentage;
						issuancePercent2ndToFin += Math.Abs(Percentage);
						issuancePercent2ndToFinMonthCount++;
					}
					issuance3882ndPrecedingMonthCount++;
				}
				if (Col4 != 0)
				{
					issuance46FinalMonthCount++;
				}
				//----------------------------------------------------------
				issuance388OriginalTotal += Col1;
				issuance388RevisedTotal += Col2;
				issuance3882ndPrecedingTotal += Col3;
				issuance46FinalTotal += Col4;
			}
//			issuancePercentOrigToFin /= issuance388OriginalMonthCount;
//			issuancePercentRevToFin /= issuance388RevisedMonthCount;
//			issuancePercent2ndToFin /= issuance3882ndPrecedingMonthCount;
			if (issuancePercentOrigToFinMonthCount != 0)
				issuancePercentOrigToFin /= issuancePercentOrigToFinMonthCount;
			if (issuancePercentRevToFinMonthCount != 0)
				issuancePercentRevToFin /= issuancePercentRevToFinMonthCount;
			if (issuancePercent2ndToFinMonthCount != 0)
				issuancePercent2ndToFin /= issuancePercent2ndToFinMonthCount;


			/*
			 * Issuance - % of Reports Accepted
			 */
			bool isLocationUS = (WorksheetName.Substring(0,2) == "US");
			object[] dataAR4 = lookup.GetPercentOf46ReportsAccepted(SqlAccess.SqlDB_Analysis, isLocationUS, sqlTime, sqlBenefitType, sqlLocation);
			string FNS46Footnote = "";
			for (int i=0; i<MonthCount; i++)
			{
				/*
				 * Show the * footnote (LESS THAN 100% FNS-46 REPORTS) next to the
				 * (Issuance) Final FNS-46 column when applicable.
				 * NaN indicates there are no active 46 reporting points for a particular month.
				 */
				if (dataAR4[i].ToString() == "NaN")
					dataAR4[i] = "";
				//else if (Convert.ToDouble(dataAR4[i]) == 100.0)
                else if (Convert.ToDouble(dataAR4[i]) == 1.00)
					dataAR4[i] = "";
				else
				{
					dataAR4[i] = "*";
					FNS46Footnote = "*";
				}
			}


			/*
			 * Participation - People
			 */
			//int months = MonthCount;
			double partPeopleOriginalAvg = 0, partPeople388RevisedAvg = 0, partPeopleFinalAvg = 0;
			double partPeoplePercentOrigToFin = 0, partPeoplePercentRevToFin = 0;
			int partPeopleOriginalMonthCount = 0, partPeople388RevisedMonthCount = 0, partPeopleFinalMonthCount = 0;
			int partPeoplePercentOrigToFinMonthCount = 0, partPeoplePercentRevToFinMonthCount = 0;
			object[] dataAR11 = new object[MonthCount];
			object[] dataAR12 = new object[MonthCount];
			for (int i=0; i<MonthCount; i++)
			{
				Col1 = Convert.ToDouble(dataSR8.Tables[0].Rows[i][2]);
				Col2 = Convert.ToDouble(dataSR9.Tables[0].Rows[i][2]);
				Col3 = Convert.ToDouble(dataSR10.Tables[0].Rows[i][2]);
				//----------------------------------------------------------
				//if ((Col1 == 0) && (Col2 == 0) && (Col3 == 0)) months--;
				//----------------------------------------------------------
				if (Col1 == 0)
					dataAR11[i] = "0";
				else
				{
					if (Col3 == 0)
						dataAR11[i] = "0";
					else
					{
						//Percentage = ((Col3 - Col1)/Col1)*100;
                        Percentage = ((Col3 - Col1) / Col1);
						dataAR11[i] = Percentage;
						partPeoplePercentOrigToFin += Math.Abs(Percentage);
						partPeoplePercentOrigToFinMonthCount++;
					}
					partPeopleOriginalMonthCount++;
				}
				if (Col2 == 0)
					dataAR12[i] = "0";
				else
				{
					if (Col3 == 0)
						dataAR12[i] = "0";
					else
					{
						//Percentage = ((Col3 - Col2)/Col2)*100;
                        Percentage = ((Col3 - Col2) / Col2);
						dataAR12[i] = Percentage;
						partPeoplePercentRevToFin += Math.Abs(Percentage);
						partPeoplePercentRevToFinMonthCount++;
					}
					partPeople388RevisedMonthCount++;
				}
				if (Col3 != 0)
				{
					partPeopleFinalMonthCount++;
				}
				//----------------------------------------------------------
				partPeopleOriginalAvg += Col1;
				partPeople388RevisedAvg += Col2;
				partPeopleFinalAvg += Col3;
			}
//			if (months > 0)
//			{
//				partPeopleOriginalAvg /= months;
//				partPeople388RevisedAvg /= months;
//				partPeopleFinalAvg /= months;
//				partPeoplePercentOrigToFin /= months;
//				partPeoplePercentRevToFin /= months;
//			}
			if (partPeopleOriginalMonthCount != 0)
				partPeopleOriginalAvg /= partPeopleOriginalMonthCount;
			if (partPeople388RevisedMonthCount != 0)
				partPeople388RevisedAvg /= partPeople388RevisedMonthCount;
			if (partPeopleFinalMonthCount != 0)
				partPeopleFinalAvg /= partPeopleFinalMonthCount;
			if (partPeoplePercentOrigToFinMonthCount != 0)
				partPeoplePercentOrigToFin /= partPeoplePercentOrigToFinMonthCount;
			if (partPeoplePercentRevToFinMonthCount != 0)
				partPeoplePercentRevToFin /= partPeoplePercentRevToFinMonthCount;


			/*
			 * Participation - Households
			 */
			//months = MonthCount;
			double partHouseOriginalAvg = 0, partHouse388RevisedAvg = 0, partHouseFinalAvg = 0;
			double partHousePercentOrigToFin = 0, partHousePercentRevToFin = 0;
			int partHouseOriginalMonthCount = 0, partHouse388RevisedMonthCount = 0, partHouseFinalMonthCount = 0;
			int partHousePercentOrigToFinMonthCount = 0, partHousePercentRevToFinMonthCount = 0;
			object[] dataAR16 = new object[MonthCount];
			object[] dataAR17 = new object[MonthCount];
			for (int i=0; i<MonthCount; i++)
			{
				Col1 = Convert.ToDouble(dataSR13.Tables[0].Rows[i][2]);
				Col2 = Convert.ToDouble(dataSR14.Tables[0].Rows[i][2]);
				Col3 = Convert.ToDouble(dataSR15.Tables[0].Rows[i][2]);
				//----------------------------------------------------------
				//if ((Col1 == 0) && (Col2 == 0) && (Col3 == 0)) months--;
				//----------------------------------------------------------
				if (Col1 == 0)
					dataAR16[i] = "0";
				else
				{
					if (Col3 == 0)
						dataAR16[i] = "0";
					else
					{
						//Percentage = ((Col3 - Col1)/Col1)*100;
                        Percentage = ((Col3 - Col1) / Col1);
						dataAR16[i] = Percentage;
						partHousePercentOrigToFin += Math.Abs(Percentage);
						partHousePercentOrigToFinMonthCount++;
					}
					partHouseOriginalMonthCount++;
				}
				if (Col2 == 0)
					dataAR17[i] = "0";
				else
				{
					if (Col3 == 0)
						dataAR17[i] = "0";
					else
					{
						Percentage = CalculatePercentage(Col3, Col2);
						dataAR17[i] = Percentage;
						partHousePercentRevToFin += Math.Abs(Percentage);
						partHousePercentRevToFinMonthCount++;
					}
					partHouse388RevisedMonthCount++;
				}
				if (Col3 != 0)
				{
					partHouseFinalMonthCount++;
				}
				//----------------------------------------------------------
				partHouseOriginalAvg += Col1;
				partHouse388RevisedAvg += Col2;
				partHouseFinalAvg += Col3;
			}
//			if (months > 0)
//			{
//				partHouseOriginalAvg /= months;
//				partHouse388RevisedAvg /= months;
//				partHouseFinalAvg /= months;
//				partHousePercentOrigToFin /= months;
//				partHousePercentRevToFin /= months;
//			}
			if (partHouseOriginalMonthCount != 0)
				partHouseOriginalAvg /= partHouseOriginalMonthCount;
			if (partHouse388RevisedMonthCount != 0)
				partHouse388RevisedAvg /= partHouse388RevisedMonthCount;
			if (partHouseFinalMonthCount != 0)
				partHouseFinalAvg /= partHouseFinalMonthCount;
			if (partHousePercentOrigToFinMonthCount != 0)
				partHousePercentOrigToFin /= partHousePercentOrigToFinMonthCount;
			if (partHousePercentRevToFinMonthCount != 0)
				partHousePercentRevToFin /= partHousePercentRevToFinMonthCount;


			// Report Header
			sheet.Cells[2,1].Value = Region;
			sheet.Cells[3,1].Value = State;
//			sheet.Cells[4,1].Value = BenefitType + "  1/";
			sheet.Cells[4,1].Value = ConvertDisplay.SwitchDisplay(ProgramId.ToString(), 0, "ProgramId");
			sheet.Cells[3,9].Value = FYHeader;
			sheet.Cells[1,21].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			sheet.Cells[2,21].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
//***
//*** Disable LOC
//***
//			if (LOC == "")
//			{
//				sheet.Cells[4,20].Value = "";
//				sheet.Cells[4,21].Value = "";
//			}
//			else
//			{
//				sheet.Cells[4,20].Value = "LOC:";
//				sheet.Cells[4,21].Value = LOC;
//			}
//***
//*** END Disable LOC
//***
			

			// Issuance
			for (int i=0; i<dataSR1.Tables[0].Rows.Count; i++)
			{
				sheet.Cells[8+i,1].Value = dataSR1.Tables[0].Rows[i][1];
				sheet.Cells[8+i,2].Value = dataSR1.Tables[0].Rows[i][2];
			}
			for (int i=0; i<dataSR2.Tables[0].Rows.Count; i++)
			{
				sheet.Cells[8+i,4].Value = dataSR2.Tables[0].Rows[i][2];
			}
			for (int i=0; i<dataSR3.Tables[0].Rows.Count; i++)
			{
				sheet.Cells[8+i,6].Value = dataSR3.Tables[0].Rows[i][2];
			}
			for (int i=0; i<dataSR4.Tables[0].Rows.Count; i++)
			{
				sheet.Cells[8+i,10].Value = dataSR4.Tables[0].Rows[i][2];
			}
			for (int i=0; i<dataAR4.Length; i++)
			{
				sheet.Cells[8+i,11].Value = dataAR4[i];
			}
			for (int i=0; i<dataAR5.Length; i++)
			{
				sheet.Cells[8+i,13].Value = dataAR5[i];
			}
			for (int i=0; i<dataAR6.Length; i++)
			{
				sheet.Cells[8+i,15].Value = dataAR6[i];
			}
			for (int i=0; i<dataAR7.Length; i++)
			{
				sheet.Cells[8+i,17].Value = dataAR7[i];
			}
			sheet.Cells[20,2].Value = issuance388OriginalTotal;
			sheet.Cells[20,4].Value = issuance388RevisedTotal;
			sheet.Cells[20,6].Value = issuance3882ndPrecedingTotal;
			sheet.Cells[20,10].Value = issuance46FinalTotal;
			sheet.Cells[20,11].Value = FNS46Footnote;
			sheet.Cells[20,13].Value = issuancePercentOrigToFin;
			sheet.Cells[20,15].Value = issuancePercentRevToFin;
			sheet.Cells[20,17].Value  = issuancePercent2ndToFin;
			sheet.Cells[21,2].Value = "(" + issuance388OriginalMonthCount + " Months)";
			sheet.Cells[21,4].Value = "(" + issuance388RevisedMonthCount + " Months)";
			sheet.Cells[21,6].Value = "(" + issuance3882ndPrecedingMonthCount + " Months)";
			sheet.Cells[21,10].Value = "(" + issuance46FinalMonthCount + " Months)";

			// Participation - People
			for (int i=0; i<dataSR8.Tables[0].Rows.Count; i++)
			{
				sheet.Cells[26+i,1].Value = dataSR8.Tables[0].Rows[i][1];
				sheet.Cells[26+i,2].Value = dataSR8.Tables[0].Rows[i][2];
			}
			for (int i=0; i<dataSR9.Tables[0].Rows.Count; i++)
			{
				sheet.Cells[26+i,4].Value = dataSR9.Tables[0].Rows[i][2];
			}
			for (int i=0; i<dataSR10.Tables[0].Rows.Count; i++)
			{
				sheet.Cells[26+i,6].Value = dataSR10.Tables[0].Rows[i][2];
			}
			for (int i=0; i<dataAR11.Length; i++)
			{
				sheet.Cells[26+i,8].Value = dataAR11[i];
			}
			for (int i=0; i<dataAR12.Length; i++)
			{
				sheet.Cells[26+i,10].Value = dataAR12[i];
			}
			// Participation - Households
			for (int i=0; i<dataSR13.Tables[0].Rows.Count; i++)
			{
				sheet.Cells[26+i,13].Value = dataSR13.Tables[0].Rows[i][2];
			}
			for (int i=0; i<dataSR14.Tables[0].Rows.Count; i++)
			{
				sheet.Cells[26+i,15].Value = dataSR14.Tables[0].Rows[i][2];
			}
			for (int i=0; i<dataSR15.Tables[0].Rows.Count; i++)
			{
				sheet.Cells[26+i,17].Value = dataSR15.Tables[0].Rows[i][2];
			}
			for (int i=0; i<dataAR16.Length; i++)
			{
				sheet.Cells[26+i,19].Value = dataAR16[i];
			}
			for (int i=0; i<dataAR17.Length; i++)
			{
				sheet.Cells[26+i,21].Value = dataAR17[i];
			}
			// Participation - People / Totals
			sheet.Cells[38,2].Value = partPeopleOriginalAvg;
			sheet.Cells[38,4].Value = partPeople388RevisedAvg;
			sheet.Cells[38,6].Value = partPeopleFinalAvg;
			sheet.Cells[38,8].Value = partPeoplePercentOrigToFin;
			sheet.Cells[38,10].Value = partPeoplePercentRevToFin;
			sheet.Cells[39,2].Value = "(" + partPeopleOriginalMonthCount + " Months)";
			sheet.Cells[39,4].Value = "(" + partPeople388RevisedMonthCount + " Months)";
			sheet.Cells[39,6].Value = "(" + partPeopleFinalMonthCount + " Months)";
			// Participation - Households / Totals
			sheet.Cells[38,13].Value = partHouseOriginalAvg;
			sheet.Cells[38,15].Value = partHouse388RevisedAvg;
			sheet.Cells[38,17].Value = partHouseFinalAvg;
			sheet.Cells[38,19].Value = partHousePercentOrigToFin;
			sheet.Cells[38,21].Value = partHousePercentRevToFin;
			sheet.Cells[39,13].Value = "(" + partHouseOriginalMonthCount + " Months)";
			sheet.Cells[39,15].Value = "(" + partHouse388RevisedMonthCount + " Months)";
			sheet.Cells[39,17].Value = "(" + partHouseFinalMonthCount + " Months)";

			BindFootnotes(sheet, ProgramId, BenefitType);

			return true;
//			}
		}


		private void BindEmptyData()
		{
			for (int i = 1; i <= 6; i++)   
				xlw.set_DataSource("", 65000, "");
			for (int i = 7; i <= 10; i++)
				xlw.set_DataSource("", 65000, emptyData2);
			for (int i = 11; i <= 14; i++)  
				xlw.set_DataSource("", 65000, emptyData1);
			for (int i = 15; i <= 22; i++) 
				xlw.set_DataSource("", 65000, "");
			for (int i = 23; i <= 25; i++)
				xlw.set_DataSource("", 65000, emptyData2);
			for (int i = 26; i <= 27; i++) 
				xlw.set_DataSource("", 65000, emptyData1);
			for (int i = 28; i <= 30; i++)
				xlw.set_DataSource("", 65000, emptyData2);
			for (int i = 31; i <= 32; i++) 
				xlw.set_DataSource("", 65000, emptyData1);
			for (int i = 33; i <= 47; i++) xlw.set_DataSource("", 65000, "");
		}

		private void BindFootnotes(SAWorksheet sheet, string ProgramId, string BenefitType)
		{
			int rowIndex = 41;

			if (ProgramId != "")
			{
				switch (ProgramId)
				{
					case "FSP.FSPO1.FS":
						 sheet.Cells[rowIndex++, 1].Value = "1/   Reflects state coupon data only, excluding demonstration projects (EBT, PCO, SSI WRI Coupon or Cash).";
						 break;
					case "FSP.EBTO1.EB":
					case "FSP.PCOD1.CA":
					case "FSP.SSIO1.CA":
					case "FSP.WRID1.CA":
					case "FSP.WRID2.CA":
						 sheet.Cells[rowIndex++,1].Value = "1/   Reflects specific noncoupon project data only -- as indicated on line 5.";
						 break;
				}
			}
			else
			{
				switch (BenefitType)
				{
					case BENEFIT_TYPE_NONCOUPON_TOTALS:
						sheet.Cells[rowIndex++,1].Value = "1/   Reflects specific noncoupon project data only -- as indicated on line 5.";
						sheet.Cells[rowIndex++,1].Value = "1/   Reflects noncoupon issuance totals for the state (EBT, PCO, SSI, WRI -- coupon and cash).";
						break;
					     
 					case BENEFIT_TYPE_COUPON_NONCOUPON_TOTALS:
						sheet.Cells[rowIndex++,1].Value = "1/   Reflects the state total of all data (SNAP and all demonstration projects -- coupon and cash, noncoupon data from FNS-388).";
						break;
				}
			}

			sheet.Cells[rowIndex++,1].Value = "2/   Cumulative Totals are measured by the average absolute percent change.";
			sheet.Cells[rowIndex,1].Value = "NOTE:  This report is based on preliminary data submitted by states.  Users should anticipate changes in future reports as states finalize monthly data.";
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


		private double CalculatePercentage(double Dividend, double Divisor)
		{
			if ((Dividend == 0)  || (Divisor == 0))
				return 0;
			else
				//return ((Dividend - Divisor)/Divisor)*100;
                return ((Dividend - Divisor) / Divisor);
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

			/*
			 * Clear the footnote section which starts on row 41
			 */
			for (int i=41; i<=50; i++)
				sheet.Cells[i,1].Value = "";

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

//		private string GetLetterOfCredit(string StateId, string ProgramId)
//		{
//			string sql = "SELECT DISTINCT LOC.LetterOfCreditNumber, COUNT(*) AS Count " +
//				"FROM TLetterOfCredit LOC INNER JOIN TAgency_Program_FormWhen APFW ON " +
//				"LOC.AgencyId = APFW.AgencyId " +
//				"INNER JOIN TAgency A ON LOC.AgencyId = A.AgencyID " +
//				"WHERE A.StateId = " + StateId + " " +
//				"AND LOC.ProgramId = '" + ProgramId + "' " +
//				"AND APFW.FormId IN ('46', '388') " +
//				"AND APFW.ProgramId <> 'FSP.46' " +
//				"AND '" + CYMonthStart + "' BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd " +
//				"AND '" + CYMonthEnd + "' BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd " + 
//				"AND '" + CYMonthStart + "' BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd " +
//				"AND '" + CYMonthEnd + "' BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd " + 
//				"GROUP BY LOC.LetterOfCreditNumber " +
//				"ORDER BY Count DESC";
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

		protected override void GetTimeList() 
		{
//			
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



/*
 * The following version of BindData() uses large SQL to retrieve data into a single
 * recordset.  Tests show no significant gain in speed with this approach.
 */
//		private void BindData(string sqlBenefitType, string sqlTime, string sqlLocation, 
//			                  string WorksheetName, string FYHeader, string Region, 
//			                  string State, string BenefitType, string ProgramId, string LOC)
//		{
//			string sqlSR1 = "SELECT CYM.CYMonth, CYM.Month, " +
//				"ISNULL(Raw30001, '0') AS Val30001, Raw30001, " +
//				"ISNULL(Raw30002, '0') AS Val30001, Raw30002, " +
//				"ISNULL(Raw30003, '0') AS Val30001, Raw30003, " +
//				"ISNULL(Raw30004, '0') AS Val30001, Raw30004, " +
//				"ISNULL(Raw30005, '0') AS Val30001, Raw30005, " +
//				"ISNULL(Raw30006, '0') AS Val30001, Raw30006, " +
//				"ISNULL(Raw30009, '0') AS Val30001, Raw30009, " +
//				"ISNULL(Raw30010, '0') AS Val30001, Raw30010, " +
//				"ISNULL(Raw30011, '0') AS Val30001, Raw30011 " +
//				"FROM (SELECT CYMonth, UPPER(SUBSTRING(Description,1,3)) AS Month " + 
//				"FROM TCYMonth WHERE " + sqlTime + ") CYM ";
//			sqlSR1 += GetSQLByElementId("30001", sqlTime, sqlBenefitType, sqlLocation);
//			sqlSR1 += GetSQLByElementId("30002", sqlTime, sqlBenefitType, sqlLocation);
//			sqlSR1 += GetSQLByElementId("30003", sqlTime, sqlBenefitType, sqlLocation);
//			sqlSR1 += GetSQLByElementId("30004", sqlTime, sqlBenefitType, sqlLocation);
//			sqlSR1 += GetSQLByElementId("30005", sqlTime, sqlBenefitType, sqlLocation);
//			sqlSR1 += GetSQLByElementId("30006", sqlTime, sqlBenefitType, sqlLocation);
//			sqlSR1 += GetSQLByElementId("30009", sqlTime, sqlBenefitType, sqlLocation);
//			sqlSR1 += GetSQLByElementId("30010", sqlTime, sqlBenefitType, sqlLocation);
//			sqlSR1 += GetSQLByElementId("30011", sqlTime, sqlBenefitType, sqlLocation);
//			sqlSR1 += "ORDER BY CYM.CYMonth";
//
//
//			/*
//			 * SQL for FNs-46 Data columns
//			 */
//			string sqlSR4 = "SELECT CYM.CYMonth, CYM.MonthYear, " +
//				"CASE WHEN M.CellValue IS NULL THEN '0' ELSE ABS(M.CellValue) END, M.CellValue " +
//				"FROM (SELECT CYMonth, SUBSTRING(Description,1,3)+' '+CONVERT(VARCHAR(4),CalendarYear) AS MonthYear " + 
//				"FROM TCYMonth WHERE " + sqlTime + ") CYM LEFT JOIN " +
//				"(SELECT CYMonth, SUM(CellValue) AS CellValue " +
//				"FROM TMeasure32 WHERE " + sqlTime + " AND " + 
//				"ElementId IN (32015,32016,32017,32018,32019,32020) AND " + sqlBenefitType;
//			if (sqlLocation != "") 	
//				sqlSR4 += " AND " + sqlLocation;
//			sqlSR4 += " GROUP BY CYMonth) M ON CYM.CYMonth = M.CYMonth ORDER BY CYM.CYMonth";
//
//
//			DataSet dataSR1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR1);
//			DataSet dataSR4 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR4);
//
////			if (!(IsDatasetNull(dataSR1)  && IsDatasetNull(dataSR2)  &&	IsDatasetNull(dataSR3) &&
////				IsDatasetNull(dataSR4)  && IsDatasetNull(dataSR8)  &&	IsDatasetNull(dataSR9) &&
////				IsDatasetNull(dataSR10) && IsDatasetNull(dataSR13) && IsDatasetNull(dataSR14) &&
////				IsDatasetNull(dataSR15)))
////			{
//				worksheetCount++;
//				WorksheetNames[worksheetCount] = WorksheetName;
//				SAWorksheet sheet = createOneSheet();
//
//				/*
//				 * Issuance
//				 */
//				double Col1, Col2, Col3, Col4, Percentage;
//				double issuance388OriginalTotal = 0, issuance388RevisedTotal = 0, issuance3882ndPrecedingTotal = 0, issuance46FinalTotal = 0;
//				double issuancePercentOrigToFin = 0, issuancePercentRevToFin = 0, issuancePercent2ndToFin = 0;
//			    int issuance388OriginalMonthCount = 0, issuance388RevisedMonthCount = 0, issuance3882ndPrecedingMonthCount = 0, issuance46FinalMonthCount = 0;
//			    int issuancePercentOrigToFinMonthCount = 0, issuancePercentRevToFinMonthCount = 0, issuancePercent2ndToFinMonthCount = 0;
//				object[] dataAR5 = new object[MonthCount];
//				object[] dataAR6 = new object[MonthCount];
//				object[] dataAR7 = new object[MonthCount];
//				for (int i=0; i<MonthCount; i++)
//				{
//					Col1 = Convert.ToDouble(dataSR1.Tables[0].Rows[i][2]);
//					Col2 = Convert.ToDouble(dataSR1.Tables[0].Rows[i][4]);
//					Col3 = Convert.ToDouble(dataSR1.Tables[0].Rows[i][6]);
//					Col4 = Convert.ToDouble(dataSR4.Tables[0].Rows[i][2]);
//					//----------------------------------------------------------
//					if (Col1 == 0)
//					{
//						dataAR5[i] = "0";
//					}
//					else
//					{
//						if (Col4 == 0)
//							dataAR5[i]= "0";
//						else
//						{
//							Percentage = ((Col4 - Col1)/Col1)*100;
//							dataAR5[i] = Convert.ToString(Percentage);
//							issuancePercentOrigToFin += Math.Abs(Percentage);
//							issuancePercentOrigToFinMonthCount++;
//						}
//						issuance388OriginalMonthCount++;
//					}
//					if (Col2 == 0)
//						dataAR6[i] = "0";
//					else
//					{
//						if (Col4 == 0)
//							dataAR6[i] = "0";
//						else
//						{
//							Percentage = ((Col4 - Col2)/Col2)*100;
//							dataAR6[i] = Convert.ToString(Percentage);
//							issuancePercentRevToFin += Math.Abs(Percentage);
//							issuancePercentRevToFinMonthCount++;
//						}
//						issuance388RevisedMonthCount++;
//					}
//					if (Col3 == 0)
//						dataAR7[i] = "0";
//					else
//					{
//						if (Col4 == 0)
//							dataAR7[i] = "0";
//						else
//						{
//							Percentage = ((Col4 - Col3)/Col3)*100;
//							dataAR7[i] = Convert.ToString(Percentage);
//							issuancePercent2ndToFin += Math.Abs(Percentage);
//							issuancePercent2ndToFinMonthCount++;
//						}
//						issuance3882ndPrecedingMonthCount++;
//					}
//					if (Col4 != 0)
//					{
//						issuance46FinalMonthCount++;
//					}
//					//----------------------------------------------------------
//					issuance388OriginalTotal += Col1;
//					issuance388RevisedTotal += Col2;
//					issuance3882ndPrecedingTotal += Col3;
//					issuance46FinalTotal += Col4;
//				}
////				issuancePercentOrigToFin /= issuance388OriginalMonthCount;
////				issuancePercentRevToFin /= issuance388RevisedMonthCount;
////				issuancePercent2ndToFin /= issuance3882ndPrecedingMonthCount;
//				issuancePercentOrigToFin /= issuancePercentOrigToFinMonthCount;
//				issuancePercentRevToFin /= issuancePercentRevToFinMonthCount;
//				issuancePercent2ndToFin /= issuancePercent2ndToFinMonthCount;
//				/*
//				 * Issuance - % of Reports Accepted
//				 */
//				bool isLocationUS = (WorksheetName.Substring(0,2) == "US");
//				object[] dataAR4 = lookup.GetPercentOf46ReportsAccepted(isLocationUS, sqlTime, sqlBenefitType, sqlLocation);
//				string FNS46Footnote = "";
//				for (int i=0; i<MonthCount; i++)
//				{
//					/*
//					 * Show the * footnote (LESS THAN 100% FNS-46 REPORTS) next to the
//					 * (Issuance) Final FNS-46 column when applicable.
//					 * NaN indicates there are no active 46 reporting points for a particular month.
//					 */
//					if (dataAR4[i] == "NaN")
//						dataAR4[i] = "";
//					else if (Convert.ToDouble(dataAR4[i]) == 100.0)
//						dataAR4[i] = "";
//					else
//					{
//						dataAR4[i] = "*";
//						FNS46Footnote = "*";
//					}
//				}
//
//
//				/*
//				 * Participation - People
//				 */
//				//int months = MonthCount;
//				double partPeopleOriginalAvg = 0, partPeople388RevisedAvg = 0, partPeopleFinalAvg = 0;
//				double partPeoplePercentOrigToFin = 0, partPeoplePercentRevToFin = 0;
//			    int partPeopleOriginalMonthCount = 0, partPeople388RevisedMonthCount = 0, partPeopleFinalMonthCount = 0;
//			    int partPeoplePercentOrigToFinMonthCount = 0, partPeoplePercentRevToFinMonthCount = 0;
//				object[] dataAR11 = new object[MonthCount];
//				object[] dataAR12 = new object[MonthCount];
//				for (int i=0; i<MonthCount; i++)
//				{
//					Col1 = Convert.ToDouble(dataSR1.Tables[0].Rows[i][8]);
//					Col2 = Convert.ToDouble(dataSR1.Tables[0].Rows[i][10]);
//					Col3 = Convert.ToDouble(dataSR1.Tables[0].Rows[i][12]);
//					//----------------------------------------------------------
//					//if ((Col1 == 0) && (Col2 == 0) && (Col3 == 0)) months--;
//					//----------------------------------------------------------
//					if (Col1 == 0)
//						dataAR11[i] = "0";
//					else
//					{
//						if (Col3 == 0)
//							dataAR11[i] = "0";
//						else
//						{
//							Percentage = ((Col3 - Col1)/Col1)*100;
//							dataAR11[i] = Convert.ToString(Percentage);
//							partPeoplePercentOrigToFin += Math.Abs(Percentage);
//							partPeoplePercentOrigToFinMonthCount++;
//						}
//						partPeopleOriginalMonthCount++;
//					}
//					if (Col2 == 0)
//						dataAR12[i] = "0";
//					else
//					{
//						if (Col3 == 0)
//							dataAR12[i] = "0";
//						else
//						{
//							Percentage = ((Col3 - Col2)/Col2)*100;
//							dataAR12[i] = Convert.ToString(Percentage);
//							partPeoplePercentRevToFin += Math.Abs(Percentage);
//							partPeoplePercentRevToFinMonthCount++;
//						}
//						partPeople388RevisedMonthCount++;
//					}
//					if (Col3 != 0)
//					{
//						partPeopleFinalMonthCount++;
//					}
//					//----------------------------------------------------------
//					partPeopleOriginalAvg += Col1;
//					partPeople388RevisedAvg += Col2;
//					partPeopleFinalAvg += Col3;
//				}
////				if (months > 0)
////				{
////					partPeopleOriginalAvg /= months;
////					partPeople388RevisedAvg /= months;
////					partPeopleFinalAvg /= months;
////					partPeoplePercentOrigToFin /= months;
////					partPeoplePercentRevToFin /= months;
////				}
//				partPeopleOriginalAvg /= partPeopleOriginalMonthCount;
//				partPeople388RevisedAvg /= partPeople388RevisedMonthCount;
//				partPeopleFinalAvg /= partPeopleFinalMonthCount;
//				partPeoplePercentOrigToFin /= partPeoplePercentOrigToFinMonthCount;
//				partPeoplePercentRevToFin /= partPeoplePercentRevToFinMonthCount;
//
//
//				/*
//				 * Participation - Households
//				 */
//				//months = MonthCount;
//				double partHouseOriginalAvg = 0, partHouse388RevisedAvg = 0, partHouseFinalAvg = 0;
//				double partHousePercentOrigToFin = 0, partHousePercentRevToFin = 0;
//			    int partHouseOriginalMonthCount = 0, partHouse388RevisedMonthCount = 0, partHouseFinalMonthCount = 0;
//			    int partHousePercentOrigToFinMonthCount = 0, partHousePercentRevToFinMonthCount = 0;
//				object[] dataAR16 = new object[MonthCount];
//				object[] dataAR17 = new object[MonthCount];
//				for (int i=0; i<MonthCount; i++)
//				{
//					Col1 = Convert.ToDouble(dataSR1.Tables[0].Rows[i][14]);
//					Col2 = Convert.ToDouble(dataSR1.Tables[0].Rows[i][16]);
//					Col3 = Convert.ToDouble(dataSR1.Tables[0].Rows[i][18]);
//					//----------------------------------------------------------
//					//if ((Col1 == 0) && (Col2 == 0) && (Col3 == 0)) months--;
//					//----------------------------------------------------------
//					if (Col1 == 0)
//						dataAR16[i] = "0";
//					else
//					{
//						if (Col3 == 0)
//							dataAR16[i] = "0";
//						else
//						{
//							Percentage = ((Col3 - Col1)/Col1)*100;
//							dataAR16[i] = Convert.ToString(Percentage);
//							partHousePercentOrigToFin += Math.Abs(Percentage);
//							partHousePercentOrigToFinMonthCount++;
//						}
//						partHouseOriginalMonthCount++;
//					}
//					if (Col2 == 0)
//						dataAR17[i] = "0";
//					else
//					{
//						if (Col3 == 0)
//							dataAR17[i] = "0";
//						else
//						{
//							Percentage = CalculatePercentage(Col3, Col2);
//							dataAR17[i] = Convert.ToString(Percentage);
//							partHousePercentRevToFin += Math.Abs(Percentage);
//							partHousePercentRevToFinMonthCount++;
//						}
//						partHouse388RevisedMonthCount++;
//					}
//					if (Col3 != 0)
//					{
//						partHouseFinalMonthCount++;
//					}
//					//----------------------------------------------------------
//					partHouseOriginalAvg += Col1;
//					partHouse388RevisedAvg += Col2;
//					partHouseFinalAvg += Col3;
//				}
////				if (months > 0)
////				{
////					partHouseOriginalAvg /= months;
////					partHouse388RevisedAvg /= months;
////					partHouseFinalAvg /= months;
////					partHousePercentOrigToFin /= months;
////					partHousePercentRevToFin /= months;
////				}
//				partHouseOriginalAvg /= partHouseOriginalMonthCount;
//				partHouse388RevisedAvg /= partHouse388RevisedMonthCount;
//				partHouseFinalAvg /= partHouseFinalMonthCount;
//				partHousePercentOrigToFin /= partHousePercentOrigToFinMonthCount;
//				partHousePercentRevToFin /= partHousePercentRevToFinMonthCount;
//
//
//				// Report Header
//				sheet.Cells[2,1].Value = Region;
//				sheet.Cells[3,1].Value = State;
//				sheet.Cells[4,1].Value = BenefitType;
//				sheet.Cells[3,9].Value = FYHeader;
//				sheet.Cells[1,21].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
//				sheet.Cells[2,21].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
//				if (LOC == "")
//				{
//					sheet.Cells[4,20].Value = "";
//					sheet.Cells[4,21].Value = "";
//				}
//				else
//				{
//					sheet.Cells[4,20].Value = "LOC:";
//					sheet.Cells[4,21].Value = LOC;
//				}
//			
//
//				// Issuance
//				for (int i=0; i<dataSR1.Tables[0].Rows.Count; i++)
//				{
//					sheet.Cells[8+i,1].Value = dataSR1.Tables[0].Rows[i][1];
//					sheet.Cells[8+i,2].Value = dataSR1.Tables[0].Rows[i][2];
//					sheet.Cells[8+i,4].Value = dataSR1.Tables[0].Rows[i][4];
//					sheet.Cells[8+i,6].Value = dataSR1.Tables[0].Rows[i][6];
//				}
//				for (int i=0; i<dataSR4.Tables[0].Rows.Count; i++)
//				{
//					sheet.Cells[8+i,10].Value = dataSR4.Tables[0].Rows[i][2];
//				}
//				for (int i=0; i<dataAR4.Length; i++)
//				{
//					sheet.Cells[8+i,11].Value = dataAR4[i];
//				}
//				for (int i=0; i<dataAR5.Length; i++)
//				{
//					sheet.Cells[8+i,13].Value = dataAR5[i];
//				}
//				for (int i=0; i<dataAR6.Length; i++)
//				{
//					sheet.Cells[8+i,15].Value = dataAR6[i];
//				}
//				for (int i=0; i<dataAR7.Length; i++)
//				{
//					sheet.Cells[8+i,17].Value = dataAR7[i];
//				}
//				sheet.Cells[20,2].Value = issuance388OriginalTotal;
//				sheet.Cells[20,4].Value = issuance388RevisedTotal;
//				sheet.Cells[20,6].Value = issuance3882ndPrecedingTotal;
//				sheet.Cells[20,10].Value = issuance46FinalTotal;
//				sheet.Cells[20,11].Value = FNS46Footnote;
//				sheet.Cells[20,13].Value = issuancePercentOrigToFin;
//				sheet.Cells[20,15].Value = issuancePercentRevToFin;
//				sheet.Cells[20,17].Value  = issuancePercent2ndToFin;
//			    sheet.Cells[21,2].Value = "(" + issuance388OriginalMonthCount + " Months)";
//			    sheet.Cells[21,4].Value = "(" + issuance388RevisedMonthCount + " Months)";
//			    sheet.Cells[21,6].Value = "(" + issuance3882ndPrecedingMonthCount + " Months)";
//			    sheet.Cells[21,10].Value = "(" + issuance46FinalMonthCount + " Months)";
//
//				// Participation - People
//				for (int i=0; i<dataSR1.Tables[0].Rows.Count; i++)
//				{
//					sheet.Cells[26+i,1].Value = dataSR1.Tables[0].Rows[i][1];
//					sheet.Cells[26+i,2].Value = dataSR1.Tables[0].Rows[i][8];
//					sheet.Cells[26+i,4].Value = dataSR1.Tables[0].Rows[i][10];
//					sheet.Cells[26+i,6].Value = dataSR1.Tables[0].Rows[i][12];
//				}
//				for (int i=0; i<dataAR11.Length; i++)
//				{
//					sheet.Cells[26+i,8].Value = dataAR11[i];
//				}
//				for (int i=0; i<dataAR12.Length; i++)
//				{
//					sheet.Cells[26+i,10].Value = dataAR12[i];
//				}
//				// Participation - Households
//				for (int i=0; i<dataSR1.Tables[0].Rows.Count; i++)
//				{
//					sheet.Cells[26+i,13].Value = dataSR1.Tables[0].Rows[i][14];
//					sheet.Cells[26+i,15].Value = dataSR1.Tables[0].Rows[i][16];
//					sheet.Cells[26+i,17].Value = dataSR1.Tables[0].Rows[i][18];
//				}
//				for (int i=0; i<dataAR16.Length; i++)
//				{
//					sheet.Cells[26+i,19].Value = dataAR16[i];
//				}
//				for (int i=0; i<dataAR17.Length; i++)
//				{
//					sheet.Cells[26+i,21].Value = dataAR17[i];
//				}
//				// Participation - People / Totals
//				sheet.Cells[38,2].Value = partPeopleOriginalAvg;
//				sheet.Cells[38,4].Value = partPeople388RevisedAvg;
//				sheet.Cells[38,6].Value = partPeopleFinalAvg;
//				sheet.Cells[38,8].Value = partPeoplePercentOrigToFin;
//				sheet.Cells[38,10].Value = partPeoplePercentRevToFin;
//			    sheet.Cells[39,2].Value = "(" + partPeopleOriginalMonthCount + " Months)";
//			    sheet.Cells[39,4].Value = "(" + partPeople388RevisedMonthCount + " Months)";
//			    sheet.Cells[39,6].Value = "(" + partPeopleFinalMonthCount + " Months)";
//				// Participation - Households / Totals
//				sheet.Cells[38,13].Value = partHouseOriginalAvg;
//				sheet.Cells[38,15].Value = partHouse388RevisedAvg;
//				sheet.Cells[38,17].Value = partHouseFinalAvg;
//				sheet.Cells[38,19].Value = partHousePercentOrigToFin;
//				sheet.Cells[38,21].Value = partHousePercentRevToFin;
//			    sheet.Cells[39,13].Value = "(" + partHouseOriginalMonthCount + " Months)";
//			    sheet.Cells[39,15].Value = "(" + partHouse388RevisedMonthCount + " Months)";
//			    sheet.Cells[39,17].Value = "(" + partHouseFinalMonthCount + " Months)";
//
//				BindFootnotes(sheet, ProgramId, BenefitType);
////			}
//		}
//
//		private string GetSQLByElementId(string ElementId, string sqlTime, string sqlBenefitType, string sqlLocation)
//		{
//			string sql =  "LEFT JOIN (SELECT CYMonth, SUM(CellValue) AS Raw" + ElementId + " " +
//				          "FROM TMeasure30 WHERE " + sqlTime + " AND " + 
//				          "ElementId = " + ElementId + " AND " + sqlBenefitType;
//			if (sqlLocation != "")	
//				sql += " AND " + sqlLocation;
//			sql += " GROUP BY CYMonth) S" + ElementId + 
//                   " ON CYM.CYMonth = S" + ElementId + ".CYMonth ";
//			return sql;
//		}
	}
}