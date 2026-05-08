using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbFSPA007R3 : NdbReport {
		const int WORKSHEET_COUNT = 100;
//		const string BENEFIT_TYPE_NONCOUPON_TOTALS = "Noncoupon Issuance Totals";
//		const string BENEFIT_TYPE_COUPON_NONCOUPON_TOTALS = "Coupon & Noncoupon Totals";

		string CYMonthStart, CYMonthEnd;
		int MonthCount;
		string sqlTime, sqlLocation;
		string[] WorksheetNames = new string[WORKSHEET_COUNT];
		int worksheetCount;
		object[]  emptyData1 = new object[12];
		object[,] emptyData2 = new object[1,12];
        int SplitYear = 2015;
//		DataSet dsCoupon, dsNonCoupon;
//		int couponReportCount, nonCouponReportCount;


		/*
		 * The following ElementIDs are estimated by system:
		 *      30001, 30002, 30003, 60001
		 * The following ElementIDs are NOT estimated by system or user:
		 *	    32015, 32016, 32017, 32018, 32019, 32020
		 */
		const string sqlSR = "SELECT CYM.CYMonth, CYM.MonthYear, ISNULL(M.CellValue, '0'), M.CellValue " +
			"FROM (SELECT CYMonth, SUBSTRING(Description,1,3)+' '+CONVERT(VARCHAR(4),CalendarYear) AS MonthYear " + 
			"FROM TCYMonth WHERE $Time$) CYM LEFT JOIN " +
			"(SELECT CYMonth, SUM(CellValue) AS CellValue " +
			"FROM $DB$..TMeasure030 WHERE $Time$ AND " + 
			"ElementId = $ElementId$ AND ProgramId = 'FSP.FSPO1.FS' AND " +
			"IsSystemEstimate = 0 AND IsUserEstimate = 0 " +
			"$Location$ " +
			"GROUP BY CYMonth) M ON CYM.CYMonth = M.CYMonth ORDER BY CYM.CYMonth";
		const string sqlSR4 = "SELECT CYM.CYMonth, CYM.MonthYear, ISNULL(M.CellValue, '0'), M.CellValue " +
			"FROM (SELECT CYMonth, SUBSTRING(Description,1,3)+' '+CONVERT(VARCHAR(4),CalendarYear) AS MonthYear " + 
			"FROM TCYMonth WHERE $Time$) CYM LEFT JOIN " +
			"(SELECT CYMonth, SUM(CellValue) AS CellValue " +
			"FROM $DB$..TMeasure032 WHERE $Time$ AND " + 
			"ElementId IN (32015,32016,32017,32018,32019,32020) AND ProgramId = 'FSP.FSPO1.FS' AND " +
			"IsSystemEstimate = 0 AND IsUserEstimate = 0 " +
			"$Location$ " + 
			" GROUP BY CYMonth) M ON CYM.CYMonth = M.CYMonth ORDER BY CYM.CYMonth";
		const string sqlSR6 = "SELECT CYM.CYMonth, NULL, ISNULL(M.CellValue, '0'), M.CellValue " +
			"FROM (SELECT CYMonth FROM TCYMonth WHERE $Time$) CYM LEFT JOIN " +
			"(SELECT CYMonth, SUM(CellValue) AS CellValue " +
			"FROM $DB$..TMeasure060 WHERE $Time$ AND " + 
			"ElementId = 60001 AND ProgramId = 'FSP.FSPO1.FS' AND " +
			"IsSystemEstimate = 0 AND IsUserEstimate = 0 " +
			"$Location$ " + 
			" GROUP BY CYMonth) M ON CYM.CYMonth = M.CYMonth ORDER BY CYM.CYMonth";


		public NdbFSPA007R3() 
		{
			this.ReportName = "FSPA007R3";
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


			string FYHeader = "";
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			int reportYear = Convert.ToInt32(timeStr.Substring(0,4));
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
					FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU SEP " + reportYear.ToString();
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
				FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU " + dt.ToString("MMM").ToUpper() + " " + timeStrYear.ToString();
			}
			sqlTime = "CYMONTH BETWEEN '" + CYMonthStart + "' AND '" + CYMonthEnd + "'";


			//string reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA007R3.xls";
			//xlw.Open(reportTemplatePath);
			xlApp = new SAExcelApplication();
            if (reportYear >= SplitYear)
            {
                xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA007R3AfterFY15.xlsx", false);
            }
            else
            {
                xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA007R3.xlsx", false);
            }


			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			if (locationStr == "X")
			{
				/******************************************
				 * ALL - include States, Regions, and US
				 *****************************************/
				emptyRegion = "Location: ALL";
				emptyState = "";

				for (int i=0; i<dsRegion.Tables[0].Rows.Count; i++)
				{
					DataTable dtRegion = dsRegion.Tables[0];
					Region = dtRegion.Rows[i][1].ToString();

					//
					//	State Total
					//
					sql = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + dtRegion.Rows[i][0];
					SqlDataReader drState = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql);
					while (drState.Read())
					{
						string StateId = drState[0].ToString();
						sqlLocation = "AND StateId = " + StateId;
						WorksheetName = drState[2].ToString();
						State = drState[1].ToString();
						BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
					}
					
					//
					//	Regional Total
					//
					sqlLocation = "AND RegionId = " + dtRegion.Rows[i][0].ToString();
					WorksheetName = dtRegion.Rows[i][2].ToString();
					State = "";
					BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
				}
				
				
				//
				// US Total
				//
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
			}
			else if (locationStr == "0")
			{
				/***********
				 * US Total
				 **********/
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				emptyRegion = Region;
				State = "";
				emptyState = "";
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
			}			
			else if (Convert.ToInt32(locationStr) < 0) 
			{
				/**********
				 * Region
				 *********/
				Region = GetRegionName(dsRegion, locationStr);
				emptyRegion = "Region:  " + Region.Replace("Region", "").Trim();
				emptyState = "";

				//
				//	Process individual states within the selected region
				//
				sql = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + locationStr;
				SqlDataReader drState = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				while (drState.Read())
				{
					string StateId = drState[0].ToString();
					sqlLocation = "AND StateId = " + StateId;
					WorksheetName = drState[2].ToString();
					State = drState[1].ToString();
					//dsCoupon = GetProgramsByBenefitType(true, StateId, CYMonthStart, CYMonthEnd);
					//dsNonCoupon = GetProgramsByBenefitType(false, StateId, CYMonthStart, CYMonthEnd);
					BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
				}

				//
				//  Region Total
				//
				sqlLocation = "AND RegionId = " + locationStr;
				WorksheetName = GetRegionShortName(dsRegion, locationStr);
				//dsCoupon = GetProgramsByBenefitType(true, locationStr, CYMonthStart, CYMonthEnd);
				//dsNonCoupon = GetProgramsByBenefitType(false, locationStr, CYMonthStart, CYMonthEnd);
				State = "";
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);

				//
				//	US Total
				//
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
			}			
			else if (Convert.ToInt32(locationStr) > 0) 
			{
				/**********
				 * State
				 *********/

				//
				//	Process the selected individual state
				//
				sqlLocation = "AND StateId = " + locationStr;
				sql = "SELECT R.RegionId, R.Name, R.Shortname, S.Name, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND S.StateId = " + locationStr;
				DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				string RegionId = dsState.Tables[0].Rows[0][0].ToString();
				Region = dsState.Tables[0].Rows[0][1].ToString();
				emptyRegion = "Region:  " + Region.Replace("Region", "").Trim();
				string RegionShortname = dsState.Tables[0].Rows[0][2].ToString();
				State = dsState.Tables[0].Rows[0][3].ToString();
				emptyState = "State:  " + State;
				WorksheetName = dsState.Tables[0].Rows[0][4].ToString();
				//dsCoupon = GetProgramsByBenefitType(true, locationStr, CYMonthStart, CYMonthEnd);
				//dsNonCoupon = GetProgramsByBenefitType(false, locationStr, CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);

				//
				//	Regional Total
				//
				sqlLocation = "AND RegionId = " + RegionId;
				WorksheetName = RegionShortname;
				State = "";
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
				
				//
				// US Total
				//
				sqlLocation = "";
				WorksheetName = "US";
				Region = "National Total";
				State = "";
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
			}



//			for (int i = worksheetCount+1; i <= WORKSHEET_COUNT; i++)
//			{
//				BindEmptyData();
//			}
//
//			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);
//
			/*
			 * Assign sequential numbers (1)...(n) to Excel worksheets having the location 
			 * (i.e. region or state) name
			 */
			int index = 0;
			for (int i = 1; i < WORKSHEET_COUNT-1; i++)
			{
				if (WorksheetNames[i] != null)
				{
					if (WorksheetNames[i] == WorksheetNames[i+1])
					{
						index++;
						WorksheetNames[i] += " (" + index.ToString() + ")";
						if ((i+1) == (WORKSHEET_COUNT-1))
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
				sheet.Cells[4,3].Value = FYHeader;
				sheet.Cells[1,14].Value = "DATE:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,14].Value = "TIME:   " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");
				sheet.Cells[8,9].Value = "FNS-46 DATA AS OF " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[11,1].Value = "   No data found for the selected criteria";
				sheet.Cells[11,1].Format.Font.Bold = 1;
				sheet.Cells[11,1].Format.WrapText = 0;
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
//					sheet.PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
//					sheet.Cells[1,1].Value = xlApp.Worksheets[1].Cells[1,1].Value.ToString().Replace("$DATABASENAME$",lookup.GetDatabaseDisplayText(DataBaseName));
//					for (int j=26; j<=36; j++)
//					{
//						sheet.Cells[j,11].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgNone);
//					}
				}
//	
//				for (int i=worksheetCount+1; i<=WORKSHEET_COUNT; i++)
//				{
//					xlApp.Worksheets[i].Visible = SAXlSheetVisibility.saxlSheetHidden;
//				}
			}

			return xlApp;
		}

		private void BindByBenefitType(string sqlTime, string sqlLocation, 
			                           string WorksheetName, string FYHeader, string Region, string State)
		{
			string sqlBenefitType, BenefitType, ProgramId;//, LOC;
			sqlBenefitType = "ProgramId = 'FSP.FSPO1.FS'";
			ProgramId = "FSP.FSPO1.FS";
//			BenefitType = "FOOD STAMP OPERATIONAL";
			BenefitType = "SUPPLEMENTAL NUTRITION ASSISTANCE OPERATIONAL";
//***
//*** Disable LOC
//***
//			if (State != "")
//			{
//				string StateId = sqlLocation.Substring(sqlLocation.Length-2);
//				LOC = GetLetterOfCredit(StateId, "FSP.FSPO1.FS");
//			}
//			else
//				LOC = "";
			//BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, BenefitType, ProgramId, LOC);
//***
//*** END Disable LOC
//***
			BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State, BenefitType, ProgramId);


			/*
			 * Use the following code section if this reports has multiple Benefit/Program types.
			 */
//			string sqlBenefitType, BenefitType, ProgramId;
//			string CouponProgIdList, NonCouponProgIdList;
//			
//			CouponProgIdList = "";
//			NonCouponProgIdList = "";
//
//
//			/*
//			 * Retrieve data for Food Stamp (Coupon) Benefit Type (FS)
//			 */
//			for (int i=0; i < dsCoupon.Tables[0].Rows.Count; i++)
//			{
//				DataRow dr = dsCoupon.Tables[0].Rows[i];
//				sqlBenefitType = "ProgramId = '" + dr[0].ToString() + "'";
//				ProgramId = dr[0].ToString();
//				CouponProgIdList += "'" + ProgramId + "',";
//				BenefitType = dr[1].ToString();
//				BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName, Region, State, BenefitType, ProgramId, reportYear);
//			}
//			/*
//			 * Retrieve data for Non-Coupon Benefit Types (CA, EB, FP)
//			 */
//			for (int i=0; i < dsNonCoupon.Tables[0].Rows.Count; i++)
//			{
//				DataRow dr = dsNonCoupon.Tables[0].Rows[i];
//				sqlBenefitType = "ProgramId = '" + dr[0].ToString() + "'";
//				ProgramId = dr[0].ToString();
//				NonCouponProgIdList += "'" + ProgramId + "',";
//				BenefitType = dr[1].ToString();
//				BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName, Region, State, BenefitType, ProgramId, reportYear);
//			}
//
//			if (CouponProgIdList != "")
//				CouponProgIdList = CouponProgIdList.Substring(0, CouponProgIdList.Length-1);
//			if (NonCouponProgIdList != "")
//				NonCouponProgIdList = NonCouponProgIdList.Substring(0, NonCouponProgIdList.Length-1);
//
//			/*
//			 * If more than one individual Non-Coupon Benefit Type is applicable, retrieve data for 
//			 * combined Non-Coupon totals
//			 */
//			if (dsNonCoupon.Tables[0].Rows.Count > 1)
//			{
//				ProgramId = "";
//				sqlBenefitType = "ProgramId IN (" + NonCouponProgIdList + ") ";
//				BenefitType = BENEFIT_TYPE_NONCOUPON_TOTALS;
//				BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName, Region, State, BenefitType, ProgramId, reportYear);
//			}
//			/*
//			 * If both Coupon and Non-Coupon Benefit Types are applicable, retrieve data for this combination.
//			 */
//			if ((dsCoupon.Tables[0].Rows.Count > 0) && (dsNonCoupon.Tables[0].Rows.Count > 0))
//			{
//				ProgramId = "";
//				sqlBenefitType = "ProgramId IN (" + CouponProgIdList + "," + NonCouponProgIdList + ") ";
//				BenefitType = BENEFIT_TYPE_COUPON_NONCOUPON_TOTALS;
//				BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName, Region, State, BenefitType, ProgramId, reportYear);
//			}
		}


//***
//*** Disable LOC
//***
//		private void BindData(string sqlBenefitType, string sqlTime, string sqlLocation, 
//			                  string WorksheetName, string FYHeader, string Region, string State, 
//			                  string BenefitType, string ProgramId, string LOC)
//***
//*** END Disable LOC
//***
		private void BindData(string sqlBenefitType, string sqlTime, string sqlLocation, 
	  						  string WorksheetName, string FYHeader, string Region, string State, 
							  string BenefitType, string ProgramId)
			{
			if ((Region != "") && (Region != "National Total")) 
			{
				Region = "Region:  " + Region.Replace("Region", "").Trim();
			}
			if (State != "") State = "State:  " + State;

			/*
			 * SQL for FNS-388 Data columns
			 */
			string sql1 = sqlSR.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sql1 = sql1.Replace("$Time$", sqlTime);
			sql1 = sql1.Replace("$Location$", sqlLocation);
			sql1 = sql1.Replace("$ElementId$", "30001");
			string sql2 = sqlSR.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sql2 = sql2.Replace("$Time$", sqlTime);
			sql2 = sql2.Replace("$Location$", sqlLocation);
			sql2 = sql2.Replace("$ElementId$", "30002");
			string sql3 = sqlSR.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sql3 = sql3.Replace("$Time$", sqlTime);
			sql3 = sql3.Replace("$Location$", sqlLocation);
			sql3 = sql3.Replace("$ElementId$", "30003");


			/*
			 * SQL for FNS-46 Data columns
			 */
			string sql4 = sqlSR4.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sql4 = sql4.Replace("$Time$", sqlTime);
			sql4 = sql4.Replace("$Location$", sqlLocation);


			/*
			 * SQL for Monthly Issuance Amount column
			 */
			string sql6 = sqlSR6.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sql6 = sql6.Replace("$Time$", sqlTime);
			sql6 = sql6.Replace("$Location$", sqlLocation);


			DataSet dataSR1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql1);
			DataSet dataSR2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql2);
			DataSet dataSR3 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql3);
			DataSet dataSR4 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql4);
			DataSet dataSR6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql6);


			if (!(IsDatasetNull(dataSR1) && IsDatasetNull(dataSR2) &&	
				IsDatasetNull(dataSR3) && IsDatasetNull(dataSR4) &&
				IsDatasetNull(dataSR6)))
			{
//				reportCount++;  //increment counter of coupon or non-coupon reports
//				if (worksheetCount < WORKSHEET_COUNT)
//				{
//					WorksheetNames[worksheetCount++] = WorksheetName;
//				}
				worksheetCount++;
				WorksheetNames[worksheetCount] = WorksheetName;
				SAWorksheet sheet = createOneSheet();


				string sqlLocation2 = sqlLocation.Replace("AND ", "");
				bool isLocationUS = (Region == "National Total");
				object[] dataAR5 = lookup.GetPercentOf46ReportsAccepted(SqlAccess.SqlDB_Analysis, isLocationUS, sqlTime, sqlBenefitType, sqlLocation2);


				/*
				 * FNS-46 % Accepted
				 * NaN indicates there are no active 46 reporting points for a particular month.
				 */
				for (int i=0; i<dataAR5.Length; i++)
				{
					if (dataAR5[i].ToString() == "NaN") dataAR5[i] = "0";
				}


				/*
				 * Build dataset for the Year to Date Issuance column
				 */
				object[] yearToDateIssuance = new object[MonthCount];
				yearToDateIssuance[0] = Convert.ToString(Convert.ToInt64(dataSR6.Tables[0].Rows[0][2]));
				for (int i=1; i<MonthCount; i++)
				{
					yearToDateIssuance[i] = Convert.ToString(Convert.ToInt64(yearToDateIssuance[i-1]) + 
						Convert.ToInt64(dataSR6.Tables[0].Rows[i][2]));
				}

				//xlw.set_DataSource("", 65000, Region);
				sheet.Cells[2,1].Value = Region;
				//xlw.set_DataSource("", 65000, State);
				sheet.Cells[3,1].Value = State;
				//xlw.set_DataSource("", 65000, BenefitType);
//				sheet.Cells[4,1].Value = BenefitType;
				sheet.Cells[4,1].Value = "Program: " + ConvertDisplay.SwitchDisplay(ProgramId, 0, "ProgramId");
				//xlw.set_DataSource("", 65000, "FISCAL YEAR " + reportYear.ToString() + " THRU (SEP) " + reportYear.ToString());
				sheet.Cells[4,3].Value = FYHeader;
				//xlw.set_DataSource("", 65000, "DATE:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
				sheet.Cells[1,14].Value = "DATE:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				//xlw.set_DataSource("", 65000, "TIME:    " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss"));
				sheet.Cells[2,14].Value = "TIME:   " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");
//***
//*** Disable LOC
//***
//				if (LOC != "")
//					sheet.Cells[4,14].Value = "LOC:  " + LOC;
//				else
//					sheet.Cells[4,14].Value = "";
//***
//*** END Disable LOC
//***
				//xlw.set_DataSource("", 65000, "FNS-46 DATA AS OF " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
				sheet.Cells[8,9].Value = "FNS-46 DATA AS OF " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				//xlw.set_DataSource("", 65000, dataSR1);
				for (int i=0; i<dataSR1.Tables[0].Rows.Count; i++)
				{
					sheet.Cells[10+i,1].Value = dataSR1.Tables[0].Rows[i][1];
					sheet.Cells[10+i,2].Value = dataSR1.Tables[0].Rows[i][2];
				}
				//xlw.set_DataSource("", 65000, dataSR2);
				for (int i=0; i<dataSR2.Tables[0].Rows.Count; i++)
				{
					sheet.Cells[10+i,4].Value = dataSR2.Tables[0].Rows[i][2];
				}
				//xlw.set_DataSource("", 65000, dataSR3);
				for (int i=0; i<dataSR3.Tables[0].Rows.Count; i++)
				{
					sheet.Cells[10+i,6].Value = dataSR3.Tables[0].Rows[i][2];
				}
				//xlw.set_DataSource("", 65000, dataSR4);
				for (int i=0; i<dataSR4.Tables[0].Rows.Count; i++)
				{
					sheet.Cells[10+i,9].Value = dataSR4.Tables[0].Rows[i][2];
				}
				//xlw.set_DataSource("", 65000, dataAR5);
				for (int i=0; i<dataAR5.Length; i++)
				{
					sheet.Cells[10+i,11].Value = dataAR5[i];
				}
				//xlw.set_DataSource("", 65000, dataSR6);
				for (int i=0; i<dataSR6.Tables[0].Rows.Count; i++)
				{
					sheet.Cells[10+i,13].Value = dataSR6.Tables[0].Rows[i][2];
				}
				//xlw.set_DataSource("", 65000, yearToDateIssuance);
				for (int i=0; i<yearToDateIssuance.Length; i++)
				{
					sheet.Cells[10+i,14].Value = yearToDateIssuance[i];
				}
			}
		}

		private void BindEmptyData()
		{
			for (int i = 1; i <= 7; i++)   
				xlw.set_DataSource("", 65000, "");
			for (int i = 8; i <= 11; i++)
				xlw.set_DataSource("", 65000, emptyData2);
			xlw.set_DataSource("", 65000, emptyData1);
			xlw.set_DataSource("", 65000, emptyData2);
			xlw.set_DataSource("", 65000, emptyData1);
		}


		private string GetRegionName(DataSet dsRegion, string RegionId)
		{
			string RegionName = "";

			if (dsRegion.Tables[0].Rows.Count > 0)
			{
				for (int i=0; i<dsRegion.Tables[0].Rows.Count; i++)
				{
					if (dsRegion.Tables[0].Rows[i][0].ToString() == RegionId)
					{
						RegionName = dsRegion.Tables[0].Rows[i][1].ToString();
						break;
					}
				}
			}

			return RegionName;
		}

		private string GetRegionShortName(DataSet dsRegion, string RegionId)
		{
			string Name = "";

			if (dsRegion.Tables[0].Rows.Count > 0)
			{
				for (int i=0; i<dsRegion.Tables[0].Rows.Count; i++)
				{
					if (dsRegion.Tables[0].Rows[i][0].ToString() == RegionId)
					{
						Name = dsRegion.Tables[0].Rows[i][2].ToString();
						break;
					}
				}
			}

			return Name;
		}

		private DataSet GetProgramsByBenefitType(bool IsCoupon, string LocationId, string CYMonthStart, string CYMonthEnd)
		{
			string sql, sqlBenefitType;
			
			if (IsCoupon)
				sqlBenefitType = "BenefitId = 'FS'";
			else
				sqlBenefitType = "BenefitId IN ('CA','EB','FP')";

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
					"AND CYM.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd";
			}
			else	// Region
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
					"AND CYM.CYMonth BETWEEN APFW.CYMonthStart AND APFW.CYMonthEnd";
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