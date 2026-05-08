using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbFSPA018R2 : NdbReport {
		const int WORKSHEET_COUNT = 100;
		const string BENEFIT_TYPE_NONCOUPON_TOTALS = "Noncoupon Issuance Totals";
		const string BENEFIT_TYPE_COUPON_NONCOUPON_TOTALS = "Coupon & Noncoupon Totals";

		int DataColumnNumber = 6;
		string timeList;
		protected string[] timeArray;
		private string sqlTime, sqlLocation;
		DataSet dsCoupon, dsNonCoupon;
		int couponReportCount, nonCouponReportCount;
		string[] WorksheetNames = new string[WORKSHEET_COUNT];
		int worksheetCount;
		string reportTime = "";
		string emptyRegion = "";


		public NdbFSPA018R2() 
		{
			this.ReportName = "FSPA018R2";
		}

		public override SAExcelApplication GenerateWorkBook() {
			string sql, Region, WorksheetName;

			sql = "SELECT RegionId, Name, Shortname from TRegion";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);


			string CYMonthStart = "", CYMonthEnd = "";
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			int reportYear = Convert.ToInt32(timeStr.Substring(0,4));
			CYMonthStart = timeStr;
			CYMonthEnd = timeStr;
			sqlTime = "CYMonth = '" + timeStr + "'";
			DateTime dt = new DateTime(reportYear, Convert.ToInt32(timeStr.Substring(4,2)), 1);
			reportTime = dt.ToString("MMMM yyyy").ToUpper();
			
//			if (timeStr.Length == 4)
//			{
//				CYMonthStart = (reportYear-1) + "10";
//				CYMonthEnd = reportYear.ToString() + "09";
//				sqlTime = "CYMonth BETWEEN '" + CYMonthStart + "' AND '" + CYMonthEnd + "'";
//				reportTime = timeStr;
//			}
//			else if (timeStr.IndexOf("Q") >= 0 )
//			{
//				switch (timeStr.Substring(5, 1))
//				{
//					case "1": CYMonthStart = (reportYear-1) + "10";
//						      CYMonthEnd = (reportYear- 1) + "12";
//						      reportTime = "FIRST QUARTER, " + reportYear;
//						      break;
//					case "2": CYMonthStart = reportYear + "01";
//						      CYMonthEnd = reportYear + "03";
//						      reportTime = "SECOND QUARTER, " + reportYear;
//							  break;
//					case "3": CYMonthStart = reportYear + "04";
//							  CYMonthEnd = reportYear + "06";
//						      reportTime = "THIRD QUARTER, " + reportYear;
//						      break;
//					case "4": CYMonthStart = reportYear + "07";
//							  CYMonthEnd = reportYear + "09";
//						      reportTime = "FOURTH QUARTER, " + reportYear;
//						      break;
//				}
//				sqlTime = "CYMonth BETWEEN '" + CYMonthStart + "' AND '" + CYMonthEnd + "'";
//			}
//			else
//			{
//				CYMonthStart = timeStr;
//				CYMonthEnd = timeStr;
//				sqlTime = "CYMonth = '" + timeStr + "'";
//				switch(timeStr.Substring(4, 2))
//				{
//					case "01": reportTime = "JANUARY " + reportYear; break;
//					case "02": reportTime = "FEBRUARY " + reportYear; break;
//					case "03": reportTime = "MARCH " + reportYear; break;
//					case "04": reportTime = "APRIL " + reportYear; break;
//					case "05": reportTime = "MAY " + reportYear; break;
//					case "06": reportTime = "JUNE " + reportYear; break;
//					case "07": reportTime = "JULY " + reportYear; break;
//					case "08": reportTime = "AUGUST " + reportYear; break;
//					case "09": reportTime = "SEPTEMBER " + reportYear; break;
//					case "10": reportTime = "OCTOBER " + reportYear; break;
//					case "11": reportTime = "NOVEMBER " + reportYear; break;
//					case "12": reportTime = "DECEMBER " + reportYear; break;
//				}
//			}


			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA018R2.xlsx", false);


			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			if (locationStr == "X")
			{
				/******************************************
				 * ALL - include Regions and US
				 *****************************************/
				emptyRegion = "Location:  ALL";

				for (int i=0; i<dsRegion.Tables[0].Rows.Count; i++)
				{
					string RegionId = dsRegion.Tables[0].Rows[i][0].ToString();
					Region = dsRegion.Tables[0].Rows[i][1].ToString();
					Region = "Region:  " + Region.Replace(" Region", "");
					sqlLocation = "RegionId = " + RegionId;
					WorksheetName = dsRegion.Tables[0].Rows[i][2].ToString();
					dsCoupon = GetProgramsByBenefitType(true, RegionId, CYMonthStart, CYMonthEnd);
					dsNonCoupon = GetProgramsByBenefitType(false, RegionId, CYMonthStart, CYMonthEnd);
					BindByBenefitType(sqlTime, sqlLocation, WorksheetName, Region, reportTime);
				}


				//
				// US Total
				//
				sqlLocation = "";
				BindDataUS(sqlTime, sqlLocation, reportTime);
			}
			else if (locationStr == "0")
			{
				/**********
				 * US
				 *********/
				emptyRegion = "Location:  US";
				sqlLocation = "";
				BindDataUS(sqlTime, sqlLocation, reportTime);
			}
			else if (Convert.ToInt32(locationStr) < 0)
			{
				/**********
				 * Region
				 *********/
				Region = GetRegionName(dsRegion, locationStr);
				Region = "Region:  " + Region.Replace(" Region", "");
				emptyRegion = Region;

				/*
				 * Retrieve and bind data for the selected region
				 */
				sqlLocation = "RegionId = " + locationStr;
				WorksheetName = GetRegionShortName(dsRegion, locationStr);
				dsCoupon = GetProgramsByBenefitType(true, locationStr, CYMonthStart, CYMonthEnd);
				dsNonCoupon = GetProgramsByBenefitType(false, locationStr, CYMonthStart, CYMonthEnd);
				BindByBenefitType(sqlTime, sqlLocation, WorksheetName, Region, reportTime);

				//
				// US Total
				//
				sqlLocation = "";
				BindDataUS(sqlTime, sqlLocation, reportTime);
			}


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

			return xlApp;
		}

		private void BindByBenefitType(string sqlTime, string sqlLocation, 
			                           string WorksheetName, string Region, string reportTime)
		{
			string sqlBenefitType, BenefitType, ProgramId;
			string WorksheetName2;
			string CouponProgIdList, NonCouponProgIdList;
			
			CouponProgIdList = "";
			NonCouponProgIdList = "";

			/*
			 * Retrieve data for Food Stamp (Coupon) Benefit Type (FS)
			 */
			for (int i=0; i<dsCoupon.Tables[0].Rows.Count; i++)
			{
				DataRow dr = dsCoupon.Tables[0].Rows[i];
				sqlBenefitType = "ProgramId = '" + dr[0].ToString() + "'";
				ProgramId = dr[0].ToString();
				CouponProgIdList += "'" + ProgramId + "',";
				BenefitType = dr[1].ToString();
				WorksheetName2 = WorksheetName + " (" + ProgramId.Substring(4) + ")";
				BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, Region, BenefitType, ProgramId, reportTime, ref couponReportCount);
			}
			/*
			 * Retrieve data for Non-Coupon Benefit Types (CA, EB, FP)
			 */
			for (int i=0; i<dsNonCoupon.Tables[0].Rows.Count; i++)
			{
				DataRow dr = dsNonCoupon.Tables[0].Rows[i];
				sqlBenefitType = "ProgramId = '" + dr[0].ToString() + "'";
				ProgramId = dr[0].ToString();
				NonCouponProgIdList += "'" + ProgramId + "',";
				BenefitType = dr[1].ToString();
				WorksheetName2 = WorksheetName + " (" + ProgramId.Substring(4) + ")";
				BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName2, Region, BenefitType, ProgramId, reportTime, ref nonCouponReportCount);
			}

//			if (CouponProgIdList != "")
//				CouponProgIdList = CouponProgIdList.Substring(0, CouponProgIdList.Length-1);
//			if (NonCouponProgIdList != "")
//				NonCouponProgIdList = NonCouponProgIdList.Substring(0, NonCouponProgIdList.Length-1);
//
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
//				BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName, Region, BenefitType, ProgramId, reportTime, ref dummyCount);
//			}
//			/*
//			 * If both Coupon and Non-Coupon Benefit Types are applicable, retrieve data for this combination.
//			 */
//			if ((dsCoupon.Tables[0].Rows.Count > 0) && (dsNonCoupon.Tables[0].Rows.Count > 0))
//			{
//				ProgramId = "";
//				sqlBenefitType = "ProgramId IN (" + CouponProgIdList + "," + NonCouponProgIdList + ") ";
//				BenefitType = BENEFIT_TYPE_COUPON_NONCOUPON_TOTALS;
//				BindData(sqlBenefitType, sqlTime, sqlLocation, WorksheetName, Region, BenefitType, ProgramId, reportTime, ref dummyCount);
//			}
		}

		private void BindData(string sqlBenefitType, string sqlTime, string sqlLocation, 
			                  string WorksheetName, string Region,
			                  string BenefitType, string ProgramId,
			                  string reportTime, ref int reportCount)
		{
			string sqlSR = "SELECT A.RootAgencyId, AG.Name, ISNULL(Col1,0) AS Col1, ISNULL(Col2,0) AS Col2, ISNULL(Col3,0) AS Col3, ISNULL(Col4,0) AS Col4 " +
				           "FROM (" +
				           "SELECT dbo.FGetRootAgency(AgencyId) AS RootAgencyId " +
				           "FROM $DB$..TMeasure031 " +
				           "WHERE ElementId IN (31001, 31002, 31003, 31004) AND " + 
				           sqlBenefitType + " AND " + sqlTime + " AND " + sqlLocation + 
				           " UNION " +
						   "SELECT dbo.FGetRootAgency(AgencyId) AS RootAgencyId " +
						   "FROM $DB$..TMeasure030 " +
						   "WHERE ElementId IN (30007, 30008, 30012, 30013) AND " + 
						   sqlBenefitType + " AND " + sqlTime + " AND " + sqlLocation + 
				           ") A " +
				           "FULL OUTER JOIN (" + 
						   "SELECT dbo.FGetRootAgency(AgencyId) AS RootAgencyId, SUM(M.CellValue) AS Col1 " +
				           "FROM $DB$..TMeasure031 M " +
				           "WHERE ElementId IN (31003, 31004) AND " +
				           sqlBenefitType + " AND " + sqlTime + " AND " + sqlLocation + " " +
				           "GROUP BY dbo.FGetRootAgency(AgencyId)) B ON A.RootAgencyId = B.RootAgencyId " +
				           "FULL OUTER JOIN (" +
				           "SELECT dbo.FGetRootAgency(AgencyId) AS RootAgencyId, SUM(M.CellValue) AS Col2 " +
				           "FROM $DB$..TMeasure030 M " +
				           "WHERE ElementId IN (30012, 30013) AND " +
				           sqlBenefitType + " AND " + sqlTime + " AND " + sqlLocation + " " +
				           "GROUP BY dbo.FGetRootAgency(AgencyId)) C ON A.RootAgencyId = C.RootAgencyId " +
				           "FULL OUTER JOIN (" +
				           "SELECT dbo.FGetRootAgency(AgencyId) AS RootAgencyId, SUM(M.CellValue) AS Col3 " +
				           "FROM $DB$..TMeasure031 M " +
				           "WHERE ElementId IN (31001, 31002) AND " +
				           sqlBenefitType + " AND " + sqlTime + " AND " + sqlLocation + " " +
				           "GROUP BY dbo.FGetRootAgency(AgencyId)) D ON A.RootAgencyId = D.RootAgencyId " +
				           "FULL OUTER JOIN (" +
				           "SELECT dbo.FGetRootAgency(AgencyId) AS RootAgencyId, SUM(M.CellValue) AS Col4 " +
				           "FROM $DB$..TMeasure030 M " +
				           "WHERE ElementId IN (30007, 30008) AND " +
				           sqlBenefitType + " AND " + sqlTime + " AND " + sqlLocation + " " +
				           "GROUP BY dbo.FGetRootAgency(AgencyId)) E ON A.RootAgencyId = E.RootAgencyId " +
				           "INNER JOIN TAgency AG ON AG.AgencyId = A.RootAgencyId " +
						   "WHERE (ISNULL(Col1,0) <> ISNULL(Col2,0)) " +
				           "OR (ISNULL(Col3,0) <> ISNULL(Col4,0))";
			sqlSR = sqlSR.Replace("$DB$", SqlAccess.SqlDB_Analysis);


			DataSet dataSR = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR);

			if (dataSR.Tables[0].Rows.Count > 0)
			{
				int i; 

				object [,] dataAR = new object[1,4];
				for (i=0; i<4; i++)
					dataAR[0,i] = 0;
				for (i=0; i<dataSR.Tables[0].Rows.Count; i++)
				{
					dataAR[0,0] = Convert.ToDouble(dataAR[0,0]) + Convert.ToDouble(dataSR.Tables[0].Rows[i][2]);
					dataAR[0,1] = Convert.ToDouble(dataAR[0,1]) + Convert.ToDouble(dataSR.Tables[0].Rows[i][3]);
					dataAR[0,2] = Convert.ToDouble(dataAR[0,2]) + Convert.ToDouble(dataSR.Tables[0].Rows[i][4]);
					dataAR[0,3] = Convert.ToDouble(dataAR[0,3]) + Convert.ToDouble(dataSR.Tables[0].Rows[i][5]);
				}				

			
				worksheetCount++;
//				WorksheetNames[worksheetCount] = WorksheetName;
				WorksheetNames[worksheetCount] = WorksheetName.Replace(".", "-");
				SAWorksheet sheet = createOneSheet();


				// Report Header
				sheet.Cells[2,1].Value = Region;
//				sheet.Cells[3,1].Value = BenefitType;
				sheet.Cells[3,1].Value = ConvertDisplay.SwitchDisplay(sqlBenefitType.ToString(), 0, "ProgramId").Replace("ProgramId", "Program: ").Replace("'", "").Replace("=", "");
				sheet.Cells[4,3].Value = reportTime;
				sheet.Cells[1,14].Value = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,14].Value = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt");
				//
				DataTable dtSR = dataSR.Tables[0];
				for (i=0; i<dtSR.Rows.Count; i++)
				{
					sheet.Cells[10+i,1].Value = dtSR.Rows[i][1];
					sheet.Cells[10+i,4].Value = dtSR.Rows[i][2];
					sheet.Cells[10+i,7].Value = dtSR.Rows[i][3];
					sheet.Cells[10+i,10].Value = dtSR.Rows[i][4];
					sheet.Cells[10+i,13].Value = dtSR.Rows[i][5];
				}
				int BorderColor = sheet.Cells[9,1].Format.get_BorderColor(SACellBorderIndex.sabpBottom);
				for (int col=1; col<=14; col++)
				{
					sheet.Cells[9+i, col].Format.set_BorderColor(SACellBorderIndex.sabpBottom, BorderColor);
					sheet.Cells[9+i, col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgMedium);
				}
				//
				sheet.Cells[10+i,1].Value = "REGION TOTAL";
				sheet.Cells[10+i,1].Style.Font.Bold = 0;
				sheet.Cells[10+i,4].Value = dataAR[0,0];
				sheet.Cells[10+i,7].Value = dataAR[0,1];
				sheet.Cells[10+i,10].Value = dataAR[0,2];
				sheet.Cells[10+i,13].Value = dataAR[0,3];
			}
		}

		private void BindDataUS(string sqlTime, string sqlLocation, string reportTime)
		{
			double[] NonCouponTotal = new double[4];
			double[] GrandTotal = new double[4];

			string sql = "SELECT NULL, A.Description, ISNULL(B.Col1,0) AS Col1, " +
				                "ISNULL(C.Col2,0) AS Col2, ISNULL(D.Col3,0) AS Col3, " +
				                "ISNULL(E.Col4,0) AS Col4 " + ", A.ProgramId " + 
				"FROM (" +
				"SELECT TProgram.ProgramId, TProgram.Description " +
				"FROM TBenefit INNER JOIN TProgram ON TBenefit.BenefitId = TProgram.BenefitId " +
				"WHERE TBenefit.BenefitId @SqlBenefitType " + 
				") A " +
				"LEFT JOIN (" + 
				"SELECT ProgramId, SUM(M.CellValue) AS Col1 " +
				"FROM $DB$..TMeasure031 M " +
				"WHERE ElementId IN (31003, 31004) AND " + sqlTime + " " +
				"GROUP BY ProgramId) B ON A.ProgramId = B.ProgramId " +
				"LEFT JOIN (" +
				"SELECT ProgramId, SUM(M.CellValue) AS Col2 " +
				"FROM $DB$..TMeasure030 M " +
				"WHERE ElementId IN (30012, 30013) AND " + sqlTime + " " +
				"GROUP BY ProgramId) C ON A.ProgramId = C.ProgramId " +
				"LEFT JOIN (" +
				"SELECT ProgramId, SUM(M.CellValue) AS Col3 " +
				"FROM $DB$..TMeasure031 M " +
				"WHERE ElementId IN (31001, 31002) AND " + sqlTime + " " +
				"GROUP BY ProgramId) D ON A.ProgramId = D.ProgramId " +
				"LEFT JOIN (" +
				"SELECT ProgramId, SUM(M.CellValue) AS Col4 " +
				"FROM $DB$..TMeasure030 M " +
				"WHERE ElementId IN (30007, 30008) AND " + sqlTime + " " +
				"GROUP BY ProgramId) E ON A.ProgramId = E.ProgramId " +
				"WHERE Col1 IS NOT NULL OR Col2 IS NOT NULL OR Col3 IS NOT NULL OR Col4 IS NOT NULL";
			sql = sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			string sqlCoupon = sql.Replace("@SqlBenefitType", " = 'FS'");
			string sqlNonCoupon = sql.Replace("@SqlBenefitType", " <> 'FS'");
			DataSet dsCoupon = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlCoupon);
			DataSet dsNonCoupon = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlNonCoupon);
			DataSet dsTotal;
			DataTable dt;

			if ((dsCoupon.Tables[0].Rows.Count > 0) || (dsNonCoupon.Tables[0].Rows.Count > 0))
			{
				dt = dsNonCoupon.Tables[0];

				if (dt.Rows.Count > 0) dsTotal = dsNonCoupon.Clone();
				else dsTotal = dsCoupon.Clone();

				if (dt.Rows.Count > 1)
				{
					for (int i=0; i<dt.Rows.Count; i++)
					{
						NonCouponTotal[0] += Convert.ToDouble(dt.Rows[i][2]);
						NonCouponTotal[1] += Convert.ToDouble(dt.Rows[i][3]);
						NonCouponTotal[2] += Convert.ToDouble(dt.Rows[i][4]);
						NonCouponTotal[3] += Convert.ToDouble(dt.Rows[i][5]);
					}
					DataRow dr = dsTotal.Tables[0].NewRow();
					dr[1] = "Noncoupon Totals";
					for (int i=0; i<4; i++)
						dr[i+2] = NonCouponTotal[i];
					dsTotal.Tables[0].Rows.Add(dr);
				}

				if ((dsCoupon.Tables[0].Rows.Count > 0) && (dsNonCoupon.Tables[0].Rows.Count > 0))
				{
					dt = dsCoupon.Tables[0];
					for (int i=0; i<dt.Rows.Count; i++)
					{
						GrandTotal[0] += Convert.ToDouble(dt.Rows[i][2]);
						GrandTotal[1] += Convert.ToDouble(dt.Rows[i][3]);
						GrandTotal[2] += Convert.ToDouble(dt.Rows[i][4]);
						GrandTotal[3] += Convert.ToDouble(dt.Rows[i][5]);
					}
					dt = dsNonCoupon.Tables[0];
					for (int i=0; i<dt.Rows.Count; i++)
					{
						GrandTotal[0] += Convert.ToDouble(dt.Rows[i][2]);
						GrandTotal[1] += Convert.ToDouble(dt.Rows[i][3]);
						GrandTotal[2] += Convert.ToDouble(dt.Rows[i][4]);
						GrandTotal[3] += Convert.ToDouble(dt.Rows[i][5]);
					}
					DataRow dr = dsTotal.Tables[0].NewRow();
					dr[1] = "Coupon and Noncoupon Grand Totals";
					for (int i=0; i<4; i++)
						dr[i+2] = GrandTotal[i];
					dsTotal.Tables[0].Rows.Add(dr);
				}
				
				DataSet dsFinal;
				if (dsCoupon.Tables[0].Rows.Count > 0)
				{
					if (dsNonCoupon.Tables[0].Rows.Count > 0) dsCoupon.Merge(dsNonCoupon);
					if (dsTotal.Tables[0].Rows.Count > 0) dsCoupon.Merge(dsTotal);
					dsFinal = dsCoupon;
				}
				else //dsNonCoupon has data
				{
					if (dsTotal.Tables[0].Rows.Count > 0) dsNonCoupon.Merge(dsTotal);
					dsFinal = dsNonCoupon;
				}

				
				worksheetCount++;
				WorksheetNames[worksheetCount] = "US";
				SAWorksheet sheet = createOneSheet();


				// Report Header
				sheet.Cells[2,1].Value = "NATIONAL TOTAL";
				sheet.Cells[3,1].Value = "";
				sheet.Cells[4,3].Value = reportTime;
				sheet.Cells[1,14].Value = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,14].Value = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				//
				DataTable dtFinal = dsFinal.Tables[0];
				for (int i=0; i<dtFinal.Rows.Count; i++)
				{
//					sheet.Cells[10+i,1].Value = dtFinal.Rows[i][1];
//					if (i != (dtFinal.Rows.Count - 2))
					if (dtFinal.Rows[i][6] != System.DBNull.Value)
						sheet.Cells[10+i,1].Value = dtFinal.Rows[i][6].ToString().Substring(4).Replace(".", "-");
					else
						sheet.Cells[10+i,1].Value = dtFinal.Rows[i][1];
					sheet.Cells[10+i,4].Value = dtFinal.Rows[i][2];
					sheet.Cells[10+i,7].Value = dtFinal.Rows[i][3];
					sheet.Cells[10+i,10].Value = dtFinal.Rows[i][4];
					sheet.Cells[10+i,13].Value = dtFinal.Rows[i][5];
				}
				//
				sheet.Cells[44,1].Value = "";
				sheet.Cells[44,4].Value = "";
				sheet.Cells[44,7].Value = "";
				sheet.Cells[44,10].Value = "";
				sheet.Cells[44,13].Value = "";
			}
			else
			{
				BindEmptyData();
			}
		}


		private void BindEmptyData()
		{
			SAWorksheet sheet = xlApp.Worksheets[1];
			sheet.Cells[2,1].Value = emptyRegion;
			sheet.Cells[3,1].Value = "";
			sheet.Cells[4,3].Value = reportTime;
			sheet.Cells[1,14].Value = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			sheet.Cells[2,14].Value = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt");
			sheet.Cells[11,1].Value = "NO EXCEPTIONS FOUND BETWEEN FNS-388A AND FNS-388 REPORTS FOR THE REQUESTED REPORT PERIOD";
			sheet.Cells[11,1].Format.Font.Bold = 0;
		}

		private string GetRegionName(DataSet dsRegion, string RegionId)
		{
			string RegionName = "";

			for (int i=0; i<dsRegion.Tables[0].Rows.Count; i++)
			{
				if (Convert.ToInt16(dsRegion.Tables[0].Rows[i][0]) == Convert.ToInt16(RegionId))
				{
					RegionName = dsRegion.Tables[0].Rows[i][1].ToString();
					break;
				}
			}

			return RegionName;
		}

		private string GetRegionShortName(DataSet dsRegion, string RegionId)
		{
			string Name = "";

			for (int i=0; i<dsRegion.Tables[0].Rows.Count; i++)
			{
				if (Convert.ToInt16(dsRegion.Tables[0].Rows[i][0]) == Convert.ToInt16(RegionId))
				{
					Name = dsRegion.Tables[0].Rows[i][2].ToString();
					break;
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
					"AND APFW.FormId IN ('388', '388A') " +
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
					"AND APFW.FormId IN ('388', '388A') " +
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
			for (int row=10; row<=100; row++)
				for (int col=1; col<=14; col++)
				{
					sheet.Cells[row, col].Value = "";
					sheet.Cells[row, col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgNone);
				}

			return sheet; 
		}

		protected override void GetTimeList() {
			
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			string reportHeader = timeStr;
			int reportYear = Convert.ToInt32(reportHeader.Substring(0,4));

			timeArray = new string[DataColumnNumber];
			timeList = "";
			for(int i=0;i<DataColumnNumber;i++){
				timeArray[i] = reportHeader.Replace(reportYear.ToString(), (reportYear-5+i).ToString());
				timeList += timeArray[i] + "," ;
			}

			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}


		protected override void GetLocationList() {
			//this.LocationList = "0";
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}
	}
}