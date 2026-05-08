using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Diagnostics;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbSNCT031R2 : NdbReport {
		//protected string[] timeArray;
		int reportYear, monthCount;
		string CYMonthStart, CYMonthEnd, FYHeader;
		string reportDate, reportTime;
		int worksheetCount = 0;
		ArrayList SAArray = new ArrayList();

		const int SQL_INDV_SA = 0;
		const int SQL_REGION_TOTAL = 1;
		const int SQL_US_TOTAL = 2;


		public NdbSNCT031R2() 
		{
			this.ReportName = "SNCT031R2";
		}

		public override SAExcelApplication GenerateWorkBook() {
			string locationStr = this.LocationIn.Split(new Char[]{','})[0];

			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			int timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));
			
			if (timeStr.Length == 4)
			{
				string cutoff = lookup.GetReportCutOffTime("SNCT031R2", NdbConstant.DB_ANALYSIS).ToString();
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
						monthCount = cutoffMonth - 9;
					else
						monthCount = cutoffMonth + 3;
					DateTime dt = new DateTime(cutoffYear, cutoffMonth, 1);
				}
				else
				{
					/*
					 * If the report year is prior to the current fiscal year,
					 * then run report for all 12 months.
					 */
					CYMonthStart = (reportYear-1) + "10";
					CYMonthEnd = reportYear + "09";
					monthCount = 12;
				}
			}
			else if (timeStr.Length == 6)
			{
				/*
				 * Exact fiscal year and month is selected.
				 */
				int month = Convert.ToInt32(timeStr.Substring(4,2));
				if (10 <= month)
				{
					reportYear = timeStrYear + 1;
					CYMonthStart = timeStrYear + "10";
					monthCount = month - 9;
				}
				else
				{
					reportYear = timeStrYear;
					CYMonthStart = (reportYear-1) + "10";
					monthCount = month + 3;
				}
				CYMonthEnd = timeStr;
			}
			FYHeader = "FISCAL YEAR " + reportYear.ToString();


			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNCT031R2.xlsx", false);

			reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss") + "   ";


			DataSet ds = GetTMeasureData(locationStr);
			if (ds.Tables[2].Rows.Count > 0)
			{
				DataTable dtSA = ds.Tables[0];
				DataTable dtRegionTotal = ds.Tables[1];
				DataTable dtNationalTotal = ds.Tables[2];
		
				if (locationStr == "X")
				{
					for (int regionId = -8; regionId <= -2; regionId++)
					{
						dtSA.DefaultView.RowFilter  = "RegionId = " + regionId.ToString();
						CategorizeAgencyId(dtSA.DefaultView);
						for (int i = 0; i < SAArray.Count; i++)
						{
							dtSA.DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
							BindData(dtSA.DefaultView, SQL_INDV_SA);
						}

						dtRegionTotal.DefaultView.RowFilter = "RegionId = " + regionId.ToString();
						if (dtRegionTotal.DefaultView.Count > 0)
						{
							BindData(dtRegionTotal.DefaultView, SQL_REGION_TOTAL);
						}
					}
	
					BindData(dtNationalTotal.DefaultView, SQL_US_TOTAL);
				}
				else if (locationStr == "0")
				{
					BindData(dtNationalTotal.DefaultView, SQL_US_TOTAL);
				}
				else
				{
					if (dtSA.Rows.Count > 0)
					{
						CategorizeAgencyId(dtSA.DefaultView);
						for (int i = 0; i < SAArray.Count; i++)
						{
							dtSA.DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
							BindData(dtSA.DefaultView, SQL_INDV_SA);
						}

						dtRegionTotal.DefaultView.RowFilter = "RegionId = " + dtSA.Rows[0][0].ToString();
					}
					else if (Convert.ToInt32(locationStr) < 0)
					{
						dtRegionTotal.DefaultView.RowFilter = "RegionId = " + locationStr;
					}
					else	//locationStr > 0
					{
						string sql = "SELECT RegionId FROM TState S WHERE StateId  = " + locationStr;
						DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
						dtRegionTotal.DefaultView.RowFilter = "RegionId = " + dsState.Tables[0].Rows[0][0];
					}
					if (dtRegionTotal.DefaultView.Count > 0)
					{
						BindData(dtRegionTotal.DefaultView, SQL_REGION_TOTAL);
					}

					BindData(dtNationalTotal.DefaultView, SQL_US_TOTAL);
				}			
			}
			else
			{
				SAWorksheet sheet = xlApp.Worksheets[1];
				
				if (locationStr == "X")
				{
					sheet.Cells[2,1].Value = "Location:  ALL";
					sheet.Cells[3,1].Value = "";
				}
				else if (locationStr == "0")
				{
					sheet.Cells[2,1].Value = "National Total";
					sheet.Cells[3,1].Value = "";
				}
				else if (Convert.ToInt32(locationStr) < 0)
				{
					string sql = "SELECT REPLACE(Name, ' REGION', '') FROM TRegion WHERE RegionId = " + locationStr;
					DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
					sheet.Cells[2,1].Value = "Region:  " + dsRegion.Tables[0].Rows[0][0].ToString();
					sheet.Cells[3,1].Value = "";
				}
				else
				{
					string sql = "SELECT REPLACE(R.Name, ' REGION', ''), S.Name FROM TState S INNER JOIN TRegion R ON S.RegionId = R.RegionId AND S.StateId  = " + locationStr;
					DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
					sheet.Cells[2,1].Value = "Region:  " + dsState.Tables[0].Rows[0][0];
					sheet.Cells[3,1].Value = "State:  " + dsState.Tables[0].Rows[0][1];
				}
				sheet.Cells[4,1].Value = "";
				sheet.Cells[5,1].Value = "";
				sheet.Cells[4,4].Value = FYHeader;

				for (int row=14; row<=27; row++)
					for (int col=2; col<=13; col++)
						sheet.Cells[row,col].ClearContents();

				sheet.Cells[15,3].Value = "No data available for the selected report criteria";
				sheet.Cells[15,3].Format.Font.Bold = 1;
				sheet.Cells[15,3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;				
			}


			for (int i=1; i<=xlApp.Worksheets.Count; i++)
			{
				SAWorksheet sheet = xlApp.Worksheets[i];
				sheet.PageSetup.HeaderMargin = 0.25;
				sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
				sheet.PageSetup.LeftFooter = FOOTER_LEFT;
				sheet.PageSetup.CenterFooter = FOOTER_CENTER;
			}

			return xlApp;
		}

		
		private DataSet GetTMeasureData(string location)
		{
			StringBuilder sql = new StringBuilder(@"
					SELECT R.RegionId, REPLACE(R.Name, ' Region', ''), 
                           S.StateId, S.Shortname, S.Name, A.AgencyId, A.Name, 
                           LOC.LetterOfCreditNumber, 
                           M.CYMonth, M.ElementId, M.CellValue
					FROM TAgency A
                         INNER JOIN TState S ON S.StateId = A.StateId
                         INNER JOIN TRegion R ON R.RegionId = S.RegionId
                         LEFT JOIN TLetterOfCredit LOC
                                    ON LOC.AgencyId = A.AgencyId
                                    AND LOC.ProgramId = 'CSFP'
                                    AND LOC.CYMonthStart <= $CYMonthEnd$
                                    AND LOC.CYMonthEnd >= $CYMonthStart$
                         LEFT JOIN $DB$..TMeasure M 
                                   ON M.AgencyId = A.AgencyId
					               AND M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
					               AND M.ElementId IN (19007,19008,55013)
					WHERE A.AgencyId IN
						(SELECT APFW.AgencyId
						 FROM TAgency_Program_FormWhen APFW
						      INNER JOIN TAgency A 
										 ON APFW.AgencyId = A.AgencyId
										 AND APFW.FormId = '153'
										 AND APFW.ProgramId = 'CSFP-SUP'
										 AND APFW.CYMonthStart <= $CYMonthEnd$
										 AND APFW.CYMonthEnd >= $CYMonthStart$
							  INNER JOIN TState S 
										 ON A.StateId = S.StateId
										 $LocationSQL$
						)
                    ORDER BY S.RegionId, A.AgencyId, M.CYMonth, M.ElementId;


					SELECT R.RegionId, R.Shortname, REPLACE(R.Name, ' Region', ''), 
                           M.CYMonth, M.ElementId, SUM(M.CellValue)
					FROM $DB$..TMeasure M
					     INNER JOIN TAgency A ON A.AgencyId = M.AgencyId
                         INNER JOIN TState S ON S.StateId = A.StateId
                         INNER JOIN TRegion R ON R.RegionId = S.RegionId
					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
					AND M.ElementId IN (19007,19008,55013)
					AND M.AgencyId IN
						(SELECT APFW.AgencyId
						 FROM TAgency_Program_FormWhen APFW
						      INNER JOIN TAgency A 
										 ON APFW.AgencyId = A.AgencyId
										 AND APFW.FormId = '153'
										 AND APFW.ProgramId = 'CSFP-SUP'
										 AND APFW.CYMonthStart <= $CYMonthEnd$
										 AND APFW.CYMonthEnd >= $CYMonthStart$
						)
                    GROUP BY R.RegionId, R.Shortname, R.Name, M.CYMonth, M.ElementId
                    ORDER BY R.RegionId, M.CYMonth;


					SELECT M.CYMonth, M.ElementId, SUM(M.CellValue)
					FROM $DB$..TMeasure M
					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
					AND M.ElementId IN (19007,19008,55013)
					AND M.AgencyId IN
						(SELECT APFW.AgencyId
						 FROM TAgency_Program_FormWhen APFW
						      INNER JOIN TAgency A 
										 ON APFW.AgencyId = A.AgencyId
										 AND APFW.FormId = '153'
										 AND APFW.ProgramId = 'CSFP-SUP'
										 AND APFW.CYMonthStart <= $CYMonthEnd$
										 AND APFW.CYMonthEnd >= $CYMonthStart$
						)
                    GROUP BY M.CYMonth, M.ElementId
					ORDER BY M.ElementId
			");
//			StringBuilder sql = new StringBuilder(@"
//					SELECT R.RegionId, REPLACE(R.Name, ' Region', ''), 
//                           S.StateId, S.Shortname, S.Name, A.AgencyId, A.Name, 
//                           LOC.LetterOfCreditNumber, 
//                           M.CYMonth, M.ElementId, M.CellValue
//					FROM $DB$..TMeasure M
//					     INNER JOIN TAgency A ON A.AgencyId = M.AgencyId
//                         INNER JOIN TState S ON S.StateId = A.StateId
//                         INNER JOIN TRegion R ON R.RegionId = S.RegionId
//                         LEFT JOIN TLetterOfCredit LOC
//                                    ON LOC.AgencyId = A.AgencyId
//                                    AND LOC.ProgramId = 'CSFP'
//                                    AND LOC.CYMonthStart <= $CYMonthEnd$
//                                    AND LOC.CYMonthEnd >= $CYMonthStart$
//					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
//					AND M.ElementId IN (19007,19008,55013)
//					AND M.AgencyId IN
//						(SELECT APFW.AgencyId
//						 FROM TAgency_Program_FormWhen APFW
//						      INNER JOIN TAgency A 
//										 ON APFW.AgencyId = A.AgencyId
//										 AND APFW.FormId = '153'
//										 AND APFW.ProgramId = 'CSFP'
//										 AND APFW.CYMonthStart <= $CYMonthEnd$
//										 AND APFW.CYMonthEnd >= $CYMonthStart$
//							  INNER JOIN TState S 
//										 ON A.StateId = S.StateId
//										 $LocationSQL$
//						)
//                    ORDER BY S.RegionId, A.AgencyId, M.CYMonth, M.ElementId;
//
//
//					SELECT R.RegionId, R.Shortname, REPLACE(R.Name, ' Region', ''), 
//                           M.CYMonth, M.ElementId, SUM(M.CellValue)
//					FROM $DB$..TMeasure M
//					     INNER JOIN TAgency A ON A.AgencyId = M.AgencyId
//                         INNER JOIN TState S ON S.StateId = A.StateId
//                         INNER JOIN TRegion R ON R.RegionId = S.RegionId
//					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
//					AND M.ElementId IN (19007,19008,55013)
//					AND M.AgencyId IN
//						(SELECT APFW.AgencyId
//						 FROM TAgency_Program_FormWhen APFW
//						      INNER JOIN TAgency A 
//										 ON APFW.AgencyId = A.AgencyId
//										 AND APFW.FormId = '153'
//										 AND APFW.ProgramId = 'CSFP'
//										 AND APFW.CYMonthStart <= $CYMonthEnd$
//										 AND APFW.CYMonthEnd >= $CYMonthStart$
//						)
//                    GROUP BY R.RegionId, R.Shortname, R.Name, M.CYMonth, M.ElementId
//                    ORDER BY R.RegionId, M.CYMonth;
//
//
//					SELECT M.CYMonth, M.ElementId, SUM(M.CellValue)
//					FROM $DB$..TMeasure M
//					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
//					AND M.ElementId IN (19007,19008,55013)
//					AND M.AgencyId IN
//						(SELECT APFW.AgencyId
//						 FROM TAgency_Program_FormWhen APFW
//						      INNER JOIN TAgency A 
//										 ON APFW.AgencyId = A.AgencyId
//										 AND APFW.FormId = '153'
//										 AND APFW.ProgramId = 'CSFP'
//										 AND APFW.CYMonthStart <= $CYMonthEnd$
//										 AND APFW.CYMonthEnd >= $CYMonthStart$
//						)
//                    GROUP BY M.CYMonth, M.ElementId
//					ORDER BY M.ElementId
//			");


			if ((location == "X") || (location == "0"))
			{
				sql.Replace("$LocationSQL$", "");
			}
			else if (Convert.ToInt32(location) < 0)	//Region
			{
				sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
			}
			else	//State
			{
				sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
			}
			sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sql.Replace("$CYMonthStart$", CYMonthStart);
			sql.Replace("$CYMonthEnd$", CYMonthEnd);

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}                 


		private void BindData(DataView dv, int sqlType)
		{
			SAWorksheet sheet;
			double caseloadWIC = 0;//, caseloadElderly = 0;
			double participationWIC = 0, participationElderly = 0;

			worksheetCount++;
			sheet = createOneSheet();

			// Report Header
			sheet.Cells[4,4].Value = FYHeader;
			sheet.Cells[1,7].Value = reportDate;
			sheet.Cells[2,7].Value = reportTime;


			int colCYMonth = 0, colElementId = 0, colCellValue = 0;
			if (sqlType == SQL_INDV_SA)
			{
				/*
				 * Prepare worksheet for individual Reporting Unit
				 */
				sheet.Name = dv[0][3].ToString() + " (" + dv[0][5].ToString() + ")";
				sheet.Cells[2,1].Value = "Region:  " + dv[0][1].ToString();
				sheet.Cells[3,1].Value = "State:  " + dv[0][4].ToString();
				sheet.Cells[4,1].Value = "Reporting Unit:  " + dv[0][6].ToString();
				sheet.Cells[5,1].Value = "LOC:  " + dv[0][7].ToString();

				colCYMonth = 8;
				colElementId = 9;
				colCellValue = 10;
			}
			else if (sqlType == SQL_REGION_TOTAL)
			{
				sheet.Name = dv[0][1].ToString();
				sheet.Cells[2,1].Value = "Region:  " + dv[0][2].ToString();
				sheet.Cells[3,1].Value = "";
				sheet.Cells[4,1].Value = "";
				sheet.Cells[5,1].Value = "";

				colCYMonth = 3;
				colElementId = 4;
				colCellValue = 5;
			}
			else if (sqlType == SQL_US_TOTAL)
			{
				sheet.Name = "U.S.";
				sheet.Cells[2,1].Value = "National Total";
				sheet.Cells[3,1].Value = "";
				sheet.Cells[4,1].Value = "";
				sheet.Cells[5,1].Value = "";

				colCYMonth = 0;
				colElementId = 1;
				colCellValue = 2;
			}

			/*
			 * If the DataView object contains agency-level data, has only 1 record and
			 * the CYMonth field is NULL, then the participating agency has no
			 * submission data available.
			 */
			if (((sqlType == SQL_INDV_SA) && (dv.Count > 1) && (dv[0][8] != null)) ||
				(sqlType == SQL_REGION_TOTAL) || (sqlType == SQL_US_TOTAL))
			{
				int row = 0;
				foreach (DataRowView dvRow in dv)
				{
					switch(dvRow[colCYMonth].ToString().Substring(4,2))
					{
						case "10":	row = 14; break;
						case "11":	row = 15; break;
						case "12":	row = 16; break;
						case "01":	row = 17; break;
						case "02":	row = 18; break;
						case "03":	row = 19; break;
						case "04":	row = 20; break;
						case "05":	row = 21; break;
						case "06":	row = 22; break;
						case "07":	row = 23; break;
						case "08":	row = 24; break;
						case "09":	row = 25; break;
					}

					switch(dvRow[colElementId].ToString())
					{
						case "55013":	sheet.Cells[row,2].Value = Convert.ToInt64(dvRow[colCellValue]);
							caseloadWIC += Convert.ToInt64(dvRow[colCellValue]);
							break;
						case "19007":	sheet.Cells[row,3].Value = Convert.ToInt64(dvRow[colCellValue]);
							participationWIC += Convert.ToInt64(dvRow[colCellValue]);
							break;
						case "19008":	sheet.Cells[row,4].Value = Convert.ToInt64(dvRow[colCellValue]);
							participationElderly += Convert.ToInt64(dvRow[colCellValue]);
							break;
					}
				}

				sheet.Cells[27,2].Value = caseloadWIC / monthCount;
				sheet.Cells[27,3].Value = participationWIC / monthCount;
				sheet.Cells[27,4].Value = participationElderly / monthCount;
				sheet.Cells[27,5].Value = (participationWIC + participationElderly) / monthCount;
				sheet.Cells[27,6].Value = (caseloadWIC - participationWIC - participationElderly) / monthCount;
			}
		}


		private void CategorizeAgencyId (DataView dv)
		{
			string agencyId;

			SAArray.Clear();

			foreach (DataRowView row in dv)
			{
				agencyId = row[5].ToString().Trim();
				if (!SAArray.Contains(agencyId))
					SAArray.Add(agencyId);
			}
		}
	

		private SAWorksheet createOneSheet() 
		{

			if (worksheetCount > 1 ) 
				xlApp.Worksheets[worksheetCount-1].Copy(); 
			
			SAWorksheet sheet = xlApp.Worksheets[worksheetCount]; 
			sheet.ShowGridlines = 0;

			/*
			 * Re-initialize new worksheet
			 */
			sheet.Cells[2,1].Value = "";
			sheet.Cells[3,1].Value = "";
			sheet.Cells[4,1].Value = "";
			sheet.Cells[5,1].Value = "";
            //for (int row=14; row<=26; row++)
            //{
            //    sheet.Cells[row,2].Value = 0;
            //    sheet.Cells[row,3].Value = 0;
            //    sheet.Cells[row,4].Value = 0;
            //}
            //for (int col=2; col<=7; col++)
            //    sheet.Cells[27,col].Value = 0;

			return sheet; 
		}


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
	}
}