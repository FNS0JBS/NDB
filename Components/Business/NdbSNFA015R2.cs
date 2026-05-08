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

	public class NdbSNFA015R2 : NdbReport {
		protected string[] timeArray;
		protected string[] projectArray;
		int reportYear, monthCount;
		string CYMonthStart, CYMonthEnd, FYHeader;
		string reportDate, reportTime;
		ArrayList nonITOArray = new ArrayList();
		ArrayList ITOArray = new ArrayList();
		ArrayList worksheetNameArray = new ArrayList();

		const int SQL_INDV_RECORD = 0;
		const int SQL_NON_ITO_TOTAL = 1;
		const int SQL_ITO_TOTAL = 2;
		const int SQL_TOTAL = 3;
		protected string a1,a2,b1,b2;


		public NdbSNFA015R2() 
		{
			this.ReportName = "SNFA015R2";
		}

		public override SAExcelApplication GenerateWorkBook() {
			DataView dv;
			string sql, regionId, regionName, regionShortName, regionLabel, stateName, worksheetName = "";
			string emptyRegion = "", emptyState = "";
			int timeStrYear;

			sql = "SELECT RegionId, Name, Shortname from TRegion";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			DataTable dtRegion = dsRegion.Tables[0];

			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));
			if (timeStr.Length == 4)
			{
				string cutoff = lookup.GetReportCutOffTime("SNFA015R2", NdbConstant.DB_ANALYSIS).ToString();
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
			FYHeader = "FISCAL YEAR " + reportYear.ToString();


			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNFA015R2.xlsx", false);

			reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");

			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			if (locationStr == "X")
			{
				/******************************************
				 * ALL - include States, Regions, and US
				 *****************************************/
				DataSet dsState, ds;
				emptyRegion = "Location:  ALL";

				//
				// Loop through each region and individual states within region
				//
				for (int regionIndex = -8; regionIndex <= -2; regionIndex++)
				{
					regionId = regionIndex.ToString();
					sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
					dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
					regionName = dsState.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
					regionLabel = "Region:  " + regionName;
					regionShortName = dsState.Tables[0].Rows[0][2].ToString();

					ds = GetSubmission798Data(regionId, SQL_INDV_RECORD);
					//Build list of non-Indian SAs and ITOs
					CategorizeAgencyId(ds);
					//Build pages of non-Indian SAs; calculate non-Indian totals
					for (int i = 0; i < nonITOArray.Count; i++)
					{
						worksheetName = GetStateAbbr(dsState, nonITOArray[i].ToString().Substring(0,2));
						ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + nonITOArray[i].ToString() + "'";
						dv = ds.Tables[0].DefaultView;
						BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_RECORD);
					}
					//Build pages of ITOs; calculate ITO totals
					for (int i = 0; i < ITOArray.Count; i++)
					{
						//worksheetName = GetStateAbbr(dsState, ITOArray[i].ToString().Substring(0,2)) + "_ITO";
						worksheetName = ITOArray[i].ToString();
						ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + ITOArray[i].ToString() + "'";
						dv = ds.Tables[0].DefaultView;
						BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_RECORD);
					}

					GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);
				}


				GenerateUSTotals(reportDate, reportTime);
			}
			else if (locationStr == "0")
			{
				/**********
				 * US
				 *********/
				emptyRegion = "National Total";
				GenerateUSTotals(reportDate, reportTime);
			}			
			else if (Convert.ToInt32(locationStr) < 0) 
			{
				/**********
				 * Region
				 *********/
				regionId = locationStr;
				sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
				DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				regionName = dsState.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
				regionLabel = "Region:  " + regionName;
				emptyRegion = regionLabel;
				regionShortName = dsState.Tables[0].Rows[0][2].ToString();

				DataSet ds = GetSubmission798Data(locationStr, SQL_INDV_RECORD);
				//Build list of non-Indian SAs and ITOs
				CategorizeAgencyId(ds);
				//Build pages of non-Indian SAs; calculate non-Indian totals
				for (int i = 0; i < nonITOArray.Count; i++)
				{
					worksheetName = GetStateAbbr(dsState, nonITOArray[i].ToString().Substring(0,2));
					ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + nonITOArray[i].ToString() + "'";
					dv = ds.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_RECORD);
				}
				//Build pages of ITOs; calculate ITO totals
				for (int i = 0; i < ITOArray.Count; i++)
				{
					//worksheetName = GetStateAbbr(dsState, ITOArray[i].ToString().Substring(0,2)) + "_ITO";
					worksheetName = ITOArray[i].ToString();
					ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + ITOArray[i].ToString() + "'";
					dv = ds.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_RECORD);
				}


				GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);

				GenerateUSTotals(reportDate, reportTime);
			}
			else if (Convert.ToInt32(locationStr) > 0) 
			{
				/**********
				 * State
				 *********/

				//
				//	Process the selected individual state
				//
				sql = "SELECT R.RegionId, R.Name, R.Shortname, S.Name, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND S.StateId = " + locationStr;
				DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				regionId = dsState.Tables[0].Rows[0][0].ToString();
				regionName = dsState.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
				regionLabel = "Region:  " + regionName;
				emptyRegion = regionLabel;
				regionShortName = dsState.Tables[0].Rows[0][2].ToString();
				stateName = dsState.Tables[0].Rows[0][3].ToString();
				emptyState = "State:  " + stateName;
				worksheetName = dsState.Tables[0].Rows[0][4].ToString();
				DataSet ds = GetSubmission798Data(locationStr, SQL_INDV_RECORD);
				//Build list of non-Indian SAs and ITOs
				CategorizeAgencyId(ds);
				//Build pages of non-Indian SAs; calculate non-Indian totals
				for (int i = 0; i < nonITOArray.Count; i++)
				{
					ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + nonITOArray[i].ToString() + "'";
					dv = ds.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_RECORD);
				}
				//Build pages of ITOs; calculate ITO totals
				for (int i = 0; i < ITOArray.Count; i++)
				{
					worksheetName = ITOArray[i].ToString();
					ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + ITOArray[i].ToString() + "'";
					dv = ds.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_RECORD);
				}


				GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);

				GenerateUSTotals(reportDate, reportTime);
			}


			/*
			 * Assign sequential numbers (1)...(n) to Excel worksheets having the location 
			 * (i.e. region or state) name
			 */
			int index = 0;
			for (int i = 0; i < worksheetNameArray.Count-1; i++)
			{
				if (worksheetNameArray[i].ToString() == worksheetNameArray[i+1].ToString())
				{
					index++;
					worksheetNameArray[i] += " (" + index.ToString() + ")";
					if ((i+1) == (worksheetNameArray.Count-1))
					{
						index++;
						worksheetNameArray[i+1] += " (" + index.ToString() + ")";
					}
				}
				else
				{
					if ((i > 1) && (worksheetNameArray[i-1].ToString().IndexOf(worksheetNameArray[i].ToString()) >= 0))
					{
						index++;
						worksheetNameArray[i] += " (" + index.ToString() + ")";
					}
					index = 0;
				}
			}

			if (worksheetNameArray.Count == 0)
			{
				SAWorksheet sheet = xlApp.Worksheets[1];
				sheet.Cells[2,1].Value = emptyRegion;
				sheet.Cells[3,1].Value = emptyState;
				sheet.Cells[4,3].Value = FYHeader;
				sheet.Cells[1,8].Value = reportDate;
				sheet.Cells[2,8].Value = reportTime;
				for (int row=8; row<=35; row++)
					for (int col=1; col<=8; col++)
					{
						sheet.Cells[row, col].Value = "";
					}
				sheet.Cells[9,1].Value = "  No data found for the selected criteria";
				sheet.Cells[9,1].Format.Font.Bold = 1;
				sheet.Cells[9,1].Format.WrapText = 0;

				sheet.PageSetup.HeaderMargin = 0.25;
				sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
				sheet.PageSetup.LeftFooter = FOOTER_LEFT;
				sheet.PageSetup.CenterFooter = FOOTER_CENTER;
				//sheet.PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
			}
			else
			{
				for (int i = 0; i < worksheetNameArray.Count; i++)
				{
					SAWorksheet sheet = xlApp.Worksheets[i+1];
					sheet.Name = worksheetNameArray[i].ToString();
					sheet.PageSetup.HeaderMargin = 0.25;
					sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
					sheet.PageSetup.LeftFooter = FOOTER_LEFT;
					sheet.PageSetup.CenterFooter = FOOTER_CENTER;
					//sheet.PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
				}
			}

			return xlApp;
		}

		
		private DataSet GetSubmission798Data(string location, int sqlType)
		{
//			StringBuilder sql = new StringBuilder(@"
//					SELECT $Columns$
//				    FROM TSubmission798 S1 
//				    INNER JOIN
//				    (SELECT S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, MAX(S2.Revision) AS Revision
//				     FROM TSubmission798 S2 
//                          INNER JOIN
//				          (SELECT S3.AgencyId, S4.ForCYMonth, MAX(OnCYMonth) AS OnCYMonth
//                           FROM TSubmission798 S3
//                           INNER JOIN
//                           (SELECT AgencyId, MAX(ForCYMonth) AS ForCYMonth
//				            FROM TSubmission798
//				            WHERE AgencyId IN
//				               (SELECT APFW.AgencyId 
//                                FROM TAgency_Program_FormWhen APFW 
//                                     INNER JOIN TAgency A 
//                                           ON APFW.AgencyId = A.AgencyId
//				                           AND APFW.FormId = '798' 
//                                           AND APFW.ProgramId = 'WIC' 
//				                           AND $CYMonthStart$ BETWEEN APFW.CYMonthStart and APFW.CYMonthEnd
//				                     INNER JOIN TState S 
//                                           ON A.StateId = S.StateId 
//                                           $LocationSQL$
//                                $TotalAgencyIdFilter$
//	 			               )
//                            AND ForCYMonth <= $CYMonthEnd$
//				            GROUP BY AgencyId 
//                           ) S4 ON S3.AgencyId = S4.AgencyId
//                                AND S3.ForCYMonth = S4.ForCYMonth
//                           GROUP BY S3.AgencyId, S4.ForCYMonth
//				          ) S5 ON S2.AgencyId = S5.AgencyId 
//                               AND S2.ForCYMonth = S5.ForCYMonth
//                               AND S2.OnCYMonth = S5.OnCYMonth
//				     GROUP BY S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth
//				    ) S6 ON S1.AgencyId = S6.AgencyId 
//                         AND S1.ForCYMonth = S6.ForCYMonth 
//				         AND S1.OnCYMonth = S6.OnCYMonth 
//                         AND S1.Revision = S6.Revision
//                    INNER JOIN TSubmissionData798 SD ON S1.SubmissionId = SD.SubmissionId
//                    INNER JOIN TAgency A ON S1.AgencyId = A.AgencyId
//                    INNER JOIN TLetterOfCredit LOC ON A.AgencyId = LOC.AgencyId
//                                                   AND LOC.ProgramId = 'WIC'
//                                                   AND S6.ForCYMonth BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd
//                    INNER JOIN TState S ON A.StateId = S.StateId
//					$TotalGroupBy$
//                    $OrderBy$
//			");
			/*
			 * The @MaxRevision temp table has records sorted by AgencyId, max ForCYMonth, maxOnCYMonth,
			 * and SubmissionTypeId (e.g., max 'CLOSE', followed by max 'INITIAL').  The cursor loops
			 * through records and picks the max SubmissionTypeId (i.e. if both 'CLOSE' and
			 * 'INITIAL' SubmissiontTypeId are present for a given AgencyId, delete the 'INITIAL'
			 * record.
			 */
			StringBuilder sql = new StringBuilder(@"
					DECLARE @MaxRevision TABLE
						(AgencyId varchar(10), ForCYMonth int, OnCYMonth int, SubmissionTypeId varchar(10), Revision int, SubmissionTypeWeight int)
					INSERT INTO @MaxRevision
				    SELECT S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId, MAX(S2.Revision) AS Revision, ST.SubmissionTypeWeight
				    FROM TSubmission798 S2 
                         INNER JOIN
				         (SELECT S3.AgencyId, S4.ForCYMonth, MAX(OnCYMonth) AS OnCYMonth
                          FROM TSubmission798 S3
                          INNER JOIN
                          (SELECT AgencyId, MAX(ForCYMonth) AS ForCYMonth
				           FROM TSubmission798
				           WHERE AgencyId IN
				                 (SELECT APFW.AgencyId 
                                  FROM TAgency_Program_FormWhen APFW 
                                       INNER JOIN TAgency A 
                                             ON APFW.AgencyId = A.AgencyId
				                             AND APFW.FormId = '798' 
                                             AND APFW.ProgramId = 'WIC' 
				                             AND APFW.CYMonthStart <= $CYMonthEnd$
											 AND APFW.CYMonthEnd >= $CYMonthStart$
				                       INNER JOIN TState S 
                                             ON A.StateId = S.StateId 
                                             $LocationSQL$
                                  $TotalAgencyIdFilter$
	 			                 )
                           AND ForCYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
						   AND StatusId = 'P'
				           GROUP BY AgencyId 
                          ) S4 ON S3.AgencyId = S4.AgencyId
                               AND S3.ForCYMonth = S4.ForCYMonth
						  WHERE S3.StatusId = 'P'
                          GROUP BY S3.AgencyId, S4.ForCYMonth
				         ) S5 ON S2.AgencyId = S5.AgencyId 
                              AND S2.ForCYMonth = S5.ForCYMonth
                              AND S2.OnCYMonth = S5.OnCYMonth
					INNER JOIN TSubmissionType ST
							   ON ST.SubmissionTypeId = S2.SubmissionTypeId
                    WHERE S2.StatusId = 'P'
				    GROUP BY S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId, ST.SubmissionTypeWeight
                    ORDER BY S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, ST.SubmissionTypeWeight DESC

					DECLARE @AgencyId varchar(10), @NextAgencyId varchar(10)
					SET @AgencyId = '';

					DECLARE maxrevision_cursor CURSOR FOR SELECT AgencyId FROM @MaxRevision
					OPEN maxrevision_cursor
					FETCH NEXT FROM maxrevision_cursor INTO @NextAgencyId
					WHILE @@FETCH_STATUS = 0
					BEGIN
						IF @AgencyId = @NextAgencyId
						BEGIN
							DELETE @MaxRevision
							WHERE CURRENT of maxrevision_cursor
						END
 						SET @AgencyId = @NextAgencyId
						FETCH NEXT FROM maxrevision_cursor INTO @NextAgencyId
					END
					CLOSE maxrevision_cursor
					DEALLOCATE maxrevision_cursor	

					SELECT $Columns$
				    FROM TSubmission798 S1 INNER JOIN @MaxRevision S6
						 ON S1.AgencyId = S6.AgencyId 
                         AND S1.ForCYMonth = S6.ForCYMonth 
				         AND S1.OnCYMonth = S6.OnCYMonth 
						 AND S1.SubmissionTypeId = S6.SubmissionTypeId
                         AND S1.Revision = S6.Revision
                    INNER JOIN TSubmissionData798 SD ON S1.SubmissionId = SD.SubmissionId
                    INNER JOIN TAgency A ON S1.AgencyId = A.AgencyId
                    LEFT JOIN TLetterOfCredit LOC ON A.AgencyId = LOC.AgencyId
                                                   AND LOC.ProgramId = 'WIC'
                                                   AND S6.ForCYMonth BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd
                    INNER JOIN TState S ON A.StateId = S.StateId
					$TotalGroupBy$
                    $OrderBy$
			");

			if (location == "ALL")
			{
				switch(sqlType)
				{
					case SQL_INDV_RECORD:	sql.Replace("$Columns$", "LOC.LetterOfCreditNumber, S.Name AS StateName, S1.AgencyId, A.Name AS AgencyName, SD.FormCellId, SD.CellValue");
											sql.Replace("$LocationSQL$", "");
											sql.Replace("$TotalAgencyIdFilter$", "");
											sql.Replace("$TotalGroupBy$", "");
											sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, SD.FormCellId");
											break;
					case SQL_NON_ITO_TOTAL:	sql.Replace("$Columns$", "SD.FormCellId, SUM(SD.CellValue)");
											sql.Replace("$LocationSQL$", "");
											sql.Replace("$TotalAgencyIdFilter$", "WHERE APFW.AgencyId NOT LIKE '__990%'");
											sql.Replace("$TotalGroupBy$", "GROUP BY SD.FormCellId");
											sql.Replace("$OrderBy$", "ORDER BY SD.FormCellId");
											break;
					case SQL_ITO_TOTAL:		sql.Replace("$Columns$", "SD.FormCellId, SUM(SD.CellValue)");
											sql.Replace("$LocationSQL$", "");
											sql.Replace("$TotalAgencyIdFilter$", "WHERE APFW.AgencyId LIKE '__990%'");
											sql.Replace("$TotalGroupBy$", "GROUP BY SD.FormCellId");
											sql.Replace("$OrderBy$", "ORDER BY SD.FormCellId");
											break;
					case SQL_TOTAL:			sql.Replace("$Columns$", "SD.FormCellId, SUM(SD.CellValue)");
											sql.Replace("$LocationSQL$", "");
											sql.Replace("$TotalAgencyIdFilter$", "");
											sql.Replace("$TotalGroupBy$", "GROUP BY SD.FormCellId");
											sql.Replace("$OrderBy$", "ORDER BY SD.FormCellId");
											break;
				}
			}
			else if (Convert.ToInt32(location) < 0)
			{
				switch(sqlType)
				{
					case SQL_INDV_RECORD:	sql.Replace("$Columns$", "LOC.LetterOfCreditNumber, S.Name AS StateName, S1.AgencyId, A.Name AS AgencyName, SD.FormCellId, SD.CellValue");
											sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
											sql.Replace("$TotalAgencyIdFilter$", "");
											sql.Replace("$TotalGroupBy$", "");
											sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, SD.FormCellId");
											break;
					case SQL_NON_ITO_TOTAL:	sql.Replace("$Columns$", "SD.FormCellId, SUM(SD.CellValue)");
											sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
											sql.Replace("$TotalAgencyIdFilter$", "WHERE APFW.AgencyId NOT LIKE '__990%'");
											sql.Replace("$TotalGroupBy$", "GROUP BY SD.FormCellId");
											sql.Replace("$OrderBy$", "ORDER BY SD.FormCellId");
											break;
					case SQL_ITO_TOTAL:		sql.Replace("$Columns$", "SD.FormCellId, SUM(SD.CellValue)");
											sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
											sql.Replace("$TotalAgencyIdFilter$", "WHERE APFW.AgencyId LIKE '__990%'");
											sql.Replace("$TotalGroupBy$", "GROUP BY SD.FormCellId");
											sql.Replace("$OrderBy$", "ORDER BY SD.FormCellId");
											break;
					case SQL_TOTAL:			sql.Replace("$Columns$", "SD.FormCellId, SUM(SD.CellValue)");
											sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
											sql.Replace("$TotalAgencyIdFilter$", "");
											sql.Replace("$TotalGroupBy$", "GROUP BY SD.FormCellId");
											sql.Replace("$OrderBy$", "ORDER BY SD.FormCellId");
											break;
				}
			}
			else
			{
				sql.Replace("$Columns$", "LOC.LetterOfCreditNumber, S.Name AS StateName, S1.AgencyId, A.Name AS AgencyName, SD.FormCellId, SD.CellValue");
				sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
				sql.Replace("$TotalAgencyIdFilter$", "");
				sql.Replace("$TotalGroupBy$", "");
				sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, SD.FormCellId");
			}
			sql.Replace("$CYMonthStart$", CYMonthStart);
			sql.Replace("$CYMonthEnd$", CYMonthEnd);

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}                 


		private void CategorizeAgencyId (DataSet ds)
		{
			DataTable dt = ds.Tables[0];
			string agencyId;

			ITOArray.Clear();
			nonITOArray.Clear();

			for (int i = 0; i < dt.Rows.Count; i++)
			{
				agencyId = dt.Rows[i][2].ToString();
				if (agencyId.Substring(2, 3) == "990") 
				{
					if (!ITOArray.Contains(agencyId))
						ITOArray.Add(agencyId);
				}
				else 
				{	
					if (!nonITOArray.Contains(agencyId))
						nonITOArray.Add(agencyId);
				}
			}
		}


		private bool BindData(string region, string worksheetName, 
							  string reportDate, string reportTime,
							  DataView dv, int sqlType)
		{
			int colFormCellId, colCellValue;
			string LOC = "", agencyId = " ", regionState = "", formCellId, formVersion;
			double Food04=0, Food12=0, Food13=0, Food14=0, Food16=0, Food18=0, Food21=0, Food24=0;
			double NSA04=0, NSA12=0, NSA13=0, NSA14=0, NSA16=0, NSA18=0, NSA21=0, NSA24=0, NSA27=0, NSA28=0;
			


			worksheetNameArray.Add(worksheetName);
			SAWorksheet sheet = createOneSheet();

			if (sqlType == SQL_INDV_RECORD)
			{
				foreach (DataRowView row in dv)
				{
					LOC = row[0].ToString();
					agencyId = row[2].ToString();
					if (agencyId.Substring(2,3) == "990")	//If ITO, use agency name
						regionState = row[3].ToString();
					else									//IF non-ITO, use state name
						regionState = row[1].ToString();
					break;
				}

				colFormCellId = 4;
				colCellValue = 5;
			}
			else
			{
				colFormCellId = 0;
				colCellValue = 1;

				if (region.IndexOf("National Total") >= 0)
				{
					LOC = region;
				}
				else
				{
					if (sqlType == SQL_ITO_TOTAL)
						LOC = "Regional Total - Indians Only";
					else if (sqlType == SQL_NON_ITO_TOTAL)
						LOC = "Regional Total - No Indians";
					else if (sqlType == SQL_TOTAL)
						LOC = "Regional Total";
				}
			}


			// Report Header
			sheet.Cells[2,1].Value = region;
			sheet.Cells[4,3].Value = FYHeader;
			sheet.Cells[1,8].Value = reportDate;
			sheet.Cells[2,8].Value = reportTime;
			sheet.Cells[8,1].Value = LOC;
			sheet.Cells[8,2].Value = regionState;

			foreach (DataRowView row in dv)
			{
				formCellId = row[colFormCellId].ToString();
				formVersion = formCellId.Substring(0,10);
				switch(formCellId.Substring(11).Trim())
				{
					/*
					 *	Food
					 */
                    case "5.13": sheet.Cells[13, 5].Value = Convert.ToDouble(row[colCellValue]); 
									break;
                    case "6.13": sheet.Cells[12, 5].Value = Convert.ToDouble(row[colCellValue]); 
									Food13 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "7.13": sheet.Cells[14, 5].Value = Convert.ToDouble(row[colCellValue]); 
									Food12 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "8.13": sheet.Cells[15, 5].Value = Convert.ToDouble(row[colCellValue]); 
									Food12 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "9.13": sheet.Cells[16, 5].Value = Convert.ToDouble(row[colCellValue]); 
									Food12 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "10.13": sheet.Cells[17, 5].Value = Convert.ToDouble(row[colCellValue]); 
									Food12 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "11.13": sheet.Cells[18, 5].Value = Convert.ToDouble(row[colCellValue]); 
									Food12 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "29.A": sheet.Cells[8, 5].Value = Convert.ToDouble(row[colCellValue]); 
						            Food04 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "30b.A": sheet.Cells[10, 5].Value = Convert.ToDouble(row[colCellValue]); 
						            Food04 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "34.A": sheet.Cells[22, 5].Value = Convert.ToDouble(row[colCellValue]); 
									Food16 += Convert.ToDouble(row[colCellValue]);
									break;
					case "36a.A":   a1 = row[colCellValue].ToString();
						            Food18 += Convert.ToDouble(a1);
						            break;
					case "36b.A":	a2 = row[colCellValue].ToString(); 						            
						            Food18 += Convert.ToDouble(a2);						
						            break;//

                    case "38b.A": sheet.Cells[27, 5].Value = Convert.ToDouble(row[colCellValue]); 
									Food21 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "40a.A": sheet.Cells[29, 5].Value = Convert.ToDouble(row[colCellValue]); 
									Food24 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "40b.A": sheet.Cells[30, 5].Value = Convert.ToDouble(row[colCellValue]); 
									Food24 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "42.A": sheet.Cells[32, 5].Value = Convert.ToDouble(row[colCellValue]); break;
					/*
					 *	NSA
					 */
					case "5a.3":	NSA27 += Convert.ToDouble(row[colCellValue]); 
									break;
					case "5a.4":	NSA27 += Convert.ToDouble(row[colCellValue]); 
									NSA28 += Convert.ToDouble(row[colCellValue]);
									break;
					case "5a.7":	NSA27 += Convert.ToDouble(row[colCellValue]); 
									break;
					case "5a.8":	NSA27 += Convert.ToDouble(row[colCellValue]); 
									NSA28 += Convert.ToDouble(row[colCellValue]);
									break;
					case "5b.3":	NSA27 += Convert.ToDouble(row[colCellValue]); 
									break;
					case "5b.4":	NSA27 += Convert.ToDouble(row[colCellValue]); 
									NSA28 += Convert.ToDouble(row[colCellValue]);
									break;
					case "5b.7":	NSA27 += Convert.ToDouble(row[colCellValue]); 
									break;
					case "5b.8":	NSA27 += Convert.ToDouble(row[colCellValue]); 
									NSA28 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "29.B": sheet.Cells[8, 6].Value = Convert.ToDouble(row[colCellValue]); 
									NSA04 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "30a.B": sheet.Cells[9, 6].Value = Convert.ToDouble(row[colCellValue]); 
									NSA04 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "30b.B": sheet.Cells[10, 6].Value = Convert.ToDouble(row[colCellValue]); 
									NSA04 += Convert.ToDouble(row[colCellValue]);
									break;
					case "21.1":	
						if(reportYear<2010) 
						{
                            sheet.Cells[12, 6].Value = Convert.ToDouble(row[colCellValue]); 
							NSA13 += Convert.ToDouble(row[colCellValue]);
						}
									break;
					case "21.13":
						if(reportYear>=2010) 
						{
                            sheet.Cells[12, 6].Value = Convert.ToDouble(row[colCellValue]); 
							NSA13 += Convert.ToDouble(row[colCellValue]);
						}
						break;

					case "20.1":	
						if(reportYear<2010) 
						{
                            sheet.Cells[13, 6].Value = Convert.ToDouble(row[colCellValue]); 
						}
						break;
					case "20.13":
						if(reportYear>=2010) 
						{
                            sheet.Cells[13, 6].Value = Convert.ToDouble(row[colCellValue]); 
						}
						break;

					case "22.1":	
						if(reportYear<2010) 
						{
                            sheet.Cells[15, 6].Value = Convert.ToDouble(row[colCellValue]); 
							NSA12 += Convert.ToDouble(row[colCellValue]);
						}
									break;
					case "22.13":
						if(reportYear>=2010) 
						{
                            sheet.Cells[15, 6].Value = Convert.ToDouble(row[colCellValue]); 
							NSA12 += Convert.ToDouble(row[colCellValue]);
						}
						break;

					case "23.1":	
						if(reportYear<2010) 
						{
                            sheet.Cells[16, 6].Value = Convert.ToDouble(row[colCellValue]); 
							NSA12 += Convert.ToDouble(row[colCellValue]);
						}
									break;
					case "23.13":
						if(reportYear>=2010) 
						{
                            sheet.Cells[16, 6].Value = Convert.ToDouble(row[colCellValue]); 
							NSA12 += Convert.ToDouble(row[colCellValue]);
						}
						break;
					case "24.1":
						if(reportYear<2010) 
						{
                            sheet.Cells[17, 6].Value = Convert.ToDouble(row[colCellValue]); 
							NSA12 += Convert.ToDouble(row[colCellValue]);
						}
						break;
					case "24.13":
						if(reportYear>=2010) 
						{
                            sheet.Cells[17, 6].Value = Convert.ToDouble(row[colCellValue]); 
							NSA12 += Convert.ToDouble(row[colCellValue]);
						}
						break;

					case "25.1":	
						if(reportYear<2010) 
						{
                            sheet.Cells[18, 6].Value = Convert.ToDouble(row[colCellValue]); 
							NSA12 += Convert.ToDouble(row[colCellValue]);
						}
						break;
					case "25.13":	
						if(reportYear>=2010) 
						{
                            sheet.Cells[18, 6].Value = Convert.ToDouble(row[colCellValue]); 
							NSA12 += Convert.ToDouble(row[colCellValue]);
						}
						break;

                    case "34.B": sheet.Cells[22, 6].Value = Convert.ToDouble(row[colCellValue]); 
									NSA16 += Convert.ToDouble(row[colCellValue]);
									break;
					case "36a.B":   b1 = row[colCellValue].ToString();
						            NSA18 += Convert.ToDouble(b1);
						            break;
					case "36b.B":	b2 = row[colCellValue].ToString(); 						            
						            NSA18 += Convert.ToDouble(b2);
						            break;//							
                    case "38a.B": sheet.Cells[26, 6].Value = Convert.ToDouble(row[colCellValue]); 
									NSA21 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "38b.B": sheet.Cells[27, 6].Value = Convert.ToDouble(row[colCellValue]); 
									NSA21 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "40a.B": sheet.Cells[29, 6].Value = Convert.ToDouble(row[colCellValue]); 
									NSA24 += Convert.ToDouble(row[colCellValue]);	
									break;
                    case "40b.B": sheet.Cells[30, 6].Value = Convert.ToDouble(row[colCellValue]); 
									NSA24 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "42.B": sheet.Cells[32, 6].Value = Convert.ToDouble(row[colCellValue]); 
									break;
                    case "43.B": sheet.Cells[33, 6].Value = Convert.ToDouble(row[colCellValue]); 
									break;
					// for 200207 and 200809 version, line 44 is 5a of 798a
					case "44.3":	if (formVersion == "798.200005" ||formVersion=="798.200809" || formVersion=="798.201109")
										NSA27 += Convert.ToDouble(row[colCellValue]);
									break;
                    case "44.4": if (formVersion == "798.200005" || formVersion == "798.200809" || formVersion == "798.201109")
									{
										NSA27 += Convert.ToDouble(row[colCellValue]);
										NSA28 += Convert.ToDouble(row[colCellValue]);
									}
									break;
                    case "44.7": if (formVersion == "798.200005" || formVersion == "798.200809" || formVersion == "798.201109")
									{
										NSA27 += Convert.ToDouble(row[colCellValue]);
									}
									break;
                    case "44.8": if (formVersion == "798.200005" || formVersion == "798.200809" || formVersion == "798.201109")
									{
										NSA27 += Convert.ToDouble(row[colCellValue]);
										NSA28 += Convert.ToDouble(row[colCellValue]);
									}
									break;
					//for 200207 version, line 45 is 5a of 798A
					//for 200005 verion and 200809 version, line 45 is 5b of 798A
					case "45.3":	if(formVersion=="798.200207")
									{
										NSA27 += Convert.ToDouble(row[colCellValue]);
									}
									else if(formVersion == "798.200005"||formVersion=="798.200809" || formVersion=="798.201109")
									{
                                        NSA27 += Convert.ToDouble(row[colCellValue]);
									}
									break;
					case "45.4":	if(formVersion=="798.200207")
									{
										NSA27 += Convert.ToDouble(row[colCellValue]);
										NSA28 += Convert.ToDouble(row[colCellValue]);
									}
									else if(formVersion == "798.200005"||formVersion=="798.200809"|| formVersion=="798.201109")
									{
									   NSA27 += Convert.ToDouble(row[colCellValue]);
                                       NSA28 += Convert.ToDouble(row[colCellValue]);
									}
									break;
					case "45.7":	if(formVersion=="798.200207")
									{
										NSA27 += Convert.ToDouble(row[colCellValue]);										
									}
                                    else if (formVersion == "798.200005" || formVersion == "798.200809" || formVersion == "798.201109")
									{
                                       NSA27 += Convert.ToDouble(row[colCellValue]);
									}
									break;
					case "45.8":	if(formVersion=="798.200207")
									{
										NSA27 += Convert.ToDouble(row[colCellValue]);
										NSA28 += Convert.ToDouble(row[colCellValue]);
									}
                                    else if (formVersion == "798.200005" || formVersion == "798.200809" || formVersion == "798.201109")
									{
										NSA27 += Convert.ToDouble(row[colCellValue]);
										NSA28 += Convert.ToDouble(row[colCellValue]);
									}
									break;
                    //for 200207 version, line 46 is 5b of 798A
					case "46.3":	if (formVersion == "798.200207")
										NSA27 += Convert.ToDouble(row[colCellValue]);
									break;
					case "46.4":	if (formVersion == "798.200207")
									{
										NSA27 += Convert.ToDouble(row[colCellValue]);
										NSA28 += Convert.ToDouble(row[colCellValue]);
									}
									break;
					case "46.7":	if (formVersion == "798.200207")
										NSA27 += Convert.ToDouble(row[colCellValue]);
									break;
					case "46.8":	if (formVersion == "798.200207")
									{
										NSA27 += Convert.ToDouble(row[colCellValue]);
										NSA28 += Convert.ToDouble(row[colCellValue]);
									}
									break;
				}
				//kavitha added below due to the requirement change
				sheet.Cells[24, 5].Value = Food18;
				sheet.Cells[24, 6].Value = NSA18;
				
			}


			/*
			 * Food
			 */
			Food13 -= Food12;
			Food14 = Food04 - Food13;
			Food16 += Food14;
			Food18 += Food16;
			Food21 += Food18;
			Food24 += Food21;
			sheet.Cells[11,5].Value = Food04;
			sheet.Cells[19,5].Value = Food12;
			sheet.Cells[20,5].Value = Food13;
			sheet.Cells[21,5].Value = Food14;
			sheet.Cells[23,5].Value = Food16;
			sheet.Cells[25,5].Value = Food18;
			sheet.Cells[28,5].Value = Food21;
			sheet.Cells[31,5].Value = Food24;
			/*
			 * NSA
			 */
			NSA13 -= NSA12;
			NSA14 = NSA04 - NSA13;
			NSA16 += NSA14;
			NSA18 += NSA16;
			NSA21 += NSA18;
			NSA24 += NSA21;
			sheet.Cells[11,6].Value = NSA04;
			sheet.Cells[19,6].Value = NSA12;
			sheet.Cells[20,6].Value = NSA13;
			sheet.Cells[21,6].Value = NSA14;
			sheet.Cells[23,6].Value = NSA16;
			sheet.Cells[25,6].Value = NSA18;
			sheet.Cells[28,6].Value = NSA21;
			sheet.Cells[31,6].Value = NSA24;
			sheet.Cells[34,6].Value = NSA27;
			sheet.Cells[35,6].Value = NSA28;
			/*
			 * Total
			 */
			for (int row = 8; row <= 35; row++)
			{
				sheet.Cells[row,7].Value = Convert.ToDouble(sheet.Cells[row,5].Value) +
					                                        Convert.ToDouble(sheet.Cells[row,6].Value);
			}

//			if (isITO)
//			{
//				for (int i = 8; i <= 35; i++)
//					for (int j = 5; j <= 7; j++)
//						ITOTotal[i,j] += Convert.ToDouble(sheet.Cells[i,j].Value);
//			}
//			else
//			{
//				for (int i = 8; i <= 35; i++)
//					for (int j = 5; j <= 7; j++)
//						nonITOTotal[i,j] += Convert.ToDouble(sheet.Cells[i,j].Value);
//			}

			return true;
		}


		private void GenerateRegionTotals(string regionId, string regionName, string regionShortName, 
										  string reportDate, string reportTime)
		{
			DataSet ds = GetSubmission798Data(regionId, SQL_ITO_TOTAL);
			DataView dv = ds.Tables[0].DefaultView;
			string regionCaption = regionShortName + " Total - Indians Only";
			string worksheetName = regionShortName + " ITO";
			BindData(regionCaption, worksheetName, reportDate, reportTime, dv, SQL_ITO_TOTAL);
			//----------------------------------------------------------------------------
			ds = GetSubmission798Data(regionId, SQL_NON_ITO_TOTAL);
			dv = ds.Tables[0].DefaultView;
			regionCaption = regionShortName + " Total - No Indians";
			worksheetName = regionShortName + " SA";
			BindData(regionCaption, worksheetName, reportDate, reportTime, dv, SQL_NON_ITO_TOTAL);
			//----------------------------------------------------------------------------
			ds = GetSubmission798Data(regionId, SQL_TOTAL);
			dv = ds.Tables[0].DefaultView;
			regionCaption = "Region:  " + regionName ;
			worksheetName = regionShortName + " Total";
			BindData(regionCaption, worksheetName, reportDate, reportTime, dv, SQL_TOTAL);
		}

		
		private void GenerateUSTotals(string reportDate, string reportTime)
		{
			DataSet ds = GetSubmission798Data("ALL", SQL_ITO_TOTAL);
			DataView dv = ds.Tables[0].DefaultView;
			BindData("National Total - Indians Only", "U.S. ITO", reportDate, reportTime, dv, SQL_ITO_TOTAL);
			//----------------------------------------------------------------------------
			ds = GetSubmission798Data("ALL", SQL_NON_ITO_TOTAL);
			dv = ds.Tables[0].DefaultView;
			BindData("National Total - No Indians", "U.S. SA", reportDate, reportTime, dv, SQL_NON_ITO_TOTAL);
			//----------------------------------------------------------------------------
			ds = GetSubmission798Data("ALL", SQL_TOTAL);
			dv = ds.Tables[0].DefaultView;
			BindData("National Total", "U.S. Total", reportDate, reportTime, dv, SQL_TOTAL);
		}
        

		private string GetRegionName(DataTable dtRegion, string regionId)
		{
			string RegionName = "";

			if (dtRegion.Rows.Count > 0)
			{
				for (int i=0; i<dtRegion.Rows.Count; i++)
				{
					if (dtRegion.Rows[i][0].ToString() == regionId)
					{
						RegionName = dtRegion.Rows[i][1].ToString();
						break;
					}
				}
			}

			return RegionName;
		}

		private string GetRegionShortName(DataTable dtRegion, string regionId)
		{
			string Name = "";

			if (dtRegion.Rows.Count > 0)
			{
				for (int i=0; i<dtRegion.Rows.Count; i++)
				{
					if (dtRegion.Rows[i][0].ToString() == regionId)
					{
						Name = dtRegion.Rows[i][2].ToString();
						break;
					}
				}
			}

			return Name;
		}


		private string GetStateAbbr(DataSet dsState, string stateId)
		{
			for (int i = 0; i < dsState.Tables[0].Rows.Count; i++)
			{
				if (Convert.ToInt32(dsState.Tables[0].Rows[i][3].ToString()) ==
					Convert.ToInt32(stateId))
				{
					return dsState.Tables[0].Rows[i][4].ToString();
				}
			}

			return "";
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

			if (worksheetNameArray.Count > 1 ) 
				xlApp.Worksheets[worksheetNameArray.Count-1].Copy(); 
			
			SAWorksheet sheet = xlApp.Worksheets[worksheetNameArray.Count]; 
			sheet.ShowGridlines = 0;

			/*
			 * Re-initialize the Food and NSA columns to zeros
			 */
			for (int row=8; row<=35; row++)
			{
				sheet.Cells[row,5].Value = 0;
				sheet.Cells[row,6].Value = 0;
			}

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