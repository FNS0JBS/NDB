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

	public class NdbSNFA016R1 : NdbReport {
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


		public NdbSNFA016R1() 
		{
			this.ReportName = "SNFA016R1";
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
				string cutoff = lookup.GetReportCutOffTime("SNFA016R1", NdbConstant.DB_ANALYSIS).ToString();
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
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNFA016R1.xlsx", false);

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
				emptyState = "";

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
						worksheetName = regionShortName;
						ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + nonITOArray[i].ToString() + "'";
						dv = ds.Tables[0].DefaultView;
						BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_RECORD, i);
					}
					//Build pages of ITOs; calculate ITO totals
					for (int i = 0; i < ITOArray.Count; i++)
					{
						worksheetName = regionShortName;
						ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + ITOArray[i].ToString() + "'";
						dv = ds.Tables[0].DefaultView;
						/*
						 * The last parameter value, i+nonITOArray.Count enables the first ITO to appear immediately
						 * after the last SA on a Excel worksheet without having to begin a new worksheet.
						 */
						BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_RECORD, i+nonITOArray.Count);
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
					//worksheetName = GetStateAbbr(dsState, nonITOArray[i].ToString().Substring(0,2));
					worksheetName = regionShortName;
					ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + nonITOArray[i].ToString() + "'";
					dv = ds.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_RECORD, i);
				}
				//Build pages of ITOs; calculate ITO totals
				for (int i = 0; i < ITOArray.Count; i++)
				{
					//worksheetName = ITOArray[i].ToString();
					worksheetName = regionShortName;
					ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + ITOArray[i].ToString() + "'";
					dv = ds.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_RECORD, i+nonITOArray.Count);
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
					BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_RECORD, i);
				}
				//Build pages of ITOs; calculate ITO totals
				for (int i = 0; i < ITOArray.Count; i++)
				{
					worksheetName = ITOArray[i].ToString();
					ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + ITOArray[i].ToString() + "'";
					dv = ds.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_RECORD, i);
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
				sheet.Cells[8,1].Value = "  No data found for the selected criteria";
				sheet.Cells[8,1].Format.Font.Bold = 1;
				sheet.Cells[8,1].Format.WrapText = 0;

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
//				    (SELECT TOP 1 S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId, MAX(S2.Revision) AS Revision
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
//				     GROUP BY S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId
//                     ORDER BY S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId
//				    ) S6 ON S1.AgencyId = S6.AgencyId 
//                         AND S1.ForCYMonth = S6.ForCYMonth 
//				         AND S1.OnCYMonth = S6.OnCYMonth 
//						 AND S1.SubmissionTypeId = S6.SubmissionTypeId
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
						  AND S3.StatusId = 'P'
                          GROUP BY S3.AgencyId, S4.ForCYMonth
				         ) S5 ON S2.AgencyId = S5.AgencyId 
                              AND S2.ForCYMonth = S5.ForCYMonth
                              AND S2.OnCYMonth = S5.OnCYMonth
					INNER JOIN TSubmissionType ST
							   ON ST.SubmissionTypeId = S2.SubmissionTypeId
					AND S2.StatusId = 'P'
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
							  DataView dv, int sqlType, int recordCount)
		{
			SAWorksheet sheet;
			int colFormCellId, colCellValue;
			string LOC = "", agencyId = " ", regionState = "", formCellId;
			double[] Food = new Double[13];
			double[] NSA = new Double[13];


			if ((recordCount % 3) == 0)
			{
				worksheetNameArray.Add(worksheetName);
				sheet = createOneSheet();
			}
			else
			{
				sheet = xlApp.Worksheets[worksheetNameArray.Count];
			}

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

			foreach (DataRowView row in dv)
			{
				formCellId = row[colFormCellId].ToString();
				switch(formCellId.Substring(11).Trim())
				{
					/*
					 *	Food
					 */
					case "5.13":	Food[6] -= Convert.ToDouble(row[colCellValue]); 
									Food[10] = Convert.ToDouble(row[colCellValue]);
									break;
					case "29.A":							
							Food[4] += Convert.ToDouble(row[colCellValue]);						
							break;

					case "30b.A":	Food[7] = Convert.ToDouble(row[colCellValue])* -1; 
									break;
					case "32.A":	Food[6] += Convert.ToDouble(row[colCellValue]);
									break;
					case "34.A":	Food[5] += Convert.ToDouble(row[colCellValue]);
									break;
					case "36a.A":	
					case "36b.A":	Food[5] += Convert.ToDouble(row[colCellValue]);
									break;
					case "38b.A":	Food[6] -= Convert.ToDouble(row[colCellValue]);
									break;
					case "40a.A":	Food[1] += Convert.ToDouble(row[colCellValue]);
									break;
					case "40b.A":	Food[2] += Convert.ToDouble(row[colCellValue]);
									break;
					/*
					 *	NSA
					 */
					case "20.1":	
						if(reportYear<2010) 
						{
							NSA[6] -= Convert.ToDouble(row[colCellValue]); 
							NSA[10] = Convert.ToDouble(row[colCellValue]);
						}
									break;
					case "20.13": 
						if(reportYear>=2010) 
						{
							NSA[6] -= Convert.ToDouble(row[colCellValue]); 
							NSA[10] = Convert.ToDouble(row[colCellValue]);
						}
						break;
					case "29.B":	NSA[4] = Convert.ToDouble(row[colCellValue]);
									break;
					case "30a.B":	NSA[6] -= Convert.ToDouble(row[colCellValue]); 
									break;
					case "30b.B":	NSA[7] = Convert.ToDouble(row[colCellValue]) * -1;
									break;
					case "32.B":	NSA[6] += Convert.ToDouble(row[colCellValue]);
									break;
					case "34.B":	NSA[5] += Convert.ToDouble(row[colCellValue]);
									break;
					case "36a.B":	
					case "36b.B":	NSA[5] += Convert.ToDouble(row[colCellValue]);
									break;
					case "38a.B":	NSA[8] = Convert.ToDouble(row[colCellValue]) * -1;
									break;
					case "38b.B":	NSA[6] -= Convert.ToDouble(row[colCellValue]);
									break;
					case "40a.B":	NSA[1] = Convert.ToDouble(row[colCellValue]);
									break;
					case "40b.B":	NSA[2] = Convert.ToDouble(row[colCellValue]);
									break;
				}
			}


			/*
			 * Food
			 */
			Food[3] = Food[1] + Food[2];
			Food[4] += Food[3];
			Food[5] += Food[4];
			Food[9] = Food[6] + Food[7] + Food[8];
			Food[11] = Food[9] + Food[10];
			Food[12] = Food[5] - Food[11];
			/*
			 * NSA
			 */
			NSA[3] = NSA[1] + NSA[2];
			NSA[4] += NSA[3];
			NSA[5] += NSA[4];
			NSA[9] = NSA[6] + NSA[7] + NSA[8];
			NSA[11] = NSA[9] + NSA[10];
			NSA[12] = NSA[5] - NSA[11];


			int rowOffset = 13 * (recordCount % 3);
			//---------------------------------------------------
			sheet.Cells[7+rowOffset,1].Value = LOC;
			sheet.Cells[7+rowOffset,2].Value = regionState;
			//---------------------------------------------------
			sheet.Cells[7+rowOffset,3].Value = "01";
			sheet.Cells[8+rowOffset,3].Value = "02";
			sheet.Cells[9+rowOffset,3].Value = "03";
			sheet.Cells[10+rowOffset,3].Value = "04";
			sheet.Cells[11+rowOffset,3].Value = "05";
			sheet.Cells[12+rowOffset,3].Value = "06";
			sheet.Cells[13+rowOffset,3].Value = "07";
			sheet.Cells[14+rowOffset,3].Value = "08";
			sheet.Cells[15+rowOffset,3].Value = "09";
			sheet.Cells[16+rowOffset,3].Value = "10";
			sheet.Cells[17+rowOffset,3].Value = "11";
			sheet.Cells[18+rowOffset,3].Value = "12";
			//---------------------------------------------------
			sheet.Cells[7+rowOffset,4].Value = "Initial Recovery";
			sheet.Cells[8+rowOffset,4].Value = "Cash Transfers In (Out)";
			sheet.Cells[9+rowOffset,4].Value = "Total Modifications";
			sheet.Cells[10+rowOffset,4].Value = "Modified Formula Grant";
			sheet.Cells[11+rowOffset,4].Value = "Mod. Formula Grant Adj for Conv/Prepymt";
			sheet.Cells[12+rowOffset,4].Value = "Report Year Costs";
			sheet.Cells[13+rowOffset,4].Value = "Costs of Prior Year (Back Spent)";
			sheet.Cells[14+rowOffset,4].Value = "Costs of Following Year (Spent Forward)";
			sheet.Cells[15+rowOffset,4].Value = "Total Federal Outlays";
			sheet.Cells[16+rowOffset,4].Value = "Fed'l Unliquidated Obligations";
			sheet.Cells[17+rowOffset,4].Value = "Fed'l Outlays & Unliquidated Obligations";
			sheet.Cells[18+rowOffset,4].Value = "Federal Funds to be Recovered";
			//---------------------------------------------------
			sheet.Cells[7+rowOffset,5].Value = Food[1];
			sheet.Cells[8+rowOffset,5].Value = Food[2];
			sheet.Cells[9+rowOffset,5].Value = Food[3];
			sheet.Cells[10+rowOffset,5].Value = Food[4];
			sheet.Cells[11+rowOffset,5].Value = Food[5];
			sheet.Cells[12+rowOffset,5].Value = Food[6];
			sheet.Cells[13+rowOffset,5].Value = Food[7];
			sheet.Cells[14+rowOffset,5].Value = Food[8];
			sheet.Cells[15+rowOffset,5].Value = Food[9];
			sheet.Cells[16+rowOffset,5].Value = Food[10];
			sheet.Cells[17+rowOffset,5].Value = Food[11];
			sheet.Cells[18+rowOffset,5].Value = Food[12];
			//---------------------------------------------------
			sheet.Cells[7+rowOffset,6].Value = NSA[1];
			sheet.Cells[8+rowOffset,6].Value = NSA[2];
			sheet.Cells[9+rowOffset,6].Value = NSA[3];
			sheet.Cells[10+rowOffset,6].Value = NSA[4];
			sheet.Cells[11+rowOffset,6].Value = NSA[5];
			sheet.Cells[12+rowOffset,6].Value = NSA[6];
			sheet.Cells[13+rowOffset,6].Value = NSA[7];
			sheet.Cells[14+rowOffset,6].Value = NSA[8];
			sheet.Cells[15+rowOffset,6].Value = NSA[9];
			sheet.Cells[16+rowOffset,6].Value = NSA[10];
			sheet.Cells[17+rowOffset,6].Value = NSA[11];
			sheet.Cells[18+rowOffset,6].Value = NSA[12];
			//---------------------------------------------------
			sheet.Cells[7+rowOffset,7].Value = Food[1] + NSA[1];
			sheet.Cells[8+rowOffset,7].Value = Food[2] + NSA[2];
			sheet.Cells[9+rowOffset,7].Value = Food[3] + NSA[3];
			sheet.Cells[10+rowOffset,7].Value = Food[4] + NSA[4];
			sheet.Cells[11+rowOffset,7].Value = Food[5] + NSA[5];
			sheet.Cells[12+rowOffset,7].Value = Food[6] + NSA[6];
			sheet.Cells[13+rowOffset,7].Value = Food[7] + NSA[7];
			sheet.Cells[14+rowOffset,7].Value = Food[8] + NSA[8];
			sheet.Cells[15+rowOffset,7].Value = Food[9] + NSA[9];
			sheet.Cells[16+rowOffset,7].Value = Food[10] + NSA[10];
			sheet.Cells[17+rowOffset,7].Value = Food[11] + NSA[11];
			sheet.Cells[18+rowOffset,7].Value = Food[12] + NSA[12];

//
////			if (isITO)
////			{
////				for (int i = 8; i <= 35; i++)
////					for (int j = 5; j <= 7; j++)
////						ITOTotal[i,j] += Convert.ToDouble(sheet.Cells[i,j].Value);
////			}
////			else
////			{
////				for (int i = 8; i <= 35; i++)
////					for (int j = 5; j <= 7; j++)
////						nonITOTotal[i,j] += Convert.ToDouble(sheet.Cells[i,j].Value);
////			}

			return true;
		}


		private void GenerateRegionTotals(string regionId, string regionName, string regionShortName, 
										  string reportDate, string reportTime)
		{
			DataSet ds = GetSubmission798Data(regionId, SQL_ITO_TOTAL);
			DataView dv = ds.Tables[0].DefaultView;
			string regionCaption = regionShortName + " Total - Indians Only";
			string worksheetName = regionShortName + " ITO";
			BindData(regionCaption, worksheetName, reportDate, reportTime, dv, SQL_ITO_TOTAL, 0);
			//----------------------------------------------------------------------------
			ds = GetSubmission798Data(regionId, SQL_NON_ITO_TOTAL);
			dv = ds.Tables[0].DefaultView;
			regionCaption = regionShortName + " Total - No Indians";
			worksheetName = regionShortName + " SA";
			BindData(regionCaption, worksheetName, reportDate, reportTime, dv, SQL_NON_ITO_TOTAL, 0);
			//----------------------------------------------------------------------------
			ds = GetSubmission798Data(regionId, SQL_TOTAL);
			dv = ds.Tables[0].DefaultView;
			regionCaption = "Region:  " + regionName ;
			worksheetName = regionShortName + " Total";
			BindData(regionCaption, worksheetName, reportDate, reportTime, dv, SQL_TOTAL, 0);
		}

		
		private void GenerateUSTotals(string reportDate, string reportTime)
		{
			DataSet ds = GetSubmission798Data("ALL", SQL_ITO_TOTAL);
			DataView dv = ds.Tables[0].DefaultView;
			BindData("National Total - Indians Only", "U.S. ITO", reportDate, reportTime, dv, SQL_ITO_TOTAL, 0);
			//----------------------------------------------------------------------------
			ds = GetSubmission798Data("ALL", SQL_NON_ITO_TOTAL);
			dv = ds.Tables[0].DefaultView;
			BindData("National Total - No Indians", "U.S. SA", reportDate, reportTime, dv, SQL_NON_ITO_TOTAL, 0);
			//----------------------------------------------------------------------------
			ds = GetSubmission798Data("ALL", SQL_TOTAL);
			dv = ds.Tables[0].DefaultView;
			BindData("National Total", "U.S. Total", reportDate, reportTime, dv, SQL_TOTAL, 0);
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
			 * Clear the footnote section which starts on row 41
			 */
			for (int i=7; i<=44; i++)
				for (int j=1; j<=7; j++)
					sheet.Cells[i,j].Value = "";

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