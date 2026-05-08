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

	public class NdbSNAR081R1 : NdbReport {
		protected string[] timeArray;
		protected string[] projectArray;
		int reportYear, monthCount;
		string CYMonthStart, CYMonthEnd, FYHeader;
		string reportDate, reportTime;
		ArrayList SAArray = new ArrayList();
		ArrayList ROArray = new ArrayList();
		ArrayList worksheetNameArray = new ArrayList();

		const int SQL_INDV_SA_RO = 0;
		const int SQL_ROAP_TOTAL = 1;
		const int SQL_SA_TOTAL = 2;
		const int SQL_TOTAL = 3;


		public NdbSNAR081R1() 
		{
			this.ReportName = "SNAR081R1";
		}

		public override SAExcelApplication GenerateWorkBook() {
			DataView dv, dvTM;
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
				string cutoff = lookup.GetReportCutOffTime("SNAR081R1", NdbConstant.DB_ANALYSIS).ToString();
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
			FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU " + CYMonthEnd.Substring(4,2) + "/" + CYMonthEnd.Substring(0,4);


			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR081R1.xlsx", false);

			reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");

			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			if (locationStr == "X")
			{
				/******************************************
				 * ALL - include States, Regions, and US
				 *****************************************/
				DataSet dsState, ds, dsTM;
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

					ds = GetSubmission418Data(regionId, SQL_INDV_SA_RO);
					dsTM = GetTMeasure04Data(regionId, SQL_INDV_SA_RO);
					CategorizeAgencyId(ds);
					for (int i = 0; i < SAArray.Count; i++)
					{
						worksheetName = GetStateAbbr(dsState, SAArray[i].ToString().Substring(0,2));
						ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
						dv = ds.Tables[0].DefaultView;
						dsTM.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
						dvTM = dsTM.Tables[0].DefaultView;
						BindData(regionLabel, worksheetName, reportDate, reportTime, dv, dvTM, SQL_INDV_SA_RO);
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
				emptyRegion = "National Totals";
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

				DataSet ds = GetSubmission418Data(locationStr, SQL_INDV_SA_RO);
				DataSet dsTM = GetTMeasure04Data(locationStr, SQL_INDV_SA_RO);
				CategorizeAgencyId(ds);
				for (int i = 0; i < SAArray.Count; i++)
				{
					worksheetName = GetStateAbbr(dsState, SAArray[i].ToString().Substring(0,2));
					ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dv = ds.Tables[0].DefaultView;
					dsTM.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dvTM = dsTM.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, dv, dvTM, SQL_INDV_SA_RO);
				}

				GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);

				GenerateUSTotals(reportDate, reportTime);
			}
			else if (Convert.ToInt32(locationStr) > 0) 
			{
				/**********
				 * State
				 *********/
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

				DataSet ds = GetSubmission418Data(locationStr, SQL_INDV_SA_RO);
				DataSet dsTM = GetTMeasure04Data(locationStr, SQL_INDV_SA_RO);
				CategorizeAgencyId(ds);
				for (int i = 0; i < SAArray.Count; i++)
				{
					ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dv = ds.Tables[0].DefaultView;
					dsTM.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dvTM = dsTM.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, dv, dvTM, SQL_INDV_SA_RO);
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
					if ((i > 0) && (worksheetNameArray[i-1].ToString().IndexOf(worksheetNameArray[i].ToString()) >= 0))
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
				sheet.Cells[3,4].Value = FYHeader;
				sheet.Cells[1,15].Value = reportDate;
				sheet.Cells[2,15].Value = reportTime;
				for (int row=9; row<=17; row++)
					for (int col=1; col<=14; col++)
					{
						sheet.Cells[row, col].ClearContents();
					}
				for (int row=21; row<=36; row++)
					for (int col=1; col<=14; col++)
					{
						sheet.Cells[row, col].ClearContents();
					}
				for (int row=41; row<=51; row++)
					for (int col=1; col<=14; col++)
					{
						sheet.Cells[row, col].ClearContents();
					}
				sheet.Cells[7,1].Value = "July " + reportYear;
				sheet.Cells.MergeCells(11,1,1,3);
				sheet.Cells[11,1].Value = "  No data found for the selected criteria";
				sheet.Cells[11,1].Format.Font.Bold = 1;
				sheet.Cells[11,1].Format.WrapText = 0;

				sheet.PageSetup.HeaderMargin = 0.25;
				sheet.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only.  Not Authorized For Release.";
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
					sheet.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only.  Not Authorized For Release.";
					sheet.PageSetup.LeftFooter = FOOTER_LEFT;
					sheet.PageSetup.CenterFooter = FOOTER_CENTER;
					//sheet.PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
				}
			}

			return xlApp;
		}

		
		private DataSet GetSubmission418Data(string location, int sqlType)
		{
//			StringBuilder sql = new StringBuilder(@"
//					DECLARE @MaxRevision TABLE
//						(AgencyId varchar(10), ForCYMonth int, OnCYMonth int, SubmissionTypeId varchar(10), Revision int, SubmissionTypeWeight int)
//					INSERT INTO @MaxRevision
//				    SELECT S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId, MAX(S2.Revision) AS Revision, ST.SubmissionTypeWeight
//				    FROM TSubmission418 S2 
//                         INNER JOIN
//				         (SELECT S3.AgencyId, S3.ForCYMonth, MAX(OnCYMonth) AS OnCYMonth
//                          FROM TSubmission418 S3
//                          INNER JOIN
//                          (SELECT APFW.AgencyId 
//                           FROM TAgency_Program_FormWhen APFW 
//                                INNER JOIN TAgency A 
//                                           ON APFW.AgencyId = A.AgencyId
//				                           AND APFW.FormId = '418' 
//                                           AND APFW.ProgramId = 'CN' 
//				                           AND APFW.CYMonthStart <= $CYMonthEnd$
//									       AND APFW.CYMonthEnd >= $CYMonthStart$
//				                 INNER JOIN TState S 
//                                           ON A.StateId = S.StateId 
//                                           $LocationSQL$
//                           $TotalAgencyIdFilter$
//                          ) S4 ON S3.AgencyId = S4.AgencyId
//                          WHERE S3.ForCYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
//                          GROUP BY S3.AgencyId, S3.ForCYMonth
//				         ) S5 ON S2.AgencyId = S5.AgencyId 
//                              AND S2.ForCYMonth = S5.ForCYMonth
//                              AND S2.OnCYMonth = S5.OnCYMonth
//					INNER JOIN TSubmissionType ST
//							   ON ST.SubmissionTypeId = S2.SubmissionTypeId
//				    GROUP BY S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId, ST.SubmissionTypeWeight
//                    ORDER BY S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, ST.SubmissionTypeWeight DESC
//
//					DECLARE @AgencyId varchar(10), @NextAgencyId varchar(10)
//					DECLARE @ForCYMonth int, @NextForCYMonth int
//					SET @AgencyId = '';
//					SET @ForCYMonth = 0;
//
//					DECLARE maxrevision_cursor CURSOR FOR SELECT AgencyId, ForCYMonth FROM @MaxRevision
//					OPEN maxrevision_cursor
//					FETCH NEXT FROM maxrevision_cursor INTO @NextAgencyId, @NextForCYMonth
//					WHILE @@FETCH_STATUS = 0
//					BEGIN
//						IF @AgencyId = @NextAgencyId AND @ForCYMonth = @NextForCYMonth
//						BEGIN
//							DELETE @MaxRevision
//							WHERE CURRENT of maxrevision_cursor
//						END
// 						SET @AgencyId = @NextAgencyId
//						SET @ForCYMonth = @NextForCYMonth
//						FETCH NEXT FROM maxrevision_cursor INTO @NextAgencyId, @NextForCYMonth
//					END
//					CLOSE maxrevision_cursor
//					DEALLOCATE maxrevision_cursor	
//
//					SELECT $Columns$
//				    FROM @MaxRevision S6 LEFT JOIN TSubmission418 S1
//						 ON S1.AgencyId = S6.AgencyId 
//                         AND S1.ForCYMonth = S6.ForCYMonth 
//				         AND S1.OnCYMonth = S6.OnCYMonth 
//						 AND S1.SubmissionTypeId = S6.SubmissionTypeId
//                         AND S1.Revision = S6.Revision
//                    LEFT JOIN TSubmissionData418 SD ON S1.SubmissionId = SD.SubmissionId
//                    LEFT JOIN TAgency A ON S1.AgencyId = A.AgencyId
//                    LEFT JOIN TState S ON A.StateId = S.StateId
//                    LEFT JOIN TLetterOfCredit LOC ON A.AgencyId = LOC.AgencyId
//                                                   AND LOC.ProgramId = 'CN'
//                                                   AND S6.ForCYMonth BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd
//					$TotalGroupBy$
//                    $OrderBy$
//			");
			StringBuilder sql = new StringBuilder(@"
					DECLARE @TESubmission TABLE
					(
					SubmissionId DECIMAL(14,0),
					AgencyId VARCHAR(10),
					FormId VARCHAR(10),
					Version INT,
					ProgramId VARCHAR(12),
					SubmissionTypeId VARCHAR(10),
					ForCYMonth INT,
					OnCYMonth INT,
					Revision INT,
					SignDate SMALLDATETIME,
					StampDate SMALLDATETIME,
					ProcessDate SMALLDATETIME,
					LastUpdateUserId VARCHAR(110),
					StatusId VARCHAR(4),
					Note VARCHAR(2000),
					UpdateDateTime DATETIME,
					JournalId int
					)


					INSERT INTO @TESubmission
					SELECT SUB.* 
					FROM TSubmission418 SUB
						 INNER JOIN TAgency A
									ON SUB.AgencyId = A.AgencyId
									AND SUB.ProgramId = 'CN'
									AND SUB.ForCYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
						 INNER JOIN TState S
									ON A.StateId = S.StateId
									$LocationSQL$
					UNION ALL
					SELECT SE.* 
					FROM TSubmissionEstimate SE
						 INNER JOIN TAgency A
									ON SE.AgencyId = A.AgencyId
									AND SE.FormId = '418'
									AND SE.ProgramId = 'CN'
									AND SE.ForCYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
						 INNER JOIN TState S
									ON A.StateId = S.StateId
									$LocationSQL$


					DECLARE @TMaxRevision TABLE 
							(SubmissionId DECIMAL, AgencyId VARCHAR(10), 
							 ForCYMonth INT, OnCYMonth INT, 
							 SubmissionTypeId VARCHAR(10), SubmissionTypeWeight INT,
						     Revision INT, Version INT)
					

					INSERT INTO @TMaxRevision
                           (AgencyId, ForCYMonth, OnCYMonth, SubmissionTypeId, SubmissionTypeWeight, Revision)
					SELECT T1.AgencyId, T1.ForCYMonth, T1.OnCYMonth, T7.SubmissionTypeId,
                           T7.SubmissionTypeWeight, MAX(Revision) AS MaxRevision
					FROM @TESubmission T1
						 INNER JOIN
						      (SELECT T2.AgencyId, T2.ForCYMonth, T2.OnCYMonth,
								      MAX(T3.SubmissionTypeWeight) MaxSubmissionTypeWeight
							   FROM @TESubmission T2
								    INNER JOIN TSubmissionType T3
									           ON T2.SubmissionTypeId = T3.SubmissionTypeId
									INNER JOIN
										 (SELECT AgencyId, ForCYMonth, MAX(OnCYMonth) MaxOnCYMonth
										  FROM @TESubmission T4
										  WHERE AgencyId IN
												(SELECT APFW.AgencyId
												 FROM TAgency_Program_FormWhen APFW
												      INNER JOIN TAgency A 
																 ON APFW.AgencyId = A.AgencyId
																 AND APFW.FormId = '418'
																 AND APFW.ProgramId = 'CN'
																 AND APFW.CYMonthStart <= $CYMonthEnd$
																 AND APFW.CYMonthEnd >= $CYMonthStart$
													  INNER JOIN TState S 
																 ON A.StateId = S.StateId
																 $LocationSQL$
												 $TotalAgencyIdFilter$
												)
										  AND ForCYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
										  AND FormId = '418'
										  AND (StatusId = 'P' OR StatusId IS NULL)
										  GROUP BY AgencyId, ForCYMonth
										 ) T5
										 ON T2.AgencyId = T5.AgencyId
										 AND T2.ForCYMonth = T5.ForCYMonth
										 AND T2.OnCYMonth = T5.MaxOnCYMonth
							   WHERE T2.FormId = '418'
							         AND (T2.StatusId = 'P' OR T2.StatusId IS NULL)
							   GROUP BY T2.AgencyId, T2.ForCYMonth, T2.OnCYMonth
							  ) T6
								ON T1.AgencyId = T6.AgencyId
								AND T1.ForCYMonth = T6.ForCYMonth
								AND T1.OnCYMonth = T6.OnCYMonth
						 INNER JOIN TSubmissionType T7
								    ON T1.SubmissionTypeId = T7.SubmissionTypeId
									AND T7.SubmissionTypeWeight = T6.MaxSubmissionTypeWeight
									AND T7.SubmissionTypeId NOT IN ('45D','A','CLOSESAE','CM','CQ','INITIAL','SA')
					WHERE T1.FormId = '418'
					      AND (T1.StatusId = 'P' OR T1.StatusId IS NULL)
					GROUP BY T1.AgencyId, T1.ForCYMonth, T1.OnCYMonth, T7.SubmissionTypeId, T7.SubmissionTypeWeight
					ORDER BY T1.AgencyId, T1.ForCYMonth, T1.OnCYMonth


					UPDATE @TMaxRevision
					SET SubmissionId = T1.SubmissionId,
					    Version = T1.Version
					FROM @TMaxRevision TM INNER JOIN @TESubmission T1
						 ON T1.AgencyId = TM.AgencyId
						 AND T1.ForCYMonth = TM.ForCYMonth
						 AND T1.OnCYMonth = TM.OnCYMonth
						 AND T1.SubmissionTypeId = TM.SubmissionTypeId
						 AND T1.Revision = TM.Revision
						 AND T1.FormId = '418'
						 AND (T1.StatusId = 'P' OR T1.StatusId IS NULL)

					SELECT $Columns$
				    FROM @TMaxRevision S1
                    LEFT JOIN TSubmissionData418 SD ON S1.SubmissionId = SD.SubmissionId
                    INNER JOIN TAgency A ON S1.AgencyId = A.AgencyId
                    INNER JOIN TState S ON A.StateId = S.StateId
                    LEFT JOIN TLetterOfCredit LOC ON A.AgencyId = LOC.AgencyId
                                                  AND LOC.ProgramId = 'CN'
                                                  AND S1.ForCYMonth BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd
					$TotalGroupBy$
                    $OrderBy$
			");


			if (location == "ALL")
			{
				switch(sqlType)
				{
					case SQL_INDV_SA_RO:	sql.Replace("$Columns$", "LOC.LetterOfCreditNumber, S.Name AS StateName, S1.AgencyId, A.Name AS AgencyName, S1.ForCYMonth, S1.SubmissionTypeId, S1.Revision, SD.FormCellId, SD.CellValue");
											sql.Replace("$LocationSQL$", "");
											sql.Replace("$TotalAgencyIdFilter$", "");
											sql.Replace("$TotalGroupBy$", "");
											sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S1.ForCYMonth, SD.FormCellId");
											break;
					case SQL_ROAP_TOTAL:	sql.Replace("$Columns$", "S1.ForCYMonth, SD.FormCellId, SUM(SD.CellValue)");
											sql.Replace("$LocationSQL$", "");
											sql.Replace("$TotalAgencyIdFilter$", "WHERE APFW.AgencyId LIKE '__943%'");
											sql.Replace("$TotalGroupBy$", "GROUP BY S1.ForCYMonth, SD.FormCellId");
											sql.Replace("$OrderBy$", "ORDER BY S1.ForCYMonth, SD.FormCellId");
											break;
					case SQL_SA_TOTAL:		sql.Replace("$Columns$", "S1.ForCYMonth, SD.FormCellId, SUM(SD.CellValue)");
											sql.Replace("$LocationSQL$", "");
											sql.Replace("$TotalAgencyIdFilter$", "WHERE APFW.AgencyId NOT LIKE '__943%'");
											sql.Replace("$TotalGroupBy$", "GROUP BY S1.ForCYMonth, SD.FormCellId");
											sql.Replace("$OrderBy$", "ORDER BY S1.ForCYMonth, SD.FormCellId");
											break;
					case SQL_TOTAL:			sql.Replace("$Columns$", "S1.ForCYMonth, SD.FormCellId, SUM(SD.CellValue)");
											sql.Replace("$LocationSQL$", "");
											sql.Replace("$TotalAgencyIdFilter$", "");
											sql.Replace("$TotalGroupBy$", "GROUP BY S1.ForCYMonth, SD.FormCellId");
											sql.Replace("$OrderBy$", "ORDER BY S1.ForCYMonth, SD.FormCellId");
											break;
				}
			}
			else if (Convert.ToInt32(location) < 0)	//Region
			{
				switch(sqlType)
				{
					case SQL_INDV_SA_RO:	sql.Replace("$Columns$", "LOC.LetterOfCreditNumber, S.Name AS StateName, S1.AgencyId, A.Name AS AgencyName, S1.ForCYMonth, S1.SubmissionTypeId, S1.Revision, SD.FormCellId, SD.CellValue");
											sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
											sql.Replace("$TotalAgencyIdFilter$", "");
											sql.Replace("$TotalGroupBy$", "");
											sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S1.ForCYMonth, SD.FormCellId");
											break;
					case SQL_ROAP_TOTAL:	sql.Replace("$Columns$", "S1.ForCYMonth, SD.FormCellId, SUM(SD.CellValue)");
											sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
											sql.Replace("$TotalAgencyIdFilter$", "WHERE APFW.AgencyId LIKE '__943%'");
											sql.Replace("$TotalGroupBy$", "GROUP BY S1.ForCYMonth, SD.FormCellId");
											sql.Replace("$OrderBy$", "ORDER BY S1.ForCYMonth, SD.FormCellId");
											break;
					case SQL_SA_TOTAL:		sql.Replace("$Columns$", "S1.ForCYMonth, SD.FormCellId, SUM(SD.CellValue)");
											sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
											sql.Replace("$TotalAgencyIdFilter$", "WHERE APFW.AgencyId NOT LIKE '__943%'");
											sql.Replace("$TotalGroupBy$", "GROUP BY S1.ForCYMonth, SD.FormCellId");
											sql.Replace("$OrderBy$", "ORDER BY S1.ForCYMonth, SD.FormCellId");
											break;
					case SQL_TOTAL:			
											sql.Replace("$Columns$", "S1.ForCYMonth, SD.FormCellId, SUM(SD.CellValue)");
											sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
											sql.Replace("$TotalAgencyIdFilter$", "");
											sql.Replace("$TotalGroupBy$", "GROUP BY S1.ForCYMonth, SD.FormCellId");
											sql.Replace("$OrderBy$", "ORDER BY S1.ForCYMonth, SD.FormCellId");
											break;
				}
			}
			else	//State
			{
				sql.Replace("$Columns$", "LOC.LetterOfCreditNumber, S.Name AS StateName, S1.AgencyId, A.Name AS AgencyName, S1.ForCYMonth, S1.SubmissionTypeId, S1.Revision, SD.FormCellId, SD.CellValue");
				sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
				sql.Replace("$TotalAgencyIdFilter$", "");
				sql.Replace("$TotalGroupBy$", "");
				sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S1.ForCYMonth, SD.FormCellId");
			}
			sql.Replace("$CYMonthStart$", CYMonthStart);
			sql.Replace("$CYMonthEnd$", CYMonthEnd);

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}                 


		private DataSet GetTMeasure04Data(string location, int sqlType)
		{
			StringBuilder sql = new StringBuilder(@"
					SELECT $Columns$
				    FROM $DB$..TMeasure004
                    WHERE ElementId IN (4709,4902)
                    AND CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
                    AND ProgramId = 'CN'
					$LocationSQL$
					$TotalAgencyIdFilter$
					$TotalGroupBy$
                    $OrderBy$
			");


			if (location == "ALL")
			{
				switch(sqlType)
				{
					case SQL_INDV_SA_RO:	sql.Replace("$Columns$", "ElementId, AgencyId, CYMonth, CellValue, CASE WHEN CAST(IsSystemEstimate AS INT) > 0 THEN '3/' ELSE NULL END");
											sql.Replace("$LocationSQL$", "");
											sql.Replace("$TotalAgencyIdFilter$", "");
											sql.Replace("$TotalGroupBy$", "");
											sql.Replace("$OrderBy$", "ORDER BY ElementId, AgencyId, CYMonth");
											break;
					case SQL_ROAP_TOTAL:	sql.Replace("$Columns$", "ElementId, NULL AS AgencyId, CYMonth, SUM(CellValue), CASE WHEN SUM(CAST(IsSystemEstimate AS INT)) > 0 THEN '3/' ELSE NULL END");
											sql.Replace("$LocationSQL$", "");
											sql.Replace("$TotalAgencyIdFilter$", "AND AgencyId LIKE '__943%'");
											sql.Replace("$TotalGroupBy$", "GROUP BY ElementId, CYMonth");
											sql.Replace("$OrderBy$", "ORDER BY ElementId, CYMonth");
											break;
					case SQL_SA_TOTAL:		sql.Replace("$Columns$", "ElementId, NULL AS AgencyId, CYMonth, SUM(CellValue), CASE WHEN SUM(CAST(IsSystemEstimate AS INT)) > 0 THEN '3/' ELSE NULL END");
											sql.Replace("$LocationSQL$", "");
											sql.Replace("$TotalAgencyIdFilter$", "AND AgencyId NOT LIKE '__943%'");
											sql.Replace("$TotalGroupBy$", "GROUP BY ElementId, CYMonth");
											sql.Replace("$OrderBy$", "ORDER BY ElementId, CYMonth");
											break;
					case SQL_TOTAL:			sql.Replace("$Columns$", "ElementId, NULL AS AgencyId, CYMonth, SUM(CellValue), CASE WHEN SUM(CAST(IsSystemEstimate AS INT)) > 0 THEN '3/' ELSE NULL END");
											sql.Replace("$LocationSQL$", "");
											sql.Replace("$TotalAgencyIdFilter$", "");
											sql.Replace("$TotalGroupBy$", "GROUP BY ElementId, CYMonth");
											sql.Replace("$OrderBy$", "ORDER BY ElementId, CYMonth");
											break;
				}
			}
			else if (Convert.ToInt32(location) < 0)	//Region
			{
				switch(sqlType)
				{
					case SQL_INDV_SA_RO:	sql.Replace("$Columns$", "ElementId, AgencyId, CYMonth, CellValue, CASE WHEN CAST(IsSystemEstimate AS INT) > 0 THEN '3/' ELSE NULL END");
											sql.Replace("$LocationSQL$", " AND RegionId = " + location.ToString());
											sql.Replace("$TotalAgencyIdFilter$", "");
											sql.Replace("$TotalGroupBy$", "");
											sql.Replace("$OrderBy$", "ORDER BY ElementId, AgencyId, CYMonth");
											break;
					case SQL_ROAP_TOTAL:	sql.Replace("$Columns$", "ElementId, NULL AS AgencyId, CYMonth, SUM(CellValue), CASE WHEN SUM(CAST(IsSystemEstimate AS INT)) > 0 THEN '3/' ELSE NULL END");
											sql.Replace("$LocationSQL$", " AND RegionId = " + location.ToString());
											sql.Replace("$TotalAgencyIdFilter$", " AND AgencyId LIKE '__943%'");
											sql.Replace("$TotalGroupBy$", "GROUP BY ElementId, CYMonth");
											sql.Replace("$OrderBy$", "ORDER BY ElementId, CYMonth");
											break;
					case SQL_SA_TOTAL:		sql.Replace("$Columns$", "ElementId, NULL AS AgencyId, CYMonth, SUM(CellValue), CASE WHEN SUM(CAST(IsSystemEstimate AS INT)) > 0 THEN '3/' ELSE NULL END");
											sql.Replace("$LocationSQL$", " AND RegionId = " + location.ToString());
											sql.Replace("$TotalAgencyIdFilter$", " AND AgencyId NOT LIKE '__943%'");
											sql.Replace("$TotalGroupBy$", "GROUP BY ElementId, CYMonth");
											sql.Replace("$OrderBy$", "ORDER BY ElementId, CYMonth");
											break;
					case SQL_TOTAL:			sql.Replace("$Columns$", "ElementId, NULL AS AgencyId, CYMonth, SUM(CellValue), CASE WHEN SUM(CAST(IsSystemEstimate AS INT)) > 0 THEN '3/' ELSE NULL END");
											sql.Replace("$LocationSQL$", " AND RegionId = " + location.ToString());
											sql.Replace("$TotalAgencyIdFilter$", "");
											sql.Replace("$TotalGroupBy$", "GROUP BY ElementId, CYMonth");
											sql.Replace("$OrderBy$", "ORDER BY ElementId, CYMonth");
											break;
				}
			}
			else	//State
			{
				sql.Replace("$Columns$", "ElementId, AgencyId, CYMonth, CellValue, CASE WHEN CAST(IsSystemEstimate AS INT) > 0 THEN '3/' ELSE NULL END");
				sql.Replace("$LocationSQL$", " AND StateId = " + location.ToString());
				sql.Replace("$TotalAgencyIdFilter$", "");
				sql.Replace("$TotalGroupBy$", "");
				sql.Replace("$OrderBy$", "ORDER BY ElementId, CYMonth");
			}
			sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sql.Replace("$CYMonthStart$", CYMonthStart);
			sql.Replace("$CYMonthEnd$", CYMonthEnd);

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}                 


		private void CategorizeAgencyId (DataSet ds)
		{
			DataTable dt = ds.Tables[0];
			string agencyId;

			SAArray.Clear();

			for (int i = 0; i < dt.Rows.Count; i++)
			{
				agencyId = dt.Rows[i][2].ToString().Trim();
				if (!SAArray.Contains(agencyId))
					SAArray.Add(agencyId);
			}
		}


		private bool BindData(string region, string worksheetName,
							  string reportDate, string reportTime,
							  DataView dv, DataView dvTM,
			                  int sqlType)
		{
			SAWorksheet sheet;
			int colForCYMonth = 0, colSubmissionTypeId=0, colRevision=0, colFormCellId, colCellValue;
			string LOC = "", agencyId = " ", stateName = "", formCellId;
			string[] monthAbbrv = new string[] {"OCT","NOV","DEC","JAN","FEB","MAR",
												"APR","MAY","JUN","JUL","AUG","SEP"};

			worksheetNameArray.Add(worksheetName);
			sheet = createOneSheet();

			if (sqlType == SQL_INDV_SA_RO)
			{
				foreach (DataRowView row in dv)
				{
					LOC = "LOC:  " + row[0].ToString();
					agencyId = row[2].ToString();
					if (agencyId.Substring(2,3) == "943")
						stateName = "State:  RO " + row[1].ToString();
					else									
						stateName = "State:  SA " + row[1].ToString();
					agencyId = "Agency:  " + agencyId;

					break;
				}

				colForCYMonth = 4;
				colSubmissionTypeId = 5;
				colRevision = 6;
				colFormCellId = 7;
				colCellValue = 8;

				sheet.Cells[47,1].Value = "Status Codes:  30 = 30-Day FNS-418;  60 = 60-Day;  90 = 90-Day;  * = Estimated;  R## = Revised 90-Day;  CO = Closeout;  CO## = Revised Closeout";
			}
			else  
			{
				colForCYMonth = 0;
				colFormCellId = 1;
				colCellValue = 2;

				switch(sqlType)
				{
					case SQL_ROAP_TOTAL:		stateName = "ROAP Totals"; 
												break;
					case SQL_SA_TOTAL:			stateName = "SA Totals";   
												break;
					case SQL_TOTAL:				stateName = "Combined Totals";
												break;
				}

				LOC = "";
				agencyId = "";

				//Do not display Status Code footnote on regional or national total worksheet
				sheet.Cells[47,1].Value = "";
			}


			// Report Header
			sheet.Cells[2,1].Value = region;
			sheet.Cells[3,1].Value = stateName;
			sheet.Cells[3,4].Value = FYHeader;
			sheet.Cells[1,15].Value = reportDate;
			sheet.Cells[2,15].Value = reportTime;
			sheet.Cells[3,15].Value = agencyId;
			sheet.Cells[7,1].Value = "July " + reportYear;

			for (int i=0; i<monthCount; i++)
			{
				sheet.Cells[23+i,1].Value = monthAbbrv[i];
			}

			int month, rowOffset;
			string submissionTypeId, revision, status = "";
			/*
			 * TotalMeals[0,,] ==> Self Prep/Rural
			 * TotalMeals[1,,] ==> Other Sites
			 * TotalMeals[,0,] ==> Breakfasts
			 * TotalMeals[,1,] ==> Lunches
			 * TotalMeals[,2,] ==> Suppers
			 * TotalMeals[,3,] ==> Supplements
			 * TotalMeals[,4,] ==> Actual
			 * TotalMeals[,5,] ==> Total
			 * TotalMeals[,,0-11] ==> October through September
			 */
			Double[,,] TotalMeals = new Double[2,6,12];	
			foreach (DataRowView row in dv)
			{
				month = Convert.ToInt32(row[colForCYMonth].ToString().Substring(4));
				if (month >= 10)
					rowOffset = month - 10;
				else
					rowOffset = month + 2;

				submissionTypeId = row[colSubmissionTypeId].ToString();
				revision = Convert.ToInt32(row[colRevision]).ToString("00");
				switch (submissionTypeId)
				{
					case "30D":			status = "30";
										break;
					case "60D":			status = "60";
										break;
					case "90D":			if (revision != "00")
											status = "R" + revision;
										else
											status = "90";
										break;
					case "CLOSE":		if (revision != "00")
											status = "CO" + revision;
										else
											status = "CO";
										break;
					case "ESTIMATE":	status = "*";
										break;
				}
				sheet.Cells[23+rowOffset,2].Value = status;

				formCellId = row[colFormCellId].ToString();
				if (formCellId != "")
				{
					switch(formCellId.Substring(11).Trim())
					{
						case "7.A":		TotalMeals[0,0,rowOffset] = Convert.ToDouble(row[colCellValue]); 
										TotalMeals[0,5,rowOffset] += TotalMeals[0,0,rowOffset];
										break;
						case "7.B":		TotalMeals[1,0,rowOffset] = Convert.ToDouble(row[colCellValue]); 
										TotalMeals[1,5,rowOffset] += TotalMeals[1,0,rowOffset];
										break;
						case "10.A":	TotalMeals[0,1,rowOffset] = Convert.ToDouble(row[colCellValue]); 
										TotalMeals[0,5,rowOffset] += TotalMeals[0,1,rowOffset];
										break;
						case "10.B":	TotalMeals[1,1,rowOffset] = Convert.ToDouble(row[colCellValue]); 
										TotalMeals[1,5,rowOffset] += TotalMeals[1,1,rowOffset];
										break;
						case "13.A":	TotalMeals[0,2,rowOffset] = Convert.ToDouble(row[colCellValue]); 
										TotalMeals[0,5,rowOffset] += TotalMeals[0,2,rowOffset];
										break;
						case "13.B":	TotalMeals[1,2,rowOffset] = Convert.ToDouble(row[colCellValue]); 
										TotalMeals[1,5,rowOffset] += TotalMeals[1,2,rowOffset];
										break;
						case "16.A":	TotalMeals[0,3,rowOffset] = Convert.ToDouble(row[colCellValue]); 
										TotalMeals[0,5,rowOffset] += TotalMeals[0,3,rowOffset];
										break;
						case "16.B":	TotalMeals[1,3,rowOffset] = Convert.ToDouble(row[colCellValue]); 
										TotalMeals[1,5,rowOffset] += TotalMeals[1,3,rowOffset];
										break;
						case "17.A":	TotalMeals[0,4,rowOffset] = Convert.ToDouble(row[colCellValue]); 
										break;
						case "17.B":	TotalMeals[1,4,rowOffset] = Convert.ToDouble(row[colCellValue]); 
										break;
						/*
						 * 19.A and 19.B are NOT estimated like rows 7, 10, 13, and 16 are.
						 * Calculate 19.A and 19.B total values from rows 7, 10, 13, and 16.
						 */
//						case "19.A":	TotalMeals[0,5,rowOffset] = Convert.ToDouble(row[colCellValue]); 
//										break;
//						case "19.B":	TotalMeals[1,5,rowOffset] = Convert.ToDouble(row[colCellValue]); 
//										break;
						case "30.A":	sheet.Cells[11,3].Value = Convert.ToDouble(row[colCellValue]);
										break;
						case "30.B":	sheet.Cells[12,3].Value = Convert.ToDouble(row[colCellValue]);
										break;
						case "30.C":	sheet.Cells[13,3].Value = Convert.ToDouble(row[colCellValue]);
										break;
						case "30.D":	sheet.Cells[14,3].Value = Convert.ToDouble(row[colCellValue]);
										break;
						case "30.E":	sheet.Cells[15,3].Value = Convert.ToDouble(row[colCellValue]);
										break;
						case "31.A":	sheet.Cells[11,5].Value = Convert.ToDouble(row[colCellValue]);
										break;
						case "31.B":	sheet.Cells[12,5].Value = Convert.ToDouble(row[colCellValue]);
										break;
						case "31.C":	sheet.Cells[13,5].Value = Convert.ToDouble(row[colCellValue]);
										break;
						case "31.D":	sheet.Cells[14,5].Value = Convert.ToDouble(row[colCellValue]);
										break;
						case "31.E":	sheet.Cells[15,5].Value = Convert.ToDouble(row[colCellValue]);
										break;
						case "32.E":	sheet.Cells[15,9].Value = Convert.ToDouble(row[colCellValue]);
										break;
						case "33.A":	sheet.Cells[11,7].Value = Convert.ToDouble(row[colCellValue]);
										break;
						case "33.B":	sheet.Cells[12,7].Value = Convert.ToDouble(row[colCellValue]);
										break;
						case "33.C":	sheet.Cells[13,7].Value = Convert.ToDouble(row[colCellValue]);
										break;
						case "33.D":	sheet.Cells[14,7].Value = Convert.ToDouble(row[colCellValue]);
										break;
						case "33.E":	sheet.Cells[15,7].Value = Convert.ToDouble(row[colCellValue]);
										break;
					}
				}
			}

			/*
			 * Populate data in the Total Meals Served All Sponsors Types section
			 */
			Double actualTotal, totalTotal, actualTotalSum = 0, totalTotalSum = 0;
			Double[,] YTDTotal = new Double[2,5];
            for (int i=0; i<monthCount; i++)
            {
                sheet.Cells[23+i,3].Value = TotalMeals[0,0,i] + TotalMeals[1,0,i];
                sheet.Cells[23+i,5].Value = TotalMeals[0,1,i] + TotalMeals[1,1,i];
                sheet.Cells[23+i,7].Value = TotalMeals[0,2,i] + TotalMeals[1,2,i];
                sheet.Cells[23+i,9].Value = TotalMeals[0,3,i] + TotalMeals[1,3,i];
                actualTotal = TotalMeals[0,4,i] + TotalMeals[1,4,i];
                totalTotal = TotalMeals[0,5,i] + TotalMeals[1,5,i];
                actualTotalSum += actualTotal;
                totalTotalSum += totalTotal;
                sheet.Cells[23+i,11].Value = totalTotal;
/*
 * CER # 1274 
 * The Total Meals Percent Actual column is removed as requested by Johanna Eckley
 */
//				if (totalTotal == 0)
//				{
////					/*
////					 * If status code is blank or * (for estimated), show
////					 * 0 in the Total Meals Percent Actual column.
////					 */
////					if ((sheet.Cells[23+i,2].Value.ToString() == "") ||
////						(sheet.Cells[23+i,2].Value.ToString() == "*"))
////						sheet.Cells[23+i,13].Value = "0";
////					else
////						sheet.Cells[23+i,13].Value = "1";
//					/*
//					 * Per discussion with Alan Rich on 08/05/2005, show 0% in the
//					 * Total Meals Percent Actual column if totalTotal is zero.  
//					 * Mainframe reports show 0% or 100% in an inconsistent manner.
//					 */
//					sheet.Cells[23+i,13].Value = "0";
//				}
//				else
//					sheet.Cells[23+i,13].Value = actualTotal / totalTotal;

                YTDTotal[0, 0] += TotalMeals[0, 0, i];	//YTD Self Prep/Rural Breakfasts Total
                YTDTotal[0, 1] += TotalMeals[0, 1, i];	//YTD Self Prep/Rural Lunches Total
                YTDTotal[0, 2] += TotalMeals[0, 2, i];	//YTD Self Prep/Rural Suppers Total
                YTDTotal[0, 3] += TotalMeals[0, 3, i];	//YTD Self Prep/Rural Supplements Total
                YTDTotal[0, 4] += TotalMeals[0, 5, i];	//YTD Self Prep/Rural Total Total
                YTDTotal[1, 0] += TotalMeals[1, 0, i];	//YTD Other Sites Breakfasts Total
                YTDTotal[1, 1] += TotalMeals[1, 1, i];	//YTD Other Sites Lunches Total
                YTDTotal[1, 2] += TotalMeals[1, 2, i];	//YTD Other Sites Suppers Total
                YTDTotal[1, 3] += TotalMeals[1, 3, i];	//YTD Other Sites Supplements Total
                YTDTotal[1, 4] += TotalMeals[1, 5, i];	//YTD Other Sites Total Total
			
            }
//			if (totalTotalSum == 0)
//				sheet.Cells[36,13].Value = "0";
//			else
//				sheet.Cells[36,13].Value = actualTotalSum / totalTotalSum;


            int rowIndex = 0, colIndex = 0;
            for (int i = 0; i < monthCount; i++)
            {
                sheet.Cells[23 + i, 13].Value = 0;
                sheet.Cells[23 + i, 14].Value = "";
                sheet.Cells[23 + i, 15].Value = 0;
                sheet.Cells[23 + i, 16].Value = "";
            }
            sheet.Cells[36, 14].Value = "";
            sheet.Cells[36, 16].Value = "";
            foreach (DataRowView dvTMRow in dvTM)
            {
                string elementId = dvTMRow[0].ToString();
                month = Convert.ToInt32(dvTMRow[2].ToString().Substring(4,2));
                if (elementId == "4902")
                    colIndex = 13;
                else if (elementId == "4709")
                    colIndex = 15;
                switch(month)
                {
                    case 10:	rowIndex = 23; break;
                    case 11:	rowIndex = 24; break;
                    case 12:	rowIndex = 25; break;
                    case 1:		rowIndex = 26; break;
                    case 2:		rowIndex = 27; break;
                    case 3:		rowIndex = 28; break;
                    case 4:		rowIndex = 29; break;
                    case 5:		rowIndex = 30; break;
                    case 6:		rowIndex = 31; break;
                    case 7:		rowIndex = 32; break;
                    case 8:		rowIndex = 33; break;
                    case 9:		rowIndex = 34; break;
                }
                sheet.Cells[rowIndex, colIndex].Value = Convert.ToDouble(dvTMRow[3]);
                if (!Convert.IsDBNull(dvTMRow[4]))
                {
                    sheet.Cells[rowIndex, colIndex + 1].Value = "3/";
                    sheet.Cells[36, colIndex + 1].Value = "3/";
                    sheet.Cells[50, 1].Value = "3/ - Includes automated system generated estimate";
                }
            }



			/*
			 * Populate data in the Total Meals Year to Date section
			 */
            sheet.Cells[41, 3].Value = YTDTotal[0, 0];
            sheet.Cells[41, 5].Value = YTDTotal[0, 1];
            sheet.Cells[41, 7].Value = YTDTotal[0, 2];
            sheet.Cells[41, 9].Value = YTDTotal[0, 3];
            //sheet.Cells[41, 11].Value = YTDTotal[0, 4];
            sheet.Cells[43, 3].Value = YTDTotal[1, 0];
            sheet.Cells[43, 5].Value = YTDTotal[1, 1];
            sheet.Cells[43, 7].Value = YTDTotal[1, 2];
            sheet.Cells[43, 9].Value = YTDTotal[1, 3];
            //sheet.Cells[43, 11].Value = YTDTotal[1, 4];

			return true;
		}


		private void GenerateRegionTotals(string regionId, string regionName, string regionShortName, 
										  string reportDate, string reportTime)
		{
			DataSet ds = GetSubmission418Data(regionId, SQL_ROAP_TOTAL);
			DataSet dsTM = GetTMeasure04Data(regionId, SQL_ROAP_TOTAL);
			DataView dv = ds.Tables[0].DefaultView;
			DataView dvTM = dsTM.Tables[0].DefaultView;
			string regionCaption = "Region:  " + regionName;
			string worksheetName = regionShortName + " ROAP";
			BindData(regionCaption, worksheetName, reportDate, reportTime, dv, dvTM, SQL_ROAP_TOTAL);
			//----------------------------------------------------------------------------
			ds = GetSubmission418Data(regionId, SQL_SA_TOTAL);
			dsTM = GetTMeasure04Data(regionId, SQL_SA_TOTAL);
			dv = ds.Tables[0].DefaultView;
			dvTM = dsTM.Tables[0].DefaultView;
			regionCaption = "Region:  " + regionName;
			worksheetName = regionShortName + " SA";
			BindData(regionCaption, worksheetName, reportDate, reportTime, dv, dvTM, SQL_SA_TOTAL);
			//----------------------------------------------------------------------------
			ds = GetSubmission418Data(regionId, SQL_TOTAL);
			dsTM = GetTMeasure04Data(regionId, SQL_TOTAL);
			dv = ds.Tables[0].DefaultView;
			dvTM = dsTM.Tables[0].DefaultView;
			regionCaption = "Region:  " + regionName ;
			worksheetName = regionShortName + " Total";
			BindData(regionCaption, worksheetName, reportDate, reportTime, dv, dvTM, SQL_TOTAL);
		}

		
		private void GenerateUSTotals(string reportDate, string reportTime)
		{
			DataSet ds = GetSubmission418Data("ALL", SQL_ROAP_TOTAL);
			DataSet dsTM = GetTMeasure04Data("ALL", SQL_ROAP_TOTAL);
			DataView dv = ds.Tables[0].DefaultView;
			DataView dvTM = dsTM.Tables[0].DefaultView;
			BindData("National Totals", "U.S. ROAP", reportDate, reportTime, dv, dvTM, SQL_ROAP_TOTAL);
			//----------------------------------------------------------------------------
			ds = GetSubmission418Data("ALL", SQL_SA_TOTAL);
			dsTM = GetTMeasure04Data("ALL", SQL_SA_TOTAL);
			dv = ds.Tables[0].DefaultView;
			dvTM = dsTM.Tables[0].DefaultView;
			BindData("National Totals", "U.S. SA", reportDate, reportTime, dv, dvTM, SQL_SA_TOTAL);
			//----------------------------------------------------------------------------
			ds = GetSubmission418Data("ALL", SQL_TOTAL);
			dsTM = GetTMeasure04Data("ALL", SQL_TOTAL);
			dv = ds.Tables[0].DefaultView;
			dvTM = dsTM.Tables[0].DefaultView;
			BindData("National Totals", "U.S. Total", reportDate, reportTime, dv, dvTM, SQL_TOTAL);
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
			 * Re-initialize new worksheet
            // */
            sheet.Cells[2, 1].Value = "";
            sheet.Cells[3, 1].Value = "";
            sheet.Cells[3, 13].Value = "";
            for (int row = 11; row <= 15; row++)
                for (int col = 3; col <= 7; col = col + 2)
                {
                    sheet.Cells[row, col].Value = "0";
                }
            sheet.Cells[15, 9].Value = "0";
            //sheet.Cells[17, 9].Value = "0";
            for (int row = 23; row <= 34; row++)
                sheet.Cells[row, 2].Value = "";
            for (int row = 23; row <= 34; row++)
                for (int col = 3; col <= 11; col = col + 2)
                {
                    sheet.Cells[row, col].Value = "";
                }
            for (int row = 23; row <= 34; row++)
                for (int col = 13; col <= 16; col++)
                {
                    sheet.Cells[row, col].Value = "";
                }
            sheet.Cells[50, 1].Value = "";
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