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

	public class NdbSNAR042R1 : NdbReport {
		protected string[] timeArray;
		protected string[] projectArray;
		int reportYear, monthCount;
		string CYMonthStart, CYMonthEnd, FYHeader;
		string reportDate, reportTime;
		ArrayList SAArray = new ArrayList();
		ArrayList ROArray = new ArrayList();
		ArrayList worksheetNameArray = new ArrayList();

		const int SQL_INDV_SA_RO = 0;
		const int SQL_STATE_TOTAL = 1;
		const int SQL_REGION_US_TOTAL = 2;


		public NdbSNAR042R1() 
		{
			this.ReportName = "SNAR042R1";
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
				string cutoff = lookup.GetReportCutOffTime("SNAR042R1", NdbConstant.DB_ANALYSIS).ToString();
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
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR042R1.xlsx", false);


			//reportDate = "Date:    " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			//reportTime = "Time:       " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");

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

					ds = GetSubmission10Data(regionId, SQL_INDV_SA_RO);
					CategorizeAgencyId(ds);
					bool showStateTotal = false;
					for (int i = 0; i < SAArray.Count; i++)
					{
						worksheetName = GetStateAbbr(dsState, SAArray[i].ToString().Substring(0,2));
						ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
						dv = ds.Tables[0].DefaultView;
						BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_SA_RO);

						/*
						 * State Total
						 */
						if (i < SAArray.Count-1)
						{
							if (SAArray[i].ToString().Substring(0,2) == SAArray[i+1].ToString().Substring(0,2))
							{
								/*
								 * Next SA/RO is also of the same state; multiple state SA/RO's detected
								 */
								showStateTotal = true;
							}
							else if (showStateTotal)
							{
								/*
								 * We've reached the last SA/RO of a state that has multiple SA/RO's.
								 * Create state total worksheet
								 */
								worksheetName += " Total";
								string stateId = SAArray[i].ToString().Substring(0,2);
								DataSet dsStateTotal = GetSubmission10Data(stateId, SQL_STATE_TOTAL);
								DataView dvStateTotal = dsStateTotal.Tables[0].DefaultView;
								BindData(regionLabel, worksheetName, reportDate, reportTime, dvStateTotal, SQL_STATE_TOTAL);
								showStateTotal = false;
							}
						}
						else if (showStateTotal)	//i == SAArray.Count - 1
						{
							/*
							 * We've reached the very last SA/RO. 
							 * If this particular state has multiple SA/RO's, then
							 * create state total worksheet
							 */
							worksheetName += " Total";
							string stateId = SAArray[i].ToString().Substring(0,2);
							DataSet dsStateTotal = GetSubmission10Data(stateId, SQL_STATE_TOTAL);
							DataView dvStateTotal = dsStateTotal.Tables[0].DefaultView;
							BindData(regionLabel, worksheetName, reportDate, reportTime, dvStateTotal, SQL_STATE_TOTAL);
							showStateTotal = false;
						}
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

				DataSet ds = GetSubmission10Data(locationStr, SQL_INDV_SA_RO);
				CategorizeAgencyId(ds);
				bool showStateTotal = false;
				for (int i = 0; i < SAArray.Count; i++)
				{
					worksheetName = GetStateAbbr(dsState, SAArray[i].ToString().Substring(0,2));
					ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dv = ds.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_SA_RO);

					/*
					 * State Total
					 */
					if (i < SAArray.Count-1)
					{
						if (SAArray[i].ToString().Substring(0,2) == SAArray[i+1].ToString().Substring(0,2))
						{
							/*
							 * Next SA/RO is also of the same state; multiple state SA/RO's detected
							 */
							showStateTotal = true;
						}
						else if (showStateTotal)
						{
							/*
							 * We've reached the last SA/RO of a state that has multiple SA/RO's.
							 * Create state total worksheet
							 */
							worksheetName += " Total";
							string stateId = SAArray[i].ToString().Substring(0,2);
							DataSet dsStateTotal = GetSubmission10Data(stateId, SQL_STATE_TOTAL);
							DataView dvStateTotal = dsStateTotal.Tables[0].DefaultView;
							BindData(regionLabel, worksheetName, reportDate, reportTime, dvStateTotal, SQL_STATE_TOTAL);
							showStateTotal = false;
						}
					}
					else if (showStateTotal)	//i == SAArray.Count - 1
					{
						/*
						 * We've reached the very last SA/RO. 
						 * If this particular state has multiple SA/RO's, then
						 * create state total worksheet
						 */
						worksheetName += " Total";
						string stateId = SAArray[i].ToString().Substring(0,2);
						DataSet dsStateTotal = GetSubmission10Data(stateId, SQL_STATE_TOTAL);
						DataView dvStateTotal = dsStateTotal.Tables[0].DefaultView;
						BindData(regionLabel, worksheetName, reportDate, reportTime, dvStateTotal, SQL_STATE_TOTAL);
						showStateTotal = false;
					}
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

				DataSet ds = GetSubmission10Data(locationStr, SQL_INDV_SA_RO);
				CategorizeAgencyId(ds);
				for (int i = 0; i < SAArray.Count; i++)
				{
					ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dv = ds.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_SA_RO);
				}
				/*
				 * If a state has more than one SA/RO, then create worksheet for state total
				 */
				if (SAArray.Count > 1)
				{
					worksheetName += " Total";
					ds = GetSubmission10Data(locationStr, SQL_STATE_TOTAL);
					dv = ds.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_STATE_TOTAL);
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
				sheet.Cells[3,6].Value = FYHeader;
				sheet.Cells[1,13].Value = reportDate;
				sheet.Cells[2,13].Value = reportTime;
				sheet.Cells[3,13].Value = "";	//Agency ID
				for (int row=9; row<=48; row++)
					for (int col=1; col<=14; col++)
					{
						sheet.Cells[row, col].ClearContents();
					}
				for (int col=4; col<=14; col++)
				{
					sheet.Cells[11,col].Format.BackgroundColor = sheet.Cells[11,1].Format.BackgroundColor;
					sheet.Cells[30,col].Format.BackgroundColor = sheet.Cells[11,1].Format.BackgroundColor;
				}
				sheet.Cells[10,1].Value = "  No data found for the selected criteria";
				sheet.Cells[10,1].Format.Font.Bold = 1;
				sheet.Cells[10,1].Format.WrapText = 0;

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
                    if (monthCount < 12)
                    {
                        int rowOffset;
                        int month = Convert.ToInt32(CYMonthEnd.ToString().Substring(4));
                        if (month >= 10)
                            rowOffset = month - 10;
                        else
                            rowOffset = month + 2;

                        for (int row = 12 + rowOffset + 1; row <= 23; row++)
                        {
                            sheet.Cells[row, 5].ClearContents();
                            sheet.Cells[row, 6].ClearContents();
                            sheet.Cells[row, 7].ClearContents();
                            sheet.Cells[row, 8].ClearContents();
                            sheet.Cells[row, 11].Value = "";
                            sheet.Cells[row, 12].Value = "";
                            sheet.Cells[row, 13].Value = "";
                            sheet.Cells[row, 14].ClearContents();
                        }
                        for (int row = 31 + rowOffset + 1; row <= 42; row++)
                        {
                            sheet.Cells[row, 5].Value = "";
                            sheet.Cells[row, 6].Value = "";
                            sheet.Cells[row, 7].Value = "";
                            sheet.Cells[row, 8].ClearContents();
                            sheet.Cells[row, 10].Value = "";
                            sheet.Cells[row, 11].Value = "";
                            sheet.Cells[row, 12].Value = "";
                            sheet.Cells[row, 13].Value = "";
                            sheet.Cells[row, 14].ClearContents();
                        }
                    }
				}
			}

           

			return xlApp;
		}

		
		private DataSet GetSubmission10Data(string location, int sqlType)
		{
//			StringBuilder sql = new StringBuilder(@"
//					DECLARE @MaxRevision TABLE
//						(AgencyId varchar(10), ForCYMonth int, OnCYMonth int, SubmissionTypeId varchar(10), Revision int, SubmissionTypeWeight int)
//					INSERT INTO @MaxRevision
//				    SELECT S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId, MAX(S2.Revision) AS Revision, ST.SubmissionTypeWeight
//				    FROM TSubmission10 S2 
//                         INNER JOIN
//				         (SELECT S3.AgencyId, S3.ForCYMonth, MAX(OnCYMonth) AS OnCYMonth
//                          FROM TSubmission10 S3
//                          INNER JOIN
//                          (SELECT APFW.AgencyId 
//                           FROM TAgency_Program_FormWhen APFW 
//                                INNER JOIN TAgency A 
//                                           ON APFW.AgencyId = A.AgencyId
//				                           AND APFW.FormId = '10' 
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
//				    FROM TSubmission10 S1 INNER JOIN @MaxRevision S6
//						 ON S1.AgencyId = S6.AgencyId 
//                         AND S1.ForCYMonth = S6.ForCYMonth 
//				         AND S1.OnCYMonth = S6.OnCYMonth 
//						 AND S1.SubmissionTypeId = S6.SubmissionTypeId
//                         AND S1.Revision = S6.Revision
//                    LEFT JOIN TSubmissionData10 SD ON S1.SubmissionId = SD.SubmissionId
//                    INNER JOIN TAgency A ON S1.AgencyId = A.AgencyId
//                    INNER JOIN TState S ON A.StateId = S.StateId
//                    LEFT JOIN TLetterOfCredit LOC ON A.AgencyId = LOC.AgencyId
//                                                   AND LOC.ProgramId = 'CN'
//                                                   AND S6.ForCYMonth BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd
//					WHERE SD.FormCellId IS NOT NULL
//                    AND SD.CellValue IS NOT NULL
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
					FROM TSubmission10 SUB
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
									AND SE.FormId = '10'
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
																 AND APFW.FormId = '10'
																 AND APFW.ProgramId = 'CN'
																 AND APFW.CYMonthStart <= $CYMonthEnd$
																 AND APFW.CYMonthEnd >= $CYMonthStart$
													  INNER JOIN TState S 
																 ON A.StateId = S.StateId
																 $LocationSQL$
												)
										  AND ForCYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
										  AND FormId = '10'
										  AND (StatusId = 'P' OR StatusId IS NULL)
										  GROUP BY AgencyId, ForCYMonth
										 ) T5
										 ON T2.AgencyId = T5.AgencyId
										 AND T2.ForCYMonth = T5.ForCYMonth
										 AND T2.OnCYMonth = T5.MaxOnCYMonth
							   WHERE T2.FormId = '10'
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
					WHERE T1.FormId = '10'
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
						 AND T1.FormId = '10'
						 AND (T1.StatusId = 'P' OR T1.StatusId IS NULL)

					SELECT $Columns$
				    FROM @TMaxRevision S1
                    LEFT JOIN TSubmissionData10 SD ON S1.SubmissionId = SD.SubmissionId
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
											sql.Replace("$TotalGroupBy$", "");
											sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S1.ForCYMonth, SD.FormCellId");
											break;
					case SQL_REGION_US_TOTAL:			
											sql.Replace("$Columns$", "S1.ForCYMonth, SD.FormCellId, SUM(SD.CellValue)");
											sql.Replace("$LocationSQL$", "");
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
											sql.Replace("$TotalGroupBy$", "");
											sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S1.ForCYMonth, SD.FormCellId");
											break;
					case SQL_REGION_US_TOTAL:			
											sql.Replace("$Columns$", "S1.ForCYMonth, SD.FormCellId, SUM(SD.CellValue)");
											sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
											sql.Replace("$TotalGroupBy$", "GROUP BY S1.ForCYMonth, SD.FormCellId");
											sql.Replace("$OrderBy$", "ORDER BY S1.ForCYMonth, SD.FormCellId");
											break;
				}
			}
			else	//State
			{
				switch(sqlType)
				{
					case SQL_INDV_SA_RO:	sql.Replace("$Columns$", "LOC.LetterOfCreditNumber, S.Name AS StateName, S1.AgencyId, A.Name AS AgencyName, S1.ForCYMonth, S1.SubmissionTypeId, S1.Revision, SD.FormCellId, SD.CellValue");
											sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
											sql.Replace("$TotalGroupBy$", "");
											sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S1.ForCYMonth, SD.FormCellId");
											break;
					case SQL_STATE_TOTAL:	sql.Replace("$Columns$", "S1.ForCYMonth, SD.FormCellId, SUM(SD.CellValue)");
											sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
											sql.Replace("$TotalGroupBy$", "GROUP BY S1.ForCYMonth, SD.FormCellId");
											sql.Replace("$OrderBy$", "ORDER BY S1.ForCYMonth, SD.FormCellId");
											break;
				}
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
							  DataView dv, int sqlType)
		{
			SAWorksheet sheet;
			int colForCYMonth = 0, colSubmissionTypeId=0, colRevision=0, colFormCellId, colCellValue;
			string LOC = "", agencyId = " ", stateName = "", formCellId;
			/*string[] monthAbbrv = new string[] {"OCT","NOV","DEC","JAN","FEB","MAR",
												"APR","MAY","JUN","JUL","AUG","SEP"};*/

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
					agencyId = "Agency:   " + agencyId;

					break;
				}

				colForCYMonth = 4;
				colSubmissionTypeId = 5;
				colRevision = 6;
				colFormCellId = 7;
				colCellValue = 8;

				//sheet.Cells[46,1].Value = "Status Codes:  30 = 30-Day FNS-10;  60 = 60-Day;  90 = 90-Day;  * = Estimated;  R## = Revised 90-Day;  CO = Closeout;  CO## = Revised Closeout;  *** = No Code";
				sheet.Cells[46,1].Value = "Status Codes:  30 = 30-Day FNS-10;  60 = 60-Day;  90 = 90-Day;  * = Estimated;  R## = Revised 90-Day;  CO = Closeout;  CO## = Revised Closeout";
			}
			else  //sqlType == SQL_STATE_TOTAL or SQL_REGION_US_TOTAL
			{
				colForCYMonth = 0;
				colFormCellId = 1;
				colCellValue = 2;

				if (sqlType == SQL_STATE_TOTAL)
				{
					stateName = xlApp.Worksheets[worksheetNameArray.Count-1].Cells[3,1].Value.ToString();
					stateName = stateName.Replace("SA ", "");
					stateName = stateName.Replace("RO ", "");
				}
				else
					stateName = "";
				LOC = "";
				agencyId = "";

				//Do not display Status Code footnote on regional or national total worksheet
				sheet.Cells[46,1].Value = "";
			}


			// Report Header
			sheet.Cells[2,1].Value = region;
			sheet.Cells[3,1].Value = stateName;
			sheet.Cells[3,6].Value = FYHeader;
			sheet.Cells[1,13].Value = reportDate;
			sheet.Cells[2,13].Value = reportTime;
			sheet.Cells[3,13].Value = agencyId;

			for (int i=0; i<monthCount; i++)
			{
				//sheet.Cells[12+i,3].Value = monthAbbrv[i];
				//sheet.Cells[31+i,3].Value = monthAbbrv[i];
			}

			int month, rowOffset;
			string submissionTypeId, revision, status = "";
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
				sheet.Cells[12+rowOffset,1].Value = status;
				sheet.Cells[31+rowOffset,1].Value = status;

				formCellId = row[colFormCellId].ToString();
				if (formCellId != "")
				{
					switch(formCellId.Substring(10).Trim())
					{
						case "9aT.A":	sheet.Cells[12+rowOffset,12].Value = Convert.ToDouble(row[colCellValue]); 
							break;
						case "9aT.B":	sheet.Cells[12+rowOffset,11].Value = Convert.ToDouble(row[colCellValue]);
							break;
						case "9aT.D":	sheet.Cells[12+rowOffset,13].Value = Convert.ToDouble(row[colCellValue]); 
							break;
						case "9bT.A":	sheet.Cells[31+rowOffset,6].Value = Convert.ToDouble(row[colCellValue]);
							break;
						case "9bT.B":	sheet.Cells[31+rowOffset,5].Value = Convert.ToDouble(row[colCellValue]);
							break;
						case "9bT.D":	sheet.Cells[31+rowOffset,7].Value = Convert.ToDouble(row[colCellValue]);
							break;
						case "9cT.A":	sheet.Cells[31+rowOffset,12].Value = Convert.ToDouble(row[colCellValue]);
							break;
						case "9cT.B":	sheet.Cells[31+rowOffset,11].Value = Convert.ToDouble(row[colCellValue]);
							break;
						case "9cT.D":	sheet.Cells[31+rowOffset,13].Value = Convert.ToDouble(row[colCellValue]);
							break;
						case "12a.L":	sheet.Cells[26,10].Value = Convert.ToDouble(row[colCellValue]);
							break;
						case "13a.L":	sheet.Cells[27,10].Value = Convert.ToDouble(row[colCellValue]); 
							break;
						case "14a.L":	sheet.Cells[28,10].Value = Convert.ToDouble(row[colCellValue]);
							break;
						case "16.L":	sheet.Cells[31,4].Value = Convert.ToDouble(row[colCellValue]);
							break;
						case "17.L":	sheet.Cells[40,10].Value = Convert.ToDouble(row[colCellValue]); 
							break;
					}
				}
			}

            //if (monthCount < 12)
            //{
            //    month = Convert.ToInt32(CYMonthEnd.ToString().Substring(4));
            //    if (month >= 10)
            //        rowOffset = month - 10;
            //    else
            //        rowOffset = month + 2;

            //    for (int row=12+rowOffset+1; row<=23; row++)
            //    {
            //        sheet.Cells[row,5].ClearContents();
            //        sheet.Cells[row,6].ClearContents();
            //        sheet.Cells[row,7].ClearContents();
            //        sheet.Cells[row,8].ClearContents();
            //        sheet.Cells[row,11].Value = "";
            //        sheet.Cells[row,12].Value = "";
            //        sheet.Cells[row,13].Value = "";
            //        sheet.Cells[row,14].ClearContents();
            //    }
            //    for (int row=31+rowOffset+1; row<=42; row++)
            //    {
            //        sheet.Cells[row,5].Value = "";
            //        sheet.Cells[row,6].Value = "";
            //        sheet.Cells[row,7].Value = "";
            //        sheet.Cells[row,8].ClearContents();
            //        sheet.Cells[row,10].Value = "";
            //        sheet.Cells[row,11].Value = "";
            //        sheet.Cells[row,12].Value = "";
            //        sheet.Cells[row,13].Value = "";
            //        sheet.Cells[row,14].ClearContents();
            //    }
            //}

			return true;
		}


		private void GenerateRegionTotals(string regionId, string regionName, string regionShortName, 
										  string reportDate, string reportTime)
		{
			DataSet ds = GetSubmission10Data(regionId, SQL_REGION_US_TOTAL);
			DataView dv = ds.Tables[0].DefaultView;
			string regionCaption = "Region:  " + regionName ;
			string worksheetName = regionShortName + " Total";
			BindData(regionCaption, worksheetName, reportDate, reportTime, dv, SQL_REGION_US_TOTAL);
		}

		
		private void GenerateUSTotals(string reportDate, string reportTime)
		{
			DataSet ds = GetSubmission10Data("ALL", SQL_REGION_US_TOTAL);
			DataView dv = ds.Tables[0].DefaultView;
			BindData("National Total", "U.S. Total", reportDate, reportTime, dv, SQL_REGION_US_TOTAL);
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
			 */
			/*sheet.Cells[26,10].Value = 0;
			sheet.Cells[27,10].Value = 0;
			sheet.Cells[28,10].Value = 0;
			sheet.Cells[31,4].Value = 0;
			sheet.Cells[40,10].Value = 0;
			for (int i=12; i<=23; i++)
			{
				sheet.Cells[i,1].Value = "";
				sheet.Cells[i,3].Value = "";
				sheet.Cells[i,5].Value = 0;
				sheet.Cells[i,6].Value = 0;
				sheet.Cells[i,7].Value = 0;
				sheet.Cells[i,11].Value = 0;
				sheet.Cells[i,12].Value = 0;
				sheet.Cells[i,13].Value = 0;
			}
			for (int i=31; i<=42; i++)
			{
				sheet.Cells[i,1].Value = "";
				sheet.Cells[i,3].Value = "";
				sheet.Cells[i,5].Value = 0;
				sheet.Cells[i,6].Value = 0;
				sheet.Cells[i,7].Value = 0;
				sheet.Cells[i,11].Value = 0;
				sheet.Cells[i,12].Value = 0;
				sheet.Cells[i,13].Value = 0;
			}*/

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