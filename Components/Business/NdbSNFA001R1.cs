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

	public class NdbSNFA001R1 : NdbReport {
		protected string[] timeArray;
		protected string[] projectArray;
		int reportYear, monthCount;
		new int FiscalYear;
		string quarter, FYHeader; 
		string forCYMonthStart, forCYMonthEnd, SAEOnCYMonthStart, SAEOnCYMonthEnd;
		string reportDate, reportTime;
		ArrayList SAArray = new ArrayList();
		ArrayList ROArray = new ArrayList();
		ArrayList worksheetNameArray = new ArrayList();
        

		const int SQL_INDV_SA_RO = 0;
		const int SQL_STATE_TOTAL = 1;
		const int SQL_REGION_US_TOTAL = 2;

		public NdbSNFA001R1() {
			this.ReportName = "SNFA001R1";
		}

		public override SAExcelApplication GenerateWorkBook() {
			DataView dvNonSAE, dvSAE;
			string sql, regionId, regionName, regionShortName, regionLabel, stateName, worksheetName = "";
			string emptyRegion = "", emptyState = "";
			int timeStrYear;

           
			sql = "SELECT RegionId, Name, Shortname from TRegion";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			DataTable dtRegion = dsRegion.Tables[0];

			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));
			FiscalYear=timeStrYear;
			if (timeStr.Length == 4) {
				string cutoff = lookup.GetReportCutOffTime("SNFA001R1", NdbConstant.DB_ANALYSIS).ToString();
				int cutoffYear = Convert.ToInt32(cutoff.Substring(0,4));
				int cutoffMonth = Convert.ToInt32(cutoff.Substring(4));
				int cutoffFY = cutoffYear;
				if (cutoffMonth >= 10) cutoffFY++;

				reportYear = timeStrYear;

				if (reportYear == cutoffFY) {
					/*
					 * If the report year is the current fiscal year,
					 * then run report up to the current cutoff month.
					 */
					forCYMonthStart = (reportYear-1) + "10";
					forCYMonthEnd = cutoff;
					if (10 <= cutoffMonth)
						monthCount = cutoffMonth - 9;
					else
						monthCount = cutoffMonth + 3;
					DateTime dt = new DateTime(cutoffYear, cutoffMonth, 1);
				}
				else {
					/*
					 * If the report year is prior to the current fiscal year,
					 * then run report for all 12 months.
					 */
					forCYMonthStart = (reportYear-1) + "10";
					forCYMonthEnd = reportYear + "09";
					monthCount = 12;
				}
			}
			else if (timeStr.Length == 6) {
				/*
				 * Exact fiscal year and quarter is selected.
				 */
				forCYMonthStart = (timeStrYear-1) + "10";
				quarter = timeStr.Substring(5,1);
				switch (quarter) {
					case "1":	forCYMonthEnd = (timeStrYear-1) + "12"; 
						SAEOnCYMonthEnd = timeStrYear + "09";
						break;
					case "2":	forCYMonthEnd = timeStrYear + "03";	
						SAEOnCYMonthEnd = timeStrYear + "09";
						break;
					case "3":	forCYMonthEnd = timeStrYear + "06";	
						SAEOnCYMonthEnd = timeStrYear + "09";
						break;
					case "4":	forCYMonthEnd = timeStrYear + "09"; 
						SAEOnCYMonthEnd = timeStrYear + "09";
						break;
					case "5":	forCYMonthEnd = timeStrYear + "09"; 
						SAEOnCYMonthEnd = timeStrYear + "12";
						break;
					case "6":	forCYMonthEnd = timeStrYear + "09"; 
						SAEOnCYMonthEnd = (timeStrYear+1) + "03";
						break;
					case "7":	forCYMonthEnd = timeStrYear + "09"; 	
						SAEOnCYMonthEnd = (timeStrYear+1) + "06";
						break;
					case "8":	forCYMonthEnd = timeStrYear + "09"; 	
						SAEOnCYMonthEnd = (timeStrYear+1) + "09";
						break;
					case "F":	forCYMonthEnd = timeStrYear + "09"; 	
						SAEOnCYMonthEnd = (timeStrYear+1) + "09";
						break;
				}
				SAEOnCYMonthStart = timeStrYear + "09";
			}
			FYHeader = "GRANT YEAR " + timeStrYear.ToString();


			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNFA001R1.xlsx", false);
           // copysheet = xlApp.Worksheets[1].Copy();

			reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");

			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			if (locationStr == "X") {
				/******************************************
				 * ALL - include States, Regions, and US
				 *****************************************/
				DataSet dsState;//, ds;
				emptyRegion = "Location:  ALL";
				emptyState = "";

				//
				// Loop through each region and individual states within region
				//
				for (int regionIndex = -8; regionIndex <= -1; regionIndex++) {
					regionId = regionIndex.ToString();
					sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, CASE WHEN S.Shortname BETWEEN '80' AND '99' THEN REPLACE(S.Name, '/', '_') ELSE S.Shortname END FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
					dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
					regionName = dsState.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
					regionLabel = "Region:  " + regionName;
					regionShortName = dsState.Tables[0].Rows[0][2].ToString();

					DataSet dsNonSAE = GetSubmission269CNNonSAEData(regionId, SQL_INDV_SA_RO);
					DataSet dsSAE = GetSubmission269CNSAEData(regionId, SQL_INDV_SA_RO);
					CategorizeAgencyId(dsNonSAE, dsSAE);
					for (int i = 0; i < SAArray.Count; i++) {
						worksheetName = GetStateAbbr(dsState, SAArray[i].ToString().Substring(0,2));
						dsNonSAE.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
						dvNonSAE = dsNonSAE.Tables[0].DefaultView; 
						dsSAE.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
						dvSAE = dsSAE.Tables[0].DefaultView; 
						if ((dvNonSAE.Count > 0) || (dvSAE.Count > 0)) {
							BindData(regionLabel, worksheetName, reportDate, reportTime, dvNonSAE, dvSAE, SQL_INDV_SA_RO);
						}
					}

					GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);
				}

				GenerateUSTotals(reportDate, reportTime);
               

			}
			else if (locationStr == "0") {
				/**********
				 * US
				 *********/
				emptyRegion = "National Total";
				GenerateUSTotals(reportDate, reportTime);
                

			}			
			else if (Convert.ToInt32(locationStr) < 0) {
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

				DataSet dsNonSAE = GetSubmission269CNNonSAEData(locationStr, SQL_INDV_SA_RO);
				DataSet dsSAE = GetSubmission269CNSAEData(locationStr, SQL_INDV_SA_RO);
				CategorizeAgencyId(dsNonSAE, dsSAE);
				for (int i = 0; i < SAArray.Count; i++) {
					worksheetName = GetStateAbbr(dsState, SAArray[i].ToString().Substring(0,2));
					dsNonSAE.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dvNonSAE = dsNonSAE.Tables[0].DefaultView; 
					dsSAE.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dvSAE = dsSAE.Tables[0].DefaultView; 
					if ((dvNonSAE.Count > 0) || (dvSAE.Count > 0)) {
						BindData(regionLabel, worksheetName, reportDate, reportTime, dvNonSAE, dvSAE, SQL_INDV_SA_RO);
					}
				}

				GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);

				GenerateUSTotals(reportDate, reportTime);
               

			}
			else if (Convert.ToInt32(locationStr) > 0) {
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

				DataSet dsNonSAE = GetSubmission269CNNonSAEData(locationStr, SQL_INDV_SA_RO);
				DataSet dsSAE = GetSubmission269CNSAEData(locationStr, SQL_INDV_SA_RO);
				CategorizeAgencyId(dsNonSAE, dsSAE);
				for (int i = 0; i < SAArray.Count; i++) {
					dsNonSAE.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dvNonSAE = dsNonSAE.Tables[0].DefaultView; 
					dsSAE.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dvSAE = dsSAE.Tables[0].DefaultView; 
					if ((dvNonSAE.Count > 0) || (dvSAE.Count > 0)) {
						BindData(regionLabel, worksheetName, reportDate, reportTime, dvNonSAE, dvSAE, SQL_INDV_SA_RO);
					}
				}

				GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);

				GenerateUSTotals(reportDate, reportTime);
               

               
			}

			/*
			 * Assign sequential numbers (1)...(n) to Excel worksheets having the location 
			 * (i.e. region or state) name
			 */
			int index = 0;
			for (int i = 0; i < worksheetNameArray.Count-1; i++) {
				if (worksheetNameArray[i].ToString() == worksheetNameArray[i+1].ToString()) {
					index++;
					worksheetNameArray[i] += " (" + index.ToString() + ")";
					if ((i+1) == (worksheetNameArray.Count-1)) {
						index++;
						worksheetNameArray[i+1] += " (" + index.ToString() + ")";
					}
				}
				else {
					if ((i > 0) && (worksheetNameArray[i-1].ToString().IndexOf(worksheetNameArray[i].ToString()) >= 0)) {
						index++;
						worksheetNameArray[i] += " (" + index.ToString() + ")";
					}
					index = 0;
				}
			}

			if (worksheetNameArray.Count == 0) {
				SAWorksheet sheet = xlApp.Worksheets[2];
				sheet.Cells[2,1].Value = emptyRegion;
				sheet.Cells[3,1].Value = emptyState;
				sheet.Cells[3,1].Format.Font.Bold = 1;
				sheet.Cells[4,2].Value = FYHeader;
				sheet.Cells[1,11].Value = reportDate;
				sheet.Cells[2,11].Value = reportTime;
				sheet.Cells[9,1].Value = "  No data found for the selected criteria";
				sheet.Cells[9,1].Format.Font.Bold = 1;
				sheet.Cells[9,1].Format.WrapText = 0;

				sheet.PageSetup.HeaderMargin = 0.25;
				sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
				sheet.PageSetup.LeftFooter = FOOTER_LEFT;
				sheet.PageSetup.CenterFooter = FOOTER_CENTER;
				//sheet.PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
			}
			else {
				for (int i = 0; i < worksheetNameArray.Count; i++) {
					SAWorksheet sheet = xlApp.Worksheets[i+2];
					sheet.Name = worksheetNameArray[i].ToString();
					sheet.PageSetup.HeaderMargin = 0.25;
					sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
					sheet.PageSetup.LeftFooter = FOOTER_LEFT;
					sheet.PageSetup.CenterFooter = FOOTER_CENTER;
					//sheet.PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
				}
			}

            xlApp.Worksheets[1].Visible = 0;
            xlApp.Worksheets[2].Select();
			return xlApp;
		}


		private DataSet GetSubmission269CNNonSAEData(string location, int sqlType) {
			StringBuilder sql = new StringBuilder(@"
					DECLARE @MaxRevision TABLE
						(AgencyId varchar(10), ForCYMonth int, OnCYMonth int, SubmissionTypeId varchar(10), SubmissionTypeWeight int, Revision int)
					INSERT INTO @MaxRevision
				    SELECT S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId, ST.SubmissionTypeWeight, MAX(S2.Revision) AS Revision
				    FROM TSubmission$formID$ S2 
                         INNER JOIN
				         (SELECT S3.AgencyId, S3.SubmissionTypeId, S3.ForCYMonth, MAX(OnCYMonth) AS OnCYMonth
                          FROM TSubmission$formID$ S3
                          INNER JOIN
						  (SELECT DISTINCT AgencyId, SubmissionTypeId, Max(ForCYMonth) AS ForCYMonth
						   FROM TSubmission$formID$
						   WHERE AgencyId IN
                                 (SELECT APFW.AgencyId 
                                  FROM TAgency_Program_FormWhen APFW 
                                       INNER JOIN TAgency A 
                                                  ON APFW.AgencyId = A.AgencyId
				                                  AND APFW.FormId = '$formID$' 
                                                  AND APFW.ProgramId = 'CN' 
				                                  AND APFW.CYMonthStart <= $ForCYMonthEnd$
									              AND APFW.CYMonthEnd >= $ForCYMonthStart$
				                       INNER JOIN TState S 
                                                  ON A.StateId = S.StateId 
                                                  $LocationSQL$
                                       $TotalAgencyIdFilter$
                                 )
						   AND ForCYMonth BETWEEN $ForCYMonthStart$ AND $ForCYMonthEnd$
						   AND SubmissionTypeId NOT IN ($SubmissionTypeId$)	
						   GROUP BY AgencyId, SubmissionTypeId
                          ) S4 ON S3.AgencyId = S4.AgencyId
							   AND S3.SubmissionTypeId = S4.SubmissionTypeId
							   AND S3.ForCYMonth = S4.ForCYMonth
                          WHERE S3.ForCYMonth BETWEEN $ForCYMonthStart$ AND $ForCYMonthEnd$
						 -- AND S3.OnCYMonth BETWEEN $ForCYMonthStart$ AND $ForCYMonthEnd$
					      AND S3.OnCYMonth = S3.ForCYMonth
                          GROUP BY S3.AgencyId, S3.SubmissionTypeId, S3.ForCYMonth
				         ) S5 ON S2.AgencyId = S5.AgencyId 
                              AND S2.ForCYMonth = S5.ForCYMonth
                              AND S2.OnCYMonth = S5.OnCYMonth
							  AND S2.SubmissionTypeId = S5.SubmissionTypeId
					INNER JOIN TSubmissionType ST
							   ON ST.SubmissionTypeId = S2.SubmissionTypeId
				    GROUP BY S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, ST.SubmissionTypeWeight, S2.SubmissionTypeId
                    ORDER BY S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth DESC, ST.SubmissionTypeWeight DESC, S2.SubmissionTypeId DESC

					DECLARE @AgencyId varchar(10), @NextAgencyId varchar(10)
					DECLARE @OnCYMonth int, @NextOnCYMonth int
					SET @AgencyId = '';
					SET @OnCYMonth = 0;

					DECLARE maxrevision_cursor CURSOR FOR SELECT AgencyId, OnCYMonth FROM @MaxRevision
					OPEN maxrevision_cursor
					FETCH NEXT FROM maxrevision_cursor INTO @NextAgencyId, @NextOnCYMonth
					WHILE @@FETCH_STATUS = 0
					BEGIN
						IF @AgencyId = @NextAgencyId AND 
						   @OnCYMonth = @NextOnCYMonth
						BEGIN
							DELETE @MaxRevision
							WHERE CURRENT of maxrevision_cursor
						END
 						SET @AgencyId = @NextAgencyId
						SET @OnCYMonth = @NextOnCYMonth
						FETCH NEXT FROM maxrevision_cursor INTO @NextAgencyId, @NextOnCYMonth
					END
					CLOSE maxrevision_cursor
					DEALLOCATE maxrevision_cursor	

					SELECT $Columns$
				    FROM @MaxRevision S6 LEFT JOIN TSubmission$formID$ S1
						 ON S1.AgencyId = S6.AgencyId 
                         AND S1.ForCYMonth = S6.ForCYMonth 
				         AND S1.OnCYMonth = S6.OnCYMonth 
						 AND S1.SubmissionTypeId = S6.SubmissionTypeId
                         AND S1.Revision = S6.Revision
                    LEFT JOIN TSubmissionData$formID$ SD ON S1.SubmissionId = SD.SubmissionId
                    INNER JOIN TAgency A ON S1.AgencyId = A.AgencyId
                    INNER JOIN TState S ON A.StateId = S.StateId
					INNER JOIN TformCell FC ON SD.FormCellId = FC.FormCellId
					WHERE FC.RowNumber IN ('10E', '10F','10G','10I','10J','10K','10L','10M','10N')                            
						     AND ColumnNumber NOT IN $ColumnNumber$
						  --SD.FormCellId LIKE '%10E.%' OR
					      --SD.FormCellId LIKE '%10F.%' OR
					      --SD.FormCellId LIKE '%10G.%' OR
					      --SD.FormCellId LIKE '%10I.%' OR
					      --SD.FormCellId LIKE '%10J.%' OR
					      --SD.FormCellId LIKE '%10K.%' OR
					      --SD.FormCellId LIKE '%10L.%' OR
					      --SD.FormCellId LIKE '%10M.%' OR
					      --SD.FormCellId LIKE '%10N.%' 
					$TotalGroupBy$
                    $OrderBy$
			");

			if (location == "ALL") {
				switch(sqlType) {
					case SQL_INDV_SA_RO:	sql.Replace("$Columns$", "S.Name AS StateName, S1.AgencyId, A.Name AS AgencyName, S6.ForCYMonth, S6.SubmissionTypeId, S6.Revision, SD.FormCellId, SD.CellValue");
						sql.Replace("$LocationSQL$", "");
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "");
						sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S6.ForCYMonth, S6.SubmissionTypeId, SD.FormCellId");
						break;
					case SQL_REGION_US_TOTAL:			
						sql.Replace("$Columns$", "SD.FormCellId, SUM(SD.CellValue)");
						sql.Replace("$LocationSQL$", "");
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "GROUP BY SD.FormCellId");
						sql.Replace("$OrderBy$", "ORDER BY SD.FormCellId");
						break;
				}
			}
			else if (Convert.ToInt32(location) < 0) {	//Region
				switch(sqlType) {
					case SQL_INDV_SA_RO:	sql.Replace("$Columns$", "S.Name AS StateName, S1.AgencyId, A.Name AS AgencyName, S6.ForCYMonth, S6.OnCYMonth, S6.SubmissionTypeId, S6.Revision, SD.FormCellId, SD.CellValue");
						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "");
						sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S6.ForCYMonth, S6.SubmissionTypeId, SD.FormCellId");
						break;
					case SQL_REGION_US_TOTAL:			
						sql.Replace("$Columns$", "SD.FormCellId, SUM(SD.CellValue)");
						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "GROUP BY SD.FormCellId");
						sql.Replace("$OrderBy$", "ORDER BY SD.FormCellId");
						break;
				}
			}
			else {	//State
				switch(sqlType) {
					case SQL_INDV_SA_RO:	sql.Replace("$Columns$", "S.Name AS StateName, S1.AgencyId, A.Name AS AgencyName, S6.ForCYMonth, S6.OnCYMonth, S6.SubmissionTypeId, S6.Revision, SD.FormCellId, SD.CellValue");
						sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "");
						sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S6.ForCYMonth, S6.SubmissionTypeId, SD.FormCellId");
						break;
				}
			}

			switch(quarter) {
					/*
					 * Do NOT use closeout report for Q4 even if closeout report is available.
					 */
				case "1":
				case "2":
				case "3":
				case "4":	sql.Replace("$SubmissionTypeId$", "'CLOSE','CLOSESAE'");
					break;
				default:	sql.Replace("$SubmissionTypeId$", "'CLOSESAE'");
					break;
			}

			sql.Replace("$ForCYMonthStart$", forCYMonthStart);
			sql.Replace("$ForCYMonthEnd$", forCYMonthEnd);

            /*
             * After FY2011, 777CNSAE will include column 2 (Sponsor Admin) vlaue. 
             * 
             */
            if (FiscalYear > 2011)
            {
                sql.Replace ("$ColumnNumber$","('2','11','12')");
            }
            else 
            {
                sql.Replace("$ColumnNumber$", "('11','12')");
            }
			if(FiscalYear>2010) {
				sql.Replace("$formID$","777");  
                
			}
			else {
				sql.Replace("$formID$","269CN");
			}
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}                 

		//Actually this function get SAEData from both 269CN and 269SAE for different agencies	
		private DataSet GetSubmission269CNSAEData(string location, int sqlType) {
//orignal script to retrieve max revision

            StringBuilder sql = new StringBuilder();
            if (FiscalYear > 2010)
            {

               sql.Append(@"
					DECLARE @MaxRevision TABLE
						(AgencyId varchar(10), ForCYMonth int, OnCYMonth int, SubmissionTypeId varchar(10), SubmissionTypeWeight int, Revision int)
					INSERT INTO @MaxRevision
		SELECT S21.AgencyId, S21.ForCYMonth, S21.OnCYMonth, S21.SubmissionTypeId, ST.SubmissionTypeWeight, S21.Revision
		FROM TSubmission$formID2$ S21
			INNER JOIN (
				SELECT S21.AgencyId, MAX(S21.OnCYMonth*10000+ST.SubmissionTypeWeight*100+S21.Revision) MaxWeight
				FROM TSubmission$formID2$ S21
					INNER JOIN TAgency A ON S21.AgencyId = A.AgencyId
					INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId AND APFW.FormId = '$formID2$' 
					AND APFW.ProgramId = 'CN' AND APFW.CYMonthStart <= $ForCYMonthEnd$ AND APFW.CYMonthEnd >= $ForCYMonthStart$
					INNER JOIN TState S ON A.StateId = S.StateId 
					INNER JOIN TSubmissionType ST ON S21.SubmissionTypeId = ST.SubmissionTypeId
				WHERE ForCYMonth BETWEEN $ForCYMonthStart$ AND $ForCYMonthEnd$ AND $SAEFilterAddOn$ 
					  $LocationSQL$  $TotalAgencyIdFilter$ 
				GROUP BY S21.AgencyId) SMAX ON S21.AgencyId = SMAX.AgencyId 
			INNER JOIN TSubmissionType ST ON S21.SubmissionTypeId = ST.SubmissionTypeId
		WHERE S21.ForCYMonth BETWEEN $ForCYMonthStart$ AND $ForCYMonthEnd$ AND $SAEFilterAddOn$ 
			AND (S21.OnCYMonth*10000+ST.SubmissionTypeWeight*100+S21.Revision) = SMax.MaxWeight
		ORDER BY 1, 2, 3 DESC, 5 DESC, 4 DESC
--CER 1508 end
---updated ends

					DECLARE @AgencyId varchar(10), @NextAgencyId varchar(10)
					SET @AgencyId = '';

					DECLARE maxrevision_cursor CURSOR FOR SELECT AgencyId FROM @MaxRevision
					OPEN maxrevision_cursor
					FETCH NEXT FROM maxrevision_cursor INTO @NextAgencyId
					WHILE @@FETCH_STATUS = 0
					BEGIN
						--IF @AgencyId = @NextAgencyId
						--BEGIN
						--	DELETE @MaxRevision
						--	WHERE CURRENT of maxrevision_cursor
						--END
 						SET @AgencyId = @NextAgencyId
						FETCH NEXT FROM maxrevision_cursor INTO @NextAgencyId
					END
					CLOSE maxrevision_cursor
					DEALLOCATE maxrevision_cursor	
					
					SELECT $Columns$
				    FROM @MaxRevision S6 LEFT JOIN TSubmission$formID2$ S1
						 ON S1.AgencyId = S6.AgencyId 
                         AND S1.ForCYMonth = S6.ForCYMonth 
				         AND S1.OnCYMonth = S6.OnCYMonth 
						 AND S1.SubmissionTypeId = S6.SubmissionTypeId
                         AND S1.Revision = S6.Revision
                    LEFT JOIN TSubmissionData$formID2$ SD 
                              ON S1.SubmissionId = SD.SubmissionId
					LEFT JOIN TFormCell FC ON FC.FormCellId= SD.FormCellId AND FC.ColumnNumber IN $ColumnNumber$ AND FC.RowNumber IN ('10E', '10F','10G','10I','10J','10K','10L','10M','10N') 
                    INNER JOIN TAgency A ON S1.AgencyId = A.AgencyId
                    INNER JOIN TState S ON A.StateId = S.StateId
					$TotalGroupBy$                    
                    $OrderBy$
--CER 1508 end
			");
            }
            else
            {
                sql.Append(@"
					DECLARE @MaxRevision TABLE
						(AgencyId varchar(10), ForCYMonth int, OnCYMonth int, SubmissionTypeId varchar(10), SubmissionTypeWeight int, Revision int)
					INSERT INTO @MaxRevision
--updated starts
		SELECT S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId, ST.SubmissionTypeWeight, S2.Revision
		FROM TSubmission$formID1$ S2
			INNER JOIN (
				SELECT S2.AgencyId, MAX(S2.OnCYMonth*10000+ST.SubmissionTypeWeight*100+S2.Revision) MaxWeight
				FROM TSubmission$formID1$ S2
					INNER JOIN TAgency A ON S2.AgencyId = A.AgencyId
					INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId AND APFW.FormId = '$formID1$' AND APFW.ProgramId = 'CN' AND APFW.CYMonthStart <= $ForCYMonthEnd$ AND APFW.CYMonthEnd >= $ForCYMonthStart$
					INNER JOIN TState S  ON A.StateId = S.StateId 
					INNER JOIN TSubmissionType ST ON S2.SubmissionTypeId = ST.SubmissionTypeId
				WHERE   ForCYMonth BETWEEN $ForCYMonthStart$ AND $ForCYMonthEnd$ AND $SAEFilter$ 
						$LocationSQL$  $TotalAgencyIdFilter$ 
				GROUP BY S2.AgencyId) SMAX ON S2.AgencyId =SMAX.AgencyId 
			INNER JOIN TSubmissionType ST ON S2.SubmissionTypeId = ST.SubmissionTypeId
		WHERE S2.ForCYMonth BETWEEN $ForCYMonthStart$ AND $ForCYMonthEnd$ AND $SAEFilter$ 
			AND (S2.OnCYMonth*10000+ST.SubmissionTypeWeight*100+S2.Revision) = SMax.MaxWeight
		--ORDER BY S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth DESC, ST.SubmissionTypeWeight DESC, S2.SubmissionTypeId DESC
--CER 1508 start
		Union
		SELECT S21.AgencyId, S21.ForCYMonth, S21.OnCYMonth, S21.SubmissionTypeId, ST.SubmissionTypeWeight, S21.Revision
		FROM TSubmission$formID2$ S21
			INNER JOIN (
				SELECT S21.AgencyId, MAX(S21.OnCYMonth*10000+ST.SubmissionTypeWeight*100+S21.Revision) MaxWeight
				FROM TSubmission$formID2$ S21
					INNER JOIN TAgency A ON S21.AgencyId = A.AgencyId
					INNER JOIN TAgency_Program_FormWhen APFW ON A.AgencyId = APFW.AgencyId AND APFW.FormId = '$formID2$' 
					AND APFW.ProgramId = 'CN' AND APFW.CYMonthStart <= $ForCYMonthEnd$ AND APFW.CYMonthEnd >= $ForCYMonthStart$
					INNER JOIN TState S ON A.StateId = S.StateId 
					INNER JOIN TSubmissionType ST ON S21.SubmissionTypeId = ST.SubmissionTypeId
				WHERE ForCYMonth BETWEEN $ForCYMonthStart$ AND $ForCYMonthEnd$ AND $SAEFilterAddOn$ 
					  $LocationSQL$  $TotalAgencyIdFilter$ 
				GROUP BY S21.AgencyId) SMAX ON S21.AgencyId = SMAX.AgencyId 
			INNER JOIN TSubmissionType ST ON S21.SubmissionTypeId = ST.SubmissionTypeId
		WHERE S21.ForCYMonth BETWEEN $ForCYMonthStart$ AND $ForCYMonthEnd$ AND $SAEFilterAddOn$ 
			AND (S21.OnCYMonth*10000+ST.SubmissionTypeWeight*100+S21.Revision) = SMax.MaxWeight
		ORDER BY 1, 2, 3 DESC, 5 DESC, 4 DESC
--CER 1508 end
---updated ends

					DECLARE @AgencyId varchar(10), @NextAgencyId varchar(10)
					SET @AgencyId = '';

					DECLARE maxrevision_cursor CURSOR FOR SELECT AgencyId FROM @MaxRevision
					OPEN maxrevision_cursor
					FETCH NEXT FROM maxrevision_cursor INTO @NextAgencyId
					WHILE @@FETCH_STATUS = 0
					BEGIN
						--IF @AgencyId = @NextAgencyId
						--BEGIN
						--	DELETE @MaxRevision
						--	WHERE CURRENT of maxrevision_cursor
						--END
 						SET @AgencyId = @NextAgencyId
						FETCH NEXT FROM maxrevision_cursor INTO @NextAgencyId
					END
					CLOSE maxrevision_cursor
					DEALLOCATE maxrevision_cursor	

					SELECT $Columns$
				    FROM @MaxRevision S6 LEFT JOIN TSubmission$formID1$ S1
						 ON S1.AgencyId = S6.AgencyId 
                         AND S1.ForCYMonth = S6.ForCYMonth 
				         AND S1.OnCYMonth = S6.OnCYMonth 
						 AND S1.SubmissionTypeId = S6.SubmissionTypeId
                         AND S1.Revision = S6.Revision
                    LEFT JOIN TSubmissionData$formID1$ SD 
                              ON S1.SubmissionId = SD.SubmissionId
					LEFT JOIN TFormCell FC ON FC.FormCellId= SD.FormCellId AND FC.ColumnNumber IN $ColumnNumber$ AND FC.RowNumber IN ('10E', '10F','10G','10I','10J','10K','10L','10M','10N') 
                    INNER JOIN TAgency A ON S1.AgencyId = A.AgencyId
                    INNER JOIN TState S ON A.StateId = S.StateId
					$TotalGroupBy$
                    --$OrderBy$
--CER 1508 start
					Union
					SELECT $ColumnsAddOn$
				    FROM @MaxRevision S6 LEFT JOIN TSubmission$formID2$ S11
						 ON S11.AgencyId = S6.AgencyId 
                         AND S11.ForCYMonth = S6.ForCYMonth 
				         AND S11.OnCYMonth = S6.OnCYMonth 
						 AND S11.SubmissionTypeId = S6.SubmissionTypeId
                         AND S11.Revision = S6.Revision
                    LEFT JOIN TSubmissionData$formID2$ SD 
                              ON S11.SubmissionId = SD.SubmissionId
					LEFT JOIN TFormCell FC ON FC.FormCellId= SD.FormCellId AND FC.ColumnNumber IN $ColumnNumber$ AND FC.RowNumber IN ('10E', '10F','10G','10I','10J','10K','10L','10M','10N') 
                    INNER JOIN TAgency A ON S11.AgencyId = A.AgencyId
                    INNER JOIN TState S ON A.StateId = S.StateId
					$TotalGroupBy$
                    $OrderBy$

--CER 1508 end
			");
            }

			if (location == "ALL") {
				switch(sqlType) {
					case SQL_INDV_SA_RO:	sql.Replace("$Columns$", "S.Name AS StateName, S1.AgencyId, A.Name AS AgencyName, S6.ForCYMonth, S6.SubmissionTypeId, S6.Revision, SD.FormCellId, SD.CellValue, '$formID1$' AS TableFlag");
						sql.Replace("$ColumnsAddOn$", "S.Name AS StateName, S11.AgencyId, A.Name AS AgencyName, S6.ForCYMonth, S6.SubmissionTypeId, S6.Revision, SD.FormCellId, SD.CellValue, '$formID2$' AS TableFlag");	//CER 1508
						sql.Replace("$LocationSQL$", "");
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "");
						sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S6.ForCYMonth, S6.SubmissionTypeId, SD.FormCellId");
						break;
					case SQL_REGION_US_TOTAL:			
						sql.Replace("$Columns$", "SD.FormCellId, SUM(SD.CellValue), '$formID1$' AS TableFlag");
						sql.Replace("$ColumnsAddOn$", "SD.FormCellId, SUM(SD.CellValue), '$formID2$' AS TableFlag");	//CER 1508
						sql.Replace("$LocationSQL$", "");
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "GROUP BY SD.FormCellId");
						sql.Replace("$OrderBy$", "ORDER BY SD.FormCellId");
						break;
				}
			}
			else if (Convert.ToInt32(location) < 0) {	//Region
				switch(sqlType) {
					case SQL_INDV_SA_RO:	sql.Replace("$Columns$", "S.Name AS StateName, S1.AgencyId, A.Name AS AgencyName, S6.ForCYMonth, S6.OnCYMonth, S6.SubmissionTypeId, S6.Revision, SD.FormCellId, SD.CellValue, '$formID1$' AS TableFlag");
						sql.Replace("$ColumnsAddOn$", "S.Name AS StateName, S11.AgencyId, A.Name AS AgencyName, S6.ForCYMonth, S6.OnCYMonth, S6.SubmissionTypeId, S6.Revision, SD.FormCellId, SD.CellValue, '$formID2$' AS TableFlag");	//CER 1508
						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "");
						sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S6.ForCYMonth, S6.SubmissionTypeId, SD.FormCellId");
						break;
					case SQL_REGION_US_TOTAL:			
						sql.Replace("$Columns$", "SD.FormCellId, SUM(SD.CellValue), '$formID1$' AS TableFlag");
						sql.Replace("$ColumnsAddOn$", "SD.FormCellId, SUM(SD.CellValue), '$formID2$' AS TableFlag");	//CER 1508
						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "GROUP BY SD.FormCellId");
						sql.Replace("$OrderBy$", "ORDER BY SD.FormCellId");
						break;
				}
			}
			else {	//State
				switch(sqlType) {
					case SQL_INDV_SA_RO:	sql.Replace("$Columns$", "S.Name AS StateName, S1.AgencyId, A.Name AS AgencyName, S6.ForCYMonth, S6.OnCYMonth, S6.SubmissionTypeId, S6.Revision, SD.FormCellId, SD.CellValue, '$formID1$' AS TableFlag");
						sql.Replace("$ColumnsAddOn$", "S.Name AS StateName, S11.AgencyId, A.Name AS AgencyName, S6.ForCYMonth, S6.OnCYMonth, S6.SubmissionTypeId, S6.Revision, SD.FormCellId, SD.CellValue, '$formID2$' AS TableFlag");	//CER 1508
						sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "");
						//sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S6.ForCYMonth, S6.SubmissionTypeId, SD.FormCellId");
						sql.Replace("$OrderBy$", "ORDER BY 2, 4, 6, 8");	//CER 1508
						break;
				}
			}

			switch (quarter) {
				case "1":
				case "2":
				case "3":
				case "4":	/*
							 * Do NOT include Close SAE report for Q4 even if one is submitted in Q4.  
							 * The following SQL clause will return no SAE submission for Q1 thru Q4.
							 */
					sql.Replace("$SAEFilter$", "((OnCYMonth = ForCYMonth) AND (S2.SubmissionTypeId = 'INITIAL'))");
					sql.Replace("$SAEFilterAddOn$", "((OnCYMonth = ForCYMonth) AND (S21.SubmissionTypeId = 'INITIAL'))");  //CER 1508
					break;
				default:	/*
							 * For Q5/Q6/Q7/Q8/QF, get SAE report that is submitted from Q4 onwards.
							 */
                    if (FiscalYear > 2010)
                    {
                        sql.Replace("$SAEFilter$", "(((S2.SubmissionTypeId = 'CLOSE') AND (OnCYMonth = $SAEOnCYMonthStart$)) OR ((OnCYMonth > $SAEOnCYMonthStart$) AND (OnCYMonth <= $SAEOnCYMonthEnd$)))");

                    }
                    else
                    {
                        sql.Replace("$SAEFilter$", "(((S2.SubmissionTypeId = 'CLOSESAE') AND (OnCYMonth = $SAEOnCYMonthStart$)) OR ((OnCYMonth > $SAEOnCYMonthStart$) AND (OnCYMonth <= $SAEOnCYMonthEnd$)))");
                    }
					sql.Replace("$SAEFilterAddOn$", "(((S21.SubmissionTypeId = 'CLOSE') AND (OnCYMonth = $SAEOnCYMonthStart$)) OR ((OnCYMonth > $SAEOnCYMonthStart$) AND (OnCYMonth <= $SAEOnCYMonthEnd$)))");  //CER 1508
					break;
			}

			/*
			 * For Q1 through Q7 and QF, finalSAESQL will include CLOSESAE if submitted within
			 * these quarters.
			 * For Q8, finalSAESQL will exclude CLOSESAE even if it is submitted in Q8.  This
			 * is to distinguish Q8 from QF.
			 */
			sql.Replace("$ForCYMonthStart$", forCYMonthStart);
			sql.Replace("$ForCYMonthEnd$", forCYMonthEnd);
			sql.Replace("$SAEOnCYMonthStart$", SAEOnCYMonthStart);
			sql.Replace("$SAEOnCYMonthEnd$", SAEOnCYMonthEnd);

            /*
             * After FY2011, 777CNSAE will include column 2 (Sponsor Admin) vlaue. 
             * */
            if (FiscalYear > 2011)
            {
                sql.Replace("$ColumnNumber$", "('2','11','12')");
            }
            else
            {
                sql.Replace("$ColumnNumber$", "('11','12')");
            }

			if(FiscalYear>2010) {
				sql.Replace("$formID1$","777");
				sql.Replace("$formID2$","777SAE");
			}
			else {
				sql.Replace("$formID1$","269CN");
				sql.Replace("$formID2$","269SAE");
			}

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}                 


		private void CategorizeAgencyId (DataSet dsNonSAE, DataSet dsSAE) {
			string agencyId;

			SAArray.Clear();

			DataTable dt = dsNonSAE.Tables[0];
			for (int i = 0; i < dt.Rows.Count; i++) {
				agencyId = dt.Rows[i][1].ToString();
				if (!SAArray.Contains(agencyId))
					SAArray.Add(agencyId);
			}
			dt = dsSAE.Tables[0];
			for (int i = 0; i < dt.Rows.Count; i++) {
				agencyId = dt.Rows[i][1].ToString();
				if (!SAArray.Contains(agencyId))
					SAArray.Add(agencyId);
			}

			SAArray.Sort();
		}


		private bool BindData(string region, string worksheetName,
			string reportDate, string reportTime,
			DataView dvNonSAE, DataView dvSAE, int sqlType) {
			SAWorksheet sheet;
			int  colFormCellId, colCellValue;//colForCYMonth = 0, colSubmissionTypeId=0, colRevision=0,
			string agencyId = " ", stateName = "", agencyName = "", forCYMonth = "", fiscalQuarter = "", onCYMonth = "", saeFiscalQuarter ="";
			string submissionTypeId, revision,  formCellId;
			string SAETable;	//CER 1508, indicates SAE data comes from 269CN or 269SAE

			worksheetNameArray.Add(worksheetName);
			sheet = createOneSheet();

			sheet.Cells[8, 2].Value = "";
			sheet.Cells[8, 3].Value = "";
			sheet.Cells[8, 4].Value = "";
			sheet.Cells[53, 1].Value = "";

			if (sqlType == SQL_INDV_SA_RO) {
				foreach (DataRowView row in dvNonSAE) {
					stateName = row[0].ToString();
					agencyId = row[1].ToString();
					agencyName = row[2].ToString();
					forCYMonth = row[3].ToString();
					submissionTypeId = row[5].ToString();
					revision = Convert.ToInt32(row[6]).ToString("00");

					switch(forCYMonth.Substring(4, 2)) 
					{
						case "12":	fiscalQuarter = "1"; break;
						case "03":	fiscalQuarter = "2"; break;
						case "06":	fiscalQuarter = "3"; break;
						case "09":	fiscalQuarter = "4"; break;
					}

					switch (submissionTypeId) 
					{
						case "CLOSE":	
                        //case "CLOSEASE":
							sheet.Cells[8,2].Value = "F";
							sheet.Cells[8,3].Value = "00"; //revision;
							break;
						case "INITIAL":	
							sheet.Cells[8,2].Value = fiscalQuarter;
							sheet.Cells[8,3].Value = "";
							break;
					}
                    //CR2195 comment out
                    //if ((quarter == "5") || (quarter == "6") || (quarter == "7") || (quarter == "8") || (quarter == "F"))
                    //{
                    //    sheet.Cells[8,4].Value = "*";
                    //    //sheet.Cells[53, 1].Value = "       *  SAE is not final.";
                    //    sheet.Cells[53, 1].Value = "       1/ SAE is QTR" + fiscalQuarter + ", not final.";
                    //}
                    //CR2195 comment out
					break;
				}
				foreach (DataRowView row in dvSAE) {
					stateName = row[0].ToString();
					agencyId = row[1].ToString();
					agencyName = row[2].ToString();
					forCYMonth = row[3].ToString();
					onCYMonth = row[4].ToString();
					submissionTypeId = row[5].ToString();
					revision = Convert.ToInt32(row[6]).ToString("00");
					SAETable = row[9].ToString();

//					if (dvNonSAE.Count == 0) {
//						sheet.Cells[8,2].Value = "F";
//						//sheet.Cells[8,3].Value = "00";
//						sheet.Cells[8,3].Value = revision;
//					}

					//CER 1508
					if (forCYMonth.Substring(0, 4) == onCYMonth.Substring(0, 4))
					{
						switch(forCYMonth.Substring(4, 2)) 
						{
							case "12":	fiscalQuarter = "1"; break;
							case "03":	fiscalQuarter = "2"; break;
							case "06":	fiscalQuarter = "3"; break;
							case "09":	fiscalQuarter = "4"; break;
						}
					}
					else	//year of forCYMonth + 1 == year of onCYMonth
					{
						if (onCYMonth.Substring(4, 2) == "12")
							fiscalQuarter = "5";
						if (onCYMonth.Substring(4, 2) == "03")
							fiscalQuarter = "6";
						if (onCYMonth.Substring(4, 2) == "06")
							fiscalQuarter = "7";
						if (onCYMonth.Substring(4, 2) == "09")
							fiscalQuarter = "8";
					}
					//CER 1508


                    //CER 2195
                    if (forCYMonth.Substring(0, 6) == onCYMonth.Substring(0, 6))
                    {
                        switch (onCYMonth.Substring(4, 2))
                        {
                            case "12": saeFiscalQuarter = "1"; break;
                            case "03": saeFiscalQuarter = "2"; break;
                            case "06": saeFiscalQuarter = "3"; break;
                            case "09": saeFiscalQuarter = "4"; break;
                        }
                    }
                    else	//year of forCYMonth + 1 == year of onCYMonth
                    {
                        if (onCYMonth.Substring(4, 2) == "12")
                            saeFiscalQuarter = "5";
                        if (onCYMonth.Substring(4, 2) == "03")
                            saeFiscalQuarter = "6";
                        if (onCYMonth.Substring(4, 2) == "06")
                            saeFiscalQuarter = "7";
                        if (onCYMonth.Substring(4, 2) == "09")
                            saeFiscalQuarter = "8";
                    }
                    //CER 2195

					if (submissionTypeId == "INITIAL")
					{
						if (Convert.ToString(sheet.Cells[8, 2].Value) != "F")
							sheet.Cells[8, 2].Value = fiscalQuarter;
						if (quarter == "F")
						{
							sheet.Cells[8, 3].Value = "";
						}
						else
						{
							if (Convert.ToString(sheet.Cells[8, 2].Value) == "F")
								sheet.Cells[8, 3].Value = "00";
							else
								sheet.Cells[8, 3].Value = "";
						}
						if ((quarter == "5") || (quarter == "6") || (quarter == "7") || (quarter == "8") || (quarter == "F"))
						{
							sheet.Cells[8, 4].Value = "*";
							//sheet.Cells[53, 1].Value = "       *  SAE is not final.";
                            sheet.Cells[53, 1].Value = "       1/ SAE is QTR" + saeFiscalQuarter + ", not final.";
						}
					}
					else {
//						if (sheet.Cells[8,2].Value.ToString() == "F"){
						sheet.Cells[8, 2].Value = "F";
						sheet.Cells[8, 3].Value = revision;
						sheet.Cells[8, 4].Value = "";
						sheet.Cells[53, 1].Value = "";
						/*
						 * The revision number shown in Cells[8,3] concerns non-SAE closeout report.
						 */
						//sheet.Cells[8,3].Value = "00";
					}
					break;
				}
				sheet.Cells[8,3].Format.Number = "00";

//				colForCYMonth = 3;
//				colSubmissionTypeId = 5;
//				colRevision = 6;
				colFormCellId = 7;
				colCellValue = 8;

				//sheet.Cells[46,1].Value = "Status Codes:  30 = 30-Day FNS-10;  60 = 60-Day;  90 = 90-Day;  * = Estimated;  R## = Revised 90-Day;  CO = Closeout;  CO## = Revised Closeout;  *** = No Code";
			}
			else {  //sqlType == SQL_STATE_TOTAL or SQL_REGION_US_TOTAL
				//colForCYMonth = 0;
				colFormCellId = 0;
				colCellValue = 1;

				stateName = region.Replace("Region:  ", "");
				agencyId = "";
				sheet.Cells[8,2].Value = "";
				sheet.Cells[8,3].Value = "";
				sheet.Cells[8,4].Value = "";

				////Do not display Status Code footnote on regional or national total worksheet
				//sheet.Cells[46,1].Value = "";
			}


			// Report Header
			sheet.Cells[2,1].Value = region;
			if(FiscalYear >= 2011)
				sheet.Cells[3,2].Value = "CN STATUS OF OUTLAYS AND OBLIGATIONS (FNS-777)";
			sheet.Cells[4,2].Value = FYHeader;
			sheet.Cells[1,11].Value = reportDate;
			sheet.Cells[2,11].Value = reportTime;
			sheet.Cells[8,1].Value = stateName;
			sheet.Cells[9,1].Value = agencyName;
			sheet.Cells[10,1].Value = agencyId;
			sheet.Cells[10,1].Format.Number = "0000000";

			foreach (DataRowView row in dvNonSAE) {
				formCellId = row[colFormCellId].ToString();
				if (formCellId != "") {
//					switch(formCellId.Substring(13).Trim()) {
					switch(formCellId.Split('.')[2]+"."+formCellId.Split('.')[3]) {
						case "10E.1":	sheet.Cells[8,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10E.2":	sheet.Cells[8,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10E.3":	sheet.Cells[8,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10E.4":	sheet.Cells[8,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10E.5":	sheet.Cells[8,11].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10E.6":	sheet.Cells[20,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10E.7":	sheet.Cells[20,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10E.8":	sheet.Cells[20,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10E.9":	sheet.Cells[20,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10E.11":	sheet.Cells[32,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10E.12":	sheet.Cells[32,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10E.13":	sheet.Cells[32,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10E.14":	sheet.Cells[32,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10E.15":	sheet.Cells[32,11].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10E.16":	sheet.Cells[43,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10E.17":	sheet.Cells[43,8].Value = Convert.ToDouble(row[colCellValue]); break;
							//						case "10E.20":	sheet.Cells[43,9].Value = Convert.ToDouble(row[colCellValue]); break;
							//-------------------------------------------------------------------------------------
						case "10F.1":	sheet.Cells[9,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10F.2":	sheet.Cells[9,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10F.3":	sheet.Cells[9,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10F.4":	sheet.Cells[9,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10F.5":	sheet.Cells[9,11].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10F.6":	sheet.Cells[21,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10F.7":	sheet.Cells[21,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10F.8":	sheet.Cells[21,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10F.9":	sheet.Cells[21,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10F.11":	sheet.Cells[33,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10F.12":	sheet.Cells[33,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10F.13":	sheet.Cells[33,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10F.14":	sheet.Cells[33,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10F.15":	sheet.Cells[33,11].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10F.16":	sheet.Cells[44,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10F.17":	sheet.Cells[44,8].Value = Convert.ToDouble(row[colCellValue]); break;
							//						case "10F.20":	sheet.Cells[44,9].Value = Convert.ToDouble(row[colCellValue]); break;
							//-------------------------------------------------------------------------------------
						case "10G.1":	sheet.Cells[10,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10G.2":	sheet.Cells[10,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10G.3":	sheet.Cells[10,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10G.4":	sheet.Cells[10,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10G.5":	sheet.Cells[10,11].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10G.6":	sheet.Cells[22,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10G.7":	sheet.Cells[22,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10G.8":	sheet.Cells[22,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10G.9":	sheet.Cells[22,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10G.11":	sheet.Cells[34,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10G.12":	sheet.Cells[34,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10G.13":	sheet.Cells[34,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10G.14":	sheet.Cells[34,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10G.15":	sheet.Cells[34,11].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10G.16":	sheet.Cells[45,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10G.17":	sheet.Cells[45,8].Value = Convert.ToDouble(row[colCellValue]); break;
							//						case "10G.20":	sheet.Cells[45,9].Value = Convert.ToDouble(row[colCellValue]); break;
							//-------------------------------------------------------------------------------------
						case "10I.1":	sheet.Cells[11,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10I.2":	sheet.Cells[11,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10I.3":	sheet.Cells[11,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10I.4":	sheet.Cells[11,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10I.5":	sheet.Cells[11,11].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10I.6":	sheet.Cells[23,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10I.7":	sheet.Cells[23,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10I.8":	sheet.Cells[23,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10I.9":	sheet.Cells[23,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10I.11":	sheet.Cells[35,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10I.12":	sheet.Cells[35,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10I.13":	sheet.Cells[35,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10I.14":	sheet.Cells[35,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10I.15":	sheet.Cells[35,11].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10I.16":	sheet.Cells[46,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10I.17":	sheet.Cells[46,8].Value = Convert.ToDouble(row[colCellValue]); break;
							//						case "10I.20":	sheet.Cells[46,9].Value = Convert.ToDouble(row[colCellValue]); break;
							//-------------------------------------------------------------------------------------
						case "10J.1":	sheet.Cells[12,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10J.2":	sheet.Cells[12,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10J.3":	sheet.Cells[12,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10J.4":	sheet.Cells[12,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10J.5":	sheet.Cells[12,11].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10J.6":	sheet.Cells[24,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10J.7":	sheet.Cells[24,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10J.8":	sheet.Cells[24,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10J.9":	sheet.Cells[24,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10J.11":	sheet.Cells[36,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10J.12":	sheet.Cells[36,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10J.13":	sheet.Cells[36,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10J.14":	sheet.Cells[36,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10J.15":	sheet.Cells[36,11].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10J.16":	sheet.Cells[47,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10J.17":	sheet.Cells[47,8].Value = Convert.ToDouble(row[colCellValue]); break;
							//						case "10J.20":	sheet.Cells[47,9].Value = Convert.ToDouble(row[colCellValue]); break;
							//-------------------------------------------------------------------------------------
						case "10K.1":	sheet.Cells[13,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10K.2":	sheet.Cells[13,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10K.3":	sheet.Cells[13,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10K.4":	sheet.Cells[13,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10K.5":	sheet.Cells[13,11].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10K.6":	sheet.Cells[25,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10K.7":	sheet.Cells[25,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10K.8":	sheet.Cells[25,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10K.9":	sheet.Cells[25,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10K.11":	sheet.Cells[37,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10K.12":	sheet.Cells[37,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10K.13":	sheet.Cells[37,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10K.14":	sheet.Cells[37,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10K.15":	sheet.Cells[37,11].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10K.16":	sheet.Cells[48,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10K.17":	sheet.Cells[48,8].Value = Convert.ToDouble(row[colCellValue]); break;
							//						case "10K.20":	sheet.Cells[48,9].Value = Convert.ToDouble(row[colCellValue]); break;
							//-------------------------------------------------------------------------------------
						case "10L.1":	sheet.Cells[14,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10L.2":	sheet.Cells[14,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10L.3":	sheet.Cells[14,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10L.4":	sheet.Cells[14,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10L.5":	sheet.Cells[14,11].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10L.6":	sheet.Cells[26,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10L.7":	sheet.Cells[26,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10L.8":	sheet.Cells[26,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10L.9":	sheet.Cells[26,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10L.11":	sheet.Cells[38,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10L.12":	sheet.Cells[38,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10L.13":	sheet.Cells[38,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10L.14":	sheet.Cells[38,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10L.15":	sheet.Cells[38,11].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10L.16":	sheet.Cells[49,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10L.17":	sheet.Cells[49,8].Value = Convert.ToDouble(row[colCellValue]); break;
							//						case "10L.20":	sheet.Cells[49,9].Value = Convert.ToDouble(row[colCellValue]); break;
							//-------------------------------------------------------------------------------------
						case "10M.1":	sheet.Cells[15,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10M.2":	sheet.Cells[15,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10M.3":	sheet.Cells[15,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10M.4":	sheet.Cells[15,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10M.5":	sheet.Cells[15,11].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10M.6":	sheet.Cells[27,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10M.7":	sheet.Cells[27,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10M.8":	sheet.Cells[27,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10M.9":	sheet.Cells[27,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10M.11":	sheet.Cells[39,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10M.12":	sheet.Cells[39,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10M.13":	sheet.Cells[39,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10M.14":	sheet.Cells[39,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10M.15":	sheet.Cells[39,11].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10M.16":	sheet.Cells[50,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10M.17":	sheet.Cells[50,8].Value = Convert.ToDouble(row[colCellValue]); break;
							//						case "10M.20":	sheet.Cells[50,9].Value = Convert.ToDouble(row[colCellValue]); break;
							//-------------------------------------------------------------------------------------
						case "10N.1":	sheet.Cells[16,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10N.2":	sheet.Cells[16,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10N.3":	sheet.Cells[16,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10N.4":	sheet.Cells[16,10].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10N.5":	sheet.Cells[16,11].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10N.6":	sheet.Cells[28,7].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10N.7":	sheet.Cells[28,8].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10N.8":	sheet.Cells[28,9].Value = Convert.ToDouble(row[colCellValue]); break;
						case "10N.9":	sheet.Cells[28,10].Value = Convert.ToDouble(row[colCellValue]); break;
					}
				}
			}


			foreach (DataRowView row in dvSAE) {
//				formCellId = row[colFormCellId].ToString();	//CER 1508
				if (row[colFormCellId].ToString().Trim().Length == 0)
					continue;

//				if (row[colFormCellId].ToString().IndexOf("SAE") > 0)
//					formCellId = row[colFormCellId].ToString().Substring(14).Trim();
//				else
//					formCellId = row[colFormCellId].ToString().Substring(13).Trim();
				formCellId = row[colFormCellId].ToString().Split('.')[2]+"."+row[colFormCellId].ToString().Split('.')[3];
				if (formCellId != "") 
				{
//					switch(formCellId.Substring(13).Trim()) {
					switch(formCellId) {
						/*
						case "10E.11":	sheet.Cells[32,7].Value = Convert.ToDouble(sheet.Cells[32,7].Value) + Convert.ToDouble(row[colCellValue]); break;	//CER 1508 following 16 lines
						case "10F.11":	sheet.Cells[33,7].Value = Convert.ToDouble(sheet.Cells[33,7].Value) + Convert.ToDouble(row[colCellValue]); break;
						case "10G.11":	sheet.Cells[34,7].Value = Convert.ToDouble(sheet.Cells[34,7].Value) + Convert.ToDouble(row[colCellValue]); break;
						case "10I.11":	sheet.Cells[35,7].Value = Convert.ToDouble(sheet.Cells[35,7].Value) + Convert.ToDouble(row[colCellValue]); break;
						case "10J.11":	sheet.Cells[36,7].Value = Convert.ToDouble(sheet.Cells[36,7].Value) + Convert.ToDouble(row[colCellValue]); break;
						case "10K.11":	sheet.Cells[37,7].Value = Convert.ToDouble(sheet.Cells[37,7].Value) + Convert.ToDouble(row[colCellValue]); break;
						case "10L.11":	sheet.Cells[38,7].Value = Convert.ToDouble(sheet.Cells[38,7].Value) + Convert.ToDouble(row[colCellValue]); break;
						case "10M.11":	sheet.Cells[39,7].Value = Convert.ToDouble(sheet.Cells[39,7].Value) + Convert.ToDouble(row[colCellValue]); break;
							//------------------------------------------------------------------------------------
						case "10E.12":	sheet.Cells[32,8].Value = Convert.ToDouble(sheet.Cells[32,8].Value) + Convert.ToDouble(row[colCellValue]); break;
						case "10F.12":	sheet.Cells[33,8].Value = Convert.ToDouble(sheet.Cells[33,8].Value) + Convert.ToDouble(row[colCellValue]); break;
						case "10G.12":	sheet.Cells[34,8].Value = Convert.ToDouble(sheet.Cells[34,8].Value) + Convert.ToDouble(row[colCellValue]); break;
						case "10I.12":	sheet.Cells[35,8].Value = Convert.ToDouble(sheet.Cells[35,8].Value) + Convert.ToDouble(row[colCellValue]); break;
						case "10J.12":	sheet.Cells[36,8].Value = Convert.ToDouble(sheet.Cells[36,8].Value) + Convert.ToDouble(row[colCellValue]); break;
						case "10K.12":	sheet.Cells[37,8].Value = Convert.ToDouble(sheet.Cells[37,8].Value) + Convert.ToDouble(row[colCellValue]); break;
						case "10L.12":	sheet.Cells[38,8].Value = Convert.ToDouble(sheet.Cells[38,8].Value) + Convert.ToDouble(row[colCellValue]); break;
						case "10M.12":	sheet.Cells[39,8].Value = Convert.ToDouble(sheet.Cells[39,8].Value) + Convert.ToDouble(row[colCellValue]); break;
						*/												
                        case "10E.2": sheet.Cells[8, 8].Value = Convert.ToDouble(row[colCellValue]); break;
                        case "10F.2": sheet.Cells[9, 8].Value = Convert.ToDouble(row[colCellValue]); break;
                        case "10G.2": sheet.Cells[10, 8].Value = Convert.ToDouble(row[colCellValue]); break;
                        case "10I.2": sheet.Cells[11, 8].Value = Convert.ToDouble(row[colCellValue]); break;
                        case "10J.2": sheet.Cells[12, 8].Value = Convert.ToDouble(row[colCellValue]); break;
                        case "10K.2": sheet.Cells[13, 8].Value = Convert.ToDouble(row[colCellValue]); break;
                        case "10L.2": sheet.Cells[14, 8].Value = Convert.ToDouble(row[colCellValue]); break;
                        case "10M.2": sheet.Cells[15, 8].Value = Convert.ToDouble(row[colCellValue]); break;
                        case "10N.2": sheet.Cells[16, 8].Value = Convert.ToDouble(row[colCellValue]); break;
                        //Change the above code by Francis on 04/23/2009 to make CellValue to be empty instead of 0 if there is no data
						case "10E.11":	sheet.Cells[32,7].Value = (sheet.Cells[32,7].Value.ToString() == "" ? 0 : Convert.ToDouble(sheet.Cells[32,7].Value)) + Convert.ToDouble(row[colCellValue]); break;	//CER 1508 following 16 lines
						case "10F.11":	sheet.Cells[33,7].Value = (sheet.Cells[33,7].Value.ToString() == "" ? 0 : Convert.ToDouble(sheet.Cells[33,7].Value)) + Convert.ToDouble(row[colCellValue]); break;
						case "10G.11":	sheet.Cells[34,7].Value = (sheet.Cells[34,7].Value.ToString() == "" ? 0 : Convert.ToDouble(sheet.Cells[34,7].Value)) + Convert.ToDouble(row[colCellValue]); break;
						case "10I.11":	sheet.Cells[35,7].Value = (sheet.Cells[35,7].Value.ToString() == "" ? 0 : Convert.ToDouble(sheet.Cells[35,7].Value)) + Convert.ToDouble(row[colCellValue]); break;
						case "10J.11":	sheet.Cells[36,7].Value = (sheet.Cells[36,7].Value.ToString() == "" ? 0 : Convert.ToDouble(sheet.Cells[36,7].Value)) + Convert.ToDouble(row[colCellValue]); break;
						case "10K.11":	sheet.Cells[37,7].Value = (sheet.Cells[37,7].Value.ToString() == "" ? 0 : Convert.ToDouble(sheet.Cells[37,7].Value)) + Convert.ToDouble(row[colCellValue]); break;
						case "10L.11":	sheet.Cells[38,7].Value = (sheet.Cells[38,7].Value.ToString() == "" ? 0 : Convert.ToDouble(sheet.Cells[38,7].Value)) + Convert.ToDouble(row[colCellValue]); break;
						case "10M.11":	sheet.Cells[39,7].Value = (sheet.Cells[39,7].Value.ToString() == "" ? 0 : Convert.ToDouble(sheet.Cells[39,7].Value)) + Convert.ToDouble(row[colCellValue]); break;
							//------------------------------------------------------------------------------------
						case "10E.12":	sheet.Cells[32,8].Value = (sheet.Cells[32,8].Value.ToString() == "" ? 0 : Convert.ToDouble(sheet.Cells[32,8].Value)) + Convert.ToDouble(row[colCellValue]); break;
						case "10F.12":	sheet.Cells[33,8].Value = (sheet.Cells[33,8].Value.ToString() == "" ? 0 : Convert.ToDouble(sheet.Cells[33,8].Value)) + Convert.ToDouble(row[colCellValue]); break;
						case "10G.12":	sheet.Cells[34,8].Value = (sheet.Cells[34,8].Value.ToString() == "" ? 0 : Convert.ToDouble(sheet.Cells[34,8].Value)) + Convert.ToDouble(row[colCellValue]); break;
						case "10I.12":	sheet.Cells[35,8].Value = (sheet.Cells[35,8].Value.ToString() == "" ? 0 : Convert.ToDouble(sheet.Cells[35,8].Value)) + Convert.ToDouble(row[colCellValue]); break;
						case "10J.12":	sheet.Cells[36,8].Value = (sheet.Cells[36,8].Value.ToString() == "" ? 0 : Convert.ToDouble(sheet.Cells[36,8].Value)) + Convert.ToDouble(row[colCellValue]); break;
						case "10K.12":	sheet.Cells[37,8].Value = (sheet.Cells[37,8].Value.ToString() == "" ? 0 : Convert.ToDouble(sheet.Cells[37,8].Value)) + Convert.ToDouble(row[colCellValue]); break;
						case "10L.12":	sheet.Cells[38,8].Value = (sheet.Cells[38,8].Value.ToString() == "" ? 0 : Convert.ToDouble(sheet.Cells[38,8].Value)) + Convert.ToDouble(row[colCellValue]); break;
						case "10M.12":	sheet.Cells[39,8].Value = (sheet.Cells[39,8].Value.ToString() == "" ? 0 : Convert.ToDouble(sheet.Cells[39,8].Value)) + Convert.ToDouble(row[colCellValue]); break;
						//------------------------------------------------------------------------------------
							//						case "10E.20":	sheet.Cells[43,9].Value = Convert.ToDouble(row[colCellValue]); break;
							//						case "10F.20":	sheet.Cells[44,9].Value = Convert.ToDouble(row[colCellValue]); break;
							//						case "10G.20":	sheet.Cells[45,9].Value = Convert.ToDouble(row[colCellValue]); break;
							//						case "10I.20":	sheet.Cells[46,9].Value = Convert.ToDouble(row[colCellValue]); break;
							//						case "10J.20":	sheet.Cells[47,9].Value = Convert.ToDouble(row[colCellValue]); break;
							//						case "10K.20":	sheet.Cells[48,9].Value = Convert.ToDouble(row[colCellValue]); break;
							//						case "10L.20":	sheet.Cells[49,9].Value = Convert.ToDouble(row[colCellValue]); break;
							//						case "10M.20":	sheet.Cells[50,9].Value = Convert.ToDouble(row[colCellValue]); break;
					}
				}
			}

			return true;
		}


		private void GenerateRegionTotals(string regionId, string regionName, string regionShortName, 
			string reportDate, string reportTime) {
			DataSet dsNonSAE = GetSubmission269CNNonSAEData(regionId, SQL_REGION_US_TOTAL);
			DataView dvNonSAE = dsNonSAE.Tables[0].DefaultView;
			//dvNonSAE.RowFilter = "NOT ((FormCellId LIKE '%11') OR (FormCellId LIKE '%12'))";
			
			DataSet dsSAE = GetSubmission269CNSAEData(regionId, SQL_REGION_US_TOTAL);
			DataView dvSAE = dsSAE.Tables[0].DefaultView; 
			dvSAE.RowFilter = "(FormCellId LIKE '%11') OR (FormCellId LIKE '%12')";

			string regionCaption = "Region:  " + regionName ;
			string worksheetName = regionShortName + " Total";
			BindData(regionCaption, worksheetName, reportDate, reportTime, dvNonSAE, dvSAE, SQL_REGION_US_TOTAL);
		}

		
		private void GenerateUSTotals(string reportDate, string reportTime) {
			DataSet dsNonSAE = GetSubmission269CNNonSAEData("ALL", SQL_REGION_US_TOTAL);
			DataView dvNonSAE = dsNonSAE.Tables[0].DefaultView;
			//dvNonSAE.RowFilter = "NOT ((FormCellId LIKE '%11') OR (FormCellId LIKE '%12'))";

			DataSet dsSAE = GetSubmission269CNSAEData("ALL", SQL_REGION_US_TOTAL);
			DataView dvSAE = dsSAE.Tables[0].DefaultView;
			//dvSAE.RowFilter = "NOT ((FormCellId LIKE '%11') OR (FormCellId LIKE '%12'))";
			
			BindData("National Total", "U.S. Total", reportDate, reportTime, dvNonSAE, dvSAE, SQL_REGION_US_TOTAL);
		}
        

		private string GetRegionName(DataTable dtRegion, string regionId) {
			string RegionName = "";

			if (dtRegion.Rows.Count > 0) {
				for (int i=0; i<dtRegion.Rows.Count; i++) {
					if (dtRegion.Rows[i][0].ToString() == regionId) {
						RegionName = dtRegion.Rows[i][1].ToString();
						break;
					}
				}
			}

			return RegionName;
		}

		private string GetRegionShortName(DataTable dtRegion, string regionId) {
			string Name = "";

			if (dtRegion.Rows.Count > 0) {
				for (int i=0; i<dtRegion.Rows.Count; i++) {
					if (dtRegion.Rows[i][0].ToString() == regionId) {
						Name = dtRegion.Rows[i][2].ToString();
						break;
					}
				}
			}

			return Name;
		}


		private string GetStateAbbr(DataSet dsState, string stateId) {
			for (int i = 0; i < dsState.Tables[0].Rows.Count; i++) {
				if (Convert.ToInt32(dsState.Tables[0].Rows[i][3].ToString()) ==
					Convert.ToInt32(stateId)) {
					return dsState.Tables[0].Rows[i][4].ToString();
				}
			}

			return "";
		}
	
	
		private bool IsDatasetNull(DataSet ds) {
			bool hasData = false; 

			for (int i=0; i<ds.Tables[0].Rows.Count; i++) {
				//check the original CellValue column for NULL value
				if (ds.Tables[0].Rows[i][3] != DBNull.Value) {
					hasData = true;
					break;
				}
			}

			return !hasData;
		}

		private SAWorksheet createOneSheet() {

			xlApp.Worksheets[1].Copy(); 
			SAWorksheet sheet = xlApp.Worksheets[worksheetNameArray.Count+1]; 
			sheet.ShowGridlines = 0;

			/*
			 * Re-initialize new worksheet
			 */
			/*
			for (int row=8; row<=16; row++)
				for (int col=7; col<=11; col++) {
					sheet.Cells[row,col].Value = 0;
				}
			for (int row=20; row<=28; row++)
				for (int col=7; col<=10; col++) {
					sheet.Cells[row,col].Value = 0;
				}
			for (int row=32; row<=39; row++)
				for (int col=7; col<=11; col++) {
					sheet.Cells[row,col].Value = 0;
				}
			for (int row=43; row<=50; row++)
				for (int col=7; col<=9; col++) {
					sheet.Cells[row,col].Value = 0;
				}
			*/
			//Change the above initialization by Francis on 04/23/2009 to make CellValue to be empty instead of 0 if there is no data
			
            //for (int row=8; row<=16; row++)
            //    for (int col=7; col<=11; col++) 
            //    {
            //        sheet.Cells[row,col].Value = "";
            //    }
            //for (int row=20; row<=28; row++)
            //    for (int col=7; col<=10; col++) 
            //    {
            //        sheet.Cells[row,col].Value = "";
            //    }
            //for (int row=32; row<=39; row++)
            //    for (int col=7; col<=11; col++) 
            //    {
            //        sheet.Cells[row,col].Value = "";
            //    }
            //for (int row=43; row<=50; row++)
            //    for (int col=7; col<=9; col++) 
            //    {
            //        sheet.Cells[row,col].Value = "";
            //    }
			return sheet; 
		}


		protected override void GetTimeList() {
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
