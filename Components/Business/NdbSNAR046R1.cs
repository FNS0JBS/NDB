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

namespace Ndb8.Business 
{

	public class NdbSNAR046R1 : NdbReport 
	{
		//		Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
		string agencyId1;
        private string Getmeasuresql;//added now
		protected string[] timeArray;
		protected string[] projectArray;
		int reportYear, monthCount, monthCountexeption;
		string CYMonthStart, CYMonthEnd, FYHeader;
		string reportDate, reportTime;
		ArrayList SAArray = new ArrayList();
		ArrayList ROArray = new ArrayList();
		ArrayList worksheetNameArray = new ArrayList();
		SAWorksheet sheet;
		

		const int SQL_INDV_SA_RO = 0;
		const int SQL_STATE_TOTAL = 1;
		const int SQL_REGION_US_TOTAL = 2;


		public NdbSNAR046R1() 
		{
			this.ReportName = "SNAR046R1";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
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
				string cutoff = lookup.GetReportCutOffTime("SNAR046R1", NdbConstant.DB_ANALYSIS).ToString();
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
				if ((Convert.ToInt32(timeStr.Substring(4,2))) > 9)
				{
					
					reportYear = Convert.ToInt32(timeStr.Substring(0,4)) + 1;
					int Cymonth = Convert.ToInt32(timeStr.Substring(4,2));
					CYMonthStart = (reportYear-1) + "10";
					CYMonthEnd = timeStr;
					if (10 <= Cymonth)
						monthCount = Cymonth - 9;
					else
						monthCount = Cymonth + 3;
					//monthCount = 12;
				}
				else
				{					
					reportYear = Convert.ToInt32(timeStr.Substring(0,4));
					int Cymonth = Convert.ToInt32(timeStr.Substring(4,2));
					CYMonthStart = (reportYear-1) + "10";
					CYMonthEnd = timeStr;
					if (10 <= Cymonth)
						monthCount = Cymonth - 9;
					else
						monthCount = Cymonth + 3;
					//monthCount = 12;
				}
								
			}

			FYHeader = "FISCAL YEAR " + reportYear.ToString();


			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR046R1.xlsx", false);
			
			string locationStr = this.LocationIn.Split(new Char[]{','})[0];

			if (locationStr == "X")
			{
				
				// ALL - include States, Regions, and US
				
				DataSet dsState, ds;
				emptyRegion = "Location:  ALL";
				emptyState = "";

				reportDate = "DATE:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				reportTime = "TIME:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				
				//
				// Loop through each region and individual states within region
				//
				for (int regionIndex = -8; regionIndex <= -1; regionIndex++)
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
						BindData(regionLabel, worksheetName, reportDate, reportTime, locationStr, regionId,dv, SQL_INDV_SA_RO);

						
						 // State Total
						 
						if (i < SAArray.Count-1)
						{
							if (SAArray[i].ToString().Substring(0,2) == SAArray[i+1].ToString().Substring(0,2))
							{
								
								// Next SA/RO is also of the same state; multiple state SA/RO's detected
								 
								showStateTotal = true;
							}
							else if (showStateTotal)
							{
								
								 //* We've reached the last SA/RO of a state that has multiple SA/RO's.
								// * Create state total worksheet
								 
								worksheetName += " Total";
								string stateId = SAArray[i].ToString().Substring(0,2);
								DataSet dsStateTotal = GetSubmission10Data(stateId, SQL_STATE_TOTAL);
								DataView dvStateTotal = dsStateTotal.Tables[0].DefaultView;
								BindData(regionLabel, worksheetName, reportDate, reportTime, locationStr, regionId,dvStateTotal, SQL_STATE_TOTAL);
								showStateTotal = false;
							}
						}
						else if (showStateTotal)	//i == SAArray.Count - 1
						{
							
							 //* We've reached the very last SA/RO. 
							 //* If this particular state has multiple SA/RO's, then
							// * create state total worksheet
							 
							worksheetName += " Total";
							string stateId = SAArray[i].ToString().Substring(0,2);
							DataSet dsStateTotal = GetSubmission10Data(stateId, SQL_STATE_TOTAL);
							DataView dvStateTotal = dsStateTotal.Tables[0].DefaultView;
							BindData(regionLabel, worksheetName, reportDate, reportTime, locationStr, regionId,dvStateTotal, SQL_STATE_TOTAL);
							showStateTotal = false;
						}
					}
					locationStr = regionId;
					GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime, locationStr);
					
					//GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);
				}

				locationStr = "All";regionId = "";
				GenerateUSTotals(regionId, reportDate, reportTime,locationStr);	
				//GenerateUSTotals(reportDate, reportTime);
			}
			else if (locationStr == "0")
			{
				
				 // US
					   locationStr = "All"; regionId = "";
					   GenerateUSTotals(regionId, reportDate, reportTime,locationStr);
				
				//GenerateUSTotals(reportDate, reportTime);
			}			
			else if (Convert.ToInt32(locationStr) < 0) 
			{
				
				 //* Region
				
				regionId = locationStr;
				sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
				DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				regionName = dsState.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
				regionLabel = "Region:  " + regionName;
				regionShortName = dsState.Tables[0].Rows[0][2].ToString();
				reportDate = "DATE:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				reportTime = "TIME:      " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");

				DataSet ds = GetSubmission10Data(locationStr, SQL_INDV_SA_RO);
				CategorizeAgencyId(ds);
				bool showStateTotal = false;
				for (int i = 0; i < SAArray.Count; i++)
				{
					worksheetName = GetStateAbbr(dsState, SAArray[i].ToString().Substring(0,2));
					ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dv = ds.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, locationStr, regionId,dv, SQL_INDV_SA_RO);

					
					 // State Total
					
					if (i < SAArray.Count-1)
					{
						if (SAArray[i].ToString().Substring(0,2) == SAArray[i+1].ToString().Substring(0,2))
						{
							
							 // Next SA/RO is also of the same state; multiple state SA/RO's detected
							
							showStateTotal = true;
						}
						else if (showStateTotal)
						{
							
							 //* We've reached the last SA/RO of a state that has multiple SA/RO's.
							// * Create state total worksheet
							 
							worksheetName += " Total";
							string stateId = SAArray[i].ToString().Substring(0,2);
							DataSet dsStateTotal = GetSubmission10Data(stateId, SQL_STATE_TOTAL);
							DataView dvStateTotal = dsStateTotal.Tables[0].DefaultView;
							BindData(regionLabel, worksheetName, reportDate, reportTime, locationStr, regionId,dvStateTotal, SQL_STATE_TOTAL);
							showStateTotal = false;
						}
					}
					else if (showStateTotal)	//i == SAArray.Count - 1
					{
						
						 //* We've reached the very last SA/RO. 
						// * If this particular state has multiple SA/RO's, then
						// * create state total worksheet
						 
						worksheetName += " Total";
						string stateId = SAArray[i].ToString().Substring(0,2);
						DataSet dsStateTotal = GetSubmission10Data(stateId, SQL_STATE_TOTAL);
						DataView dvStateTotal = dsStateTotal.Tables[0].DefaultView;
						BindData(regionLabel, worksheetName, reportDate, reportTime, locationStr, regionId,dvStateTotal, SQL_STATE_TOTAL);
						showStateTotal = false;
					}
				}
                locationStr = regionId;
				GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime, locationStr);
                locationStr = "All";
				GenerateUSTotals(regionId, reportDate, reportTime,locationStr);				
			}
			else if (Convert.ToInt32(locationStr) > 0) 
			{
				
				// * State
				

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
				emptyState = stateName;
				worksheetName = dsState.Tables[0].Rows[0][4].ToString();
				reportDate = "DATE:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				reportTime = "TIME:      " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");

				DataSet ds = GetSubmission10Data(locationStr, SQL_INDV_SA_RO);
				CategorizeAgencyId(ds);
				
				for (int i = 0; i < SAArray.Count; i++)
				{
					ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dv = ds.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, locationStr, regionId, dv, SQL_INDV_SA_RO);
				}
				/*
				 * If a state has more than one SA/RO, then create worksheet for state total
				 */
				if (SAArray.Count > 1)
				{
					worksheetName += " Total";
					ds = GetSubmission10Data(locationStr, SQL_STATE_TOTAL);
					dv = ds.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, locationStr, regionId, dv, SQL_STATE_TOTAL);
				}

			    locationStr = regionId;
				GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime, locationStr);


                locationStr = "All";
				GenerateUSTotals(regionId, reportDate, reportTime, locationStr);
			}


			/*
			 * Assign sequential numbers (1)...(n) to Excel worksheets having the location 
			 * (i.e. region or state) name
			 */
			/*int index = 0;
			for (int i = 0; i < worksheetNameArray.Count-1; i++)
			{
				if (worksheetNameArray[i].ToString() == worksheetNameArray[i+1].ToString())
				{
					index++;
					worksheetNameArray[i] += " (" + SAArray[i] + ")";//index.ToString() + ")";
					if ((i+1) == (worksheetNameArray.Count-1))
					{
						index++;
						worksheetNameArray[i+1] += " (" + SAArray[i] + ")";//index.ToString() + ")";
					}
				}
**				else
				{
					if ((i > 0) && (worksheetNameArray[i-1].ToString().IndexOf(worksheetNameArray[i].ToString()) >= 0))
					{
						index++;
						worksheetNameArray[i] += " (" + SAArray[i] + ")";//index.ToString() + ")";
					}
					index = 0;
				}
			}*/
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
				sheet.Cells[3,7].Value = FYHeader;
				sheet.Cells[1,21].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,21].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				sheet.Cells[4,20].Value = "";
				sheet.Cells[4,21].Value = "";
				for (int row=11; row<=125; row++)
				{
					for (int col=1; col<=13; col++)
					{
						sheet.Cells[row, col].ClearContents();
						sheet.Cells[row, col].Format.set_BorderLineStyle(SACellBorderIndex.sabpAll, SABorderLineStyle.sadgNone);
						sheet.Cells[row, col].Format.Font.Color = 0;	
						
					}					
				}				
				
				sheet.Cells[10,1].Value = "No data found for the selected criteria";
				sheet.Cells[10,1].Format.Font.Color = 255;                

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
            
            //10/25/2024       	
			//sheet.Cells[26,10].Value = 0;
			//sheet.Cells[27,10].Value = 0;
			//sheet.Cells[28,10].Value = 0;
			//sheet.Cells[31,4].Value = 0;
			//sheet.Cells[40,10].Value = 0;

				}
			}

			return xlApp;
		}

	//In this dataset, added StatusId is Null to include the Estimated data in the report.	
		private DataSet GetSubmission10Data(string location, int sqlType)
		{			
//		StringBuilder sql = new StringBuilder(@"
//			
//Declare @TSubmission TABLE (
//            [SubmissionId] [decimal](14, 0) NOT NULL ,
//            [AgencyId] [varchar] (10)  ,
//            [FormId] [varchar] (10)  ,
//            [Version] [int] NOT NULL ,
//            [ProgramId] [varchar] (12)  ,
//            [SubmissionTypeId] [varchar] (10)  ,
//            [ForCYMonth] [int] NOT NULL ,
//            [OnCYMonth] [int] NOT NULL ,
//            [Revision] [int] NOT NULL ,
//            [SignDate] [smalldatetime] NULL ,
//            [StampDate] [smalldatetime] NULL ,
//            [ProcessDate] [smalldatetime] NULL ,
//            [LastUpdateUserId] [varchar] (20)  ,
//            [StatusId] [varchar] (4)  ,
//            [Note] [varchar] (500)  ,
//            [UpdateDateTime] [datetime] NULL ,
//            [JournalId] [int] NULL 
//) 
//
//Declare @TSubmissionData TABLE  (
//            [SubmissionId] [decimal](14, 0) NOT NULL ,
//            [FormCellId] [varchar] (20) ,
//            [FormId] [varchar] (10) ,
//            [CellValue] [decimal](19, 6) NULL ,
//            [UpdateDateTime] [datetime] NULL ,
//            [JournalId] [int] NULL 
//) 
// 
//DECLARE @TMAXREVISION TABLE
//(
//SUBMISSIONID DECIMAL,
//AGENCYID VARCHAR(10),
//FORCYMONTH INT,
//ONCYMONTH  INT,
//SUBMISSIONTYPEID VARCHAR(10),
//SUBMISSIONTYPEWEIGHT INT, 
//REVISION INT,
//VERSION INT
//)
//
//Insert into @TSubmission
//Select * from TSubmission10 Where ForCYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$ 
//Union all
//Select * from TSubmissionEstimate Where FormId ='10' 
//Insert into @TSubmissiondata
//Select T1.* from TSubmissiondata10 T1
//Inner join TSubmission10 T2 On T1.SubmissionId =T2.SubmissionId 
//Where T2.ForCYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$ 
//Union all
//Select * from TSubmissionEstimatedata Where SubmissionId in( Select SubmissionId from TSubmissionEstimate Where FormId ='10')
//
// 
//INSERT INTO @TMAXREVISION (AGENCYID, FORCYMONTH,ONCYMONTH,SUBMISSIONTYPEID,SUBMISSIONTYPEWEIGHT,REVISION)
//---THE FOLLOWING QUERY WILL FETCH THE MOST RECENT RECORDS FOR GIVEN AGENCY,FORCYMONTH
//SELECT RTrim(T1.AGENCYID) AGENCYID, T1.FORCYMONTH,T1.ONCYMONTH, T1.SUBMISSIONTYPEID ,T2.SUBMISSIONTYPEWEIGHT, MAX(REVISION) MaxRevision
//FROM @TSubmission T1
//INNER JOIN TSUBMISSIONTYPE T2 ON T1.SUBMISSIONTYPEID = T2.SUBMISSIONTYPEID  AND T2.SUBMISSIONTYPEID  IN (select submissiontypeid from tsubmissiontype TS1
//where TS1.submissiontypeid = 'estimate' or TS1.SUBMISSIONTYPEID  IN ( select submissiontypeid from tprogram_form_submissiontype 
//where formid = '10' and programid = 'cn') )
//INNER JOIN (
//             SELECT RTRIM(T1.AGENCYID) AGENCYID,T1.FORCYMONTH,T1.ONCYMONTH, MAX(T2.SUBMISSIONTYPEWEIGHT) MaxSubmissionTypeWeight 
//           FROM   @tsubmission T1
//            INNER JOIN TSUBMISSIONTYPE T2 ON T1.SUBMISSIONTYPEID =T2.SUBMISSIONTYPEID
//            INNER JOIN 
//                        ----SUBQ2:THE FOLLOWING SUB-QUERY WILL FIND MAXIMUM ONCYMONTH FOR A GIVEN FORM, AGENCY AND TIME PERIOD
//                        (SELECT RTRIM(S3.AgencyId) AGENCYID, S3.ForCYMonth, MAX(OnCYMonth) AS MAXONCYMONTH
//                          FROM @tsubmission S3
//                          INNER JOIN
//                          (SELECT RTRIM(APFW.AgencyId) AGENCYID  
//                           FROM TAgency_Program_FormWhen APFW 
//                                INNER JOIN TAgency A 
//                                           ON APFW.AgencyId = A.AgencyId
//                                                                           AND APFW.FormId = '10' 
//
//                                           AND APFW.ProgramId = 'CN'   AND APFW.CYMonthStart <= $CYMonthEnd$
//                                           AND APFW.CYMonthEnd >= $CYMonthStart$
//                                                                 INNER JOIN TState S 
//                                           ON A.StateId = S.StateId 
//                                          $LocationSQL$
//                        --and A.stateid = '09' 
//                           $TotalAgencyIdFilter$
//                          ) S4 ON S3.AgencyId = S4.AgencyId
//                          WHERE S3.ForCYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$ and (S3.StatusId = 'P' OR S3.StatusId Is Null) 
//                          and S3.Formid = '10' and S3.ProgramId = 'CN' 
//                          GROUP BY S3.AgencyId, S3.ForCYMonth
//                                 ) 
//
//                      AS T3
//            ON T1.AGENCYID =T3.AGENCYID AND T1.FORCYMONTH =T3.FORCYMONTH AND T1.ONCYMONTH=T3.MAXONCYMONTH 
//            WHERE  T1.FORMID ='10' AND (T1.STATUSID = 'P' OR T1.StatusId Is Null) 
//            GROUP BY T1.AGENCYID,T1.FORCYMONTH,T1.ONCYMONTH  ) AS  T3 
//            ON T1.AGENCYID =T3.AGENCYID AND T1.FORCYMONTH =T3.FORCYMONTH AND T1.ONCYMONTH=T3.ONCYMONTH 
//            AND T2.SUBMISSIONTYPEWEIGHT = T3.MAXSUBMISSIONTYPEWEIGHT
//WHERE 
//T1.FORMID ='10'
//AND (T1.STATUSID = 'P' or T1.StatusId Is Null) 
//AND T2.SUBMISSIONTYPEWEIGHT= T3.MaxSubmissionTypeWeight
//GROUP BY  T1.AGENCYID, T1.FORCYMONTH,T1.ONCYMONTH, T1.SUBMISSIONTYPEID,T2.SUBMISSIONTYPEWEIGHT
//ORDER BY T1.AGENCYID,T1.FORCYMONTH,T1.ONCYMONTH
// 
//
//UPDATE @TMAXREVISION
//SET SUBMISSIONID = T1.SUBMISSIONID
//,VERSION=T1.VERSION
//FROM @TMAXREVISION TM
//INNER JOIN @tsubmission T1 ON 
//T1.AGENCYID =TM.AGENCYID 
//AND T1.FORCYMONTH=TM.FORCYMONTH
//AND T1.ONCYMONTH=TM.ONCYMONTH
//AND T1.SUBMISSIONTYPEID=TM.SUBMISSIONTYPEID
//AND T1.REVISION=TM.REVISION
//AND T1.FORMID ='10'
//AND (T1.STATUSID = 'P' or T1.StatusId is Null) 
//
// 
//
//--SELECT * FROM @TMAXREVISION
//
// 
//SELECT $Columns$ --LOC.LetterOfCreditNumber, S.Name AS StateName, RTRIM(S1.AgencyId) AGENCYID, A.Name AS AgencyName, S6.ForCYMonth, S6.SubmissionTypeId, S6.Revision, SD.FormCellId, ISNULL(SD.CellValue,0) CELLVALUE 
//                                                  FROM @TSubmission S1 INNER JOIN @TMAXREVISION S6
//                                                                        ON S1.AgencyId = S6.AgencyId 
//                         AND S1.ForCYMonth = S6.ForCYMonth 
//                                                         AND S1.OnCYMonth = S6.OnCYMonth 
//                                                                         AND S1.SubmissionTypeId = S6.SubmissionTypeId 
//                         AND S1.Revision = S6.Revision 
//                    LEFT JOIN @TSubmissiondata SD ON S1.SubmissionId = SD.SubmissionId 
//                    INNER JOIN TAgency A ON S1.AgencyId = A.AgencyId 
//                    INNER JOIN TState S ON A.StateId = S.StateId 
//                    LEFT JOIN TLetterOfCredit LOC ON A.AgencyId = LOC.AgencyId 
//                                                   AND LOC.ProgramId = 'CN' 
//                                                   AND S6.ForCYMonth BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd 
//                                                            WHERE SD.FormCellId IS NOT NULL 
//                    AND SD.CellValue IS NOT NULL 
//                    $TotalGroupBy$ 
//                    $OrderBy$ 
//                    --ORDER BY S1.AgencyId, S6.ForCYMonth, SD.FormCellId
//");

			StringBuilder sql = new StringBuilder(@"
               SELECT $Columns$
					from 
					(select RI.AGENCYID, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH,  RI.OnCYMonth,  RI.SUBMISSIONTYPEID, RI.Version, RI.REVISION 
					FROM 
								(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
								(CASE when SUBMISSIONTYPEID = 'Close' then (10000000 +ONCYMONTH*10 + REVISION) 
									When SubmissionTypeID='90D'    then  (5000000+ ONCYMonth*10+ Revision) 
									When SubmissionTypeID='60D'    then  (1000000+ ONCYMonth*10+ Revision) 
									When SubmissionTypeID='30D'    then  (500000+ ONCYMonth*10+ Revision) 
									else (ONCYMONTH*10 + REVISION) end) weight, SUBMISSIONTYPEID, REVISION,
								TS.FORCYMONTH,TS.ONCYMonth,  TS.Version 
								FROM 
								(select * 
								from TSUBMISSION10 
								where ForCYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$ and StatusID='P' and programID='CN' and formID='10'
								union 
								select * 
								from TSubmissionEstimate
								where ForCYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$ and (StatusID is null) and programID='CN' and formID='10'
								)TS,  
								(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
								(Select Agencyid FROM TAgency_Program_FormWhen where Programid ='CN'  AND $CYMonthEnd$ between CYMonthStart AND CYMonthEnd and formID='10') APFW
								INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
								INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$
								) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='CN' and TS.formID='10' And (TS.StatusId = 'P' or TS.StatusID is null) AND TS.FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$ and TS.OnCYmonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
							)RI, 

					(
					select MX.ForCYMonth,MX.AGENCYID, MAX(WEIGHT) WEIGHT  FROM
					(SELECT   TS.AGENCYID, TS.ForCYMonth,
							(CASE when SUBMISSIONTYPEID = 'Close' then (10000000 +ONCYMONTH*10 + REVISION) 
									When SubmissionTypeID='90D'    then  (5000000+ ONCYMonth*10+ Revision) 
									When SubmissionTypeID='60D'    then  (1000000+ ONCYMonth*10+ Revision) 
									When SubmissionTypeID='30D'    then  (500000+ ONCYMonth*10+ Revision) 
									else (ONCYMONTH*10 + REVISION) end) weight
								FROM TSUBMISSION10 TS,  
								(SELECT APFW.AgencyId FROM
								(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'CN' AND $CYMonthEnd$ between CYMonthStart AND CYMonthEnd and formID='10') APFW
								INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
								INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$
								) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID ='CN'  And TS.StatusId = 'P' and TS.FormID='10' and TS.FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$ and TS.OnCYmonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
					union all
					SELECT   TS.AGENCYID, TS.ForCYMonth,
							(CASE when SUBMISSIONTYPEID = 'Close' then (10000000 +ONCYMONTH*10 + REVISION) 
									When SubmissionTypeID='90D'    then  (5000000+ ONCYMonth*10+ Revision) 
									When SubmissionTypeID='60D'    then  (1000000+ ONCYMonth*10+ Revision) 
									When SubmissionTypeID='30D'    then  (500000+ ONCYMonth*10+ Revision) 
									else (ONCYMONTH*10 + REVISION) end) weight
								FROM TSUBMISSIONEstimate TS,  
								(SELECT APFW.AgencyId FROM
								(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'CN' and formid='10' AND $CYMonthEnd$ between CYMonthStart AND CYMonthEnd) APFW
								INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
								INNER JOIN TState S ON A.StateId = S.StateId $LocationSQL$
								) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID ='CN'  And (TS.StatusId is null) and TS.FormID='10' and TS.FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$ and TS.OnCYmonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$ 
								
					) MX GROUP BY ForCYMonth, AGENCYID
					) MA 
					WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT and RI.ForCYMonth=MA.ForCYMonth
					) S6
					Left JOIN Tletterofcredit LOC 
					ON S6.AGENCYID = LOC.AGENCYID AND LOC.ProgramId = 'CN'
					AND S6.ForCYMonth BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd
					inner JOin TAgency A 
					On A.AgencyId =S6.AgencyId
					inner Join TState S On S.stateid=a.stateid
					INNER JOIN TFORMCELL TF ON  TF.VERSION=S6.VERSION AND TF.FORMID = '10' 
					inner join 
					(Select T1.* 
						from TSubmissiondata10 T1
						Inner join TSubmission10 T2 
						On T1.SubmissionId =T2.SubmissionId and 
						T2.ForCYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$ and T2.StatusID='P' and T2.programID='CN' and T2.FormID='10' and T1.FormID=T2.FormID
						Union all
						Select TED.* 
						from TSubmissionEstimatedata TED
						inner join TSubmissionEstimate TE
						on TED.SubmissionId =TE.SubmissionId and 
						TE.ForCYMonth  BETWEEN $CYMonthStart$ AND $CYMonthEnd$ and (TE.StatusID is null) and TE.programID='CN' and TE.FormID='10' and TED.FormID=TE.formID                                               
					) SD 
					ON TF.FORMCELLID = SD.FORMCELLID AND  S6.SUBMISSIONID = SD.SUBMISSIONID 
					$TotalGroupBy$ 
					$OrderBy$ 
               ");

			if (location == "ALL")
			{
				switch(sqlType)
				{
					case SQL_INDV_SA_RO:	
						//sql.Replace("$Columns$", "LOC.LetterOfCreditNumber, S.Name AS StateName, RTRIM(S1.AgencyId) AGENCYID, A.Name AS AgencyName, S6.ForCYMonth, S6.SubmissionTypeId, S6.Revision, SD.FormCellId, ISNULL(SD.CellValue,0) CELLVALUE ");
						sql.Replace("$Columns$", "LOC.LetterOfCreditNumber, S.Name AS StateName, RTRIM(S6.AgencyId) AGENCYID, A.Name AS AgencyName, S6.ForCYMonth, S6.SubmissionTypeId, S6.Revision, SD.FormCellId, ISNULL(SD.CellValue,0) CELLVALUE ");
						sql.Replace("$LocationSQL$", "");
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "");
						//sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S6.ForCYMonth, SD.FormCellId");
						sql.Replace("$OrderBy$", "ORDER BY S6.AgencyId, S6.ForCYMonth, SD.FormCellId");
						break;
					case SQL_REGION_US_TOTAL:			
						sql.Replace("$Columns$", "S6.ForCYMonth, SD.FormCellId, ISNULL(Sum(SD.CellValue),0) CELLVALUE");
						sql.Replace("$LocationSQL$", "");
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "GROUP BY S6.ForCYMonth, SD.FormCellId");
						sql.Replace("$OrderBy$", "ORDER BY S6.ForCYMonth, SD.FormCellId");
						break;
				}
			}
			else if (Convert.ToInt32(location) < 0)	//Region
			{
				switch(sqlType)
				{
					case SQL_INDV_SA_RO:	
						//sql.Replace("$Columns$","LOC.LetterOfCreditNumber, S.Name AS StateName, RTRIM(S1.AgencyId) AGENCYID, A.Name AS AgencyName, S6.ForCYMonth, S6.SubmissionTypeId, S6.Revision, SD.FormCellId, ISNULL(SD.CellValue,0) CELLVALUE ");
						sql.Replace("$Columns$","LOC.LetterOfCreditNumber, S.Name AS StateName, RTRIM(S6.AgencyId) AGENCYID, A.Name AS AgencyName, S6.ForCYMonth, S6.SubmissionTypeId, S6.Revision, SD.FormCellId, ISNULL(SD.CellValue,0) CELLVALUE ");
						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "");
						//sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S6.ForCYMonth, SD.FormCellId");
                        sql.Replace("$OrderBy$", "ORDER BY S6.AgencyId, S6.ForCYMonth, SD.FormCellId");

						break;
					case SQL_REGION_US_TOTAL:			
						sql.Replace("$Columns$", "S6.ForCYMonth, SD.FormCellId, ISNULL(Sum(SD.CellValue),0) CELLVALUE");
						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "GROUP BY S6.ForCYMonth, SD.FormCellId");
						sql.Replace("$OrderBy$", "ORDER BY S6.ForCYMonth, SD.FormCellId");
						break;
				}
			}
			else	//State
			{
				switch(sqlType)
				{
					case SQL_INDV_SA_RO:	
					   //sql.Replace("$Columns$","LOC.LetterOfCreditNumber, S.Name AS StateName, RTRIM(S1.AgencyId) AGENCYID, A.Name AS AgencyName, S6.ForCYMonth, S6.SubmissionTypeId, S6.Revision, SD.FormCellId, ISNULL(SD.CellValue,0) CELLVALUE ");
						sql.Replace("$Columns$","LOC.LetterOfCreditNumber, S.Name AS StateName, RTRIM(S6.AgencyId) AGENCYID, A.Name AS AgencyName, S6.ForCYMonth, S6.SubmissionTypeId, S6.Revision, SD.FormCellId, ISNULL(SD.CellValue,0) CELLVALUE ");
						sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "");
						//sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S6.ForCYMonth, SD.FormCellId");
						sql.Replace("$OrderBy$", "ORDER BY S6.AgencyId, S6.ForCYMonth, SD.FormCellId");
						break;
					case SQL_STATE_TOTAL:	sql.Replace("$Columns$", "S6.ForCYMonth, SD.FormCellId, ISNULL(Sum(SD.CellValue),0) CELLVALUE");
						sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "GROUP BY S6.ForCYMonth, SD.FormCellId");
						sql.Replace("$OrderBy$", "ORDER BY S6.ForCYMonth, SD.FormCellId");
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
				agencyId = dt.Rows[i][2].ToString();
				if (!SAArray.Contains(agencyId))
					SAArray.Add(agencyId);
			}
		}

		//now
	private string GetSql1(DataView dv,string locationStr,int sqlType)
	{
		if (sqlType == SQL_INDV_SA_RO)
		{
			foreach (DataRowView row in dv)
			{
				agencyId1 = row["AGENCYID"].ToString();
			}
		}
			StringBuilder sqlSR = new StringBuilder(@"
              Select $Columns$ --T1.Cymonth , ISNULL(T2.CellValue, '0') Cellvalue  
              from 		
             (SELECT CYMONTH FROM TCYMONTH WHERE cymonth between $CYMonthStart$ and $CYMonthEnd$) T1 left join 
 (SELECT CYMONTH, CELLVALUE  FROM $DB$.dbo.TMEASURE001 WHERE cymonth between $CYMonthStart$ and $CYMonthEnd$ 
            AND elementid = 1723 $Location$  --and agencyid = 3693901
) T2 
on T1.cymonth = T2.cymonth 
$TotalGroupBy$
order by T1.cymonth               
			");
			sqlSR = sqlSR.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sqlSR = sqlSR.Replace("$CYMonthStart$", CYMonthStart);
			sqlSR = sqlSR.Replace("$CYMonthEnd$", CYMonthEnd);


		//
		if (locationStr == "All")
		{
			switch(sqlType)
			{
				case SQL_INDV_SA_RO:	
					sqlSR.Replace("$Columns$", "T1.Cymonth , ISNULL(T2.CellValue, '0') Cellvalue");
					sqlSR.Replace("$Location$", "");
					sqlSR.Replace("$TotalGroupBy$", "");
					//sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S6.ForCYMonth, SD.FormCellId");
					break;
				case SQL_REGION_US_TOTAL:			
					sqlSR.Replace("$Columns$","T1.Cymonth , ISNULL(SUM(T2.CellValue), '0') Cellvalue");
					sqlSR.Replace("$Location$", "");
					sqlSR.Replace("$TotalGroupBy$", "GROUP BY T1.CYMONTH ");
					//sql.Replace("$OrderBy$", "ORDER BY S6.ForCYMonth, SD.FormCellId");
					break;				
			}
		}
		else if (Convert.ToInt32(locationStr) < 0)	//Region
		{
			switch(sqlType)
			{
				case SQL_INDV_SA_RO:	
					sqlSR.Replace("$Columns$","T1.Cymonth , ISNULL(T2.CellValue, '0') Cellvalue");
					sqlSR.Replace("$Location$", "  AND AgencyId = " + agencyId1);//AND RegionId = " + locationStr.ToString());
					sqlSR.Replace("$TotalGroupBy$", "");
					//sqlSR.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S6.ForCYMonth, SD.FormCellId");
					break;
				case SQL_REGION_US_TOTAL:			
					sqlSR.Replace("$Columns$", "T1.Cymonth , ISNULL(SUM(T2.CellValue), '0') Cellvalue");
					sqlSR.Replace("$Location$", " AND RegionId = " + locationStr.ToString());
					sqlSR.Replace("$TotalGroupBy$", "GROUP BY T1.CYMONTH ");
					//sqlSR.Replace("$OrderBy$", "ORDER BY S6.ForCYMonth, SD.FormCellId");
					break;
				case SQL_STATE_TOTAL:	sqlSR.Replace("$Columns$", "T1.Cymonth , ISNULL(SUM(T2.CellValue), '0') Cellvalue");
					sqlSR.Replace("$Location$", " AND StateId = Substring('"+agencyId1+"',1,2)");           //locationStr.ToString());
					sqlSR.Replace("$TotalGroupBy$", "group by T1.CYMONTH  ");
					//sql.Replace("$OrderBy$", "ORDER BY S6.ForCYMonth, SD.FormCellId");
					break;	
			}
		}
		else //State
		{
			switch(sqlType)
			{
				case SQL_INDV_SA_RO:	
					sqlSR.Replace("$Columns$","T1.Cymonth , ISNULL(T2.CellValue, '0') Cellvalue");
					sqlSR.Replace("$Location$", " AND AgencyId = " + agencyId1);
					sqlSR.Replace("$TotalGroupBy$", "");
					//sql.Replace("$OrderBy$", "ORDER BY S1.AgencyId, S6.ForCYMonth, SD.FormCellId");
					break;
				case SQL_STATE_TOTAL:	sqlSR.Replace("$Columns$", "T1.Cymonth , ISNULL(SUM(T2.CellValue), '0') Cellvalue");
					sqlSR.Replace("$Location$", " AND StateId = " + locationStr.ToString());
					sqlSR.Replace("$TotalGroupBy$", "group by T1.CYMONTH  ");
					//sql.Replace("$OrderBy$", "ORDER BY S6.ForCYMonth, SD.FormCellId");
					break;				
			}
		}
		//sqlSR = sqlSR.Replace("$agencyId1$", agencyId1);
			return sqlSR.ToString();
    }
        

		
		

		private bool BindData(string region, string worksheetName,
			string reportDate, string reportTime,string locationStr, string regionId, 
			DataView dv, int sqlType)
		{	
			if (locationStr != "X")
			Getmeasuresql = GetSql1(dv,locationStr,sqlType);
			else Getmeasuresql = GetSql1(dv, regionId, sqlType);
			DataSet dataSR = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, Getmeasuresql);

			int colForCYMonth = 0, colSubmissionTypeId=0, colRevision=0, colFormCellId, colCellValue;
		    double[] C = new Double[2];			
			double[] A = new Double[31];
			double[] B = new Double[20];
			bool et1 = true, et2 =true, et3=true, et4=true, et5=true, et6=true, et7=true,et8=true;
			bool et9 =true, et10 =true, et11 = true, et12 = true, et13 = true ;
			string LOC = "", agencyId = " ", stateName = "", formCellId;
			string[] monthAbbrv = new string[] {"OCT","NOV","DEC","JAN","FEB","MAR",
												   "APR","MAY","JUN","JUL","AUG","SEP"};

			worksheetNameArray.Add(worksheetName);
			sheet = createOneSheet();

			if (sqlType == SQL_INDV_SA_RO)
			{
				foreach (DataRowView row in dv)
				{
					LOC = "LOC:  " + row["LetterofCreditNumber"].ToString();
					agencyId = row["AGENCYID"].ToString();
					if (agencyId.Substring(2,3) == "943")
						stateName = "STATE:  RO " + row["STATENAME"].ToString();
					else									
						stateName = "STATE:  SA " + row["STATENAME"].ToString();
					agencyId = "AGENCY:  " + agencyId;

					break;
				}

				colForCYMonth = 4;
				colSubmissionTypeId = 5;
				colRevision = 6;
				colFormCellId = 7;
				colCellValue = 8;
				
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
				//sheet.Cells[63,1].Value = "";
			}

			// Report Header
			sheet.Cells[2,1].Value = region;
			sheet.Cells[3,1].Value = stateName;
			sheet.Cells[3,7].Value = FYHeader;
			sheet.Cells[1,12].Value = reportDate;
			sheet.Cells[2,12].Value = reportTime;
			sheet.Cells[3,12].Value = LOC;
			sheet.Cells[4,12].Value = agencyId;

			sheet.Cells[66,1].Value = region;
			sheet.Cells[67,1].Value = stateName;
			sheet.Cells[67,7].Value = FYHeader;
			sheet.Cells[65,12].Value = reportDate;
			sheet.Cells[66,12].Value = reportTime;
			sheet.Cells[67,12].Value = LOC;
			sheet.Cells[68,12].Value = agencyId;

			for (int i=0; i<monthCount; i++)
			{
				sheet.Cells[11+i,2].Value = monthAbbrv[i];
				sheet.Cells[37+i,2].Value = monthAbbrv[i];
				sheet.Cells[75+i,2].Value = monthAbbrv[i];
				sheet.Cells[100+i,2].Value = monthAbbrv[i];
			}

			int month, rowOffset;
			int rowoff = 0;
			string submissionTypeId, revision, status = "";
			foreach (DataRowView row in dv)//loop starts here
			{
				month = Convert.ToInt32(row[colForCYMonth].ToString().Substring(4));
				if (month >= 10)
					rowOffset = month - 10;
				else
					rowOffset = month + 2;

				if (rowoff != rowOffset)
				{
					et1 = true;
					et2 = true;
					et3 = true;
					et4 = true;
					et5 = true;
					et6 = true;
					et7 = true;
					et8 = true;
					et9 = true;
					et10 =true;
					et11 =true;
					et12 = true;
					et13 = true;
				}
				rowoff = rowOffset;

				formCellId = row[colFormCellId].ToString();
				submissionTypeId = row[colSubmissionTypeId].ToString();
				revision = Convert.ToInt32(row[colRevision]).ToString("00");
				switch (submissionTypeId)
				{
					case "30D":		status = "30";
						break;
					case "60D":		status = "60";
						break;
					case "90D":		if (revision != "00")
										status = "R" + revision;
									else
										status = "90";
						break;
					case "CLOSE":	if (revision != "00")
										status = "CO" + revision;
									else
										status = "CO";
						break;
					case "ESTIMATE": status = "*";break;
				}
				sheet.Cells[11+rowOffset,1].Value = status;
				sheet.Cells[37+rowOffset,1].Value = status;
				sheet.Cells[75+rowOffset,1].Value = status;
				sheet.Cells[100+rowOffset,1].Value = status;

				switch(formCellId.Substring(10).Trim())
				{
					case "5aA.D":   A[1] = Convert.ToDouble(row[colCellValue]);
						             et1 = false;break; 
                    case "5aT.D":   A[2] = Convert.ToDouble(row[colCellValue]);
						             et2 = false;break;                    
					case "5cA.D":   A[3] = Convert.ToDouble(row[colCellValue]);
						             et3 = false;break;//5c Actual
					case "5cT.D":   A[4] = Convert.ToDouble(row[colCellValue]);
						             et4 = false;break;//tot
                    case "5cT.E":   A[5] = Convert.ToDouble(row[colCellValue]);
						             et5 = false;break;//Ave
					case "5cT.B":   A[6] = Convert.ToDouble(row[colCellValue]);
						             et6 = false;break;//Free
					case "5cT.C":   A[7] = Convert.ToDouble(row[colCellValue]);
						            et7 = false;break;//Red                    
                    case "5aT.E":   A[9] = Convert.ToDouble(row[colCellValue]);
						            et8 = false;break;
                    case "5aT.B":   A[10] = Convert.ToDouble(row[colCellValue]);
						            et9 = false;break;					
         			case "5aT.C":   A[11] = Convert.ToDouble(row[colCellValue]);
						            et10 = false;break; 
					case "5aT.A":   A[12] = Convert.ToDouble(row[colCellValue]);
						            et11 = false;break;
					case "5dT.B":  A[26] = Convert.ToDouble(row[colCellValue]);
						            et12 = false;break;
					case "5cT.A":  A[27] = Convert.ToDouble(row[colCellValue]);
						            et13 = false;break;
                    
					case "12a.F":   B[3] += Convert.ToDouble(row[colCellValue]); break;
					case "13a.F":   B[4] += Convert.ToDouble(row[colCellValue]); break;
					case "14a.F":   B[5] += Convert.ToDouble(row[colCellValue]); break;
					case "12b.F":   B[6] += Convert.ToDouble(row[colCellValue]);break; 
					case "13b.F":   B[7] += Convert.ToDouble(row[colCellValue]);break;
					case "14b.F":   B[8] += Convert.ToDouble(row[colCellValue]);break;

					case "10a.E":   B[9] += Convert.ToDouble(row[colCellValue]);break;//Average
					case "10a.B":   B[10] += Convert.ToDouble(row[colCellValue]);break;//Free
					case "10a.C":   B[11] += Convert.ToDouble(row[colCellValue]);break;//Red Price
					case "10a.D":   B[12] += Convert.ToDouble(row[colCellValue]);break;//Tot
					case "11a.E":   B[13] += Convert.ToDouble(row[colCellValue]);break;//Average
					case "11a.B":   B[14] += Convert.ToDouble(row[colCellValue]);break;//Free
					case "11a.C":   B[15] += Convert.ToDouble(row[colCellValue]);break;//Red Price
					case "11a.D":   B[16] += Convert.ToDouble(row[colCellValue]);break;//Tot
					case "10a.A":   B[17] += Convert.ToDouble(row[colCellValue]);break;//Paid
					case "11a.A":   B[1] += Convert.ToDouble(row[colCellValue]);break;//Paid
					case "15a.F":   B[2] += Convert.ToDouble(row[colCellValue]);break;
					case "15b.F":   B[18] += Convert.ToDouble(row[colCellValue]);break;

						//page 2 Schools Only:
					case "12a.G":  A[8] += Convert.ToDouble(row[colCellValue]);break;
                    case "12a.H":  A[13] += Convert.ToDouble(row[colCellValue]);break;
					case "13a.G":  A[14] += Convert.ToDouble(row[colCellValue]);break;
                    case "13a.H":  A[15] += Convert.ToDouble(row[colCellValue]);break;
					case "14a.G":  A[16] += Convert.ToDouble(row[colCellValue]);break;
					case "14a.H":  A[17] += Convert.ToDouble(row[colCellValue]);break;
					case "10b.E":  A[18] += Convert.ToDouble(row[colCellValue]);break;
					case "10b.B":  A[19] += Convert.ToDouble(row[colCellValue]);break;
					case "10b.D":  A[20] += Convert.ToDouble(row[colCellValue]);break;
					case "11b.E":  A[21] += Convert.ToDouble(row[colCellValue]);break;
					case "11b.B":  A[22] += Convert.ToDouble(row[colCellValue]);break;
					case "11b.D":  A[23] += Convert.ToDouble(row[colCellValue]);break; 
					case "10b.C":  A[24] += Convert.ToDouble(row[colCellValue]);break;
					case "11b.C":  A[25] += Convert.ToDouble(row[colCellValue]);break;

					

					case "10c.B":  A[28] += Convert.ToDouble(row[colCellValue]);break;//Data exists only for Oct, so I add up all the months data.
                  	case "10b.A":  A[29] += Convert.ToDouble(row[colCellValue]);break;
					case "11b.A":  A[30] += Convert.ToDouble(row[colCellValue]);break;
							
				}

				if (et1) A[1] =0;
				if (et2) A[2] =0;
				if (et3) A[3] =0;
				if (et4) A[4] =0;
				if (et5) A[5] =0;
				if (et6) A[6] =0;
				if (et7) A[7] =0;
				if (et8) A[9] =0;
				if (et9) A[10] =0;
				if (et10) A[11] =0;
				if (et11) A[12] =0;
				if (et12) A[26] =0;
				if (et13) A[27] =0;
				
				sheet.Cells[11+rowOffset,3].Value = (A[2]!= 0)?(A[1]/A[2]) * 100:0;//Col1
				sheet.Cells[11,4].Value = B[3] + B[4] + B[5];//Col2
				sheet.Cells[11,5].Value = B[6] + B[7] + B[8];//Col3
				sheet.Cells[11+rowOffset,6].Value = (A[2]!= 0)?(A[9] * (A[10]/A[2])):0;//Col4
				sheet.Cells[11+rowOffset,7].Value = (A[2]!= 0)?A[9] * (A[11]/A[2]):0;//Col5
				sheet.Cells[11+rowOffset,9].Value = A[9];//Col7
				
			    sheet.Cells[11+rowOffset,8].Value = Convert.ToDouble(sheet.Cells[11+rowOffset,9].Value) - Convert.ToDouble(sheet.Cells[11+rowOffset,6].Value) - 
                                                              Convert.ToDouble(sheet.Cells[11+rowOffset,7].Value);//Col6
				sheet.Cells[11+rowOffset,10].Value = (A[2]!= 0)?(A[10]/A[2])*100:0;//Col8
				sheet.Cells[11+rowOffset,11].Value = (A[2]!= 0)?(A[11]/A[2])*100:0;//Col9
				
				double one = Convert.ToDouble(100 - (Convert.ToDouble(sheet.Cells[11+rowOffset,10].Value) + Convert.ToDouble(sheet.Cells[11+rowOffset,11].Value)));//Col10
				if (one == 100)
				sheet.Cells[11+rowOffset,12].Value = 0;
				else sheet.Cells[11+rowOffset,12].Value = one;

				sheet.Cells[11+rowOffset,13].Value = (A[9]!= 0)?A[2]/A[9]:0;

				sheet.Cells[29,4].Value = B[4];//oct pub col1
				sheet.Cells[29,5].Value = B[7];//oct pub col2
				sheet.Cells[29,6].Value = (B[12]!= 0)?B[9] * (B[10]/B[12]):0;//oct priv free
				sheet.Cells[29,7].Value = (B[12]!= 0)?B[9] * (B[11]/B[12]):0;//oct priv red

				sheet.Cells[31,4].Value = B[5];//oct priv col1
				sheet.Cells[31,5].Value = B[8];//oct priv col2                
				sheet.Cells[31,6].Value = (B[16]!= 0)?B[13] * (B[14]/B[16]):0;//RCCI free
				sheet.Cells[31,7].Value = (B[16]!= 0)?B[13] * (B[15]/B[16]):0;//RCCI red
				sheet.Cells[29,8].Value = B[9] - Convert.ToDouble(sheet.Cells[29,6].Value) - Convert.ToDouble(sheet.Cells[29,7].Value);
				sheet.Cells[31,8].Value = B[13] - Convert.ToDouble(sheet.Cells[31,6].Value) - Convert.ToDouble(sheet.Cells[31,7].Value);
				sheet.Cells[29,9].Value = B[9];
				sheet.Cells[31,9].Value = B[13];
				sheet.Cells[29,10].Value = (B[12]!= 0)?(B[10]/B[12]) * 100:0;
				sheet.Cells[29,11].Value = (B[12]!= 0)?(B[11]/B[12]) * 100:0;
				sheet.Cells[29,12].Value = 100 - Convert.ToDouble(sheet.Cells[29,10].Value) - Convert.ToDouble(sheet.Cells[29,11].Value);
				sheet.Cells[29,13].Value = (B[9]!= 0)?B[12]/B[9]:0;
				sheet.Cells[31,10].Value = (B[16]!= 0)?(B[14]/B[16]) * 100:0;
				sheet.Cells[31,11].Value = (B[16]!= 0)?(B[15]/B[16]) * 100:0;
				sheet.Cells[31,12].Value = 100 - Convert.ToDouble(sheet.Cells[31,10].Value) - Convert.ToDouble(sheet.Cells[31,11].Value);
				sheet.Cells[31,13].Value = (B[13]!= 0)?B[16]/B[13]:0;

                //Oct Public:
				sheet.Cells[28,4].Value = B[3];
				sheet.Cells[28,5].Value = B[6];
				
				sheet.Cells[37+rowOffset,3].Value = A[10];
				sheet.Cells[37+rowOffset,4].Value = A[11];
				sheet.Cells[37+rowOffset,5].Value = A[12];
				sheet.Cells[37+rowOffset,6].Value = A[2];

				sheet.Cells[37+rowOffset,9].Value = (A[2]!= 0)?(A[9]/0.927)*(A[10]/A[2]):0;
				sheet.Cells[37+rowOffset,10].Value = (A[2]!= 0)?(A[9]/0.927)*(A[11]/A[2]):0;
				sheet.Cells[37+rowOffset,12].Value = A[9]/0.927;
				sheet.Cells[37+rowOffset,11].Value = (A[9]/0.927) - Convert.ToDouble(sheet.Cells[37+rowOffset,9].Value) - Convert.ToDouble(sheet.Cells[37+rowOffset,10].Value);

				sheet.Cells[54,3].Value = B[10];//10aBfree
				sheet.Cells[54,4].Value = B[11];//10aCred
				sheet.Cells[54,5].Value = B[17];//10aApaid
				sheet.Cells[54,6].Value = B[12];//10aDtot

				sheet.Cells[56,3].Value = B[14];//11aBfree
				sheet.Cells[56,4].Value = B[15];//11aCred
				sheet.Cells[56,5].Value = B[1];//11aApaid
				sheet.Cells[56,6].Value = B[16];//11aDtot

				sheet.Cells[54,9].Value = (B[12]!= 0)?(B[9]/0.927*B[10]/B[12]):0;//Oct priv free	
				sheet.Cells[54,10].Value = (B[12]!= 0)?(B[9]/0.927)*(B[11]/B[12]):0;//Oct priv RED
				sheet.Cells[54,12].Value = (B[9]/0.927);//Oct priv TOT
				sheet.Cells[54,11].Value = (B[9]/0.927) - Convert.ToDouble(sheet.Cells[54,9].Value) - Convert.ToDouble(sheet.Cells[54,10].Value);//Oct priv paid	

				sheet.Cells[56,9].Value = (B[16]!= 0)?(B[13]/0.927)*(B[14]/B[16]):0;//Oct priv free	
				sheet.Cells[56,10].Value = (B[16]!= 0)?(B[13]/0.927)*(B[15]/B[16]):0;//Oct priv RED
				sheet.Cells[56,12].Value = (B[13]/0.927);//Oct priv TOT
				sheet.Cells[56,11].Value = (B[13]/0.927) - Convert.ToDouble(sheet.Cells[56,9].Value) - Convert.ToDouble(sheet.Cells[56,10].Value);//Oct priv paid	

                sheet.Cells[59,3].Value = B[2];//Chil Appr
				sheet.Cells[59,4].Value = B[18];
				sheet.Cells[59,6].Value = B[6]+B[7]+B[8];
				sheet.Cells[59,5].Value = (B[6]+B[7]+B[8]) - B[2] - B[18];

				//page 2
				sheet.Cells[75+rowOffset,3].Value = (A[4] != 0)?(A[3]/A[4]) * 100:0;
				sheet.Cells[75,4].Value = A[8] + A[14] + A[16];//Col2
				sheet.Cells[75,5].Value = A[13] + A[15] + A[17];//Col3
                sheet.Cells[75+rowOffset,6].Value = (A[4] != 0)?A[5] * (A[6]/A[4]):0;
				sheet.Cells[75+rowOffset,7].Value = (A[4] != 0)?A[5] * (A[7]/A[4]):0;
                sheet.Cells[75+rowOffset,9].Value = A[5];//Total
				sheet.Cells[75+rowOffset,8].Value = A[5] - Convert.ToDouble(sheet.Cells[75+rowOffset,6].Value) - Convert.ToDouble(sheet.Cells[75+rowOffset,7].Value);//Paid
              	sheet.Cells[75+rowOffset,11].Value = (A[5] != 0)?A[4]/A[5]:0;//DOO

				sheet.Cells[92,4].Value = A[8];
				sheet.Cells[92,5].Value = A[13];
				sheet.Cells[93,4].Value = A[14];
				sheet.Cells[93,5].Value = A[15];
				sheet.Cells[95,4].Value = A[16];
				sheet.Cells[95,5].Value = A[17];

				sheet.Cells[93,9].Value = A[18];
				sheet.Cells[95,9].Value = A[21];
                sheet.Cells[93,6].Value = (A[20] != 0)?A[18] * (A[19]/A[20]):0;
				sheet.Cells[95,6].Value = (A[23] != 0)?A[21] * (A[22]/A[23]):0;
				sheet.Cells[93,7].Value = (A[20] != 0)?A[18] * (A[24]/A[20]):0;
				sheet.Cells[95,7].Value = (A[23] != 0)?A[21] * (A[25]/A[23]):0;
				sheet.Cells[93,11].Value = (A[18] != 0)?A[20]/A[18]:0;
				sheet.Cells[95,11].Value = (A[21] != 0)?A[23]/A[21]:0;

                sheet.Cells[100+rowOffset,3].Value = A[26];
				sheet.Cells[100+rowOffset,4].Value = A[6];
				sheet.Cells[100+rowOffset,5].Value = A[7];
				sheet.Cells[100+rowOffset,6].Value = A[27];
				sheet.Cells[100+rowOffset,7].Value = A[4];

                sheet.Cells[117,3].Value = A[28];
				sheet.Cells[117,4].Value = A[19];
				sheet.Cells[117,5].Value = A[24];
				sheet.Cells[117,6].Value = A[29];
				sheet.Cells[117,7].Value = A[20];
				sheet.Cells[119,3].Value = A[22];
				sheet.Cells[119,4].Value = A[22];
				sheet.Cells[119,5].Value = A[25];
				sheet.Cells[119,6].Value = A[30];
				sheet.Cells[119,7].Value = A[23];

				sheet.Cells[117,9].Value = (A[20] != 0)?(A[18]/0.927)*(A[19]/A[20]):0;
				sheet.Cells[117,10].Value = (A[20] != 0)?(A[18]/0.927)*(A[24]/A[20]):0;
                sheet.Cells[117,12].Value = (A[18]/0.927);
                sheet.Cells[117,11].Value = (A[18]/0.927) - Convert.ToDouble(sheet.Cells[117,9].Value) - Convert.ToDouble(sheet.Cells[117,10].Value);

				sheet.Cells[119,9].Value = (A[23] != 0)?(A[21]/0.927)*(A[22]/A[23]):0;
				sheet.Cells[119,10].Value = (A[23] != 0)?(A[21]/0.927)*(A[25]/A[23]):0;
				sheet.Cells[119,12].Value = (A[21]/0.927);
				sheet.Cells[119,11].Value = (A[21]/0.927) - Convert.ToDouble(sheet.Cells[119,9].Value) - Convert.ToDouble(sheet.Cells[119,10].Value);
                
				//nowsheet.Cells[24,3].Formula = "=average(C11:C22)";
				//nowsheet.Cells[88,3].Formula = "=average(C75:C86)";
				//sheet.Cells[88,6].Formula = "=average(F75:F86)";
				//sheet.Cells[88,7].Formula = "=average(G75:G86)";
				//sheet.Cells[88,8].Formula = "=average(H75:H86)";
				//sheet.Cells[88,9].Formula = "=average(I75:I86)";

				sheet.Cells[89,6].Value = "(-----------------------------" + monthCountexeption +  " Month Average------------------------------)";
				
                monthCountexeption = (monthCount==9)?8:(monthCount==10)?8:(monthCount==11)?8:(monthCount==12)?9:monthCount;
				sheet.Cells[25,6].Value = "(-----------------------------" + monthCountexeption +  " Month Average------------------------------)";				

				//Added due to the new requirement
				//placement
				for (int i=0;i<dataSR.Tables[0].Rows.Count;i++)
				{
					sheet.Cells[i+37,7].Value = dataSR.Tables[0].Rows[i]["CellValue"];
				}
			}
			return true;
		}


		private void GenerateRegionTotals(string regionId, string regionName, string regionShortName, 
			string reportDate, string reportTime, string locationStr)
		{
			DataSet ds = GetSubmission10Data(regionId, SQL_REGION_US_TOTAL);
			DataView dv = ds.Tables[0].DefaultView;
			string regionCaption = "REGION:  " + regionName ;
			string worksheetName = regionShortName + " Total";
			if (ds.Tables[0].Rows.Count > 0)
			BindData(regionCaption, worksheetName, reportDate, reportTime, locationStr,regionId, dv, SQL_REGION_US_TOTAL);
		}

		
		private void GenerateUSTotals(string regionId, string reportDate, string reportTime, string locationStr)
		{
			DataSet ds = GetSubmission10Data("ALL", SQL_REGION_US_TOTAL);
			DataView dv = ds.Tables[0].DefaultView;
			if (ds.Tables[0].Rows.Count > 0)
			BindData("National Total", "U.S. Total", reportDate, reportTime, locationStr,regionId, dv, SQL_REGION_US_TOTAL);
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
            //sheet.Cells[26,10].Value = 0;
            //sheet.Cells[27,10].Value = 0;
            //sheet.Cells[28,10].Value = 0;
            //sheet.Cells[31,4].Value = 0;
            //sheet.Cells[40,10].Value = 0;
			/*for (int i=12; i<=23; i++)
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
			}commented*/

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


		protected override void GetLocationList() 
		{
			//			//this.LocationList = "0";
			//			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			//			this.LocationList = locationIn[0].ToString();
		}
	}
}