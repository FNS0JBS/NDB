/*
 * SNAR041
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSNAR041R1.cs 2     6/05/13 4:12p Jshi $
 * School Breakfast Program
 */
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

	public class NdbSNAR041R1 : NdbReport 
	{
		
		int reportYear, monthCount, monthCountexeption;
		string CYMonthStart, CYMonthEnd, FYHeader;
		string reportDate, reportTime;
		ArrayList SAArray = new ArrayList();
		
		ArrayList worksheetNameArray = new ArrayList();
		
		const int SQL_INDV_SA_RO = 0;
		const int SQL_STATE_TOTAL = 1;
		const int SQL_REGION_US_TOTAL = 2;

		protected int cyMonth;
		protected int nRowCount = 1;
		DataSet en; //earnings breakfasts rate
		DataSet ent;	//earnings breakfasts rate total for state, region, US
		string[] tmpStr2;


		public NdbSNAR041R1() 
		{
			this.ReportName = "SNAR041R1";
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
			
			if (timeStr.Length == 4) //select by year
			{
				string cutoff = lookup.GetReportCutOffTime("SNAR041R1", NdbConstant.DB_ANALYSIS).ToString();
				int cutoffYear = Convert.ToInt32(cutoff.Substring(0,4));
				int cutoffMonth = Convert.ToInt32(cutoff.Substring(4));
				int cutoffFY = cutoffYear;
				if (cutoffMonth >= 10) 
					cutoffFY++;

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
			else if (timeStr.Length == 6)	//select by month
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
					
				}
								
			}

			FYHeader = "FISCAL YEAR " + reportYear.ToString();
			GetMonthList(reportYear);
			
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR041R1.xlsx", false);

			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			if (locationStr == "X")
			{
				/******************************************
				 * ALL - include States, Regions, and US
				 *****************************************/
				DataSet dsState, ds;
				emptyRegion = "Location:  ALL";
				emptyState = "";

				reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				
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
					en = Getearning(reportYear, regionId,SQL_INDV_SA_RO); //earning breakfast rate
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
								ent = Getearning(reportYear, stateId,SQL_STATE_TOTAL); //state total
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
							ent = Getearning(reportYear, stateId,SQL_STATE_TOTAL);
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
				regionShortName = dsState.Tables[0].Rows[0][2].ToString();
				reportDate = "DATE:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				reportTime = "TIME:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");

				DataSet ds = GetSubmission10Data(locationStr, SQL_INDV_SA_RO);
				en = Getearning(reportYear, locationStr,SQL_INDV_SA_RO);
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
							ent = Getearning(reportYear, stateId,SQL_STATE_TOTAL);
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
						ent = Getearning(reportYear, stateId,SQL_STATE_TOTAL);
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
				reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");

				DataSet ds = GetSubmission10Data(locationStr, SQL_INDV_SA_RO);
				en = Getearning(reportYear, locationStr,SQL_INDV_SA_RO);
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
					ent = Getearning(reportYear, locationStr,SQL_STATE_TOTAL);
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
				sheet.Cells[3,9].Value = FYHeader;
				sheet.Cells[1,20].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,21].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				sheet.Cells[4,21].Value = "";
				sheet.Cells[4,21].Value = "";
				for (int row=6; row<=125; row++)
					for (int col=1; col<=13; col++)
					{
						sheet.Cells[row, col].Value = "";
					}
				for (int col=1; col<=13; col++)
				{
					sheet.Cells[7, col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgNone);				
				}
				
				sheet.Cells[11,1].Value = "No data found for the selected criteria";
				sheet.Cells[11,1].Format.WrapText = 0;

				sheet.PageSetup.HeaderMargin = 0.25;
				sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
				sheet.PageSetup.LeftFooter = FOOTER_LEFT;
				sheet.PageSetup.CenterFooter = FOOTER_CENTER;
				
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
					
				}
			}

			return xlApp;
		}

		
		
  

		private DataSet GetSubmission10Data(string location, int sqlType)
		{			
//			StringBuilder sql = new StringBuilder(@"
//			Declare @TSubmissionData TABLE  (
//
//            [SubmissionId] [decimal](14, 0) NOT NULL ,
//
//            [FormCellId] [varchar] (20) ,
//
//            [FormId] [varchar] (10) ,
//
//            [CellValue] [decimal](19, 6) NULL ,
//
//            [UpdateDateTime] [datetime] NULL ,
//
//            [JournalId] [int] NULL 
//
//			) 
//
//
//			Insert into @TSubmissiondata
//
//			Select T1.* from TSubmissiondata10 T1
//
//			Inner join TSubmission10 T2 On T1.SubmissionId =T2.SubmissionId 
//
//			Where T2.ForCYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$ 
//
//			Union all
//
//			Select * from TSubmissionEstimatedata Where SubmissionId in( Select SubmissionId from TSubmissionEstimate Where FormId ='10')
//
//			select $Columns$ from( SELECT T1.SUBMISSIONID, T1.AGENCYID, T1.FORCYMONTH, T1.ONCYMONTH, T1.VERSION, T1.SUBMISSIONTYPEID,  T1.REVISION
//				FROM DBO.FSUBMISSIONRECENTTYPE('10') T1 INNER JOIN 
//				( SELECT AGENCYID, FORCYMONTH, ONCYMONTH, VERSION, SUBMISSIONTYPEID,  MAX(REVISION) MAXREVISION
//				FROM (SELECT   AGENCYID, VERSION,SUBMISSIONTYPEID, FORCYMONTH ,  REVISION, MAX(ONCYMONTH ) ONCYMONTH
//				FROM DBO.FSUBMISSIONRECENTTYPE('10') WHERE AGENCYID in 
//				(SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW 
//                 INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId
//				 AND APFW.FormId = '10' AND APFW.ProgramId = 'CN' 
//				 AND APFW.CYMonthStart <= $CYMonthEnd$ AND APFW.CYMonthEnd >= $CYMonthStart$
//				 INNER JOIN TState S ON A.StateId = S.StateId $LocationSQL$
//                 $TotalAgencyIdFilter$ )
//				AND FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$
//				GROUP BY  AGENCYID, VERSION,SUBMISSIONTYPEID, FORCYMONTH,REVISION 
//				)  AS T1 GROUP BY AGENCYID, FORCYMONTH, ONCYMONTH, VERSION, SUBMISSIONTYPEID, ONCYMONTH 
//				) AS T2 ON T1.AGENCYID =T2.AGENCYID AND T1.FORCYMONTH=T2.FORCYMONTH 
//				AND T1.VERSION=T2.VERSION AND T1.ONCYMONTH=T2.ONCYMONTH 
//				AND T1.SUBMISSIONTYPEID =T2.SUBMISSIONTYPEID AND T1.REVISION=T2.MAXREVISION
//				UNION ALL SELECT SUBMISSIONID, AGENCYID, FORCYMONTH, ONCYMONTH, VERSION, SUBMISSIONTYPEID,  REVISION
//				FROM TSUBMISSIONESTIMATE WHERE AGENCYID in 
//				(SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW 
//                 INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId
//				 AND APFW.FormId = '10' AND APFW.ProgramId = 'CN' 
//				 AND APFW.CYMonthStart <= $CYMonthEnd$ AND APFW.CYMonthEnd >= $CYMonthStart$
//				 INNER JOIN TState S ON A.StateId = S.StateId $LocationSQL$
//                 $TotalAgencyIdFilter$ )
//					AND FORMID ='10' AND FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$ and ProgramId = 'CN' )
//					S6 INNER JOIN Tletterofcredit LOC ON S6.AGENCYID = LOC.AGENCYID AND LOC.ProgramId = 'CN'
//                    AND S6.ForCYMonth BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd
//					inner JOin TAgency A On A.AgencyId =S6.AgencyId
//					inner Join TState S On S.stateid=a.stateid
//					INNER JOIN TFORMCELL TF ON  TF.VERSION=S6.VERSION AND TF.FORMID = '10' 
//					INNER JOIN @TSubmissionData SD ON TF.FORMCELLID = SD.FORMCELLID AND  S6.SUBMISSIONID = SD.SUBMISSIONID 
//					$TotalGroupBy$ $OrderBy$
//				");

			StringBuilder sql= new StringBuilder(@"
            select $Columns$  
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
             where ForCYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$ and StatusID is null and programID='CN' and formID='10'
             )TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid ='CN'  AND $CYMonthEnd$ between CYMonthStart AND CYMonthEnd and formID='10') APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LocationSQL$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='CN' and TS.formID='10' And (TS.StatusId = 'P' or TS.StatusID is null) AND TS.FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$ and TS.OnCYmonth between $CYMonthStart$ and $CYMonthEnd$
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
						) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID ='CN'  And TS.StatusId = 'P' and TS.FormID='10' and TS.FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$ and TS.OnCYmonth between $CYMonthStart$ and $CYMonthEnd$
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
						) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID ='CN'  And TS.StatusId is null and TS.FormID='10' and TS.FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$ and TS.OnCYmonth between $CYMonthStart$ and $CYMonthEnd$ 
						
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
			INNER JOIN 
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
				TE.ForCYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$ and TE.StatusID is null and TE.programID='CN' and TE.FormID='10' and TED.FormID=TE.formID                                               
			) SD 
			ON TF.FORMCELLID = SD.FORMCELLID AND  S6.SUBMISSIONID = SD.SUBMISSIONID 
			$TotalGroupBy$ $OrderBy$
            
             ");

			if (location == "ALL")
			{
				switch(sqlType)
				{
					case SQL_INDV_SA_RO:	
						sql.Replace("$Columns$", "LOC.LetterOfCreditNumber, S.Name AS StateName, S6.AgencyId, A.Name AS AgencyName,S6.ForCYMonth, S6.SubmissionTypeId, S6.Revision,TF.FormCellId, SD.CellValue");
						sql.Replace("$LocationSQL$", "");
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "");
						sql.Replace("$OrderBy$", "ORDER BY S6.AgencyId, S6.ForCYMonth, TF.FormCellId");
						break;
					case SQL_REGION_US_TOTAL:			
						sql.Replace("$Columns$", "S6.ForCYMonth, TF.FormCellId, Sum(SD.CellValue) CELLVALUE");
						sql.Replace("$LocationSQL$", "");
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "GROUP BY S6.ForCYMonth, TF.FormCellId");
						sql.Replace("$OrderBy$", "ORDER BY S6.ForCYMonth, TF.FormCellId");
						break;
				}
			}
			else if (Convert.ToInt32(location) < 0)	//Region
			{
				switch(sqlType)
				{
					case SQL_INDV_SA_RO:	
						sql.Replace("$Columns$","LOC.LetterOfCreditNumber, S.Name AS StateName, S6.AgencyId, A.Name AS AgencyName,S6.ForCYMonth, S6.SubmissionTypeId, S6.Revision,TF.FormCellId, SD.CellValue");
						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "");
						sql.Replace("$OrderBy$", "ORDER BY S6.AgencyId, S6.ForCYMonth, TF.FormCellId");
						break;
					case SQL_REGION_US_TOTAL:			
						sql.Replace("$Columns$", "S6.ForCYMonth, TF.FormCellId, Sum(SD.CellValue) CELLVALUE");
						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "GROUP BY S6.ForCYMonth, TF.FormCellId");
						sql.Replace("$OrderBy$", "ORDER BY S6.ForCYMonth, TF.FormCellId");
						break;
				}
			}
			else	//State
			{
				switch(sqlType)
				{
					case SQL_INDV_SA_RO:	
						sql.Replace("$Columns$","LOC.LetterOfCreditNumber, S.Name AS StateName, S6.AgencyId, A.Name AS AgencyName,S6.ForCYMonth, S6.SubmissionTypeId, S6.Revision,TF.FormCellId, SD.CellValue");
						sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "");
						sql.Replace("$OrderBy$", "ORDER BY S6.AgencyId, S6.ForCYMonth, TF.FormCellId");
						break;
					case SQL_STATE_TOTAL:	
						sql.Replace("$Columns$", "S6.ForCYMonth, TF.FormCellId, Sum(SD.CellValue) CELLVALUE");
						sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
						sql.Replace("$TotalAgencyIdFilter$", "");
						sql.Replace("$TotalGroupBy$", "GROUP BY S6.ForCYMonth, TF.FormCellId");
						sql.Replace("$OrderBy$", "ORDER BY S6.ForCYMonth, TF.FormCellId");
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
				string cellid = dt.Rows[i][7].ToString();
				double va = Convert.ToDouble(dt.Rows[i][8]);

				if (!SAArray.Contains(agencyId)&&(va!=0)&&cellid.Substring(10).Equals("6A.D"))
					SAArray.Add(agencyId);
			}
		}


		private bool BindData(string region, string worksheetName,
			string reportDate, string reportTime,
			DataView dv, int sqlType)
		{
			SAWorksheet sheet;
			int colForCYMonth = 0, colSubmissionTypeId=0, colRevision=0, colFormCellId, colCellValue;
		    
			
			double[] A = new Double[12];
			double[] B = new Double[30];
			bool et1 = true, et2 =true, et3=true, et4=true, et5=true, et6=true, et7=true,et8=true;
			bool et9 =true, et10 =true, et11 = true ;
						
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
					agencyId = "AGENCY:  " + agencyId;

					break;
				}

				colForCYMonth = 4;
				colSubmissionTypeId = 5;
				colRevision = 6;
				colFormCellId = 7;
				colCellValue = 8;
				//earning breakfasts rate
								
				int ecount = en.Tables[0].Rows.Count;
				int st = 0;	//state position in dataset
				for(int j =0; j<ecount; j++)	//get state position in datatset
					if(agencyId.Substring(9).Equals(en.Tables[0].Rows[j].ItemArray.GetValue(0).ToString()))
					{
						st = j;
						break;
					}
				
				int p =0;	//adjust position
															  
				for(int i = 0; i < monthCount; i++)
					if(tmpStr2[i].Equals(en.Tables[0].Rows[st+i+ p].ItemArray.GetValue(2).ToString()))
						sheet.Cells[37 + i,8].Value = en.Tables[0].Rows[st+i+ p].ItemArray.GetValue(1).ToString();
					else 
						p = p -1;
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
				//earning breakfasts rate
				int p =0;	//adjust position
				for(int i = 0; i < monthCount; i++)
                    if (i<ent.Tables[0].Rows.Count)
                    {
                        if (tmpStr2[i].Equals(ent.Tables[0].Rows[i + p].ItemArray.GetValue(0).ToString()))
                            sheet.Cells[37 + i, 8].Value = ent.Tables[0].Rows[i + p].ItemArray.GetValue(1).ToString();
                        else
                            p = p - 1;
                    }
				//Do not display Status Code footnote on regional or national total worksheet
				
			}

			// Report Header
			sheet.Cells[2,1].Value = region;
			sheet.Cells[3,1].Value = stateName;
			sheet.Cells[3,5].Value = FYHeader;
			sheet.Cells[1,13].Value = reportDate;
			sheet.Cells[2,13].Value = reportTime;
			sheet.Cells[3,13].Value = LOC;
			sheet.Cells[4,13].Value = agencyId;

			sheet.Cells[66,1].Value = region;
			sheet.Cells[67,1].Value = stateName;
			sheet.Cells[67,5].Value = FYHeader;
			sheet.Cells[65,13].Value = reportDate;
			sheet.Cells[66,13].Value = reportTime;
			sheet.Cells[67,13].Value = LOC;
			sheet.Cells[68,13].Value = agencyId;

			for (int i=0; i<monthCount; i++)
			{
				sheet.Cells[11+i,2].Value = monthAbbrv[i];
				sheet.Cells[37+i,2].Value = monthAbbrv[i];
				sheet.Cells[75+i,2].Value = monthAbbrv[i];
				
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
				
				if(rowoff != rowOffset)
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
					case "ESTIMATE": status = "*";
						
						break;
				}
				sheet.Cells[11+rowOffset,1].Value = status;
				sheet.Cells[37+rowOffset,1].Value = status;
				
				if(cyMonth > 199909)
				switch(formCellId.Substring(10).Trim())
				{
					case "6A.D":   A[1] = Convert.ToDouble(row[colCellValue]);
						et1 = false;
						break;	//6 Actual Total  
                    
					case "6T.A":   A[2] = Convert.ToDouble(row[colCellValue]);
						et2 = false;
						break;	//6	Paid Total
					case "6T.B":   A[3] = Convert.ToDouble(row[colCellValue]);
						et3 = false;
						break;	//6 Free Total
					case "6T.C":   A[4] = Convert.ToDouble(row[colCellValue]);
						et4 = false;
						break;	//6 Reduced Total
					case "6T.D":   A[5] = Convert.ToDouble(row[colCellValue]);
						et5 = false;
						break;	//6 Totoal Total
					case "6T.E":   A[6] = Convert.ToDouble(row[colCellValue]);
						et6 = false;
						break;	//6 Average Total
					case "7T.A":   A[7] = Convert.ToDouble(row[colCellValue]);
						et7 =false;
						break;	//7 Paid Total 
					case "7T.B":   A[8] = Convert.ToDouble(row[colCellValue]);
						et8 = false;
						break;	//7 Free Total
					case "7T.C":   A[9] = Convert.ToDouble(row[colCellValue]);
						et9 = false;
						break;	//7 Reduced Total
					case "7T.E":   A[10] = Convert.ToDouble(row[colCellValue]);
						et10 = false;
						break;	//7 Average Total
					case "7T.D":   A[11] = Convert.ToDouble(row[colCellValue]);
						et11 = false;
						break;	//7 Total Total
					
					case "10d.A":  B[1] += Convert.ToDouble(row[colCellValue]);break;	//10d Paod
					case "10d.B":  B[2] += Convert.ToDouble(row[colCellValue]);break;	//10d Free
					case "10d.C":  B[3] += Convert.ToDouble(row[colCellValue]); break;	//10d Reduced
					case "10d.D":  B[4] += Convert.ToDouble(row[colCellValue]); break;	//10d Total
					case "10d.E":  B[5] += Convert.ToDouble(row[colCellValue]); break;	//10d Average
					
					case "10e.B":  B[6] += Convert.ToDouble(row[colCellValue]);break;	//10e Free
					case "10e.C":  B[7] += Convert.ToDouble(row[colCellValue]);break;	//10e Reduced
					case "10e.E":  B[8] += Convert.ToDouble(row[colCellValue]);break;	//10e Average

					case "11c.A":  B[9] += Convert.ToDouble(row[colCellValue]);break;	//11c Paid
					case "11c.B":  B[10]+= Convert.ToDouble(row[colCellValue]);break;	//11c Free
					case "11c.C":  B[11]+= Convert.ToDouble(row[colCellValue]);break;	//11c Reduced
					case "11c.D":  B[12] += Convert.ToDouble(row[colCellValue]);break;	//11c Tot
					case "11c.E":  B[13] += Convert.ToDouble(row[colCellValue]);break;	//11C Average
					
					case "11d.B":  B[14] += Convert.ToDouble(row[colCellValue]);break;	//11d Free
					case "11d.C":  B[15] += Convert.ToDouble(row[colCellValue]);break;	//11d Reduced
					case "11d.E":  B[16] += Convert.ToDouble(row[colCellValue]);break;	//11d Tot
					
					case "12a.I":  B[17] += Convert.ToDouble(row[colCellValue]);break;	//12a I 
					case "12a.J":  B[18] += Convert.ToDouble(row[colCellValue]);break;						
					case "12b.I":  B[19] += Convert.ToDouble(row[colCellValue]);break;
					case "12b.J":  B[20] += Convert.ToDouble(row[colCellValue]);break;
					case "13a.I":  B[21] += Convert.ToDouble(row[colCellValue]);break;
					case "13a.J":  B[22] += Convert.ToDouble(row[colCellValue]);break;
					case "13b.I":  B[23] += Convert.ToDouble(row[colCellValue]);break;
					case "13b.J":  B[24] += Convert.ToDouble(row[colCellValue]);break;
					case "14a.I":  B[25] += Convert.ToDouble(row[colCellValue]);break;
					case "14a.J":  B[26] += Convert.ToDouble(row[colCellValue]);break;
					case "14b.I":  B[27] += Convert.ToDouble(row[colCellValue]);break;
					case "14b.J":  B[28] += Convert.ToDouble(row[colCellValue]);break;
				}
				else if(cyMonth < 199010)
					switch(formCellId.Substring(10).Trim())
					{
						case "6A.D":   A[1] = Convert.ToDouble(row[colCellValue]);
							et1 = false;
							break;	//6 Actual Total  
                    
						case "6T.A":   A[2] = Convert.ToDouble(row[colCellValue]);
							et2 = false;
							break;	//6	Paid Total
						case "6T.B":   A[3] = Convert.ToDouble(row[colCellValue]);
							et3 = false;
							break;	//6 Free Total
						case "6T.C":   A[4] = Convert.ToDouble(row[colCellValue]);
							et4 = false;
							break;	//6 Reduced Total
						case "6T.D":   A[5] = Convert.ToDouble(row[colCellValue]);
							et5 = false;
							break;	//6 Totoal Total
						case "6T.E":   A[6] = Convert.ToDouble(row[colCellValue]);
							et6 = false;
							break;	//6 Average Total
						case "7T.A":   A[7] = Convert.ToDouble(row[colCellValue]);
							et7 =false;
							break;	//7 Paid Total 
						case "7T.B":   A[8] = Convert.ToDouble(row[colCellValue]);
							et8 = false;
							break;	//7 Free Total
						case "7T.C":   A[9] = Convert.ToDouble(row[colCellValue]);
							et9 = false;
							break;	//7 Reduced Total
						case "7T.E":   A[10] = Convert.ToDouble(row[colCellValue]);
							et10 = false;
							break;	//7 Average Total
						case "7T.D":   A[11] = Convert.ToDouble(row[colCellValue]);
							et11 = false;
							break;	//7 Total Total
					
						case "10b.A":  B[1] += Convert.ToDouble(row[colCellValue]);break;	//10b Paod
						case "10b.B":  B[2] += Convert.ToDouble(row[colCellValue]);break;	//10b Free
						case "10b.C":  B[3] += Convert.ToDouble(row[colCellValue]); break;	//10b Reduced
						case "10b.D":  B[4] += Convert.ToDouble(row[colCellValue]); break;	//10b Total
						case "10b.E":  B[5] += Convert.ToDouble(row[colCellValue]); break;	//10b Average
					
						case "10c.B":  B[6] += Convert.ToDouble(row[colCellValue]);break;	//10c Free
						case "10c.C":  B[7] += Convert.ToDouble(row[colCellValue]);break;	//10c Reduced
						case "10c.E":  B[8] += Convert.ToDouble(row[colCellValue]);break;	//10c Average

						case "11b.A":  B[9] += Convert.ToDouble(row[colCellValue]);break;	//11b Paid
						case "11b.B":  B[10]+= Convert.ToDouble(row[colCellValue]);break;	//11b Free
						case "11b.C":  B[11]+= Convert.ToDouble(row[colCellValue]);break;	//11b Reduced
						case "11b.D":  B[12] += Convert.ToDouble(row[colCellValue]);break;	//11b Tot
						case "11b.E":  B[13] += Convert.ToDouble(row[colCellValue]);break;	//11b Average
					
						case "11c.B":  B[14] += Convert.ToDouble(row[colCellValue]);break;	//11c Free
						case "11c.C":  B[15] += Convert.ToDouble(row[colCellValue]);break;	//11c Reduced
						case "11c.E":  B[16] += Convert.ToDouble(row[colCellValue]);break;	//11c Tot
					
						case "12a.G":  B[17] += Convert.ToDouble(row[colCellValue]);break;	//12a G 
						case "12a.H":  B[18] += Convert.ToDouble(row[colCellValue]);break;						
						case "12b.G":  B[19] += Convert.ToDouble(row[colCellValue]);break;
						case "12b.H":  B[20] += Convert.ToDouble(row[colCellValue]);break;
						case "13a.G":  B[21] += Convert.ToDouble(row[colCellValue]);break;
						case "13a.H":  B[22] += Convert.ToDouble(row[colCellValue]);break;
						case "13b.G":  B[23] += Convert.ToDouble(row[colCellValue]);break;
						case "13b.H":  B[24] += Convert.ToDouble(row[colCellValue]);break;
						case "14a.G":  B[25] += Convert.ToDouble(row[colCellValue]);break;
						case "14a.H":  B[26] += Convert.ToDouble(row[colCellValue]);break;
						case "14b.G":  B[27] += Convert.ToDouble(row[colCellValue]);break;
						case "14b.H":  B[28] += Convert.ToDouble(row[colCellValue]);break;
					}
				else
					switch(formCellId.Substring(10).Trim())
					{
						case "6A.D":   A[1] = Convert.ToDouble(row[colCellValue]);
							et1 = false;
							break;	//6 Actual Total  
                    
						case "6T.A":   A[2] = Convert.ToDouble(row[colCellValue]);
							et2 = false;
							break;	//6	Paid Total
						case "6T.B":   A[3] = Convert.ToDouble(row[colCellValue]);
							et3 = false;
							break;	//6 Free Total
						case "6T.C":   A[4] = Convert.ToDouble(row[colCellValue]);
							et4 = false;
							break;	//6 Reduced Total
						case "6T.D":   A[5] = Convert.ToDouble(row[colCellValue]);
							et5 = false;
							break;	//6 Totoal Total
						case "6T.E":   A[6] = Convert.ToDouble(row[colCellValue]);
							et6 = false;
							break;	//6 Average Total
						case "7T.A":   A[7] = Convert.ToDouble(row[colCellValue]);
							et7 =false;
							break;	//7 Paid Total 
						case "7T.B":   A[8] = Convert.ToDouble(row[colCellValue]);
							et8 = false;
							break;	//7 Free Total
						case "7T.C":   A[9] = Convert.ToDouble(row[colCellValue]);
							et9 = false;
							break;	//7 Reduced Total
						case "7T.E":   A[10] = Convert.ToDouble(row[colCellValue]);
							et10 = false;
							break;	//7 Average Total
						case "7T.D":   A[11] = Convert.ToDouble(row[colCellValue]);
							et11 = false;
							break;	//7 Total Total
					
						case "10c.A":  B[1] += Convert.ToDouble(row[colCellValue]);break;	//10c Paod
						case "10c.B":  B[2] += Convert.ToDouble(row[colCellValue]);break;	//10c Free
						case "10c.C":  B[3] += Convert.ToDouble(row[colCellValue]); break;	//10c Reduced
						case "10c.D":  B[4] += Convert.ToDouble(row[colCellValue]); break;	//10c Total
						case "10c.E":  B[5] += Convert.ToDouble(row[colCellValue]); break;	//10c Average
					
						case "10d.B":  B[6] += Convert.ToDouble(row[colCellValue]);break;	//10d Free
						case "10d.C":  B[7] += Convert.ToDouble(row[colCellValue]);break;	//10d Reduced
						case "10d.E":  B[8] += Convert.ToDouble(row[colCellValue]);break;	//10d Average

						case "11c.A":  B[9] += Convert.ToDouble(row[colCellValue]);break;	//11c Paid
						case "11c.B":  B[10]+= Convert.ToDouble(row[colCellValue]);break;	//11c Free
						case "11c.C":  B[11]+= Convert.ToDouble(row[colCellValue]);break;	//11c Reduced
						case "11c.D":  B[12] += Convert.ToDouble(row[colCellValue]);break;	//11c Tot
						case "11c.E":  B[13] += Convert.ToDouble(row[colCellValue]);break;	//11C Average
					
						case "11d.B":  B[14] += Convert.ToDouble(row[colCellValue]);break;	//11d Free
						case "11d.C":  B[15] += Convert.ToDouble(row[colCellValue]);break;	//11d Reduced
						case "11d.E":  B[16] += Convert.ToDouble(row[colCellValue]);break;	//11d Tot
					
						case "12a.H":  B[17] += Convert.ToDouble(row[colCellValue]);break;	//12a H 
						case "12a.I":  B[18] += Convert.ToDouble(row[colCellValue]);break;						
						case "12b.H":  B[19] += Convert.ToDouble(row[colCellValue]);break;
						case "12b.I":  B[20] += Convert.ToDouble(row[colCellValue]);break;
						case "13a.H":  B[21] += Convert.ToDouble(row[colCellValue]);break;
						case "13a.I":  B[22] += Convert.ToDouble(row[colCellValue]);break;
						case "13b.H":  B[23] += Convert.ToDouble(row[colCellValue]);break;
						case "13b.I":  B[24] += Convert.ToDouble(row[colCellValue]);break;
						case "14a.H":  B[25] += Convert.ToDouble(row[colCellValue]);break;
						case "14a.I":  B[26] += Convert.ToDouble(row[colCellValue]);break;
						case "14b.H":  B[27] += Convert.ToDouble(row[colCellValue]);break;
						case "14b.I":  B[28] += Convert.ToDouble(row[colCellValue]);break;
					}

				
				if (et1)
					A[1] =0;
				if (et2)
					A[2] =0;
				if (et3)
					A[3] =0;
				if (et4)
					A[4] =0;
				if (et5)
					A[5] =0;
				if (et6)
					A[6] =0;
				if (et7)
					A[7] =0;
				if (et8)
					A[8] =0;
				if (et9)
					A[9] =0;
				if (et10)
					A[10] =0;
				if (et11)
					A[11] =0;

				sheet.Cells[11+rowOffset,3].Value = (A[5]!= 0)?(A[1]/A[5]) * 100:0; //Col3
				sheet.Cells[11,4].Value = B[17] + B[21] + B[25];	//Col4
				sheet.Cells[11,5].Value = B[19] + B[23] + B[27];	//Col5
				sheet.Cells[11+rowOffset,6].Value = (A[5]!= 0)?(A[6] * (A[3]/A[5])):0;	//Col6
				sheet.Cells[11+rowOffset,7].Value = (A[5]!= 0)?(A[6] * (A[4]/A[5])):0;	//Col7
				sheet.Cells[11+rowOffset,9].Value = A[6];	//Col9
				sheet.Cells[11+rowOffset,8].Value = Convert.ToDouble(sheet.Cells[11+rowOffset,9].Value) - Convert.ToDouble(sheet.Cells[11+rowOffset,6].Value) - 
				Convert.ToDouble(sheet.Cells[11+rowOffset,7].Value);	//Col8
				sheet.Cells[11+rowOffset,10].Value = (A[5]!= 0)?(A[3]/A[5])*100:0;	//Col10
				sheet.Cells[11+rowOffset,11].Value = (A[5]!= 0)?(A[4]/A[5])*100:0;	//Col11
				sheet.Cells[11+rowOffset,12].Value = (A[5]!=0)?(100 - (Convert.ToDouble(sheet.Cells[11+rowOffset,10].Value) + Convert.ToDouble(sheet.Cells[11+rowOffset,11].Value))):0;	//Col12
				sheet.Cells[11+rowOffset,13].Value = (A[6]!= 0)?A[5]/A[6]:0;

				sheet.Cells[28,4].Value = B[17];	//oct pub col1
				sheet.Cells[28,5].Value = B[19];	//oct pub col2
				sheet.Cells[29,4].Value = B[21];	//oct priv col1
				sheet.Cells[29,5].Value = B[23];	//oct priv col2 
				sheet.Cells[29,6].Value = (B[4]!= 0)?B[5] * (B[2]/B[4]):0;	//oct priv free
				sheet.Cells[29,7].Value = (B[4]!= 0)?B[5] * (B[3]/B[4]):0;	//oct priv red
				sheet.Cells[29,8].Value = B[5] - Convert.ToDouble(sheet.Cells[29,6].Value) - Convert.ToDouble(sheet.Cells[29,7].Value);	//oct priv paid
				sheet.Cells[29,9].Value = B[5];		//oct priv total

				sheet.Cells[31,4].Value = B[25];	//residential  col1
				sheet.Cells[31,5].Value = B[27];	//residential col2               
				sheet.Cells[31,6].Value = (B[12]!= 0)?B[13] * (B[10]/B[12]):0;	//free
				sheet.Cells[31,7].Value = (B[12]!= 0)?B[13] * (B[11]/B[12]):0;	//reduced
				sheet.Cells[31,8].Value = B[13] - Convert.ToDouble(sheet.Cells[31,6].Value) - Convert.ToDouble(sheet.Cells[31,7].Value);	//paid
				sheet.Cells[31,9].Value = B[13];	//total
				
				//sheet.Cells[28,6].Value = Convert.ToDouble(sheet.Cells[11,6].Value) - Convert.ToDouble(sheet.Cells[29,6].Value) - Convert.ToDouble(sheet.Cells[31,6].Value); //public free
				//sheet.Cells[28,7].Value = Convert.ToDouble(sheet.Cells[11,7].Value) - Convert.ToDouble(sheet.Cells[29,7].Value) - Convert.ToDouble(sheet.Cells[31,7].Value); //public reduced	
				//sheet.Cells[28,8].Value = Convert.ToDouble(sheet.Cells[11,8].Value) - Convert.ToDouble(sheet.Cells[29,8].Value) - Convert.ToDouble(sheet.Cells[31,8].Value); //public paid
				//sheet.Cells[28,9].Value = Convert.ToDouble(sheet.Cells[11,9].Value) - Convert.ToDouble(sheet.Cells[29,9].Value) - Convert.ToDouble(sheet.Cells[31,9].Value); //public total
					
				//sheet.Cells[28,10].Value = (Convert.ToDouble(sheet.Cells[28,9].Value)!= 0)?(Convert.ToDouble(sheet.Cells[28,6].Value)/Convert.ToDouble(sheet.Cells[28,9].Value)) * 100:0; //%free
				//sheet.Cells[28,11].Value = (Convert.ToDouble(sheet.Cells[28,9].Value)!= 0)?(Convert.ToDouble(sheet.Cells[28,7].Value)/Convert.ToDouble(sheet.Cells[28,9].Value)) * 100:0; //%reduce	
				//sheet.Cells[28,12].Value = (Convert.ToDouble(sheet.Cells[28,9].Value)!= 0)?(100-Convert.ToDouble(sheet.Cells[28,10].Value)-Convert.ToDouble(sheet.Cells[28,11].Value)):0; //%paid
				
				sheet.Cells[29,11].Value = (B[4]!= 0)?(B[3]/B[4]) * 100:0; //%reduced
				sheet.Cells[29,12].Value = (B[4]!= 0)?(B[1]/B[4]) * 100:0; //%paid
				sheet.Cells[29,10].Value = (B[4]!=0)?(100 - Convert.ToDouble(sheet.Cells[29,11].Value) - Convert.ToDouble(sheet.Cells[29,12].Value)):0; //%free
				sheet.Cells[29,13].Value = (B[5]!= 0)?B[4]/B[5]:0; //op
				
				sheet.Cells[31,11].Value = (B[12]!= 0)?(B[11]/B[12]) * 100:0; //%reduced
				sheet.Cells[31,12].Value = (B[12]!= 0)?(B[9]/B[12]) * 100:0; //%paid
				sheet.Cells[31,10].Value = (B[12]!= 0)?(100 - Convert.ToDouble(sheet.Cells[31,11].Value) - Convert.ToDouble(sheet.Cells[31,12].Value)):0; //%free
				sheet.Cells[31,13].Value = (B[13]!= 0)?B[12]/B[13]:0; //op

				
				sheet.Cells[37+rowOffset,3].Value = A[3]; //free
				sheet.Cells[37+rowOffset,4].Value = A[4]; //reduced
				sheet.Cells[37+rowOffset,5].Value = A[2]; //paid
				sheet.Cells[37+rowOffset,6].Value = A[5]; //totla

				sheet.Cells[37+rowOffset,9].Value = (A[5]!= 0)?(A[6]/0.927)*(A[3]/A[5]):0; //free
				sheet.Cells[37+rowOffset,10].Value = (A[5]!= 0)?(A[6]/0.927)*(A[4]/A[5]):0; //reduced
				sheet.Cells[37+rowOffset,12].Value = A[6]/0.927; //total
				sheet.Cells[37+rowOffset,11].Value = (A[6]/0.927) - Convert.ToDouble(sheet.Cells[37+rowOffset,9].Value) - Convert.ToDouble(sheet.Cells[37+rowOffset,10].Value); //paid

				//sheet.Cells[28,13].Value = (Convert.ToDouble(sheet.Cells[28,9].Value)!= 0)?((Convert.ToDouble(sheet.Cells[37,6].Value)-B[4]-B[12])/Convert.ToDouble(sheet.Cells[28,9].Value)):0; //Oct. public op
				
				sheet.Cells[54,3].Value = B[2];	//10dBfree ---private
				sheet.Cells[54,4].Value = B[3];	//10aCred
				sheet.Cells[54,5].Value = B[1];	//10aApaid
				sheet.Cells[54,6].Value = B[4];	//10aDtot

				sheet.Cells[56,3].Value = B[10];	//11aBfree ---residential
				sheet.Cells[56,4].Value = B[11];	//11aCred
				sheet.Cells[56,5].Value = B[9];		//11aApaid
				sheet.Cells[56,6].Value = B[12];	//11aDtot

				//sheet.Cells[53,3].Value = Convert.ToDouble(sheet.Cells[37,3].Value) - Convert.ToDouble(sheet.Cells[54,3].Value) - Convert.ToDouble(sheet.Cells[56,3].Value); //Oct. public free
				//sheet.Cells[53,4].Value = Convert.ToDouble(sheet.Cells[37,4].Value) - Convert.ToDouble(sheet.Cells[54,4].Value) - Convert.ToDouble(sheet.Cells[56,4].Value); //reduced
				//sheet.Cells[53,5].Value = Convert.ToDouble(sheet.Cells[37,5].Value) - Convert.ToDouble(sheet.Cells[54,5].Value) - Convert.ToDouble(sheet.Cells[56,5].Value); //paid
				//sheet.Cells[53,6].Value = Convert.ToDouble(sheet.Cells[37,6].Value) - Convert.ToDouble(sheet.Cells[54,6].Value) - Convert.ToDouble(sheet.Cells[56,6].Value); //total

				sheet.Cells[54,9].Value = (B[4]!= 0)?(B[5]/0.927*B[2]/B[4]):0;	//Oct priv free	
				sheet.Cells[54,10].Value = (B[4]!= 0)?(B[5]/0.927)*(B[3]/B[4]):0;	//Oct priv RED
				sheet.Cells[54,12].Value = (B[5]/0.927);	//Oct priv TOT
				sheet.Cells[54,11].Value = (B[5]/0.927) - Convert.ToDouble(sheet.Cells[54,9].Value) - Convert.ToDouble(sheet.Cells[54,10].Value);	//Oct priv paid	

				sheet.Cells[56,9].Value = (B[12]!= 0)?(B[13]/0.927)*(B[10]/B[12]):0;	//Oct res free	
				sheet.Cells[56,10].Value = (B[12]!= 0)?(B[13]/0.927)*(B[11]/B[12]):0;	//Oct res RED
				sheet.Cells[56,12].Value = (B[13]/0.927);	//Oct res TOT
				sheet.Cells[56,11].Value = (B[13]/0.927) - Convert.ToDouble(sheet.Cells[56,9].Value) - Convert.ToDouble(sheet.Cells[56,10].Value); //Oct res paid	

				//sheet.Cells[53,9].Value = Convert.ToDouble(sheet.Cells[37,9].Value) - Convert.ToDouble(sheet.Cells[54,9].Value) - Convert.ToDouble(sheet.Cells[56,9].Value); //Oct. public free
				//sheet.Cells[53,10].Value = Convert.ToDouble(sheet.Cells[37,10].Value) - Convert.ToDouble(sheet.Cells[54,10].Value) - Convert.ToDouble(sheet.Cells[56,10].Value); //reduced
				//sheet.Cells[53,11].Value = Convert.ToDouble(sheet.Cells[37,11].Value) - Convert.ToDouble(sheet.Cells[54,11].Value) - Convert.ToDouble(sheet.Cells[56,11].Value); //paid
				//sheet.Cells[53,12].Value = Convert.ToDouble(sheet.Cells[37,12].Value) - Convert.ToDouble(sheet.Cells[54,12].Value) - Convert.ToDouble(sheet.Cells[56,12].Value); //total

				//page 2
				sheet.Cells[75,3].Value = B[18] + B[22] + B[26];	//Col1
				sheet.Cells[75,4].Value = B[20] + B[24] + B[28];	//Col2
				sheet.Cells[75+rowOffset,5].Value = A[8];	//free
				sheet.Cells[75+rowOffset,6].Value = A[9];	//reduced
				sheet.Cells[75+rowOffset,7].Value = A[8]+A[9];	//Total
				sheet.Cells[75+rowOffset,8].Value = A[10];	//Average(free/Red)
				sheet.Cells[75+rowOffset,9].Value = A[10]/0.927;	//Participation
				sheet.Cells[75+rowOffset,10].Value =((A[8]+A[9])!=0)?( A[8]/(A[8]+A[9])*100):0;	//%free
				sheet.Cells[75+rowOffset,11].Value =((A[8]+A[9])!=0)?( A[9]/(A[8]+A[9])*100):0;	//%reduced
				sheet.Cells[75+rowOffset,12].Value = A[6]-A[10];	//Average
				sheet.Cells[75+rowOffset,13].Value = ((A[5]-A[11])!= 0)?((A[3]-A[8])/(A[5]-A[11])*100):0; //%free
				sheet.Cells[75+rowOffset,14].Value = ((A[5]-A[11])!= 0)?((A[4]-A[9])/(A[5]-A[11])*100):0; //%Red
				sheet.Cells[75+rowOffset,15].Value = ((A[5]-A[11])!= 0)?(100 - Convert.ToDouble(sheet.Cells[75+rowOffset,13].Value) - Convert.ToDouble(sheet.Cells[75+rowOffset,14].Value)):0; //%paid
				
				sheet.Cells[92,3].Value = B[18];	//Oct. PUC SC Col1
				sheet.Cells[92,4].Value = B[20];	//Col2
				sheet.Cells[93,3].Value = B[22];	//PRI SC Col1
				sheet.Cells[93,4].Value = B[24];	//Col2
				sheet.Cells[94,3].Value = B[26];	//RCCI Col1
				sheet.Cells[94,4].Value = B[28];	//RCCI Col2

				//sheet.Cells[92,5].Value = Convert.ToDouble(sheet.Cells[75,5].Value)-B[6]-B[14]; //PUC free
				//sheet.Cells[92,6].Value = Convert.ToDouble(sheet.Cells[75,6].Value)-B[7]-B[15]; //reduced
				//sheet.Cells[92,7].Value = Convert.ToDouble(sheet.Cells[92,5].Value)+Convert.ToDouble(sheet.Cells[92,6].Value); //free+reduced
				sheet.Cells[93,5].Value = B[6]; //PRI free
				sheet.Cells[93,6].Value = B[7]; //RED
				sheet.Cells[93,7].Value = B[6]+B[7]; //Free + RED
				sheet.Cells[94,5].Value = B[14]; //RCCI free
				sheet.Cells[94,6].Value = B[15]; //RED
				sheet.Cells[94,7].Value = B[14]+B[15]; //Free+RED

				//sheet.Cells[92,8].Value = Convert.ToDouble(sheet.Cells[75,8].Value)-B[8]-B[16]; //Average(free+RED)
				sheet.Cells[93,8].Value = B[8];
				sheet.Cells[94,8].Value = B[16];

				//sheet.Cells[92,9].Value = Convert.ToDouble(sheet.Cells[92,8].Value)/0.927; //Participation
				sheet.Cells[93,9].Value = B[8]/0.927;
				sheet.Cells[94,9].Value = B[16]/0.927;

				//sheet.Cells[92,11].Value = (Convert.ToDouble(sheet.Cells[92,7].Value)!=0)?(Convert.ToDouble(sheet.Cells[92,6].Value)/Convert.ToDouble(sheet.Cells[92,7].Value)*100):0; //RED
				sheet.Cells[93,11].Value = (Convert.ToDouble(sheet.Cells[93,7].Value)!=0)?(Convert.ToDouble(sheet.Cells[93,6].Value)/Convert.ToDouble(sheet.Cells[93,7].Value)*100):0;
				sheet.Cells[94,11].Value = (Convert.ToDouble(sheet.Cells[94,7].Value)!=0)?(Convert.ToDouble(sheet.Cells[94,6].Value)/Convert.ToDouble(sheet.Cells[94,7].Value)*100):0;
				//sheet.Cells[92,10].Value = (Convert.ToDouble(sheet.Cells[92,11].Value)!=0)?(100-Convert.ToDouble(sheet.Cells[92,11].Value)):0; //Free
				sheet.Cells[93,10].Value = (Convert.ToDouble(sheet.Cells[93,11].Value)!=0)?(100-Convert.ToDouble(sheet.Cells[93,11].Value)):0;
				sheet.Cells[94,10].Value = (Convert.ToDouble(sheet.Cells[94,11].Value)!=0)?(100-Convert.ToDouble(sheet.Cells[94,11].Value)):0;

				sheet.Cells[93,12].Value = B[5]-B[8]; //Average
				sheet.Cells[94,12].Value = B[13]-B[16];
				//sheet.Cells[92,12].Value = Convert.ToDouble(sheet.Cells[75,12].Value)-Convert.ToDouble(sheet.Cells[93,12].Value)-Convert.ToDouble(sheet.Cells[94,12].Value);
				
				//Non-severe Need Breakfast
				//double pp = ((Convert.ToDouble(sheet.Cells[53,6].Value)-Convert.ToDouble(sheet.Cells[92,7].Value))!=0)?((Convert.ToDouble(sheet.Cells[53,3].Value)-Convert.ToDouble(sheet.Cells[92,5].Value))/(Convert.ToDouble(sheet.Cells[53,6].Value)-Convert.ToDouble(sheet.Cells[92,7].Value))*100):0; //free
				//sheet.Cells[92,13].Value = (pp > 0)? pp:-pp;
				//sheet.Cells[92,14].Value = ((Convert.ToDouble(sheet.Cells[53,6].Value)-Convert.ToDouble(sheet.Cells[92,7].Value))!=0)?((Convert.ToDouble(sheet.Cells[53,4].Value)-Convert.ToDouble(sheet.Cells[92,6].Value))/(Convert.ToDouble(sheet.Cells[53,6].Value)-Convert.ToDouble(sheet.Cells[92,7].Value))*100):0; //red
                //sheet.Cells[92,15].Value = ((Convert.ToDouble(sheet.Cells[92,13].Value)-Convert.ToDouble(sheet.Cells[92,14].Value))!=0)?(100-Convert.ToDouble(sheet.Cells[92,13].Value)-Convert.ToDouble(sheet.Cells[92,14].Value)):0; //paid
				sheet.Cells[93,13].Value = ((B[4]-B[6]-B[7])!=0)?((B[2]-B[6])/(B[4]-B[6]-B[7])*100):0;
				sheet.Cells[93,14].Value = ((B[4]-B[6]-B[7])!=0)?((B[3]-B[7])/(B[4]-B[6]-B[7])*100):0;
				sheet.Cells[93,15].Value = ((B[4]-B[6]-B[7])!=0)?(100-Convert.ToDouble(sheet.Cells[93,13].Value)-Convert.ToDouble(sheet.Cells[93,14].Value)):0;
				sheet.Cells[94,13].Value = ((B[12]-B[14]-B[15])!=0)?((B[10]-B[14])/(B[12]-B[14]-B[15])*100):0;
				sheet.Cells[94,14].Value = ((B[12]-B[14]-B[15])!=0)?((B[11]-B[15])/(B[12]-B[14]-B[15])*100):0;
				sheet.Cells[94,15].Value = ((B[12]-B[14]-B[15])!=0)?(100-Convert.ToDouble(sheet.Cells[94,13].Value)-Convert.ToDouble(sheet.Cells[94,14].Value)):0;
                
				sheet.Cells[24,3].Formula = "=average(C11:C22)";
				//sheet.Cells[88,10].Formula = "=average(J75:J86)";
				//sheet.Cells[88,11].Formula = "=average(K75:K86)";
				//sheet.Cells[88,13].Formula = "=average(M75:M86)";
				//sheet.Cells[88,14].Formula = "=average(N75:N86)";
				//sheet.Cells[88,15].Formula = "=average(O75:O86)";

				//sheet.Cells[25,6].Value = "(---------------- " + month +  " Month Cumulative Average-----------------)";
				
				monthCountexeption = (monthCount==9)?8:(monthCount==10)?8:(monthCount==11)?8:(monthCount==12)?9:monthCount;
				sheet.Cells[25,6].Value = "(----------------" + monthCountexeption +  " Month Average-----------------)";				
						
				}

			if(nRowCount==0)
				sheet.Cells[11,5].Value = "No data found for the selected criteria";
			return true;
		}


		private void GenerateRegionTotals(string regionId, string regionName, string regionShortName, 
			string reportDate, string reportTime)
		{
			DataSet ds = GetSubmission10Data(regionId, SQL_REGION_US_TOTAL);
			DataView dv = ds.Tables[0].DefaultView;
			string regionCaption = "Region:  " + regionName ;
			string worksheetName = regionShortName + " Total";
			ent = Getearning(reportYear, regionId,SQL_REGION_US_TOTAL); //region total
			BindData(regionCaption, worksheetName, reportDate, reportTime, dv, SQL_REGION_US_TOTAL);
		}

		
		private void GenerateUSTotals(string reportDate, string reportTime)
		{
			DataSet ds = GetSubmission10Data("ALL", SQL_REGION_US_TOTAL);
			DataView dv = ds.Tables[0].DefaultView;
			nRowCount = ds.Tables[0].Rows.Count;
			ent = Getearning(reportYear, "0",SQL_REGION_US_TOTAL);	//US total
			BindData("National Total", "U.S. Total", reportDate, reportTime, dv, SQL_REGION_US_TOTAL);
			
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
	
	
		

		private SAWorksheet createOneSheet() 
		{

			if (worksheetNameArray.Count > 1 ) 
				xlApp.Worksheets[worksheetNameArray.Count-1].Copy(); 
			
			SAWorksheet sheet = xlApp.Worksheets[worksheetNameArray.Count]; 
			sheet.ShowGridlines = 0;

			//clear sheet
			for(int j = 2; j<= 15; j++)
			{
				for (int i=11; i<=23; i++)
					sheet.Cells[i,j].Value = "";
				for (int i=37; i<= 49; i++)
					sheet.Cells[i,j].Value = "";
				for (int i=75; i<= 87; i++)
					sheet.Cells[i,j].Value = "";
			}

			return sheet; 
		}


		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			string cy = (string)timeIn[0];	//fisical year
			if(cy.Length==4)				//pick year
				cyMonth = Convert.ToInt32(cy + "09");	//forcymonth
			else 
				cyMonth = Convert.ToInt32(cy);
		}


		protected override void GetLocationList() 
		{
			//			//this.LocationList = "0";
			//			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			//			this.LocationList = locationIn[0].ToString();
		}


		protected void GetMonthList(int fiscalyear) 
		{
			tmpStr2 = new string[12];
			int cm = Convert.ToInt32((fiscalyear -1) + "10");
			for(int i= 0; i<monthCount; i++)
			{
				int pm = lookup.GetCYMonth(cm, i);
				this.TimeList = this.TimeList + pm.ToString() + "," ;
			}
			tmpStr2 = this.TimeList.Split(new Char[] {','});
			return;
		}

		
		private DataSet Getearning(int fiscalyear, string locationId, int st)
		{
			StringBuilder sql;
			if(st==0)	//state
			{
				sql = new StringBuilder(@" 
				select agencyid, cellvalue, cymonth from s1.dbo.tmeasure001 where fiscalyear = $FY$ and elementid = 1742 $AGENCYID$ order by agencyid, cymonth "); 
				if(Convert.ToInt32(locationId)<0)	//Region
					sql.Replace("$AGENCYID$", "and REGIONID =" + locationId); 
				else
					sql.Replace("$AGENCYID$", "and STATEID =" + "'" + locationId + "'"); 
			}
			else	//total
			{
				sql = new StringBuilder(@" 
				select cymonth, sum(cellvalue) from s1.dbo.tmeasure001 where fiscalyear = $FY$ and elementid = 1742 $AGENCYID$ cymonth order by cymonth	"); 
				if(st == 1)	//state
					sql.Replace("$AGENCYID$", "and STATEID =" + "'" + locationId + "' group by stateid," ); 
				else if(Convert.ToInt32(locationId)==0)	//US
					sql.Replace("$AGENCYID$", "group by "); 
				else	//region
					sql.Replace("$AGENCYID$", "and REGIONID =" + locationId + "group by regionid,"); 
			}	
			
			sql.Replace("$FY$", fiscalyear.ToString()); 
			
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}
	}
}