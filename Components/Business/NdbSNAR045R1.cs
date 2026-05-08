/*
 * SNAR045
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSNAR045R1.cs 2     6/05/13 4:16p Jshi $
 * FNS-10 TOLERANCE LEVEL ANALYSIS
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

	public class NdbSNAR045R1 : NdbReport 
	{
		int reportYear, monthCount;
		string CYMonthStart, CYMonthEnd, FYHeader;
		string reportDate, reportTime;
		ArrayList SAArray = new ArrayList();
		
		ArrayList worksheetNameArray = new ArrayList();
		
		protected int cyMonth;
		protected int UCount = 1;
		
		string[] tmpStr2;
		bool RT =false;		//regional total
		bool UT =false;		//US total
		//int p =1;
		

		public NdbSNAR045R1() 
		{
			this.ReportName = "SNAR045R1";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			DataView dv;
			string sql, regionId, regionName, regionShortName, regionLabel, stateName, worksheetName = "";
			string emptyRegion = "", emptyState = "";
			int timeStrYear, timeStrMonth;

			string[] monthAbrv = new string[] {"JAN","FEB","MAR","APR","MAY","JUN","JUL","AUG","SEP","OCT","NOV","DEC",};

			sql = "SELECT RegionId, Name, Shortname from TRegion";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			DataTable dtRegion = dsRegion.Tables[0];

			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));
			
			int aj =0; //ajust FYHeader year

			if (timeStr.Length == 4) //select by year
			{
				string cutoff = lookup.GetReportCutOffTime("SNAR045R1", NdbConstant.DB_ANALYSIS).ToString();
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
					timeStrMonth = Convert.ToInt32(cutoff.Substring(4,2));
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
					timeStrMonth = 09;
				}
			}
			else //select by month
			{
				timeStrMonth = Convert.ToInt32(timeStr.Substring(4,2));
				if ((Convert.ToInt32(timeStr.Substring(4,2))) > 9)
				{
					reportYear = Convert.ToInt32(timeStr.Substring(0,4)) + 1;
					int Cymonth = Convert.ToInt32(timeStr.Substring(4,2));
					CYMonthStart = (reportYear-1) + "10";
					CYMonthEnd = timeStr;
					if (10 <= Cymonth)
					{
						monthCount = Cymonth - 9;
						aj=1;
					}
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
					{
						monthCount = Cymonth - 9;
						aj = 1;
					}
					else
						monthCount = Cymonth + 3;
					

				}
			}
								
			
			FYHeader = "FISCAL YEAR " + reportYear.ToString() +  " THRU (" + monthAbrv[timeStrMonth-1] + " " + (reportYear-aj).ToString() + ")" ;
			
			GetMonthList(reportYear);
			
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR045R1.xlsx", false);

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

					ds = GetSubmission10Data(regionId);
					
					CategorizeAgencyId(ds);
					
					for (int i = 0; i < SAArray.Count; i++)
					{
						worksheetName = GetStateAbbr(dsState, SAArray[i].ToString().Substring(0,2));
						ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
						dv = ds.Tables[0].DefaultView;
						BindData(regionLabel, worksheetName, reportDate, reportTime, dv);
					}
					
					RT = true;
					GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);
					RT = false;
				}

				UT = true;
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

				DataSet ds = GetSubmission10Data(locationStr);
				
				CategorizeAgencyId(ds);
				for (int i = 0; i < SAArray.Count; i++)
				{
					worksheetName = GetStateAbbr(dsState, SAArray[i].ToString().Substring(0,2));
					ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dv = ds.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, dv);
				}

				RT =true;
				GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);
				RT = false;
				UT = true;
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

				DataSet ds = GetSubmission10Data(locationStr);
				
				CategorizeAgencyId(ds);
				for (int i = 0; i < SAArray.Count; i++)
				{
					ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dv = ds.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, dv);
				}
				
				RT = true;
				GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);
				RT = false;
				UT = true;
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
				sheet.Cells[3,3].Value = FYHeader;
				sheet.Cells[1,8].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,8].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				
				sheet.Cells[11,3].Value = "No data found for the selected criteria";
				sheet.Cells[11,3].Format.WrapText = 0;

				sheet.PageSetup.HeaderMargin = 0.25;
				//sheet.PageSetup.LeftHeader = @"&""Arial""&L&09&B&I&UInternal Use Only.  Not Authorized For Release.";
				//sheet.PageSetup.LeftFooter = FOOTER_LEFT;
				//sheet.PageSetup.CenterFooter = FOOTER_CENTER;
				
			}
			else
			{
				for (int i = 0; i < worksheetNameArray.Count; i++)
				{
					SAWorksheet sheet = xlApp.Worksheets[i+1];
					sheet.Name = worksheetNameArray[i].ToString();
					sheet.PageSetup.HeaderMargin = 0.25;
					//sheet.PageSetup.LeftHeader = @"&""Arial""&L&09&B&I&UInternal Use Only.  Not Authorized For Release.";
					//sheet.PageSetup.LeftFooter = FOOTER_LEFT;
					//sheet.PageSetup.CenterFooter = FOOTER_CENTER;
				}
			}

			return xlApp;
		}

		
		
  
		//get all agency data
		private DataSet GetSubmission10Data(string location)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FD.SUBMISSIONTYPEID, FD.FORCYMONTH, FD.CELLVALUE, FD.REGIONID, FD.AGENCYID,FD.NAME FROM
			(SELECT SU.AGENCYID, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SU.SUBMISSIONTYPEID,
			SU.FORCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM TSUBMISSIONDATA10 SD, 
			(SELECT DD.AGENCYID, PP.NAME, PP.REGIONID, DD.SUBMISSIONID, DD.SUBMISSIONTYPEID, 
			DD.FORCYMONTH FROM (SELECT AGENCYID, NAME, REGIONID, FORCYMONTH, MAX(WEIGHT) HD, 
			MIN(WEIGHT) LD FROM (
			SELECT   TS.AGENCYID, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, 
			TS.FORCYMONTH ,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000+REVISION) when submissiontypeid = '90D' then (100+REVISION) when submissiontypeid = '60D' then (10+REVISION) else (0-REVISION) end) weight
			FROM TSUBMISSION10 TS, (SELECT APFW.AgencyId, S.NAME, S.REGIONID FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '10' AND APFW.ProgramId = 'CN' 
			AND APFW.CYMonthStart <= $CYMonthEnd$ AND APFW.CYMonthEnd >= $CYMonthStart$
			INNER JOIN TState S ON A.StateId = S.StateId $LocationSQL$) AG WHERE TS.AGENCYID = AG.AGENCYID 
			AND FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$
			) BB WHERE FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$
			Group by AGENCYID,NAME, REGIONID,FORCYMONTH) PP, 

			(SELECT   AGENCYID, SUBMISSIONID, 
			(CASE when SUBMISSIONTYPEID = 'Close' then '90D'when SUBMISSIONTYPEID = '90D' then '90D'ELSE '30D' END) SUBMISSIONTYPEID, 
			FORCYMONTH ,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000+REVISION) when submissiontypeid = '90D' then (100+REVISION) when submissiontypeid = '60D' then (10+REVISION) else (0-REVISION) end) weight
			FROM TSUBMISSION10 WHERE AGENCYID in (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '10' AND APFW.ProgramId = 'CN' 
			AND APFW.CYMonthStart <= $CYMonthEnd$ AND APFW.CYMonthEnd >= $CYMonthStart$
			INNER JOIN TState S ON A.StateId = S.StateId $LocationSQL$)
			AND FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$ ) DD
			WHERE DD.AGENCYID =PP.AGENCYID AND DD.FORCYMONTH =PP.FORCYMONTH AND DD.WEIGHT IN (PP.HD, PP.LD) 
			)SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			AND ROWNUMBER IN('5aT', '6T', '9aT', '9bT', '9cT') AND FM.COLUMNNUMBER = 'D'
			ORDER BY AGENCYID, FORCYMONTH, ROWNUMBER
			");
			if (location == "ALL")
				sql.Replace("$LocationSQL$", "");
			else if (Convert.ToInt32(location) < 0)	//Region
				sql.Replace("$LocationSQL$", " WHERE S.RegionId = " + location.ToString());
			else	//State
				sql.Replace("$LocationSQL$", " WHERE S.StateId = " + location.ToString());
				
			sql.Replace("$CYMonthStart$", CYMonthStart);
			sql.Replace("$CYMonthEnd$", CYMonthEnd);

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}       


		//get regional total data
		private DataSet GetReData(string location, int ro)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT ROWNUMBER, SUBMISSIONTYPEID, FORCYMONTH, SUM(CELLVALUE) CELLVALUE,  
			REGIONID FROM (SELECT FD.AGENCYID,FD.NAME, FD.REGIONID, FD.SUBMISSIONTYPEID, 
			FD.FORCYMONTH,FD.CELLVALUE, FM.ROWNUMBER FROM
			(SELECT SU.AGENCYID, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SU.SUBMISSIONTYPEID,
			SU.FORCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
			TSUBMISSIONDATA10 SD, (SELECT DD.AGENCYID, PP.NAME, PP.REGIONID, DD.SUBMISSIONID, 
			DD.SUBMISSIONTYPEID, DD.FORCYMONTH FROM
			(SELECT AGENCYID, NAME, REGIONID, FORCYMONTH, MAX(WEIGHT) HD, MIN(WEIGHT) LD FROM (
			SELECT   TS.AGENCYID, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000+REVISION) when submissiontypeid = '90D' then (100+REVISION) when submissiontypeid = '60D' then (10+REVISION) else (0-REVISION) end) weight
			FROM TSUBMISSION10 TS, (SELECT APFW.AgencyId, S.NAME, S.REGIONID FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '10' AND APFW.ProgramId = 'CN' 
			AND APFW.CYMonthStart <= $CYMonthEnd$ AND APFW.CYMonthEnd >= $CYMonthStart$
			INNER JOIN TState S ON A.StateId = S.StateId $LocationSQL$) AG WHERE TS.AGENCYID = AG.AGENCYID 
			AND FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$
			) BB WHERE FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$
			Group by AGENCYID,NAME, REGIONID,FORCYMONTH) PP, 
			(SELECT   AGENCYID, SUBMISSIONID, 
			(CASE when SUBMISSIONTYPEID = 'Close' then '90D'when SUBMISSIONTYPEID = '90D' then '90D'ELSE '30D' END) SUBMISSIONTYPEID, FORCYMONTH ,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000+REVISION) when submissiontypeid = '90D' then (100+REVISION) when submissiontypeid = '60D' then (10+REVISION) else (0-REVISION) end) weight
			FROM TSUBMISSION10 WHERE AGENCYID in (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '10' AND APFW.ProgramId = 'CN' 
			AND APFW.CYMonthStart <= $CYMonthEnd$ AND APFW.CYMonthEnd >= $CYMonthStart$
			INNER JOIN TState S ON A.StateId = S.StateId $LocationSQL$) AND 
			FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$ ) DD
			WHERE DD.AGENCYID =PP.AGENCYID AND DD.FORCYMONTH =PP.FORCYMONTH AND DD.WEIGHT IN (PP.HD, PP.LD) 
			)SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			AND ROWNUMBER IN('5aT', '6T', '9aT', '9bT', '9cT') AND FM.COLUMNNUMBER = 'D'
			) SD $ROSQL$
			GROUP BY REGIONID, SUBMISSIONTYPEID, ROWNUMBER, FORCYMONTH ORDER BY FORCYMONTH, ROWNUMBER
			");
			if (location == "ALL")
				sql.Replace("$LocationSQL$", "");
			else if (Convert.ToInt32(location) < 0)	//Region
				sql.Replace("$LocationSQL$", " WHERE S.RegionId = " + location.ToString());
			else	//State
				sql.Replace("$LocationSQL$", " WHERE S.StateId = " + location.ToString());
				
			sql.Replace("$CYMonthStart$", CYMonthStart);
			sql.Replace("$CYMonthEnd$", CYMonthEnd);
			if(ro == 0)
				sql.Replace("$ROSQL$", "WHERE substring(agencyid,3,3) not in('943', '945')");
			else if (ro == 1)
				sql.Replace("$ROSQL$", "WHERE substring(agencyid,3,3) in('943', '945')");
			else 
				sql.Replace("$ROSQL$", "");

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}  
     

		//get US total data
		private DataSet GetUSData(int ro)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT ROWNUMBER, SUBMISSIONTYPEID, FORCYMONTH, SUM(CELLVALUE) CELLVALUE FROM
			(SELECT FD.AGENCYID,FD.NAME, FD.REGIONID, FD.SUBMISSIONTYPEID, FD.FORCYMONTH,FD.CELLVALUE, FM.ROWNUMBER FROM
			(SELECT SU.AGENCYID, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SU.SUBMISSIONTYPEID,SU.FORCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
			TSUBMISSIONDATA10 SD, (SELECT DD.AGENCYID, PP.NAME, PP.REGIONID, DD.SUBMISSIONID, DD.SUBMISSIONTYPEID, DD.FORCYMONTH FROM
			(SELECT AGENCYID, NAME, REGIONID, FORCYMONTH, MAX(WEIGHT) HD, MIN(WEIGHT) LD FROM (
			SELECT   TS.AGENCYID, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000+REVISION) when submissiontypeid = '90D' then (100+REVISION) when submissiontypeid = '60D' then (10+REVISION) else (0-REVISION) end) weight
			FROM TSUBMISSION10 TS,  (SELECT APFW.AgencyId, S.NAME, S.REGIONID FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '10' AND APFW.ProgramId = 'CN' 
			AND APFW.CYMonthStart <= $CYMonthEnd$ AND APFW.CYMonthEnd >= $CYMonthStart$
			INNER JOIN TState S ON A.StateId = S.StateId ) AG WHERE TS.AGENCYID = AG.AGENCYID 
			AND FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$
			) BB WHERE FORCYMONTH BETWEEN $CYMonthStart$ AND $CYMonthEnd$
			Group by AGENCYID,NAME, REGIONID,FORCYMONTH) PP, 
			(SELECT   AGENCYID, SUBMISSIONID, (CASE when SUBMISSIONTYPEID = 'Close' then '90D'when SUBMISSIONTYPEID = '90D' then '90D'ELSE '30D' END) SUBMISSIONTYPEID, FORCYMONTH ,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000+REVISION) when submissiontypeid = '90D' then (100+REVISION) when submissiontypeid = '60D' then (10+REVISION) else (0-REVISION) end) weight
			FROM TSUBMISSION10 WHERE AGENCYID in (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '10' AND APFW.ProgramId = 'CN' 
			AND APFW.CYMonthStart <= $CYMonthEnd$ AND APFW.CYMonthEnd >= $CYMonthStart$
			INNER JOIN TState S ON A.StateId = S.StateId ) AND FORCYMONTH BETWEEN $CYMonthStart$ 
			AND $CYMonthEnd$ ) DD WHERE DD.AGENCYID =PP.AGENCYID AND DD.FORCYMONTH =PP.FORCYMONTH AND DD.WEIGHT IN (PP.HD, PP.LD) 
			)SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			AND ROWNUMBER IN('5aT', '6T', '9aT', '9bT', '9cT') AND FM.COLUMNNUMBER = 'D'
			) SD $ROSQL$
			GROUP BY SUBMISSIONTYPEID, ROWNUMBER, FORCYMONTH ORDER BY FORCYMONTH, ROWNUMBER
			");
						
			sql.Replace("$CYMonthStart$", CYMonthStart);
			sql.Replace("$CYMonthEnd$", CYMonthEnd);
			if(ro == 0)
				sql.Replace("$ROSQL$", "WHERE substring(agencyid,3,3) not in('943', '945')");
			else if (ro == 1)
				sql.Replace("$ROSQL$", "WHERE substring(agencyid,3,3) in('943', '945')");
			else 
				sql.Replace("$ROSQL$", "");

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
				agencyId = dt.Rows[i][5].ToString();
				if (!SAArray.Contains(agencyId))
					SAArray.Add(agencyId);
			}
		}



		private bool BindData(string region, string worksheetName,string reportDate, string reportTime,
			DataView dv)
		{
			SAWorksheet sheet;
					
			double[] A = new Double[12];	//store 30D data
			double[] B = new Double[12];	//store 90 or close data
			
			bool et1 = true, et2 =true, et3=true, et4=true, et5=true, et6=true, et7=true,et8=true;
			bool et9 =true, et10 =true;		//for no data element
									
			string agencyId = " ", stateName = "";
			
			string[] monthAbbrv = new string[] {"OCT","NOV","DEC","JAN","FEB","MAR",
												   "APR","MAY","JUN","JUL","AUG","SEP"};

			worksheetNameArray.Add(worksheetName);
			sheet = createOneSheet();

			if(!RT&&!UT)
				foreach (DataRowView row in dv)
				{
					agencyId = row[5].ToString();
					if (agencyId.Substring(2,3) =="943"||agencyId.Substring(2,3) =="945") //RO agency
						stateName = "State:  RO " + row[6].ToString();
					else									
						stateName = "State:  SA " + row[6].ToString();
					agencyId = "Agency:  " + agencyId;

					break;
				}

			// Report Header
			sheet.Cells[2,1].Value = region;
			sheet.Cells[3,1].Value = stateName;
			sheet.Cells[3,3].Value = FYHeader;
			sheet.Cells[1,10].Value = reportDate;
			sheet.Cells[2,10].Value = reportTime;
//			sheet.Cells[4,10].Value = agencyId;
			sheet.Cells[4,1].Value = agencyId;

			for (int i=0; i<monthCount; i++)
			{
				sheet.Cells[10+i,2].Value = monthAbbrv[i];
				sheet.Cells[31+i,1].Value = monthAbbrv[i];
			}

			if(UT&&UCount==0)
				sheet.Cells[11,3].Value = "No data found for the selected criteria";

			int month, rowOffset;
			int rowoff = 0;
			
						
			foreach (DataRowView row in dv)//loop starts here
			{
				month = Convert.ToInt32(row[2].ToString().Substring(4));
				
				if (month >= 10)
					rowOffset = month - 10;
				else
					rowOffset = month + 2;

				if(rowoff != rowOffset)		//reset for next cymonth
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
					
				}

				rowoff = rowOffset;
				
				string rowNumber = row[0].ToString();
				string subId = row[1].ToString();
				
				switch(rowNumber.Trim())
				{
					case "5aT":   if(subId.Equals("30D"))
								  {
									  A[1] = Convert.ToDouble(row[3]);	
									  et1 = false;
								  }
								  else
								  {
									  B[1] = Convert.ToDouble(row[3]);
									  et2 = false;
								  }
						
						break;	 
                    
					case "6T":	  if(subId.Equals("30D"))
								  {
									  A[2] = Convert.ToDouble(row[3]);
									  et3 = false;
								  }
								  else
								  {
									  B[2] = Convert.ToDouble(row[3]);
									  et4 = false;
								  }
						
						break;	
					
					case "9aT":   if(subId.Equals("30D"))
								  {
									  A[3] = Convert.ToDouble(row[3]);
									  et5 = false;
								  }
								  else
								  {
									  B[3] = Convert.ToDouble(row[3]);
									  et6 = false;
								  }
						
						break;	
					
					case "9bT":   if(subId.Equals("30D"))
								  {
									  A[4] = Convert.ToDouble(row[3]);
									  et7 = false;
								  }
								  else
								  {
									  B[4] = Convert.ToDouble(row[3]);
									  et8 = false;
								  }
						
						break;	
					
					case "9cT":   if(subId.Equals("30D"))
								  {
									  A[5] = Convert.ToDouble(row[3]);
									  et9 = false;
								  }
								  else
								  {
									  B[5] = Convert.ToDouble(row[3]);
									  et10 = false;
								  }
						
						break;	
				}

				if (et1)
					A[1] =0;
				if (et2)
					B[1] =0;
				if (et3)
					A[2] =0;
				if (et4)
					B[2] =0;
				if (et5)
					A[3] =0;
				if (et6)
					B[3] =0;
				if (et7)
					A[4] =0;
				if (et8)
					B[4] =0;
				if (et9)
					A[5] =0;
				if (et10)
					B[5] =0;
				
				sheet.Cells[10+rowOffset,3].Value = A[1];	//30D 5A
				sheet.Cells[10+rowOffset,4].Value = B[1];	//90D 5A
				sheet.Cells[10+rowOffset,7].Value = ((Convert.ToInt32(sheet.Cells[10+rowOffset,4].Value)== 0)||(Convert.ToInt32(sheet.Cells[10+rowOffset,3].Value)== 0))?0:((Convert.ToDouble(sheet.Cells[10+rowOffset,4].Value)-Convert.ToDouble(sheet.Cells[10+rowOffset,3].Value))/Convert.ToDouble(sheet.Cells[10+rowOffset,3].Value)) * 100; 
				sheet.Cells[31+rowOffset,2].Value = A[2];	//30D 6
				sheet.Cells[31+rowOffset,3].Value = B[2];	//90D 6
				sheet.Cells[31+rowOffset,4].Value = ((Convert.ToInt32(sheet.Cells[31+rowOffset,2].Value)== 0)||(Convert.ToInt32(sheet.Cells[31+rowOffset,3].Value)== 0))?0:((Convert.ToDouble(sheet.Cells[31+rowOffset,3].Value)-Convert.ToDouble(sheet.Cells[31+rowOffset,2].Value))/Convert.ToDouble(sheet.Cells[31+rowOffset,2].Value)) * 100; 
				sheet.Cells[31+rowOffset,7].Value = A[3]+A[4]+A[5];		//30D 9A-9C
				sheet.Cells[31+rowOffset,9].Value = B[3]+B[4]+B[5];		//90D 9A-9C
				sheet.Cells[31+rowOffset,10].Value = ((Convert.ToInt32(sheet.Cells[31+rowOffset,7].Value)== 0)||(Convert.ToInt32(sheet.Cells[31+rowOffset,9].Value)== 0))?0:((Convert.ToDouble(sheet.Cells[31+rowOffset,9].Value)-Convert.ToDouble(sheet.Cells[31+rowOffset,7].Value))/Convert.ToDouble(sheet.Cells[31+rowOffset,7].Value)) * 100; 
			}
			
			int mm = 9 + monthCount;
			string m;
			if(monthCount < 10)
				m = "0" + monthCount;
			else
				m = monthCount.ToString();
			
			string formulaString="";
			sheet.Cells[10+monthCount, 2].Value = "TOT";
			formulaString = "=SUM(C10:C" + mm + ")";
			sheet.Cells[10+monthCount, 3].Formula = formulaString;		//30D 5A total
			sheet.Cells[11+monthCount, 3].Value = "(" + m + " MOS)";	
			formulaString = "=SUM(D10:D" + mm + ")";
			sheet.Cells[10+monthCount, 4].Formula = formulaString;		//90D 5A total
			sheet.Cells[11+monthCount, 4].Value = "(" + m + " MOS)";
			
			double sub =0, tot =0, dif;	
			
			for(int j =10; j< 10+monthCount; j++)
			{
				dif = Convert.ToDouble(sheet.Cells[j,4].Value)-Convert.ToDouble(sheet.Cells[j, 3].Value);	//dif 30D and 90D
				tot = tot + Convert.ToDouble(sheet.Cells[j, 3].Value); //total
				if (dif > 0)
					sub = sub + dif;
				else
					sub = sub - dif;
			}
			
			sheet.Cells[10+monthCount, 7].Value = (tot!=0&&sub!=0)?((sub/tot)*100): 0.00;
			sheet.Cells[10+monthCount, 8].Value = " 2/";

			for (int j = 2; j < 9; j++)	// draw line
			{
				sheet.Cells[10+monthCount,j].Format.set_BorderColor(SACellBorderIndex.sabpTop, sheet.Cells[9,2].Format.get_BorderColor(SACellBorderIndex.sabpBottom));
				sheet.Cells[10+monthCount,j].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, sheet.Cells[9,2].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom));
				sheet.Cells[11+monthCount,j].Format.set_BorderColor(SACellBorderIndex.sabpBottom, sheet.Cells[9,2].Format.get_BorderColor(SACellBorderIndex.sabpBottom));
				sheet.Cells[11+monthCount,j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, sheet.Cells[9,2].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom));
			}	
			
			mm = 30 + monthCount;
			sheet.Cells[31+monthCount, 1].Value = "TOT";
			formulaString = "=SUM(B31:B" + mm + ")";
			sheet.Cells[31+monthCount, 2].Formula = formulaString;	//30D 6
			sheet.Cells[32+monthCount, 2].Value = "(" + m + " MOS)";
			formulaString = "=SUM(C31:C" + mm + ")";
			sheet.Cells[31+monthCount, 3].Formula = formulaString;	//90D 6
			sheet.Cells[32+monthCount, 3].Value = "(" + m + " MOS)";
			formulaString = "=SUM(G31:G" + mm + ")";
			sheet.Cells[31+monthCount, 7].Formula = formulaString; 	//30D 9A-9C
			sheet.Cells[32+monthCount, 7].Value = "(" + m + " MOS)";
			formulaString = "=SUM(I31:I" + mm + ")";
			sheet.Cells[31+monthCount, 9].Formula = formulaString;	//90D 9A-9C
			sheet.Cells[32+monthCount, 9].Value = "(" + m + " MOS)";
			
			sub =0;		//reset for 6
			tot =0;
			for(int j =31; j< 31+monthCount; j++)
			{
				dif = Convert.ToDouble(sheet.Cells[j,3].Value)-Convert.ToDouble(sheet.Cells[j, 2].Value);
				tot = tot + Convert.ToDouble(sheet.Cells[j, 2].Value);
				if (dif > 0)
					sub = sub + dif;
				else
					sub = sub - dif;
			}
			
			sheet.Cells[31+monthCount, 4].Value = (tot!=0&&sub!=0)?(sub/tot)*100: 0.00;
			sheet.Cells[31+monthCount, 5].Value = " 2/";
			sub =0;		//reset for 9A-9C
			tot =0;
			for(int j =31; j< 31+monthCount; j++)
			{
				dif = Convert.ToDouble(sheet.Cells[j,9].Value)-Convert.ToDouble(sheet.Cells[j, 7].Value);
				tot = tot + Convert.ToDouble(sheet.Cells[j, 7].Value);
				if (dif > 0)
					sub = sub + dif;
				else
					sub = sub - dif;
			}
			
			sheet.Cells[31+monthCount, 10].Value = (tot!=0&&sub!=0)?(sub/tot)*100: 0.00;
			sheet.Cells[31+monthCount, 11].Value = " 2/"; 

			for (int j = 1; j < 12; j++)	// draw line
			{
				sheet.Cells[31+monthCount,j].Format.set_BorderColor(SACellBorderIndex.sabpTop, sheet.Cells[9,2].Format.get_BorderColor(SACellBorderIndex.sabpBottom));
				sheet.Cells[31+monthCount,j].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, sheet.Cells[9,2].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom));
				sheet.Cells[32+monthCount,j].Format.set_BorderColor(SACellBorderIndex.sabpBottom, sheet.Cells[9,2].Format.get_BorderColor(SACellBorderIndex.sabpBottom));
				sheet.Cells[32+monthCount,j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, sheet.Cells[9,2].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom));
			}	
			
			for (int j = 31; j < 33+monthCount; j++)	// draw line
			{
				sheet.Cells[j,5].Format.set_BorderColor(SACellBorderIndex.sabpRight, sheet.Cells[30,5].Format.get_BorderColor(SACellBorderIndex.sabpRight));
				sheet.Cells[j,5].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, sheet.Cells[30,5].Format.get_BorderLineStyle(SACellBorderIndex.sabpRight));
			}	
			
			return true;
		}


		
		private void GenerateRegionTotals(string regionId, string regionName, string regionShortName, 
			string reportDate, string reportTime)
		{
			DataSet ds = GetReData(regionId, 0);
			DataView dv;
			string regionCaption;
			string worksheetName;
			int cb =0;
			
			if(ds.Tables[0].Rows.Count !=0)		//SA
			{
				dv = ds.Tables[0].DefaultView;
				regionCaption = "Region:  " + regionName + " SA TOTALS";
				worksheetName = regionShortName + " SA Total";
				BindData(regionCaption, worksheetName, reportDate, reportTime, dv);
				cb++;
			}
			
			ds = GetReData(regionId, 1);	//RO
			if(ds.Tables[0].Rows.Count !=0)
			{
				dv = ds.Tables[0].DefaultView;
				regionCaption = "Region:  " + regionName + " RO TOTALS" ;
				worksheetName = regionShortName + " RO Total";
				BindData(regionCaption, worksheetName, reportDate, reportTime, dv);
				cb++;
			}
			
			if(cb >1)	//Combined total
			{
				ds = GetReData(regionId, 2);
				dv = ds.Tables[0].DefaultView;
				regionCaption = "Region:  " + regionName + " COMBINED TOTAL";
				worksheetName = regionShortName + "  COMBINED Total";
				BindData(regionCaption, worksheetName, reportDate, reportTime, dv);
			}

		}

		
		
		private void GenerateUSTotals(string reportDate, string reportTime)
		{
			DataSet ds = GetUSData(0);	//SA
			DataView dv = ds.Tables[0].DefaultView;
			BindData("SA NATIONAL TOTAL", "SA U.S. Total", reportDate, reportTime, dv);
			ds = GetUSData(1);		//RO
			if(ds.Tables[0].Rows.Count !=0)
			{
				dv = ds.Tables[0].DefaultView;
				BindData("RO NATIONAL TOTAL", "RO U.S. Total", reportDate, reportTime, dv);
				ds = GetUSData(2);		//Combined total
				UCount = ds.Tables[0].Rows.Count; 
				dv = ds.Tables[0].DefaultView;
				BindData("COMBINED NATIONAL TOTAL", "COMBINED U.S. Total", reportDate, reportTime, dv);
			}
			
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
			for(int j = 1; j<= 8; j++)
			{
				for (int i=10; i<=23; i++)
					sheet.Cells[i,j].Value = "";
				for (int i=31; i<=44; i++)
					sheet.Cells[i,j].Value = "";
				
			}
			//fill zero for avoid no data 
			for(int j = 3; j<= 4; j++)
			{
				for (int i=10; i<10 + monthCount; i++)
					sheet.Cells[i,j].Value = 0;
			}
			for (int i=10; i<10 + monthCount; i++)
				sheet.Cells[i,7].Value = 0;
			for(int j = 2; j<= 4; j++)
			{
				for (int i=31; i<31 + monthCount; i++)
					sheet.Cells[i,j].Value = 0;
			}
			for (int i=31; i<31 + monthCount; i++)
				sheet.Cells[i,7].Value = 0;
			for(int j = 9; j<= 10; j++)
			{
				for (int i=31; i<31 + monthCount; i++)
					sheet.Cells[i,j].Value = 0;
			}
			//sheet.Cells[51,5].Value = "Page " + p++;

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

		
		
	}
}