/*
 * Summary of ReportProcessed
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/Summary.cs 2     6/06/13 4:33p Jshi $
 * Summary of Reports Processed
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

	public class NdbSummary : NdbReport 
	{
		int reportYear;
		string FYHeader;
		string reportDate, reportTime;
		int sheetNumber;
		
		protected int cyMonth;
		
		bool RT =false;		//regional or US total
		
		public NdbSummary() 
		{
			this.ReportName = "Summary";
			sheetNumber =0;
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			
			string sql, regionId, regionName, regionShortName, regionLabel, stateName, worksheetName = "";
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			reportYear = Convert.ToInt32(timeStr.Substring(0,4));
							
			FYHeader = "FISCAL YEAR " + timeStr;
			reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
			
			
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/Summary.xlsx", false);
				

			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			if (locationStr == "X")
			{
				/******************************************
				 * ALL - include States, Regions, and US
				 *****************************************/
							
				//
				// Loop through each region and individual states within region
				//
				for (int regionIndex = -8; regionIndex <= -1; regionIndex++)
				{
					regionId = regionIndex.ToString();
					sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
					DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
					regionName = dsState.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
					regionLabel = "Region:  " + regionName;
					regionShortName = dsState.Tables[0].Rows[0][2].ToString();

					DataSet ds = getData(regionId, Convert.ToInt32(reportYear));
					int count = dsState.Tables[0].Rows.Count;
					
					for (int i = 0; i < count; i++)//Lopp for each state
					{
						worksheetName = dsState.Tables[0].Rows[i][4].ToString();
						stateName = dsState.Tables[0].Rows[i][5].ToString();
						locationStr = dsState.Tables[0].Rows[i][3].ToString();
						BindData(worksheetName, reportDate, reportTime, ds, locationStr, stateName);
					}
					
					RT =true;
					DataSet dsre = getReData(regionId, Convert.ToInt32(reportYear));
					BindData(regionShortName, reportDate, reportTime, dsre, regionId, regionName);
					RT = false;
				}
				RT =true;
				DataSet dsus = getReData("ALL", Convert.ToInt32(reportYear));
				BindData("US", reportDate, reportTime, dsus, "US", "US");
			}
			
			else if (Convert.ToInt32(locationStr) < 0) 
			{
				/**********
				 * Region
				 *********/
				regionId = locationStr;
				sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
				DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				regionName = dsState.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
				regionLabel = "Region:  " + regionName;
				regionShortName = dsState.Tables[0].Rows[0][2].ToString();
								
				DataSet ds = getData(locationStr, Convert.ToInt32(reportYear));
				int count = dsState.Tables[0].Rows.Count;
				
				for (int i = 0; i < count; i++)
				{
					worksheetName = dsState.Tables[0].Rows[i][4].ToString();
					stateName = dsState.Tables[0].Rows[i][5].ToString();
					locationStr = dsState.Tables[0].Rows[i][3].ToString();
					BindData(worksheetName, reportDate, reportTime, ds, locationStr, stateName);
				}

				RT =true;
				DataSet dsre = getReData(regionId, Convert.ToInt32(reportYear));
				BindData(regionShortName, reportDate, reportTime, dsre, regionId, regionName);
				DataSet dsus = getReData("ALL", Convert.ToInt32(reportYear));
				BindData("US", reportDate, reportTime, dsus, "US", "US");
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
				
				regionShortName = dsState.Tables[0].Rows[0][2].ToString();
				stateName = dsState.Tables[0].Rows[0][3].ToString();
				
				worksheetName = dsState.Tables[0].Rows[0][4].ToString();
								
				DataSet ds = getData(locationStr, Convert.ToInt32(reportYear));
				BindData(worksheetName, reportDate, reportTime, ds, locationStr, stateName);
				RT =true;
				DataSet dsre = getReData(regionId, Convert.ToInt32(reportYear));
				BindData(regionShortName, reportDate, reportTime, dsre, regionId, regionName);
				DataSet dsus = getReData("ALL", Convert.ToInt32(reportYear));
				BindData("US", reportDate, reportTime, dsus, "US", "US");
				
			}

			return xlApp;
		}

		
		
  
		//get state data
		private DataSet getData(string location, int time)
		{			
			StringBuilder sql = new StringBuilder(
			@"
			SELECT DA.FORMID, count(submissionid) number, DA.STATEID from 
			(select TS.submissionid, ts.agencyid, 
             case
              when formID='425' then '269FS'  
              when formID='777' then '269CN'      
              else ts.formid
              end as formid, ag.stateid from tsubmission TS,  
			(SELECT distinct APFW.AgencyId, S.STATEID FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LocationSQL$ ) AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart1$ and $CYMonthEnd1$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			) DA group by formid, stateid order by stateid, formid"
			+
			@" 
			SELECT DA.FORMID, count(submissionid) number, DA.STATEID from 
			(select TS.submissionid, ts.agencyid, 
              case
              when formID='425' then '269FS'  
              when formID='777' then '269CN'      
              else ts.formid
              end as formid, ag.stateid from tsubmission TS,  
			(SELECT distinct APFW.AgencyId, S.STATEID FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LocationSQL$ ) AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart2$ and $CYMonthEnd2$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			) DA group by formid, stateid order by stateid, formid"
			+
			@" 
			SELECT DA.FORMID, count(submissionid) number, DA.STATEID from 
			(select TS.submissionid, ts.agencyid, case
              when formID='425' then '269FS'  
              when formID='777' then '269CN'      
              else ts.formid
              end as formid, ag.stateid from tsubmission TS,  
			(SELECT distinct APFW.AgencyId, S.STATEID FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LocationSQL$ ) AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart3$ and $CYMonthEnd3$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			) DA group by formid, stateid order by stateid, formid"
			+
			@" 
			SELECT DA.FORMID, count(submissionid) number, DA.STATEID from 
			(select TS.submissionid, ts.agencyid, case
              when formID='425' then '269FS'  
              when formID='777' then '269CN'      
              else ts.formid
              end as formid, ag.stateid from tsubmission TS,  
			(SELECT distinct APFW.AgencyId, S.STATEID FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LocationSQL$ ) AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart4$ and $CYMonthEnd4$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			) DA group by formid, stateid order by stateid, formid"
			+
			@"
			SELECT DA.FORMID, count(submissionid) number, DA.PROGRAMID, DA.STATEID from 
			(select TS.submissionid, ts.agencyid, AG.FORMID, ag.stateid, ag.programid from tsubmission TS,  
			(SELECT distinct APFW.FORMID, APFW.AgencyId, S.STATEID, S.NAME STATE, (case 
			when APFW.PROGRAMID in ('CN-FSMI', 'SBP', 'CN-TN') then 1 when APFW.PROGRAMID NOT in 
			('CN-FSMI', 'SBP', 'CN-TN','NSIP/NPE', 'FDPIR-NET', 'FDPIR-CE') then 2
			when APFW.PROGRAMID in ('NSIP/NPE', 'FDPIR-NET', 'FDPIR-CE') then 3 end) programid FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$ and APFW.formid = '269s') AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart1$ and $CYMonthEnd1$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			AND TS.FORMID = '269S' ) DA group by formid, programid, stateid  order by stateid, PROGRAMID"
			+
			@"
			SELECT DA.FORMID, count(submissionid) number, DA.PROGRAMID, DA.STATEID from 
			(select TS.submissionid, ts.agencyid, AG.FORMID, ag.stateid, ag.programid from tsubmission TS,  
			(SELECT distinct APFW.FORMID, APFW.AgencyId, S.STATEID, S.NAME STATE, (case 
			when APFW.PROGRAMID in ('CN-FSMI', 'SBP', 'CN-TN') then 1 when APFW.PROGRAMID NOT in 
			('CN-FSMI', 'SBP', 'CN-TN','NSIP/NPE', 'FDPIR-NET', 'FDPIR-CE') then 2
			when APFW.PROGRAMID in ('NSIP/NPE', 'FDPIR-NET', 'FDPIR-CE') then 3 end) programid FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$ and APFW.formid = '269s') AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart2$ and $CYMonthEnd2$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			AND TS.FORMID = '269S' ) DA group by formid, programid, stateid  order by stateid, PROGRAMID"
			+
			@"
			SELECT DA.FORMID, count(submissionid) number, DA.PROGRAMID, DA.STATEID from 
			(select TS.submissionid, ts.agencyid, AG.FORMID, ag.stateid, ag.programid from tsubmission TS,  
			(SELECT distinct APFW.FORMID, APFW.AgencyId, S.STATEID, S.NAME STATE, (case 
			when APFW.PROGRAMID in ('CN-FSMI', 'SBP', 'CN-TN') then 1 when APFW.PROGRAMID NOT in 
			('CN-FSMI', 'SBP', 'CN-TN','NSIP/NPE', 'FDPIR-NET', 'FDPIR-CE') then 2
			when APFW.PROGRAMID in ('NSIP/NPE', 'FDPIR-NET', 'FDPIR-CE') then 3 end) programid FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$ and APFW.formid = '269s') AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart3$ and $CYMonthEnd3$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			AND TS.FORMID = '269S' ) DA group by formid, programid, stateid  order by stateid, PROGRAMID"
			+
			@"
			SELECT DA.FORMID, count(submissionid) number, DA.PROGRAMID, DA.STATEID from 
			(select TS.submissionid, ts.agencyid, AG.FORMID, ag.stateid, ag.programid from tsubmission TS,  
			(SELECT distinct APFW.FORMID, APFW.AgencyId, S.STATEID, S.NAME STATE, (case 
			when APFW.PROGRAMID in ('CN-FSMI', 'SBP', 'CN-TN') then 1 when APFW.PROGRAMID NOT in 
			('CN-FSMI', 'SBP', 'CN-TN','NSIP/NPE', 'FDPIR-NET', 'FDPIR-CE') then 2
			when APFW.PROGRAMID in ('NSIP/NPE', 'FDPIR-NET', 'FDPIR-CE') then 3 end) programid FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$ and APFW.formid = '269s') AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart4$ and $CYMonthEnd4$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			AND TS.FORMID = '269S' ) DA group by formid, programid, stateid  order by stateid, PROGRAMID"
			+
			@"
			SELECT DA.FORMID, count(submissionid) number, DA.PROGRAMID, DA.STATEID from 
			(select TS.submissionid, ts.agencyid, AG.FORMID, ag.stateid, ag.programid from tsubmission TS,  
			(SELECT distinct APFW.FORMID, APFW.AgencyId, S.STATEID, S.NAME STATE, (case 
			when APFW.PROGRAMID in ('fdpir') then 1 when APFW.PROGRAMID not in 
			('fdpir') then 2 end) programid FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$ and APFW.formid = '101') AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart1$ and $CYMonthEnd1$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			AND TS.FORMID = '101' ) DA group by formid, programid, stateid  order by stateid, PROGRAMID"
			+
			@"
			SELECT DA.FORMID, count(submissionid) number, DA.PROGRAMID, DA.STATEID from 
			(select TS.submissionid, ts.agencyid, AG.FORMID, ag.stateid, ag.programid from tsubmission TS,  
			(SELECT distinct APFW.FORMID, APFW.AgencyId, S.STATEID, S.NAME STATE, (case 
			when APFW.PROGRAMID in ('fdpir') then 1 when APFW.PROGRAMID not in 
			('fdpir') then 2 end) programid FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$ and APFW.formid = '101') AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart2$ and $CYMonthEnd2$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			AND TS.FORMID = '101' ) DA group by formid, programid, stateid  order by stateid, PROGRAMID"
			+
			@"
			SELECT DA.FORMID, count(submissionid) number, DA.PROGRAMID, DA.STATEID from 
			(select TS.submissionid, ts.agencyid, AG.FORMID, ag.stateid, ag.programid from tsubmission TS,  
			(SELECT distinct APFW.FORMID, APFW.AgencyId, S.STATEID, S.NAME STATE, (case 
			when APFW.PROGRAMID in ('fdpir') then 1 when APFW.PROGRAMID not in 
			('fdpir') then 2 end) programid FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$ and APFW.formid = '101') AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart3$ and $CYMonthEnd3$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			AND TS.FORMID = '101' ) DA group by formid, programid, stateid  order by stateid, PROGRAMID"
			+
			@"
			SELECT DA.FORMID, count(submissionid) number, DA.PROGRAMID, DA.STATEID from 
			(select TS.submissionid, ts.agencyid, AG.FORMID, ag.stateid, ag.programid from tsubmission TS,  
			(SELECT distinct APFW.FORMID, APFW.AgencyId, S.STATEID, S.NAME STATE, (case 
			when APFW.PROGRAMID in ('fdpir') then 1 when APFW.PROGRAMID not in 
			('fdpir') then 2 end) programid FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$ and APFW.formid = '101') AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart4$ and $CYMonthEnd4$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			AND TS.FORMID = '101' ) DA group by formid, programid, stateid  order by stateid, PROGRAMID"
			);

			if (location == "ALL")
				sql.Replace("$LocationSQL$", "");
			else if (Convert.ToInt32(location) < 0)	//Region
				sql.Replace("$LocationSQL$", " WHERE S.RegionId = " + location.ToString());
			else	//State
				sql.Replace("$LocationSQL$", " WHERE S.StateId = " + location.ToString());
				sql.Replace("$CYMonthStart1$", Convert.ToString(time-1) + "1001");
				sql.Replace("$CYMonthEnd1$",  Convert.ToString(time-1) + "1231");
				sql.Replace("$CYMonthStart2$", Convert.ToString(time) + "0101");
				sql.Replace("$CYMonthEnd2$", Convert.ToString(time) + "0331");
				sql.Replace("$CYMonthStart3$", Convert.ToString(time) + "0401");
				sql.Replace("$CYMonthEnd3$", Convert.ToString(time) + "0630");
				sql.Replace("$CYMonthStart4$", Convert.ToString(time) + "0701");
				sql.Replace("$CYMonthEnd4$",  Convert.ToString(time) + "0930");
		
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}       


		//get regional or US total data
		private DataSet getReData(string location, int time)
		{			
			StringBuilder sql = new StringBuilder(
			@"
			SELECT DA.FORMID, count(submissionid) number from 
			(select TS.submissionid, ts.agencyid, case
              when formID='425' then '269FS'  
              when formID='777' then '269CN'      
              else ts.formid
              end as formid, ag.stateid from tsubmission TS,  
			(SELECT distinct APFW.AgencyId, S.STATEID FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LocationSQL$ ) AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart1$ and $CYMonthEnd1$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			) DA group by formid order by formid"
			+
			@" 
			SELECT DA.FORMID, count(submissionid) number from 
			(select TS.submissionid, ts.agencyid, case
              when formID='425' then '269FS'  
              when formID='777' then '269CN'      
              else ts.formid
              end as formid, ag.stateid from tsubmission TS,  
			(SELECT distinct APFW.AgencyId, S.STATEID FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LocationSQL$ ) AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart2$ and $CYMonthEnd2$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			) DA group by formid order by formid"
			+
			@" 
			SELECT DA.FORMID, count(submissionid) number from 
			(select TS.submissionid, ts.agencyid, case
              when formID='425' then '269FS'  
              when formID='777' then '269CN'      
              else ts.formid
              end as formid, ag.stateid from tsubmission TS,  
			(SELECT distinct APFW.AgencyId, S.STATEID FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LocationSQL$ ) AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart3$ and $CYMonthEnd3$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			) DA group by formid order by formid"
			+
			@" 
			SELECT DA.FORMID, count(submissionid) number from 
			(select TS.submissionid, ts.agencyid, case
              when formID='425' then '269FS'  
              when formID='777' then '269CN'      
              else ts.formid
              end as formid, ag.stateid from tsubmission TS,  
			(SELECT distinct APFW.AgencyId, S.STATEID FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LocationSQL$ ) AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart4$ and $CYMonthEnd4$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			) DA group by formid order by formid"
			+
			@"
			SELECT DA.FORMID, count(submissionid) number, DA.PROGRAMID from 
			(select TS.submissionid, ts.agencyid, AG.FORMID, ag.stateid, ag.programid from tsubmission TS,  
			(SELECT distinct APFW.FORMID, APFW.AgencyId, S.STATEID, S.NAME STATE, (case 
			when APFW.PROGRAMID in ('CN-FSMI', 'SBP', 'CN-TN') then 1 when APFW.PROGRAMID NOT in 
			('CN-FSMI', 'SBP', 'CN-TN','NSIP/NPE', 'FDPIR-NET', 'FDPIR-CE') then 2
			when APFW.PROGRAMID in ('NSIP/NPE', 'FDPIR-NET', 'FDPIR-CE') then 3 end) programid FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$ and APFW.formid = '269s') AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart1$ and $CYMonthEnd1$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			AND TS.FORMID = '269S' ) DA group by formid, programid order by PROGRAMID"
			+
			@"
			SELECT DA.FORMID, count(submissionid) number, DA.PROGRAMID from 
			(select TS.submissionid, ts.agencyid, AG.FORMID, ag.stateid, ag.programid from tsubmission TS,  
			(SELECT distinct APFW.FORMID, APFW.AgencyId, S.STATEID, S.NAME STATE, (case 
			when APFW.PROGRAMID in ('CN-FSMI', 'SBP', 'CN-TN') then 1 when APFW.PROGRAMID NOT in 
			('CN-FSMI', 'SBP', 'CN-TN','NSIP/NPE', 'FDPIR-NET', 'FDPIR-CE') then 2
			when APFW.PROGRAMID in ('NSIP/NPE', 'FDPIR-NET', 'FDPIR-CE') then 3 end) programid FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$ and APFW.formid = '269s') AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart2$ and $CYMonthEnd2$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			AND TS.FORMID = '269S' ) DA group by formid, programid order by PROGRAMID"
			+
			@"
			SELECT DA.FORMID, count(submissionid) number, DA.PROGRAMID from 
			(select TS.submissionid, ts.agencyid, AG.FORMID, ag.stateid, ag.programid from tsubmission TS,  
			(SELECT distinct APFW.FORMID, APFW.AgencyId, S.STATEID, S.NAME STATE, (case 
			when APFW.PROGRAMID in ('CN-FSMI', 'SBP', 'CN-TN') then 1 when APFW.PROGRAMID NOT in 
			('CN-FSMI', 'SBP', 'CN-TN','NSIP/NPE', 'FDPIR-NET', 'FDPIR-CE') then 2
			when APFW.PROGRAMID in ('NSIP/NPE', 'FDPIR-NET', 'FDPIR-CE') then 3 end) programid FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$ and APFW.formid = '269s') AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart3$ and $CYMonthEnd3$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			AND TS.FORMID = '269S' ) DA group by formid, programid  order by PROGRAMID"
			+
			@"
			SELECT DA.FORMID, count(submissionid) number, DA.PROGRAMID from 
			(select TS.submissionid, ts.agencyid, AG.FORMID, ag.stateid, ag.programid from tsubmission TS,  
			(SELECT distinct APFW.FORMID, APFW.AgencyId, S.STATEID, S.NAME STATE, (case 
			when APFW.PROGRAMID in ('CN-FSMI', 'SBP', 'CN-TN') then 1 when APFW.PROGRAMID NOT in 
			('CN-FSMI', 'SBP', 'CN-TN','NSIP/NPE', 'FDPIR-NET', 'FDPIR-CE') then 2
			when APFW.PROGRAMID in ('NSIP/NPE', 'FDPIR-NET', 'FDPIR-CE') then 3 end) programid FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$ and APFW.formid = '269s') AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart4$ and $CYMonthEnd4$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			AND TS.FORMID = '269S' ) DA group by formid, programid  order by PROGRAMID"
			+
			@"
			SELECT DA.FORMID, count(submissionid) number, DA.PROGRAMID from 
			(select TS.submissionid, ts.agencyid, AG.FORMID, ag.stateid, ag.programid from tsubmission TS,  
			(SELECT distinct APFW.FORMID, APFW.AgencyId, S.STATEID, S.NAME STATE, (case 
			when APFW.PROGRAMID in ('fdpir') then 1 when APFW.PROGRAMID not in 
			('fdpir') then 2 end) programid FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$ and APFW.formid = '101') AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart1$ and $CYMonthEnd1$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			AND TS.FORMID = '101' ) DA group by formid, programid  order by PROGRAMID"
			+
			@"
			SELECT DA.FORMID, count(submissionid) number, DA.PROGRAMID from 
			(select TS.submissionid, ts.agencyid, AG.FORMID, ag.stateid, ag.programid from tsubmission TS,  
			(SELECT distinct APFW.FORMID, APFW.AgencyId, S.STATEID, S.NAME STATE, (case 
			when APFW.PROGRAMID in ('fdpir') then 1 when APFW.PROGRAMID not in 
			('fdpir') then 2 end) programid FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$ and APFW.formid = '101') AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart2$ and $CYMonthEnd2$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			AND TS.FORMID = '101' ) DA group by formid, programid  order by PROGRAMID"
			+
			@"
			SELECT DA.FORMID, count(submissionid) number, DA.PROGRAMID from 
			(select TS.submissionid, ts.agencyid, AG.FORMID, ag.stateid, ag.programid from tsubmission TS,  
			(SELECT distinct APFW.FORMID, APFW.AgencyId, S.STATEID, S.NAME STATE, (case 
			when APFW.PROGRAMID in ('fdpir') then 1 when APFW.PROGRAMID not in 
			('fdpir') then 2 end) programid FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$ and APFW.formid = '101') AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart3$ and $CYMonthEnd3$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			AND TS.FORMID = '101' ) DA group by formid, programid  order by PROGRAMID"
			+
			@"
			SELECT DA.FORMID, count(submissionid) number, DA.PROGRAMID from 
			(select TS.submissionid, ts.agencyid, AG.FORMID, ag.stateid, ag.programid from tsubmission TS,  
			(SELECT distinct APFW.FORMID, APFW.AgencyId, S.STATEID, S.NAME STATE, (case 
			when APFW.PROGRAMID in ('fdpir') then 1 when APFW.PROGRAMID not in 
			('fdpir') then 2 end) programid FROM TAgency_Program_Form APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId  $LocationSQL$ and APFW.formid = '101') AG
			where Convert(varchar,TS.processdate,112) between $CYMonthStart4$ and $CYMonthEnd4$ and TS.agencyid= AG.AGENCYID AND TS.STATUSID ='P'
			AND TS.FORMID = '101' ) DA group by formid, programid  order by PROGRAMID"
			);

			if (location == "ALL")
				sql.Replace("$LocationSQL$", "");
			else if (Convert.ToInt32(location) < 0)	//Region
				sql.Replace("$LocationSQL$", " WHERE S.RegionId = " + location.ToString());
			else	//State
				sql.Replace("$LocationSQL$", " WHERE S.StateId = " + location.ToString());
				sql.Replace("$CYMonthStart1$", Convert.ToString(time-1) + "1001");
				sql.Replace("$CYMonthEnd1$", Convert.ToString(time-1) + "1231");
				sql.Replace("$CYMonthStart2$", Convert.ToString(time) + "0101");
				sql.Replace("$CYMonthEnd2$", Convert.ToString(time) + "0331");
				sql.Replace("$CYMonthStart3$", Convert.ToString(time) + "0401");
				sql.Replace("$CYMonthEnd3$", Convert.ToString(time) + "0630");
				sql.Replace("$CYMonthStart4$", Convert.ToString(time) + "0701");
				sql.Replace("$CYMonthEnd4$", Convert.ToString(time) + "0930");
		
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}  
     

		private bool BindData(string sheetname, string reportDate, string reportTime, DataSet ds, string locationStr, string locName)
		{
			DataView dv;
			SAWorksheet sheet;
			sheet = createOneSheet();
			sheet.Name = sheetname;
			
			int [] A = new int[56];	//store each form data
						
			// Report Header
			sheet.Cells[3,2].Value = FYHeader;
			sheet.Cells[1,6].Value = reportDate;
			sheet.Cells[2,6].Value = reportTime;
			sheet.Cells[5,1].Value = locName.ToUpper();
			
			for(int d =11; d>=0; d--)
			{
				if(!RT)
					ds.Tables[d].DefaultView.RowFilter = "Stateid = '" + locationStr + "'";
				dv = ds.Tables[d].DefaultView;
				if (d > 7)	//for formid 101
				{
					foreach (DataRowView row in dv)//loop starts here
					{
						string programid = row[2].ToString();
						switch(programid.Trim())
						{
							case "1":	A[46] = Convert.ToInt32(row[1]);	
								sheet.Cells[46, d-6].Value = A[46];
								break;
							case "2":	A[8] = Convert.ToInt32(row[1]);	
								sheet.Cells[8, d-6].Value = A[8];	
								break;
						}
						
                			
					}
				}
				else if (d > 3 && d <8)	//for formid 269s
				{
					foreach (DataRowView row in dv)//loop starts here
					{
						string programid = row[2].ToString();
						switch(programid.Trim())
						{
							case "1":	A[26] = Convert.ToInt32(row[1]);	
								sheet.Cells[26, d-2].Value = A[26];
								break;
							case "2":	A[37] = Convert.ToInt32(row[1]);	
								sheet.Cells[37, d-2].Value = A[37];	
								break;
							case "3":	A[48] = Convert.ToInt32(row[1]);	
								sheet.Cells[48, d-2].Value = A[48];	
								break;	 
						}
                			
					}
				}
				else
				{
					foreach (DataRowView row in dv)//loop starts here
					{
						string formid = row[0].ToString();
						switch(formid.Trim())
						{
							case "46":		A[7] = Convert.ToInt32(row[1]);	
								sheet.Cells[7, 2+d].Value = A[7];
								break;
							case "209":		A[9] = Convert.ToInt32(row[1]);	
								sheet.Cells[9, 2+d].Value = A[9];
								break;
							case "250":		A[10] = Convert.ToInt32(row[1]);	
								sheet.Cells[10, 2+d].Value = A[10];
								break;
							case "259":		A[11] = Convert.ToInt32(row[1]);	
								sheet.Cells[11, 2+d].Value = A[11];
								break;
							case "269FS":	A[12] = Convert.ToInt32(row[1]);	
								sheet.Cells[12, 2+d].Value = A[12];
								break;
								//add by Shanyu Zheng 03/01/2011							
							case "366A":	A[13] = Convert.ToInt32(row[1]);	
								sheet.Cells[13, 2+d].Value = A[13];
								break;
							case "366B":	A[14] = Convert.ToInt32(row[1]);	
								sheet.Cells[14, 2+d].Value = A[14];
								break;
							case "388":		A[15] = Convert.ToInt32(row[1]);	
								sheet.Cells[15, 2+d].Value = A[15];
								break;
							case "388A":	A[16] = Convert.ToInt32(row[1]);	
								sheet.Cells[16, 2+d].Value = A[16];
								break;
							
							case "583":		A[17] = Convert.ToInt32(row[1]);	
								sheet.Cells[17, 2+d].Value = A[17];	
								break;
							case "10":		A[21] = Convert.ToInt32(row[1]);	
								sheet.Cells[21, 2+d].Value = A[21];
								break;
							case "13":		A[22] = Convert.ToInt32(row[1]);	
								sheet.Cells[22, 2+d].Value = A[22];	
								break;
							case "13M":		A[23] = Convert.ToInt32(row[1]);	
								sheet.Cells[23, 2+d].Value = A[23];
								break;
							case "42":		A[24] = Convert.ToInt32(row[1]);	
								sheet.Cells[24, 2+d].Value = A[24];
								break;
							case "44":		A[25] = Convert.ToInt32(row[1]);	
								sheet.Cells[25, 2+d].Value = A[25];	
								break;
							case "269CN":	A[27] = Convert.ToInt32(row[1]);	
								sheet.Cells[27, 2+d].Value = A[27];
								break;							
							case "418":		A[28] = Convert.ToInt32(row[1]);	
								sheet.Cells[28, 2+d].Value = A[28];	
								break;
							case "665":		A[29] = Convert.ToInt32(row[1]);	
								sheet.Cells[29, 2+d].Value = A[29];
								break;
							case "153":		A[33] = Convert.ToInt32(row[1]);	
								sheet.Cells[33, 2+d].Value = A[33];
								break;
							case "191":		A[34] = Convert.ToInt32(row[1]);	
								sheet.Cells[34, 2+d].Value = A[34];
								break;
							case "203":		A[35] = Convert.ToInt32(row[1]);	
								sheet.Cells[35, 2+d].Value = A[35];
								break;
							case "227":		A[36] = Convert.ToInt32(row[1]);	
								sheet.Cells[36, 2+d].Value = A[36];
								break;
							case "269M":	A[38] = Convert.ToInt32(row[1]);	
								sheet.Cells[38, 2+d].Value = A[38];
								break;
							case "269WIC":	A[39] = Convert.ToInt32(row[1]);	
								sheet.Cells[39, 2+d].Value = A[39];
								break;
							case "654":		A[40] = Convert.ToInt32(row[1]);	
								sheet.Cells[40, 2+d].Value = A[40];
								break;
							case "683":		A[41] = Convert.ToInt32(row[1]);	
								sheet.Cells[41, 2+d].Value = A[41];
								break;
							case "798":		A[42] = Convert.ToInt32(row[1]);	
								sheet.Cells[42, 2+d].Value = A[42];
								break;
							case "152":		A[47] = Convert.ToInt32(row[1]);	
								sheet.Cells[47, 2+d].Value = A[47];
								break;
							case "269L":	A[49] = Convert.ToInt32(row[1]);	
								sheet.Cells[49, 2+d].Value = A[49];
								break;
							case "292":		A[50] = Convert.ToInt32(row[1]);	
								sheet.Cells[50, 2+d].Value = A[50];	
								break;
							case "586A":	A[51] = Convert.ToInt32(row[1]);	
								sheet.Cells[51, 2+d].Value = A[51];
								break;
							case "586B":	A[52] = Convert.ToInt32(row[1]);
								sheet.Cells[52, 2+d].Value = A[52];
								break;
							case "667":		A[53] = Convert.ToInt32(row[1]);	
								sheet.Cells[53, 2+d].Value = A[53];
								break;
							case "706-1CI":		A[54] = Convert.ToInt32(row[1]);	
								sheet.Cells[54, 2+d].Value = A[54];
								break;
							case "706-1SC":		A[55] = Convert.ToInt32(row[1]);	
								sheet.Cells[55, 2+d].Value = A[55];	
								break;	
							default: break;
						}//end of switch
                			
					}//end of foreach
				}//end of else

			}//end of for

						
			return true;
		}

		
		private SAWorksheet createOneSheet() 
		{

			if (sheetNumber > 0 ) 
				xlApp.Worksheets[sheetNumber].Copy(); 
			
			sheetNumber++; 

			SAWorksheet sheet = xlApp.Worksheets[sheetNumber];  
			sheet.ShowGridlines = 0;

            //clear sheet
            for (int i = 7; i < 18; i++)
                for (int j = 2; j < 6; j++)
                    sheet.Cells[i, j].ClearContents();
            for (int i = 21; i < 30; i++)
                for (int j = 2; j < 6; j++)
                    sheet.Cells[i, j].ClearContents();
            for (int i = 33; i < 43; i++)
                for (int j = 2; j < 6; j++)
                    sheet.Cells[i, j].ClearContents();
            for (int i = 46; i < 55; i++)
                for (int j = 2; j < 6; j++)
                    sheet.Cells[i, j].ClearContents();
			return sheet; 
		}


		
		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			
		}


		
		protected override void GetLocationList() 
		{
			//			//this.LocationList = "0";
			//			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			//			this.LocationList = locationIn[0].ToString();
		}


	
	}
}