using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Diagnostics;

namespace Ndb8.Business 
{
	#region Class NdbSNFA120R1 Summary
	/// <summary>
	/// Summary description CER 1578
	/// Requirement  : Fix bug for not count region total correctly.
	///				   Submission data only consider those with 
	///				   Status is "Post".	
	/// Modified By  : Xiuping
	/// Modified Date: 03/27/2009
	/// Description  : Excludes the Agency's last submission which means
	///				   weightest and last revison that StatusId != 'P'.
	///				   Modified SQL on GetSqlAgencyIds().
	/// </summary>
	#endregion

	public class NdbSNFA120R1 : NdbReport 
	{
		string year;
		string FYHeader;
		string reportDate, reportTime;
		
		protected int sheetNumber;
		
		protected int forCYMonthEnd;	//end of month in fiscal year
		protected int forCYMonthStart;	//start of month in fiscal year
		protected int onCYmonthEnd;	//end of report time 
		bool ndata = false;		//if no data for selected criteria
		protected int totalSheetNumber;
		protected int yearStart=2010; // use to dertemine when we will use form 269s/425
		int it = 0;		//step count
		private string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST","SOUTHWEST","MOUNTAIN","WESTERN"};
		
				
		
		public NdbSNFA120R1() 
		{
			this.ReportName = "SNFA120R1";
		}
		public override SAExcelApplication GenerateWorkBook() 
		{
			FYHeader = "GRANT YEAR " + year ;							
			string location = this.LocationIn.Split(new Char[]{','})[0];
			reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
			
			xlApp = new SAExcelApplication();
			if (Convert.ToInt32(year)>=yearStart)
			{
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNFA120R1425.xlsx", false);
			}
			else 
			{
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNFA120R1.xlsx", false);
			}

            //set actual value of onCYMonthEnd and forCYmonthEnd
			if(this.FiscalYear!= "")	//set end of report time
			{
				onCYmonthEnd = Convert.ToInt32(this.FiscalYear + "09");
				if (Convert.ToInt32(this.FiscalYear)>Convert.ToInt32(year))
				{
					forCYMonthEnd=Convert.ToInt32(year+"09");

				}
				else 
				{
					forCYMonthEnd=onCYmonthEnd;
				}
			}
			else 
			{
				forCYMonthEnd=Convert.ToInt32(year+"09");
			}
			//location tree chooses "ALL"
			//We will list States, Region and US 
			if (location == "X")
			{
				/******************************************
				 ALL - include States, Regions, and US
				*******************************************/
				//
				// Loop through each region and individual states within region
				//
				totalSheetNumber=8;
				//Copy 7 sheets from the original template 
				for(int j=1; j<8;j++)
				{
					xlApp.Worksheets[1].Copy();
				}
				for(int i=1; i<9;i++)
				{
					xlApp.Worksheets[i].ShowGridlines=0;
					if(Convert.ToInt32(year)>=yearStart)
					{
						xlApp.Worksheets[i].Cells[4,2].Value=FYHeader;
					}
					else 
					{
						xlApp.Worksheets[i].Cells[4,3].Value=FYHeader;
					}
				}

				if(Convert.ToInt32(year)>=yearStart)
				{
					xlApp.Worksheets[8].Cells[7,2].Value = "NATIONAL TOTAL";
					xlApp.Worksheets[8].Cells[3,1].Value="NATIONAL";
					xlApp.Worksheets[8].Name="US";
				}
				else 
				{
					xlApp.Worksheets[8].Cells[7,3].Value = "NATIONAL TOTAL";
					xlApp.Worksheets[8].Cells[3,1].Value="NATIONAL";
					xlApp.Worksheets[8].Name="US";
				}
				//Recursively get every Region's data
				//if the fiscal is equal to or greater than the value of yearStart
				//we will show Form SF-425 data; otherwise we will show Form SF-269s data
				for (int l = -8; l < -1; l++)
				{	
					if(Convert.ToInt32(year)>=yearStart)
					{
						ShowData425(l.ToString(),forCYMonthEnd, forCYMonthStart,onCYmonthEnd);
					}
					else 
					{
						ShowData269S(l.ToString(),forCYMonthEnd, forCYMonthStart,onCYmonthEnd);
					}
				}
				// get US data
				//if the fiscal is equal to or greater than the value of yearStart
				//we will show Form SF-425 data; otherwise we will show Form SF-269s data
				if(Convert.ToInt32(year)>=yearStart)
				{
					ShowData425("0",forCYMonthEnd, forCYMonthStart,onCYmonthEnd);
				}
				else
				{
					ShowData269S("0",forCYMonthEnd, forCYMonthStart,onCYmonthEnd);	//US total
				}
			}
			 //location tree chooses "US" 
			else if (location.Equals("0")) 
			{

				if(Convert.ToInt32(year)>=yearStart)
				{
								
					xlApp.Worksheets[1].Cells[7,2].Value = "NATIONAL TOTAL";
					xlApp.Worksheets[1].Cells[3,1].Value="NATIONAL";
					xlApp.Worksheets[1].Cells[4,2].Value=FYHeader;
				}
				else 
				{
					xlApp.Worksheets[1].Cells[7,3].Value = "NATIONAL TOTAL";
					xlApp.Worksheets[1].Cells[3,1].Value="NATIONAL";
					xlApp.Worksheets[1].Cells[4,3].Value=FYHeader;
				}
				xlApp.Worksheets[1].Name="US";
				totalSheetNumber=1;
				// get US data
				//if the fiscal is equal to or greater than the value of yearStart
				//we will show Form SF-425 data; otherwise we will show Form SF-269s data
				if(Convert.ToInt32(year)>=yearStart)
				{
					ShowData425("0",forCYMonthEnd, forCYMonthStart,onCYmonthEnd);
				}
				else
				{
					ShowData269S("0",forCYMonthEnd, forCYMonthStart,onCYmonthEnd);
				}
			}
			 //location tree chooses Region 
			else if (Convert.ToInt32(location) < 0) 
			{
				/**********
				 Region
				***********/
				DataSet ds;	
				int count;
				//if the fiscal is equal to or greater than the value of yearStart
				//we will retrieve the data of Agency in Form SF-425; 
				//otherwise we will show the data of Agency in Form SF-269s
				if(Convert.ToInt32(year)>=yearStart)
				{
					ds=GetPage425(location,forCYMonthEnd);
				}
				else 
				{
					ds=GetPage269S(location,forCYMonthEnd);
				}

				//if we get the records for the Agency in Form SF-425 and SF-269s,
				//we will have additional sheet for US, otherwise, we only have a sheet only for Region
				if (ds.Tables[0].Rows.Count>0) 
				{
					count=2;
					totalSheetNumber=2;
					xlApp.Worksheets[1].Copy();
					for(int i=1; i<3;i++)
					{
						xlApp.Worksheets[i].ShowGridlines=0;
						if(Convert.ToInt32(year)>=yearStart)
						{
							xlApp.Worksheets[i].Cells[4,2].Value=FYHeader;
						}
						else 
						{
							xlApp.Worksheets[i].Cells[4,3].Value=FYHeader;
						}
					}
					if(Convert.ToInt32(year)>=yearStart)
					{
						xlApp.Worksheets[2].Cells[7,2].Value = "NATIONAL TOTAL";
						xlApp.Worksheets[2].Cells[3,1].Value="NATIONAL";
						xlApp.Worksheets[2].Name="US";
					}
					else 
					{
						xlApp.Worksheets[2].Cells[7,3].Value = "NATIONAL TOTAL";
						xlApp.Worksheets[2].Cells[3,1].Value="NATIONAL";
						xlApp.Worksheets[2].Name="US";
					}
				}
				else 
				{
					count=1;
					totalSheetNumber=1;
					xlApp.Worksheets[1].ShowGridlines=0;
					if(Convert.ToInt32(year)>=yearStart)
					{
						xlApp.Worksheets[1].Cells[4,2].Value=FYHeader;
					}
					else 
					{
						xlApp.Worksheets[1].Cells[4,3].Value=FYHeader;
					}
				}
				//if the fiscal is equal to or greater than the value of yearStart
				//we will retrieve the data in Form SF-425 
				//otherwise we will retrieve the data in Form SF-269s
				if(Convert.ToInt32(year)>=yearStart)
				{
					ShowData425(location,forCYMonthEnd, forCYMonthStart,onCYmonthEnd);				
					if (count>1)
					{
						ShowData425("0",forCYMonthEnd, forCYMonthStart,onCYmonthEnd);
					}
				}
				else 
				{
					
					ShowData269S(location,forCYMonthEnd, forCYMonthStart,onCYmonthEnd);				
					if (count>1)
					{
						ShowData269S("0",forCYMonthEnd, forCYMonthStart,onCYmonthEnd);
					}
				}
				
			}
			
			//Location tree choses state 
			else if (Convert.ToInt32(location) > 0) 
			{
				/**********
				 State
				***********/
				//
				//	Process the selected individual state
				//
				DataSet ds;	
				int count;
			    
				//if we get the records for the Agency in Form SF-425 and SF-269s,
				//we will have additional sheet for US, otherwise, we only have a sheet only for Region
				if(Convert.ToInt32(year)>=yearStart)
				{
					ds=GetPage425(location,forCYMonthEnd);
				}
				else 
				{
					ds=GetPage269S(location,forCYMonthEnd);
				}
				if (ds.Tables[0].Rows.Count>0) 
				{
					count=2;
					totalSheetNumber=2;
					xlApp.Worksheets[1].Copy();
					for(int i=1; i<3;i++)
					{
						xlApp.Worksheets[i].ShowGridlines=0;
						if(Convert.ToInt32(year)>=yearStart)
						{
							xlApp.Worksheets[i].Cells[4,2].Value=FYHeader;
						}
						else 
						{
							xlApp.Worksheets[i].Cells[4,3].Value=FYHeader;
						}
					}
										
					if (Convert.ToInt32(year)>=yearStart)
					{
						xlApp.Worksheets[2].Cells[7,2].Value = "NATIONAL TOTAL";
						xlApp.Worksheets[2].Cells[3,1].Value="NATIONAL";
						xlApp.Worksheets[2].Name="US";
					}
					else 
					{

						DataSet dState=GetState(location);
						xlApp.Worksheets[1].Cells[2,1].Value="State Name: "+ dState.Tables[0].Rows[0].ItemArray.GetValue(0);
						xlApp.Worksheets[2].Cells[7,3].Value = "NATIONAL TOTAL";
						xlApp.Worksheets[2].Cells[3,1].Value="NATIONAL";
						xlApp.Worksheets[2].Name="US";
						
					}
					
				}
				else 
				{
					
					count=1;
					totalSheetNumber=1;
					xlApp.Worksheets[1].ShowGridlines=0;
					
					if (Convert.ToInt32(year)>=yearStart)
					{
						xlApp.Worksheets[1].Cells[4,2].Value=FYHeader;
					}
					else 
					{
						DataSet dState=GetState(location);
						xlApp.Worksheets[1].Cells[2,1].Value="State Name: "+ dState.Tables[0].Rows[0].ItemArray.GetValue(0);
						xlApp.Worksheets[1].Cells[4,3].Value=FYHeader;						
					}
				}

				//if fiscal year is equal to or greater than yearStart
				// we will show state data in form 425
				// if there is at least a record in the state 
				//we will show US data in form 425
				if(Convert.ToInt32(year)>=yearStart)
				{
					//State and Regional total only
					ShowData425(location,forCYMonthEnd, forCYMonthStart,onCYmonthEnd); 


					//US total
					if (count>1)
					{
						ShowData425("0",forCYMonthEnd, forCYMonthStart,onCYmonthEnd);
					}
				}
					//if fiscal year is less than yearStart
					// we will show state data in form 269s
					// if there is at least a record in the state 
					//we will show US data in form 269s 
				else 
				{
					//State and Regional total only
					ShowData269S(location,forCYMonthEnd, forCYMonthStart,onCYmonthEnd); 
					//US total
					if (count>1)
					{
						ShowData269S("0",forCYMonthEnd, forCYMonthStart,onCYmonthEnd);
					}
				}
				
			}

	
			return xlApp;
		}

		
		//Retrieve the Agency data for program WIC-BFPC in form 269s
		private DataSet GetPage269S(string location, int forCYMonthEnd) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT distinct APFW.AgencyId, S.NAME STATE, A.NAME, S.Shortname, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid = '269s' and
				Programid = 'WIC-BFPC' AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId 
				where $LOCATION$");	
			
			sql.Replace("$CYMONTH$", forCYMonthEnd.ToString()); 
			
			if (Convert.ToInt32(location)> 0)
				sql.Replace("$LOCATION$","S.STATEID = " + location.ToString()); 
			else
				sql.Replace("$LOCATION$","S.REGIONID = " + location.ToString()); 
				
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		} 
  
		//Retrieve the Agency data for program WIC-BFPC in form 425
		private DataSet GetPage425(string location, int forCYMonthEnd) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT distinct APFW.AgencyId, S.NAME STATE, A.NAME, S.Shortname, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid = '425' and
				Programid = 'WIC-BFPC' AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId 
				where $LOCATION$");	
			
			sql.Replace("$CYMONTH$", forCYMonthEnd.ToString()); 
			
			if (Convert.ToInt32(location)> 0)
				sql.Replace("$LOCATION$","S.STATEID = " + location.ToString()); 
			else
				sql.Replace("$LOCATION$","S.REGIONID = " + location.ToString()); 
				
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		} 
		
		//Get the latest submission data of every agency for program WIC-BFPC in form 269s
		private DataSet GetData269S(string location, int forCYMonthEnd, int forCYMonthStart, int onCYmonthEnd)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FD.CELLVALUE, FD.REGIONID, FD.AGENCYID,FD.STATE,FD.NAME, FD.ONCYMONTH, FD.SUBMISSIONTYPEID, FD.REVISION FROM
			(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.ONCYMONTH,SU.SUBMISSIONTYPEID, SU.REVISION  FROM
			TSUBMISSIONDATA269S SD, 
			(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT,RI.ONCYMONTH, RI.SUBMISSIONTYPEID, RI.REVISION FROM 
			(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, SUBMISSIONTYPEID, REVISION, 
			TS.ONCYMONTH FROM TSUBMISSION269S TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'WIC-BFPC' AND $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='WIC-BFPC' And TS.StatusId = 'P' AND TS.FORCYMONTH BETWEEN $SM$ AND $CM$ and TS.ONCYMONTH BETWEEN $SM$ AND $OM$
			)RI, (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID,
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			FROM TSUBMISSION269S TS,  (SELECT APFW.AgencyId FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'WIC-BFPC' and $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID = 'WIC-BFPC' And TS.StatusId = 'P' AND TS.FORCYMONTH BETWEEN $SM$ AND $CM$ and TS.ONCYMONTH BETWEEN $SM$ AND $OM$
			) MX GROUP BY AGENCYID) MA 
			WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
			)SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			and Columnnumber IN('3') ORDER BY AGENCYID,ROWNUMBER
			");
			if (location == "ALL")
				sql.Replace("$LO$", "");
			else if (Convert.ToInt32(location) < 0)	//Region
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
			else	//State
				sql.Replace("$LO$", " WHERE S.StateId = " + location.ToString());
				
			sql.Replace("$CM$", forCYMonthEnd.ToString());
			sql.Replace("$SM$", forCYMonthStart.ToString());
			sql.Replace("$OM$", onCYmonthEnd.ToString());						
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}       

		//Get the latest submission data of every agency for program WIC-BFPC in form 425
		private DataSet GetData425(string location, int forCYMonthEnd, int forCYMonthStart, int onCYmonthEnd)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FD.CELLVALUE, FD.REGIONID, FD.AGENCYID,FD.STATE,FD.NAME, FD.ONCYMONTH, FD.SUBMISSIONTYPEID, FD.REVISION FROM
			(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.ONCYMONTH,SU.SUBMISSIONTYPEID, SU.REVISION  FROM
			TSUBMISSIONDATA425 SD, 
			(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT,RI.ONCYMONTH, RI.SUBMISSIONTYPEID, RI.REVISION FROM 
			(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, SUBMISSIONTYPEID, REVISION, 
			TS.ONCYMONTH FROM TSUBMISSION425 TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'WIC-BFPC' AND $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='WIC-BFPC' And TS.StatusId = 'P' AND TS.FORCYMONTH BETWEEN $SM$ AND $CM$ and TS.ONCYMONTH BETWEEN $SM$ AND $OM$
			)RI, (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID,
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			FROM TSUBMISSION425 TS,  (SELECT APFW.AgencyId FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'WIC-BFPC' and  $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID = 'WIC-BFPC' And TS.StatusId = 'P' AND TS.FORCYMONTH BETWEEN $SM$ AND $CM$ and TS.ONCYMONTH BETWEEN $SM$ AND $OM$
			) MX GROUP BY AGENCYID) MA 
			WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
			)SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			and Columnnumber IN('1') ORDER BY AGENCYID,ROWNUMBER
			");
			if (location == "ALL")
				sql.Replace("$LO$", "");
			else if (Convert.ToInt32(location) < 0)	//Region
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
			else	//State
				sql.Replace("$LO$", " WHERE S.StateId = " + location.ToString());
				
			sql.Replace("$CM$", forCYMonthEnd.ToString());
			sql.Replace("$SM$", forCYMonthStart.ToString());
			sql.Replace("$OM$", onCYmonthEnd.ToString());						
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}       
		//get regional or US total for program WIC-BFPC in form 269S 
		private DataSet GetReData269S(string location, int forCYMonthEnd, int forCYMonthStart, int onCYmonthEnd)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FD.CELLVALUE FROM
			(select formcellid, sum(cellvalue) cellvalue from 
			(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.FORCYMONTH FROM
			TSUBMISSIONDATA269s SD, 
			(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH FROM 
			(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, 
			TS.FORCYMONTH FROM TSUBMISSION269s TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'WIC-BFPC' AND formID='269s' and $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='WIC-BFPC' And TS.StatusId = 'P' AND TS.FORCYMONTH BETWEEN $SM$ AND $CM$ and TS.ONCYMONTH BETWEEN $SM$ AND $OM$
			)RI, (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID,
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			FROM TSUBMISSION269S TS,  (SELECT APFW.AgencyId FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'WIC-BFPC' AND formID='269s' and $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID = 'WIC-BFPC' And TS.StatusId = 'P' AND TS.FORCYMONTH BETWEEN $SM$ AND $CM$ and TS.ONCYMONTH BETWEEN $SM$ AND $OM$
			) MX GROUP BY AGENCYID) MA 
			WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
			)SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID)
			TT Group by formcellid
			) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			and Columnnumber IN('3')
			ORDER BY ROWNUMBER
			");
			
			if(location.Equals("0"))
				sql.Replace("$LO$", "");
			else
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
			
			sql.Replace("$CM$", forCYMonthEnd.ToString());
			sql.Replace("$SM$", forCYMonthStart.ToString());
			sql.Replace("$OM$", onCYmonthEnd.ToString());			
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}  


		//get regional or US total for program WIC-BFPC in form 425
		private DataSet GetReData425(string location, int forCYMonthEnd, int forCYMonthStart, int onCYmonthEnd)
		{			
			StringBuilder sql = new StringBuilder(@"
		    SELECT   ROWNUMBER, SUM(cellValue) FROM
			(select TT.formcellid, cellvalue, Agencyid, State, Name, REgionID, SubmissionID,  ForCYMonth, RowNumber  from 
			(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.FORCYMONTH FROM
			TSUBMISSIONDATA425 SD, 
			(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH FROM 
			(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, 
			TS.FORCYMONTH FROM TSUBMISSION425 TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'WIC-BFPC' AND formID='425' and $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='WIC-BFPC' And TS.StatusId = 'P' AND TS.FORCYMONTH BETWEEN $SM$ AND $CM$ and TS.ONCYMONTH BETWEEN $SM$ AND $OM$
			)RI, (select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID,
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			FROM TSUBMISSION425 TS,  (SELECT APFW.AgencyId FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'WIC-BFPC' AND formID='425' and $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID = 'WIC-BFPC' And TS.StatusId = 'P' AND TS.FORCYMONTH BETWEEN $SM$ AND $CM$ and TS.ONCYMONTH BETWEEN $SM$ AND $OM$
			) MX GROUP BY AGENCYID) MA 
			WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
			)SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID)
			TT 
            inner join TFormCell TFC on TFC.FormCellId=TT.FormCellId and TFC.ColumnNumber in ('1')
			)  FF
			Group by Substring(formcellid, LEN(formcellid)-4,5),RowNumber 			
			ORDER BY ROWNUMBER
			");
			
			if(location.Equals("0"))
				sql.Replace("$LO$", "");
			else
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
			
			sql.Replace("$CM$", forCYMonthEnd.ToString());
			sql.Replace("$SM$", forCYMonthStart.ToString());
			sql.Replace("$OM$", onCYmonthEnd.ToString());			
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}  

		//display data for program WIC-BFPC in form 269s and write them into excel using excel writer
		private void ShowData269S(string location, int forCYMonthEnd, int forCYMonthStart, int onCYmonthEnd)
		{
			DataSet dspage,ds;
			DataTable table1;
            
			//Retrieve the Agency data for program WIC-BFPC in form 269S
			dspage = GetPage269S(location,forCYMonthEnd);	
			table1 = dspage.Tables[0];	
			int count = table1.Rows.Count;
			//Get the latest submission data of every agency for program WIC-BFPC in form 269S
			ds = GetData269S(location, forCYMonthEnd, forCYMonthStart, onCYmonthEnd);	//state data
			if(!location.Equals("0"))	//not US total
			{
				if(count ==0)	//no agency for report
				{
					SAWorksheet sheet;
					sheet = createOneSheet();
					//get Report Header, Date and Time
					sheet.Cells[4,3].Value = FYHeader;
					sheet.Cells[1,7].Value = reportDate;
					sheet.Cells[2,7].Value = reportTime;
					//if location tree is state 
					//we will call getRegion to get the region for the selected state and
					// put the value in the cell[3,1] and sheet name 
					if(Convert.ToInt32(location)>0) 
					{
						DataSet dRegion=GetRegion(location);
						sheet.Cells[3,1].Value = "REGION: " + regionName[8+Convert.ToInt32(dRegion.Tables[0].Rows[0].ItemArray.GetValue(0))];
						sheet.Cells[7,3].Value = "REGIONAL TOTAL";
						sheet.Name = regionName[8+Convert.ToInt32(dRegion.Tables[0].Rows[0].ItemArray.GetValue(0))];
					}
						
					else if (Convert.ToInt32(location)<0)
					{
						sheet.Cells[3,1].Value = "REGION: " + regionName[8+Convert.ToInt32(location)];
						sheet.Cells[7,3].Value = "REGIONAL TOTAL";
						sheet.Name = regionName[8+Convert.ToInt32(location)];
					}
					//If totalSheetNumber>2,if there is no data in a sheet, we will give "There is no data" to 
					// cell[8,3]. Otherwise, we will give " There is no data for the selected criteria" to cell[8,3]
					if(totalSheetNumber>2) 
					{
						sheet.Cells[8,3].Value = "There is no data.";
						for(int j = 0; j< 9; j++)	//clean page 
						{
							sheet.Cells[7+j,5].Value = null;
							sheet.Cells[7+j,6].Value = null;
						}
					}										
					else	//write region name and sheet name
					{
						sheet.Cells[8,3].Value = "There is no data for the selected criteria.";
						for(int j = 0; j< 9; j++)	//clean page 
						{
							sheet.Cells[7+j,5].Value = null;
							sheet.Cells[7+j,6].Value = null;
						}
					}
                   //Get the footer note in the excel sheet 
					sheet.Cells[17, 1].Value = "NOTE: ";
					sheet.Cells[17,1].Format.HorizontalAlignment=SACellHorizontalAlignment.sahaRight;				    
					sheet.Cells[17,1].Style.HorizontalAlignment=SACellHorizontalAlignment.sahaRight;				    

					sheet.Cells[17, 2].Value = "Users should anticipate changes in future reports until states submit final report. F indicates Final Report, Revisions are numbered.";
					sheet.Cells.MergeCells(17,2,1,5);
					sheet.Cells[17,2].Format.HorizontalAlignment=SACellHorizontalAlignment.sahaLeft;
					sheet.Cells[17,2].Style.HorizontalAlignment=SACellHorizontalAlignment.sahaLeft;
					sheet.Cells[17,2].Style.WrapText=1;					

					ndata = true;
					return;
					
				}
				else 
					ndata = false;
			} 
			else if (location.Equals("0"))
			{
				ndata = false;
			}
			if(!ndata)	//if there is data
			{
				SAWorksheet sheet;
				sheet = createOneSheet();				
				// Report Header, Date and Time
				sheet.Cells[4,3].Value = FYHeader;
				sheet.Cells[1,7].Value = reportDate;
				sheet.Cells[2,7].Value = reportTime;
				DataSet dsre;
				
				if(location.Equals("0"))	//US total
				{
					sheet.Cells[3,1].Value = "NATIONAL";
					sheet.Name = "US";					
				}
				else
				{																	
					DataTable table2 = ds.Tables[0];	//state data table
			
					sheet.Cells[3,1].Value = "REGION: " + regionName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];					
					sheet.Name = regionName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];

					
					for( int i =0; i < count; i++)		//loop page data
					{
						
						table2.DefaultView.RowFilter = "AgencyId = '" + (string) table1.Rows[i].ItemArray.GetValue(0) + "'";

						//Format the cell format and style for excel output file
						FormatData269S(sheet);

						//display StateName in cell[7+it,2], AgencyID in cell[9+it,1] and Agency Name in cell[8+it,2]
						sheet.Cells[7+it,2].Value= (string)table1.Rows[i].ItemArray.GetValue(1);
						sheet.Cells[8+it,2].Value= (string)table1.Rows[i].ItemArray.GetValue(2);
						sheet.Cells[9+it,2].Style.Number=49;
						sheet.Cells[9+it,2].Value = (string) table1.Rows[i].ItemArray.GetValue(0);
												
						DataView dv = table2.DefaultView;
						
						foreach (DataRowView row in dv)	//loop starts here
						{
							string rw = row[0].ToString();
							double cellvalue = Convert.ToDouble(row[1]);
							int onCY = Convert.ToInt32(row[6].ToString().Substring(0,4));
                            //Display OnCYMonth in Cell[7+it,3]
							switch(row[6].ToString().Substring(4,2))	//Qtr
							{								
								case "12" : 
									sheet.Cells[7+it,4].Value = "Q1";
									sheet.Cells[7+it,3].Value=(onCY+1).ToString();
									break;
								case "03" : 
									sheet.Cells[7+it,4].Value = "Q2";
									sheet.Cells[7+it,3].Value=onCY.ToString();
									break;
								case "06" : 
									sheet.Cells[7+it,4].Value =  "Q3";
									sheet.Cells[7+it,3].Value=onCY.ToString();
									break;
								case "09" : 
									sheet.Cells[7+it,4].Value =  "Q4";
									sheet.Cells[7+it,3].Value=onCY.ToString();
									break;
							}
							//if the value of submissionType is "Close", we will overwrite the value in 
							//cell[7+it,3]
							if(row[7].ToString().Equals("CLOSE"))
							{
								sheet.Cells[7+it,4].Value = " F" + Convert.ToInt32(row[8]);
								//sheet.Cells[7+it,3].Value=year;
							}
							//mapping the forcell number to excel cell and assign the value to excel cell 
							if(rw.Equals("10A"))		
								sheet.Cells[7+it,7].Value = cellvalue;
							if(rw.Equals("10B"))		
								sheet.Cells[8+it,7].Value = cellvalue;
							if(rw.Equals("10C"))		
								sheet.Cells[9+it,7].Value = cellvalue;
							if(rw.Equals("10E"))		
								sheet.Cells[10+it,7].Value = cellvalue;
							if(rw.Equals("10F"))		
								sheet.Cells[11+it,7].Value = cellvalue;
							if(rw.Equals("10G"))		
								sheet.Cells[12+it,7].Value = cellvalue;
							if(rw.Equals("10H"))		
								sheet.Cells[13+it,7].Value = cellvalue;
							if(rw.Equals("10I"))		
								sheet.Cells[14+it,7].Value = cellvalue;
						}
						
						it =it + 9;		//next state
																	
					}

					if (Convert.ToInt32(location)> 0)
						location = (string) table1.Rows[0].ItemArray.GetValue(4).ToString();	//get regionid
				}//end of state loop
				//get regional or US total for program WIC-BFPC in form 269S 	
				dsre = GetReData269S(location,forCYMonthEnd, forCYMonthStart, onCYmonthEnd);	//region or US total data
					
				DataTable table3 = dsre.Tables[0];
					
				DataView dv3 = table3.DefaultView;
			     //Format the cell format and style for excel output file
				FormatData269S(sheet);	

				foreach (DataRowView row in dv3)	//loop starts here
				{
					string rw = row[0].ToString();
					double cellvalue = Convert.ToDouble(row[1]);
					//mapping the forcell number to excel cell and assign the value to excel cell 				
					if(rw.Equals("10A"))		
						sheet.Cells[7+it,7].Value = cellvalue;
					if(rw.Equals("10B"))		
						sheet.Cells[8+it,7].Value = cellvalue;
					if(rw.Equals("10C"))		
						sheet.Cells[9+it,7].Value = cellvalue;
					if(rw.Equals("10E"))		
						sheet.Cells[10+it,7].Value = cellvalue;
					if(rw.Equals("10F"))		
						sheet.Cells[11+it,7].Value = cellvalue;
					if(rw.Equals("10G"))		
						sheet.Cells[12+it,7].Value = cellvalue;
					if(rw.Equals("10H"))		
						sheet.Cells[13+it,7].Value = cellvalue;
					if(rw.Equals("10I"))		
						sheet.Cells[14+it,7].Value = cellvalue;
				}
					
				if(location.Equals("0"))	//US total
					sheet.Cells[7,3].Value = "NATIONAL TOTAL";
				else
					sheet.Cells[7+it,3].Value = "REGIONAL TOTAL";
				//Get the footer note in the excel sheet 
				sheet.Cells[17+it, 1].Value = "Note: ";
				sheet.Cells[17+it,1].Format.HorizontalAlignment=SACellHorizontalAlignment.sahaRight;				    
				sheet.Cells[17+it,1].Style.HorizontalAlignment=SACellHorizontalAlignment.sahaRight;	
			    
				sheet.Cells[17+it, 2].Value = "Users should anticipate changes in future reports until states submit final report. F indicates Final Report, Revisions are numbered.";
				sheet.Cells.MergeCells(17 +it,2,1,5);
				sheet.Cells[17+it,2].Format.HorizontalAlignment=SACellHorizontalAlignment.sahaLeft;
				sheet.Cells[17+it,2].Style.HorizontalAlignment=SACellHorizontalAlignment.sahaLeft;
				sheet.Cells[17+it,2].Style.WrapText=1;
				
				it = 0;

			}//end of no data
				
		}//end of void


		//display data for program WIC-BFPC in form 425 and write them into excel using excel writer
		private void ShowData425(string location, int forCYMonthEnd, int forCYMonthStart, int onCYmonthEnd)
		{
			DataSet dspage,ds;
			DataTable table1;
             //Retrieve the Agency data for program WIC-BFPC in form 425
			dspage = GetPage425(location,forCYMonthEnd);	
			table1 = dspage.Tables[0];	
			int count = table1.Rows.Count;
			//Get the latest submission data of every agency for program WIC-BFPC in form 425
			ds = GetData425(location, forCYMonthEnd, forCYMonthStart, onCYmonthEnd);	//state data
			if(!location.Equals("0"))	//not US total
			{
				if(count ==0)	//no agency for report
				{
					SAWorksheet sheet;
					sheet = createOneSheet();
					// Report Header, Data, Time 
					sheet.Cells[4,2].Value = FYHeader;
					sheet.Cells[1,6].Value = reportDate;
					sheet.Cells[2,6].Value = reportTime;
					//if location tree is state 
					//we will call getRegion to get the region for the selected state and
					// put the value in the cell[3,1] and sheet name 
					if(Convert.ToInt32(location)>0) 
					{
						DataSet dRegion=GetRegion(location);
						sheet.Cells[3,1].Value = "REGION: " + regionName[8+Convert.ToInt32(dRegion.Tables[0].Rows[0].ItemArray.GetValue(0))];
						sheet.Cells[7,2].Value = "REGIONAL TOTAL";
						sheet.Name = regionName[8+Convert.ToInt32(dRegion.Tables[0].Rows[0].ItemArray.GetValue(0))];
					}
						//if location tree is Region 
						//we will directly put the region value in the cell [3,1] and sheet name
					else if (Convert.ToInt32(location)<0)
					{
						sheet.Cells[3,1].Value = "REGION: " + regionName[8+Convert.ToInt32(location)];
						sheet.Cells[7,2].Value = "REGIONAL TOTAL";
						sheet.Name = regionName[8+Convert.ToInt32(location)];
					}	
					//If totalSheetNumber>2,if there is no data in a sheet, we will give "There is no data" to 
					// cell[7,2]. Otherwise, we will give " There is no data for the selected criteria" to cell[7,2]
					if(totalSheetNumber>2) 
					{
						sheet.Cells[7,2].Value = "There is no data.";
						for(int j = 0; j< 7; j++)	//clean page 
						{
							sheet.Cells[7+j,4].Value = null;
							sheet.Cells[7+j,5].Value = null;
						}
					}										
					else	//write region name and sheet name
					{
						sheet.Cells[7,2].Value = "There is no data for the selected criteria.";
						for(int j = 0; j< 7; j++)	//clean page 
						{
							sheet.Cells[7+j,4].Value = null;
							sheet.Cells[7+j,5].Value = null;
						}
					}
                   //Get the footer note in the excel sheet 
					sheet.Cells[15, 1].Value = "NOTE: ";
					sheet.Cells[15,1].Format.HorizontalAlignment=SACellHorizontalAlignment.sahaRight;				    
					sheet.Cells[15,1].Style.HorizontalAlignment=SACellHorizontalAlignment.sahaRight;				    

					sheet.Cells[15, 2].Value = "Users should anticipate changes in future reports until states submit final report. F indicates Final Report, Revisions are numbered.";
					sheet.Cells.MergeCells(15,2,1,5);
					sheet.Cells[15,2].Format.HorizontalAlignment=SACellHorizontalAlignment.sahaLeft;
					sheet.Cells[15,2].Style.HorizontalAlignment=SACellHorizontalAlignment.sahaLeft;
					sheet.Cells[15,2].Style.WrapText=1;
					
					ndata = true;
					return;
					
				}
				else 
					ndata = false;
			} 
			else if (location.Equals("0"))
			{
				ndata = false;
			}
			if(!ndata)	//if there is data
			{
				SAWorksheet sheet;
				sheet = createOneSheet();				
				// Report Header,Date and Time 
				sheet.Cells[4,2].Value = FYHeader;
				sheet.Cells[1,6].Value = reportDate;
				sheet.Cells[2,6].Value = reportTime;
				DataSet dsre;
				
				if(location.Equals("0"))	//US total
				{
					sheet.Cells[3,1].Value = "NATIONAL";
					sheet.Name = "US";
					//sheet.Cells[16, 1].Value = "NOTE: THIS REPORT IS BASED IN PART ON PRELIMINARY DATA SUBMITTED BY STATES. USERS SHOULD ANTICIPATE CHANGES IN FUTURE REPORTS AS STATES FINALIZE MONTHLY DATA.";
				}
				else
				{																	
					DataTable table2 = ds.Tables[0];	//state data table
			
					sheet.Cells[3,1].Value = "REGION: " + regionName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];
					sheet.Name = regionName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];
					
					for( int i =0; i < count; i++)		//loop page data
					{
						
						table2.DefaultView.RowFilter = "AgencyId = '" + (string) table1.Rows[i].ItemArray.GetValue(0) + "'";

						//Format the cell format and style for excel output file
						FormatData425(sheet);

						//display AgencyID in cell[7+it,1] and Agency Name in cell[7+it,2] 
						sheet.Cells[7+it,1].Style.Number=49;
						sheet.Cells[7+it,1].Value = (string) table1.Rows[i].ItemArray.GetValue(0);		//agencyid
						sheet.Cells[7+it,2].Value = (string) table1.Rows[i].ItemArray.GetValue(2);	
			
						DataView dv = table2.DefaultView;
						
						foreach (DataRowView row in dv)	//loop starts here
						{
							string rw = row[0].ToString();
							double cellvalue = Convert.ToDouble(row[1]);
							int onCY = Convert.ToInt32(row[6].ToString().Substring(0,4));
                            string onYear="";
                             //Display OnCYMonth in Cell[7+it,3]
                            switch (row[6].ToString().Substring(4, 2))	//Qtr
                            {
                                case "12":
                                    sheet.Cells[7 + it, 3].Value = (Convert.ToInt32(row[6].ToString().Substring(0, 4)) + 1).ToString() + " Q1";	//Oncymonth
                                    onYear = (Convert.ToInt32(row[6].ToString().Substring(0, 4)) + 1).ToString();
                                    break;
                                case "03":
                                    sheet.Cells[7 + it, 3].Value = row[6].ToString().Substring(0, 4) + " Q2";	//Oncymonth
                                    onYear = row[6].ToString().Substring(0, 4);
                                    break;
                                case "06":
                                    sheet.Cells[7 + it, 3].Value = row[6].ToString().Substring(0, 4) + " Q3";	//Oncymonth
                                    onYear =row[6].ToString().Substring(0, 4);
                                    break;
                                case "09":
                                    sheet.Cells[7+ it, 3].Value = row[6].ToString().Substring(0, 4) + " Q4";	//Oncymonth
                                    onYear = row[6].ToString().Substring(0, 4);
                                    break;
                            }
							//if the value of submissionType is "Close", we will overwrite the value in 
							//cell[7+it,3]
							if(row[7].ToString().Equals("CLOSE"))
								sheet.Cells[7+it,3].Value = onYear + " F" + Convert.ToInt32(row[8]);
							//mapping the forcell number to excel cell and assign the value to excel cell
							if(rw.ToUpper().Equals("10D"))		
								sheet.Cells[7+it,6].Value = cellvalue;
							if(rw.ToUpper().Equals("10E"))									
								sheet.Cells[8+it,6].Value = cellvalue;
																							
							if(rw.ToUpper().Equals("10F"))		
								sheet.Cells[9+it,6].Value = cellvalue;
							if(rw.ToUpper().Equals("10G"))		
								sheet.Cells[10+it,6].Value = cellvalue;
							if(rw.ToUpper().Equals("10H"))		
								sheet.Cells[11+it,6].Value = cellvalue;	
							if(rw.ToUpper().Equals("10J")) 
								sheet.Cells[12+it,6].Value=cellvalue;
						}
						
						it =it + 7;		//next state
																	
					}

					if (Convert.ToInt32(location)> 0)
						location = (string) table1.Rows[0].ItemArray.GetValue(4).ToString();	//get regionid
				}//end of state loop
				//get regional or US total for program WIC-BFPC in form 425		
				dsre = GetReData425(location,forCYMonthEnd, forCYMonthStart, onCYmonthEnd);	//region or US total data
					
				DataTable table3 = dsre.Tables[0];
					
				DataView dv3 = table3.DefaultView;
			    //Format the cell format and style for excel output file
				FormatData425(sheet);	

				foreach (DataRowView row in dv3)	//loop starts here
				{
					string rw = row[0].ToString();
					double cellvalue = Convert.ToDouble(row[1]);
					//mapping the forcell number to excel cell and assign the value to excel cell				
					if(rw.ToUpper().Equals("10D"))		
						sheet.Cells[7+it,6].Value = cellvalue;
					if(rw.ToUpper().Equals("10E"))									
						sheet.Cells[8+it,6].Value = cellvalue;																							
					if(rw.ToUpper().Equals("10F"))		
						sheet.Cells[9+it,6].Value = cellvalue;
					if(rw.ToUpper().Equals("10G"))		
						sheet.Cells[10+it,6].Value = cellvalue;
					if(rw.ToUpper().Equals("10H"))		
						sheet.Cells[11+it,6].Value = cellvalue;	
					if(rw.ToUpper().Equals("10J")) 
						sheet.Cells[12+it,6].Value=cellvalue;
				}
					
				if(location.Equals("0"))	//US total
					sheet.Cells[7,2].Value = "NATIONAL TOTAL";
				else
					sheet.Cells[7+it,2].Value = "REGIONAL TOTAL";
                //Get the footer note in the excel sheet
				sheet.Cells[15+it, 1].Value = "Note: ";
				sheet.Cells[15+it,1].Format.HorizontalAlignment=SACellHorizontalAlignment.sahaRight;				    
				sheet.Cells[15+it,1].Style.HorizontalAlignment=SACellHorizontalAlignment.sahaRight;	
			    
				sheet.Cells[15+it, 2].Value = "Users should anticipate changes in future reports until states submit final report. F indicates Final Report, Revisions are numbered.";
				sheet.Cells.MergeCells(15 +it,2,1,5);
				sheet.Cells[15+it,2].Format.HorizontalAlignment=SACellHorizontalAlignment.sahaLeft;
				sheet.Cells[15+it,2].Style.HorizontalAlignment=SACellHorizontalAlignment.sahaLeft;
				sheet.Cells[15+it,2].Style.WrapText=1;				
																		
				it = 0;

			}//end of no data
				
		}//end of void

        //Format the cell format and style for excel output file
		protected void FormatData269S(SAWorksheet sheet)
		{
			if((it!=0))
			{
				for(int j = 0; j< 8; j++)	//copy cloum 4, 5
				{
					for(int r=2; r<8;r++)
					{
						sheet.Cells[7+it+j,r].Style = sheet.Cells[7+j,r].Style;
						sheet.Cells[7+it+j,r].Format = sheet.Cells[7+j,r].Format;
						if((r==5)||(r==6))
						{
							sheet.Cells[7+it+j,r].Value = sheet.Cells[7+j,r].Value;
						}
					}				
				}	
			}
		}

         //Format the cell format and style for excel output file
		protected void FormatData425(SAWorksheet sheet)
		{
			if((it!=0))
			{
				for(int j = 0; j< 6; j++)	//copy cloum 4, 5
				{
					for(int r=1; r<7;r++)
					{
						sheet.Cells[7+it+j,r].Style = sheet.Cells[7+j,r].Style;
						sheet.Cells[7+it+j,r].Format = sheet.Cells[7+j,r].Format;
						if((r==4)||(r==5))
						{
							sheet.Cells[7+it+j,r].Value = sheet.Cells[7+j,r].Value;
						}
					}				
				}	
			}
		}
        //set sheet style and format
		private SAWorksheet createOneSheet() 
		{

			if (sheetNumber == 0 ) 
			{
				sheetNumber=1;
			}
			else 
			{
				sheetNumber++; 
			}
			SAWorksheet sheet = xlApp.Worksheets[sheetNumber];  
			sheet.ShowGridlines = 0;
			return sheet; 			
		}
        //get the region based on StateID
		private DataSet GetRegion(string location)
		{
			StringBuilder sql=new StringBuilder(@" 
                                                select regionID
                                                from TState 
                                                where StateID=$LOCATION$");
			sql.Replace("$LOCATION$",location);
			DataSet ds=SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString,CommandType.Text,sql.ToString());
			return ds;
		}
        //get the state name based on StateID
		private DataSet GetState(string location)
		{
			StringBuilder sql=new StringBuilder(@" 
                                                select Name
                                                from TState 
                                                where StateID=$LOCATION$");
			sql.Replace("$LOCATION$",location);
			DataSet ds=SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString,CommandType.Text,sql.ToString());
			return ds;
		}


		//Get the default values of forCYMonthStart, forCYMonthEnd and onCYmonthEnd
		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			this.TimeList = timeIn[0].ToString();
			year = timeIn[0].Substring(0,4);			
			string cy = year + "09";
			string sy = Convert.ToString(Convert.ToInt32(year)-1) + "10";
            if (Convert.ToInt32(year) >= yearStart)
            {
                onCYmonthEnd = Convert.ToInt32(Convert.ToString(Convert.ToInt32(year) + 4) + "09");
            }
            else
            {
                onCYmonthEnd = Convert.ToInt32(Convert.ToString(Convert.ToInt32(year) + 1) + "09");
            }
               //default end of report time
			forCYMonthStart = Convert.ToInt32(sy);
		}
		
		protected override void GetLocationList() 
		{
			

		}	
	}
}
