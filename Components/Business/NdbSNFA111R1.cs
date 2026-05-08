/*
 * SNFA111R1
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSNFA111R1.cs 2     6/06/13 3:48p Jshi $
 * SFMNP STATUS OF OUTLAYS AND OBLIGATIONS (SF-269A SHORT)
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
	#region Class NdbSNFA111R1 Summary
	/// <summary>
	/// Summary description CER 1571
	/// Requirement  : Fix bugs for the report after 2007, new version for 683A, instead of 269A.
	/// Modified By  : Xiuping
	/// Modified Date: 03/04/2009
	/// Description  : Report after 2007 has bugs for 
	///				   1. Blank title and contents issue,
	///				   2. Year comparison problem,	
	///				   3. Duplicate state agency name,
	///				   4. Do not fill data on Part B, 
	///				   5. Print layout is not correct, etc. 
	///				   This version intends to fix those bugs.
	/// </summary>
	#endregion

	public class NdbSNFA111R1 : NdbReport 
	{
		string year;
		string FYHeader;
		string reportDate, reportTime;
		
		protected int sheetNumber;
		
		protected int cyMonth;
		bool ndata = false;		//if no data for selected criteria
	
		int it = 0;		//step count
		private string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST", "SOUTHWEST", "MOUNTAIN", "WESTERN"};
		
		public NdbSNFA111R1() 
		{
			this.ReportName = "SNFA111R1";
		}
		
		public override SAExcelApplication GenerateWorkBook() 
		{
			//int timeStrYear;
			//string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			//timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));

			FYHeader = "FISCAL YEAR " + year ;
				
			xlApp = new SAExcelApplication();
			
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNFA111R1.xlsx", false);
			
			
			
			string location = this.LocationIn.Split(new Char[]{','})[0];
			reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
			
			if (location == "X")
			{
				/******************************************
				 ALL - include States, Regions, and US
				*******************************************/
				//
				// Loop through each region and individual states within region
				//
				for (int l = -8; l < -1; l++)
				{				
						ShowData(l.ToString(),cyMonth);
				}
				
					ShowData("0",cyMonth);	//US total
			}
			
			
			else 
			{
				/**********
				 Region/State
				***********/
				//
				//	Process the selected individual state
				//
				
					ShowData(location,cyMonth);		//State and Regional total only
					ShowData("0",cyMonth);		//US total
			}
	
			return xlApp;
		}

		
		//the data for page format
		private DataSet GetPage(string location, int cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.Shortname, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid = '269S' and
				Programid = 'SFMNP' AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId 
				where $LOCATION$");	
			
			sql.Replace("$CYMONTH$", cyMonth.ToString()); 
			
			if (Convert.ToInt32(location)> 0)
				sql.Replace("$LOCATION$","S.STATEID = " + location.ToString()); 
			else
				sql.Replace("$LOCATION$","S.REGIONID = " + location.ToString()); 
				
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		} 
  

		//get STATE data
		private DataSet GetData(string location, int cyMonth)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FD.CELLVALUE, FD.REGIONID, FD.AGENCYID,FD.STATE,FD.NAME FROM
			(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE FROM
			TSUBMISSIONDATA269S SD, 
			(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT FROM 
			(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (10 +REVISION) else (REVISION) end) weight
			FROM TSUBMISSION269S TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'SFMNP' AND $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId 
			$LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='SFMNP' AND TS.STATUSID = 'P' 
			AND TS.FORCYMONTH = $CM$ )RI, 
			(select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID, (CASE when SUBMISSIONTYPEID = 'Close' then (10 +REVISION) else (REVISION) end) weight
			FROM TSUBMISSION269S TS, (SELECT APFW.AgencyId FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'SFMNP' and
			Programid = 'SFMNP' AND $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId 
			$LO$ 
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID = 'SFMNP' AND TS.STATUSID = 'P' 
			AND FORCYMONTH =$CM$)
			MX GROUP BY AGENCYID) MA 
			WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
			)SU
			WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			and Columnnumber IN('3')
			ORDER BY AGENCYID,ROWNUMBER
			");
			if (location == "ALL")
				sql.Replace("$LO$", "");
			else if (Convert.ToInt32(location) < 0)	//Region
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
			else	//State
				sql.Replace("$LO$", " WHERE S.StateId = " + location.ToString());
				
			sql.Replace("$CM$", cyMonth.ToString());
			
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}       

   
		//get regional or US total 
		private DataSet GetReData(string location, int cymonth)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FD.CELLVALUE FROM
			(select formcellid, sum(cellvalue) cellvalue from 
			(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE FROM
			TSUBMISSIONDATA269S SD, (select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT FROM 
			(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (10 +REVISION) else (REVISION) end) weight
			FROM TSUBMISSION269S TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'SFMNP' AND $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId 
			$LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='SFMNP' AND TS.STATUSID = 'P' 
			AND TS.FORCYMONTH = $CM$ )RI, 
			(select MX.AGENCYID, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID,
			(CASE when SUBMISSIONTYPEID = 'Close' then (10 +REVISION) else (REVISION) end) weight
			FROM TSUBMISSION269S TS,  
			(SELECT APFW.AgencyId FROM (Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'SFMNP' and
			Programid = 'SFMNP' AND $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId 
			$LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID = 'SFMNP' AND TS.STATUSID = 'P' 
			AND FORCYMONTH =$CM$)
			MX GROUP BY AGENCYID) MA 
			WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT 
			)SU
			WHERE SU.SUBMISSIONID =SD.SUBMISSIONID ) TT Group by formcellid
			) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			and Columnnumber IN('3')
			ORDER BY ROWNUMBER
			");
			
			if(location.Equals("0"))
				sql.Replace("$LO$", "");
			else
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
			
			sql.Replace("$CM$", cymonth.ToString());
			
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}  


		//show data on pages
		private void ShowData(string location, int cymonth)
		{
			if(!ndata)	//if there is data
			{
				SAWorksheet sheet;
				sheet = createOneSheet();
				
				// Report Header
				sheet.Cells[3,2].Value = FYHeader;
				sheet.Cells[1,6].Value = reportDate;
				sheet.Cells[2,6].Value = reportTime;
				DataSet dsre;
				
				if(location.Equals("0"))	//US total
				{
					sheet.Cells[2,1].Value = "NATIONAL";
					sheet.Name = "US";
				}
				else
				{
					
					DataSet dspage,ds;
//					int p = 2;	//count regional pages number on bottom tag
					
					dspage = GetPage(location,cyMonth);		//layout data 
					DataTable table1 = dspage.Tables[0];	
					int count = table1.Rows.Count;

					ds = GetData(location, cymonth);	//state data
					
					if(count ==0)
					{
						sheet.Cells[7,2].Value = "There is no data for the selected criteria.";
						for(int j = 0; j< 9; j++)	//clean page 
						{
							sheet.Cells[6+j,3].Value = null;
							sheet.Cells[6+j,4].Value = null;
						}
						
						ndata = true;
						return;
					}
			
					DataTable table2 = ds.Tables[0];	//state data table
			
					sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];
					sheet.Name = regionName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];
					
					for( int i =0; i < count; i++)		//loop page data
					{
						table2.DefaultView.RowFilter = "AgencyId = '" + (string) table1.Rows[i].ItemArray.GetValue(0) + "'";
				
						sheet.Cells[6+it,1].Value = (string) table1.Rows[i].ItemArray.GetValue(0);		//agencyid
						sheet.Cells[6+it,2].Value = (string) table1.Rows[i].ItemArray.GetValue(2);		//name
						
						DataView dv = table2.DefaultView;
			
						foreach (DataRowView row in dv)	//loop starts here
						{
							string rw = row[0].ToString();
							double cellvalue = Convert.ToDouble(row[1]);
				
							if(rw.Equals("10A"))		
								sheet.Cells[6+it,5].Value = cellvalue;
							if(rw.Equals("10B"))		
								sheet.Cells[7+it,5].Value = cellvalue;
							if(rw.Equals("10C"))		
								sheet.Cells[8+it,5].Value = cellvalue;
							if(rw.Equals("10E"))		
								sheet.Cells[9+it,5].Value = cellvalue;
							if(rw.Equals("10F"))		
								sheet.Cells[10+it,5].Value = cellvalue;
							if(rw.Equals("10G"))		
								sheet.Cells[11+it,5].Value = cellvalue;
							if(rw.Equals("10H"))		
								sheet.Cells[12+it,5].Value = cellvalue;
							if(rw.Equals("10I"))		
								sheet.Cells[13+it,5].Value = cellvalue;
						}
						
						it =it + 9;		//next state
						
//						if (it> 43)		//next page
//						{
//							sheet = createOneSheet();
//							sheet.Name = regionName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))]+ p++;
//							it = 0;
//						}

						for(int j = 0; j< 9; j++)	//copy cloum 3, 4
						{
							sheet.Cells[6+it+j,3].Value = sheet.Cells[6+j,3].Value;
							sheet.Cells[6+it+j,4].Value = sheet.Cells[6+j,4].Value;
						}
					}

					if (Convert.ToInt32(location)> 0)
						location = (string) table1.Rows[0].ItemArray.GetValue(4).ToString();	//get regionid
				}//end of state loop
					
					dsre = GetReData(location,cyMonth);	//region or US total data
					
					DataTable table3 = dsre.Tables[0];
					
					DataView dv3 = table3.DefaultView;
			
					foreach (DataRowView row in dv3)	//loop starts here
					{
						string rw = row[0].ToString();
						double cellvalue = Convert.ToDouble(row[1]);
								
						if(rw.Equals("10A"))		
							sheet.Cells[6+it,5].Value = cellvalue;
						if(rw.Equals("10B"))		
							sheet.Cells[7+it,5].Value = cellvalue;
						if(rw.Equals("10C"))		
							sheet.Cells[8+it,5].Value = cellvalue;
						if(rw.Equals("10E"))		
							sheet.Cells[9+it,5].Value = cellvalue;
						if(rw.Equals("10F"))		
							sheet.Cells[10+it,5].Value = cellvalue;
						if(rw.Equals("10G"))		
							sheet.Cells[11+it,5].Value = cellvalue;
						if(rw.Equals("10H"))		
							sheet.Cells[12+it,5].Value = cellvalue;
						if(rw.Equals("10I"))		
							sheet.Cells[13+it,5].Value = cellvalue;
					}
					
					if(location.Equals("0"))	//US total
						sheet.Cells[6,2].Value = "NATIONAL TOTAL";
					else
						sheet.Cells[6+it,2].Value = "REGIONAL TOTAL";
					
					for(int j = 0; j< 9; j++)
					{
						sheet.Cells[6+it+j,3].Value = sheet.Cells[6+j,3].Value;
						sheet.Cells[6+it+j,4].Value = sheet.Cells[6+j,4].Value;
					}
					it = 0;
			}//end of no data
				
		}//end of void

		//show data on pages

		private SAWorksheet createOneSheet() 
		{
			if (sheetNumber > 0 ) 
				xlApp.Worksheets[sheetNumber].Copy(); 
			
			sheetNumber++; 

			SAWorksheet sheet = xlApp.Worksheets[sheetNumber];  
			sheet.ShowGridlines = 0;
			
			//clearn page content
//			for(int i = 6; i < 51; i ++)
			for(int i = 6; i < 1000; i ++)
			{
				for(int j = 1; j < 3; j++)
					sheet.Cells[i,j].Value=null;
				sheet.Cells[i,5].Value=null;
			}

//			for(int i = 14; i < 51; i ++)
			for(int i = 14; i < 1000; i ++)
				for(int j = 3; j < 5; j++)
					sheet.Cells[i,j].Value=null;
		
            return sheet; 
		}


		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			this.TimeList = timeIn[0].ToString();
			year = timeIn[0].Substring(0,4);
			string cy = year + "09";
			cyMonth = Convert.ToInt32(cy);
		}
		
		protected override void GetLocationList() 
		{
			//			//this.LocationList = "0";
			//			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			//			this.LocationList = locationIn[0].ToString();
		}
	}
}