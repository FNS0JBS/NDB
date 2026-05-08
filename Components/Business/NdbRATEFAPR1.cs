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
	/// <summary>
	/// Summary description for RATEFAPR1.
	/// </summary>
	public class NdbRATEFAPR1: NdbReport 
	{
		int year;
		string FYHeader;
		string reportDate, reportTime;
		protected int sheetNumber;		
		protected int forCYMonthEnd, forCYMonthStart,OnCYMonthEnd;
		protected int preforCYMonthEnd, preOnCYMonthEnd;
		bool ndata = false;		//if no data for selected criteria
		int it = 0;		//step count

		private string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST","SOUTHWEST","MOUNTAIN","WESTERN"};
		
		public NdbRATEFAPR1()
		{
			this.ReportName = "RA-TEFAP-R1";
		}
		public override SAExcelApplication GenerateWorkBook() 
		{
			FYHeader = "GRANT YEAR " +year.ToString() ;
				
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/RATEFAPR1.xls", false);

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
				for(int j=1; j<8;j++)
				{
					xlApp.Worksheets[1].Copy();
				}
				for(int i=1; i<9;i++)
				{
					xlApp.Worksheets[i].ShowGridlines=0;
					xlApp.Worksheets[i].Cells[3,4].Value=FYHeader;
				}
				xlApp.Worksheets[8].Cells[8,1].Value = "NATIONAL TOTAL";
				xlApp.Worksheets[8].Cells[2,1].Value="NATIONAL";
				xlApp.Worksheets[8].Name="US";

				for (int l = -8; l < -1; l++)
				{					
					ShowData(l.ToString(),forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
				}
				//US total
				ShowData("0",forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
			}
			
			else if (location.Equals("0")) 
			{
				xlApp.Worksheets[1].Cells[8,1].Value = "NATIONAL TOTAL";
				xlApp.Worksheets[1].Cells[2,1].Value="NATIONAL";
				xlApp.Worksheets[1].Cells[3,4].Value=FYHeader;
				xlApp.Worksheets[1].Name="US";

				ShowData("0",forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
			}
			else if (Convert.ToInt32(location) < 0) 
			{
				/**********
				 Region
				***********/
				xlApp.Worksheets[1].Copy();
				for(int i=1; i<3;i++)
				{
					xlApp.Worksheets[i].ShowGridlines=0;
					xlApp.Worksheets[i].Cells[3,4].Value=FYHeader;
				}
				xlApp.Worksheets[2].Cells[8,1].Value = "NATIONAL TOTAL";
				xlApp.Worksheets[2].Cells[2,1].Value="NATIONAL";
				xlApp.Worksheets[2].Name="US";

				ShowData(location,forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);				
				ShowData("0",forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
				
			}
			else if (Convert.ToInt32(location) > 0) 
			{
				/**********
				 State
				***********/
				//
				//	Process the selected individual state
				//
				xlApp.Worksheets[1].Copy();

				for(int i=1; i<3;i++)
				{
					xlApp.Worksheets[i].ShowGridlines=0;
					xlApp.Worksheets[i].Cells[3,4].Value=FYHeader;
				}
				xlApp.Worksheets[2].Cells[8,1].Value = "NATIONAL TOTAL";
				xlApp.Worksheets[2].Cells[2,1].Value="NATIONAL";
				xlApp.Worksheets[2].Name="US";
				//State and Regional total only
				ShowData(location,forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd); 

				//US total
				ShowData("0",forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
			}

	
			return xlApp;
		}


		//the data for page format
		private DataSet GetPage(string location, int endForCYmonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT distinct APFW.AgencyId, S.NAME STATE, A.NAME, S.Shortname, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid = '667' and
				Programid = 'RA-TEFAP' AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd) APFW
				INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
				INNER JOIN TState S ON A.StateId = S.StateId 
				where $LOCATION$");	
			
			sql.Replace("$CYMONTH$", endForCYmonth.ToString()); 
			
			if (Convert.ToInt32(location)> 0)
				sql.Replace("$LOCATION$","S.STATEID = " + location.ToString()); 
			else
				sql.Replace("$LOCATION$","S.REGIONID = " + location.ToString()); 
				
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		} 
  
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
		//get STATE data
		private DataSet GetData(string location, int stForCYmonth, int endForCYmonth, int endOnCYMonth)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE,FD.FORCYMONTH, FD.REGIONID, FD.AGENCYID,FD.STATE,FD.NAME,FD.REVISION,FD.SUBMISSIONTYPEID, FD.ONCYMONTH FROM
			(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REVISION,SU.REGIONID, SU.SUBMISSIONID,SU.SUBMISSIONTYPEID, SU.FORCYMONTH,SU.ONCYMonth, SD.FORMCELLID, SD.CELLVALUE FROM
			TSUBMISSIONDATA667 SD, 
			(SELECT DD.AGENCYID, PP.STATE,PP.NAME, DD.REVISION,PP.REGIONID, DD.SUBMISSIONID,DD.SUBMISSIONTYPEID, DD.FORCYMONTH,DD.OnCYMONTH FROM
			(SELECT AGENCYID, STATE, NAME, REGIONID,MAX(WEIGHT) HD FROM (
			SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*10+1000000 +REVISION) else (ONCYMONTH*10+REVISION) end) weight
			FROM TSUBMISSION667 TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '667' AND APFW.ProgramId = 'RA-TEFAP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID 
			and TS.ProgramID='RA-TEFAP' AND FORCYMONTH BETWEEN $SM$ AND $EM$ and TS.OnCYmonth between $SM$ and $CM$  And TS.StatusId = 'P') BB Group by AGENCYID,STATE,NAME, REGIONID) PP, 
			(SELECT   AGENCYID, SUBMISSIONID,  REVISION,SUBMISSIONTYPEID,
			FORCYMONTH , ONCYMonth, (CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*10+1000000 +REVISION) else (ONCYMONTH*10+REVISION) end) weight
			FROM TSUBMISSION667  WHERE AGENCYID in (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			AND APFW.FormId = '667' AND APFW.ProgramId = 'RA-TEFAP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId $LO$ )
			and ProgramID='RA-TEFAP' AND FORCYMONTH between $SM$ and $EM$ and OnCYmonth between $SM$ and $CM$  And StatusId = 'P' ) DD
			WHERE DD.AGENCYID =PP.AGENCYID AND DD.WEIGHT =PP.HD )SU
			WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID  and FM.rownumber IN('7c','7d','7f','7g','7i','7j','7k','7l','7m') 
			ORDER BY AGENCYID,ROWNUMBER, COLUMNNUMBER
			");
			if (location == "ALL")
				sql.Replace("$LO$", "");
			else if (Convert.ToInt32(location) < 0)	//Region
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
			else	//State
				sql.Replace("$LO$", " WHERE S.StateId = " + location.ToString());
				
			sql.Replace("$CM$", endOnCYMonth.ToString());
			sql.Replace("$SM$", stForCYmonth.ToString());
			sql.Replace("$EM$", endForCYmonth.ToString());


			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}       

		
		//get US total data
		private DataSet GetUSData(int stForCYmonth, int endForCYmonth, int endOnCYMonth)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE FROM
			(select FORMCELLID, sum(cellvalue) CELLVALUE FROM (
			SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID, SU.FORCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
			TSUBMISSIONDATA667 SD, (SELECT DD.AGENCYID, PP.STATE,PP.NAME, PP.REGIONID, DD.SUBMISSIONID, DD.FORCYMONTH FROM
			(SELECT AGENCYID, STATE, NAME, REGIONID,MAX(WEIGHT) HD FROM (
			SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*10+1000000 +REVISION) else (ONCYMONTH*10+REVISION) end) weight
			FROM TSUBMISSION667 TS,  (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '667' AND APFW.ProgramId = 'RA-TEFAP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId ) AG WHERE TS.AGENCYID = AG.AGENCYID 
			AND FORCYMONTH BETWEEN $SM$ AND $EM$ and TS.ProgramID='RA-TEFAP' and TS.OnCYmonth between $SM$ and $CM$ And TS.StatusId = 'P') BB Group by AGENCYID,STATE,NAME, REGIONID) PP, 
			(SELECT   AGENCYID, SUBMISSIONID, FORCYMONTH ,  (CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*10+1000000 +REVISION) else (ONCYMONTH*10+REVISION) end) weight
			FROM TSUBMISSION667 TS WHERE AGENCYID in (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			AND APFW.FormId = '667' AND APFW.ProgramId = 'RA-TEFAP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId )
			and ProgramID='RA-TEFAP' AND FORCYMONTH BETWEEN $SM$ AND $EM$ and OnCYmonth between $SM$ and $CM$ And TS.StatusId = 'P') DD WHERE DD.AGENCYID =PP.AGENCYID AND 
			DD.WEIGHT =PP.HD ) SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID )RT 
			GROUP BY FORMCELLID ) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			ORDER BY ROWNUMBER, COLUMNNUMBER
			");
						

			sql.Replace("$CM$", endOnCYMonth.ToString());
			sql.Replace("$SM$", stForCYmonth.ToString());
			sql.Replace("$EM$", endForCYmonth.ToString());

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}       

		//get regional total data
		private DataSet GetReData(string location, int stForCYmonth, int endForCYmonth, int endOnCYMonth)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FM.COLUMNNUMBER, FD.CELLVALUE FROM
			(SELECT FORMCELLID, SUM(CELLVALUE) CELLVALUE, REGIONID FROM (
			SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID, SU.FORCYMONTH, SD.FORMCELLID, SD.CELLVALUE FROM
			TSUBMISSIONDATA667 SD, (SELECT DD.AGENCYID, PP.STATE,PP.NAME, PP.REGIONID, DD.SUBMISSIONID, DD.FORCYMONTH FROM
			(SELECT AGENCYID, STATE, NAME, REGIONID,MAX(WEIGHT) HD FROM (SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID, TS.SUBMISSIONTYPEID, TS.FORCYMONTH ,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*10+1000000 +REVISION) else (ONCYMONTH*10+REVISION) end) weight
			FROM TSUBMISSION667 TS, (SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '667' AND APFW.ProgramId = 'RA-TEFAP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId $LO$ ) AG WHERE TS.AGENCYID = AG.AGENCYID 
			AND FORCYMONTH BETWEEN $SM$ AND $EM$ and TS.ProgramID='RA-TEFAP' and TS.OnCYmonth between $SM$ and $CM$ And TS.StatusId = 'P') BB Group by AGENCYID,STATE,NAME, REGIONID) PP, 
			(SELECT   AGENCYID, SUBMISSIONID, FORCYMONTH ,  (CASE when SUBMISSIONTYPEID = 'Close' then (ONCYMONTH*10+1000000 +REVISION) else (ONCYMONTH*10+REVISION) end) weight
			FROM TSUBMISSION667 TS  WHERE AGENCYID in (SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW 
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '667' AND APFW.ProgramId = 'RA-TEFAP' 
			AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $SM$
			INNER JOIN TState S ON A.StateId = S.StateId $LO$) AND ProgramID='RA-TEFAP'  and FORCYMONTH BETWEEN $SM$ AND $EM$ and OnCYmonth between $SM$ and $CM$  And TS.StatusId = 'P')  DD
			WHERE DD.AGENCYID =PP.AGENCYID AND DD.WEIGHT =PP.HD )SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID )RT GROUP BY FORMCELLID, REGIONID
			) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID and FM.rownumber IN('7c','7d','7f','7g','7i','7j','7k','7l','7m') ORDER BY REGIONID,ROWNUMBER, COLUMNNUMBER
			");
			if(location.Equals("0"))
				sql.Replace("$LO$", "");
			else
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
			sql.Replace("$CM$", endOnCYMonth.ToString());
			sql.Replace("$SM$", stForCYmonth.ToString());
			sql.Replace("$EM$", endForCYmonth.ToString());

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}  

		//show data on pages
		//show data on pages
		private void ShowData(string location, int stForCYmonth, int endForCYmonth, int endOnCYMonth, int preEndForCYMonth, int preEndOnCYmonth)
		{
			DataSet dspage,ds;
			DataTable table1;
            
			dspage = GetPage(location,endForCYmonth);	
			table1 = dspage.Tables[0];	
			int count = table1.Rows.Count;			
			ds = GetData(location, stForCYmonth, endForCYmonth, endOnCYMonth);	//state data			
			if(!location.Equals("0"))	//not US total
			{
				if(count ==0)	//no agency for report
				{
					SAWorksheet sheet;
					sheet = createOneSheet();
					sheet.Cells[3,4].Value = FYHeader;
					sheet.Cells[1,9].Value = reportDate;
					sheet.Cells[2,9].Value = reportTime;
                    
					if(sheetNumber<2)	//if first page
					{
						if(Convert.ToInt32(location)>0) 
						{
							DataSet dRegion=GetRegion(location);
							sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(dRegion.Tables[0].Rows[0].ItemArray.GetValue(0))];
							sheet.Cells[8,1].Value = "REGIONAL TOTAL";
							sheet.Name = regionName[8+Convert.ToInt32(dRegion.Tables[0].Rows[0].ItemArray.GetValue(0))];
						}
						else if (Convert.ToInt32(location)<0)
						{
							sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(location)];
							sheet.Cells[8,1].Value = "REGIONAL TOTAL";
							sheet.Name = regionName[8+Convert.ToInt32(location)];
						}										
						sheet.Cells[7,2].Value = "There is no data for the selected criteria.";
						for(int i =6; i<10; i++)			//set zero for all data
							for(int j =8; j<17; j++)
								sheet.Cells[j,i].Value =null;
						
						ndata = true;
					}
					else	//write region name and sheet name
					{
						sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(location)];
						sheet.Cells[8,1].Value = "REGIONAL TOTAL";
						sheet.Name = regionName[8+Convert.ToInt32(location)];
					}
					return;
				}
				else 
					ndata = false;
			} 
			if(!ndata)	//if there is data
			{
				SAWorksheet sheet;
				sheet = createOneSheet();
				
				// Report Header
				sheet.Cells[3,4].Value = FYHeader;
				sheet.Cells[1,9].Value = reportDate;
				sheet.Cells[2,9].Value = reportTime;
				DataSet dsre;
				
				if(location.Equals("0"))	//US total
				{
					sheet.Cells[2,1].Value = "NATIONAL";
					sheet.Name = "US";
				}
				else
				{
					
					//int p = 2;	//count regional pages number on bottom tag
							
					DataTable table2 = ds.Tables[0];	//state data table
			
					sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];
					sheet.Name = regionName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];
					
					for( int i =0; i < count; i++)		//loop page data
					{
						
						table2.DefaultView.RowFilter = "AgencyId = '" + (string) table1.Rows[i].ItemArray.GetValue(0) + "'";				        
						DataView dv = table2.DefaultView;
						sheet.Cells[8+it,1].Value = table1.Rows[i].ItemArray.GetValue(1).ToString();		//State Name
						sheet.Cells[9+it,1].Value = table1.Rows[i].ItemArray.GetValue(2).ToString();		//AgencyName	
						sheet.Cells[10+it,1].Value = table1.Rows[i].ItemArray.GetValue(0).ToString();	//AgencyId
																			
						FormatData(sheet);

						foreach (DataRowView row in dv)	//loop starts here
						{
							string rw = row[0].ToString();
							double cellvalue = Convert.ToDouble(row[1]);
							sheet.Cells[8+it,3].Value = row[8].ToString();		//Revision
							int forYear=Convert.ToInt32(row[3].ToString());							
							switch(row[3].ToString().Substring(4,2))	//Qtr
							{
									case "12" : sheet.Cells[8+it,2].Value = year + " Q1";	//forcymonth
										break;
									case "03" : sheet.Cells[8+it,2].Value = year + " Q2";	//forcymonth
										break;
									case "06" : sheet.Cells[8+it,2].Value = year + " Q3";	//forcymonth
										break;
									case "09" : sheet.Cells[8+it,2].Value = year + " Q4";	//forcymonth
										break;
							}
														
							
							if(row[9].ToString().Equals("CLOSE"))
								sheet.Cells[8+it,2].Value = year + " F" + Convert.ToInt32(row[8]);

							if("7c".Equals(rw.ToLower()))
							{
								int col = Convert.ToInt32(row[1].ToString());
								sheet.Cells[8+it,5+col].Value= Convert.ToDecimal(row[2].ToString());
							}
							if("7d".Equals(rw.ToLower()))
							{
								int col = Convert.ToInt32(row[1].ToString());
                                sheet.Cells[9 + it, 5 + col].Value = Convert.ToDecimal(row[2].ToString());
							}
							if("7f".Equals(rw.ToLower()))
							{
								int col = Convert.ToInt32(row[1].ToString());
                                sheet.Cells[10 + it, 5 + col].Value = Convert.ToDecimal(row[2].ToString());
							}
							if("7g".Equals(rw.ToLower()))
							{
								int col = Convert.ToInt32(row[1].ToString());
                                sheet.Cells[11 + it, 5 + col].Value = Convert.ToDecimal(row[2].ToString());
							}
							if("7i".Equals(rw.ToLower()))
							{
								int col = Convert.ToInt32(row[1].ToString());
                                sheet.Cells[12 + it, 5 + col].Value = Convert.ToDecimal(row[2].ToString());
							}
							if("7j".Equals(rw.ToLower()))
							{
								int col = Convert.ToInt32(row[1].ToString());
                                sheet.Cells[13 + it, 5 + col].Value = Convert.ToDecimal(row[2].ToString());
							}
							if("7k".Equals(rw.ToLower()))
							{
								int col = Convert.ToInt32(row[1].ToString());
                                sheet.Cells[14 + it, 5 + col].Value = Convert.ToDecimal(row[2].ToString());
							}
							if("7l".Equals(rw.ToLower()))
							{
								int col = Convert.ToInt32(row[1].ToString());
                                sheet.Cells[15 + it, 5 + col].Value = Convert.ToDecimal(row[2].ToString());
							}
							if("7m".Equals(rw.ToLower()))
							{
								int col = Convert.ToInt32(row[1].ToString());
                                sheet.Cells[16 + it, 5 + col].Value = Convert.ToDecimal(row[2].ToString());
							}
						}	
						
						
						it =it + 10;		//next state												
					
					}

					if (Convert.ToInt32(location)> 0)
						location = (string) table1.Rows[0].ItemArray.GetValue(4).ToString();	//get regionid
				}//end of state loop
				
				if (location.Equals("0"))
				{
					dsre = GetUSData(stForCYmonth, endForCYmonth, endOnCYMonth);
				}
				else 
				{
					dsre = GetReData(location,stForCYmonth, endForCYmonth, endOnCYMonth);	//region or US total data
				}
					
				DataTable table3 = dsre.Tables[0];
					
				DataView dv3 = table3.DefaultView;
				FormatData(sheet);
										
				
				foreach (DataRowView row in dv3)	//loop starts here
				{
					string rw = row[0].ToString();
					double cellvalue = Convert.ToDouble(row[2]);
					

					if("7c".Equals(rw.ToLower()))
					{
						int col = Convert.ToInt32(row[1].ToString());
                        sheet.Cells[8 + it, 5 + col].Value = Convert.ToDecimal(row[2].ToString());
					}
					if("7d".Equals(rw.ToLower()))
					{
						int col = Convert.ToInt32(row[1].ToString());
                        sheet.Cells[9 + it, 5 + col].Value = Convert.ToDecimal(row[2].ToString());
					}
					if("7f".Equals(rw.ToLower()))
					{
						int col = Convert.ToInt32(row[1].ToString());
                        sheet.Cells[10 + it, 5 + col].Value = Convert.ToDecimal(row[2].ToString());
					}
					if("7g".Equals(rw.ToLower()))
					{
						int col = Convert.ToInt32(row[1].ToString());
                        sheet.Cells[11 + it, 5 + col].Value = Convert.ToDecimal(row[2].ToString());
					}
					if("7i".Equals(rw.ToLower()))
					{
						int col = Convert.ToInt32(row[1].ToString());
                        sheet.Cells[12 + it, 5 + col].Value = Convert.ToDecimal(row[2].ToString());
					}
					if("7j".Equals(rw.ToLower()))
					{
						int col = Convert.ToInt32(row[1].ToString());
                        sheet.Cells[13 + it, 5 + col].Value = Convert.ToDecimal(row[2].ToString());
					}
					if("7k".Equals(rw.ToLower()))
					{
						int col = Convert.ToInt32(row[1].ToString());
                        sheet.Cells[14 + it, 5 + col].Value = Convert.ToDecimal(row[2].ToString());
					}
					if("7l".Equals(rw.ToLower()))
					{
						int col = Convert.ToInt32(row[1].ToString());
                        sheet.Cells[15 + it, 5 + col].Value = Convert.ToDecimal(row[2].ToString());
					}
					if("7m".Equals(rw.ToLower()))
					{
						int col = Convert.ToInt32(row[1].ToString());
                        sheet.Cells[16 + it, 5 + col].Value = Convert.ToDecimal(row[2].ToString());
					}				
				}
					
				if(location.Equals("0"))	//US total
					sheet.Cells[8,1].Value = "NATIONAL TOTAL";
				else
					sheet.Cells[8+it,1].Value = "REGIONAL TOTAL";
					
				it = 0;
			}//end of no data
				
		}//end of void

		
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

	    protected void FormatData(SAWorksheet sheet)
		{
			if((it!=0))
			{
				for(int j = 0; j< 9; j++)	//copy cloum 4, 5
				{
					for(int r=1; r<10;r++)
					{
						sheet.Cells[8+it+j,r].Style = sheet.Cells[8+j,r].Style;
						sheet.Cells[8+it+j,r].Format = sheet.Cells[8+j,r].Format;
						if((r==4)||(r==5))
						{
							sheet.Cells[8+it+j,r].Value = sheet.Cells[8+j,r].Value;
						}
					}				
				}	
			}
		}



		
		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			this.TimeList = timeIn[0].ToString();
			 year = Convert.ToInt32(timeIn[0].Substring(0,4));
			//reportYear = year;
			forCYMonthStart=(year-1)*100+10;
			switch (timeIn[0].Substring(4,2))
			{
				case "Q1":
					forCYMonthEnd = (year-1)*100 + 12; 
					OnCYMonthEnd = (year-1)*100 +12;
					break;
				case "Q2":
					forCYMonthEnd = year*100 + 3;	
					OnCYMonthEnd = year*100 + 3;					
					break;
				case "Q3":
					forCYMonthEnd = year*100 +6;	
					OnCYMonthEnd = year*100 + 6;					
					break;
				case "Q4":								
					forCYMonthEnd = year*100+9;
					OnCYMonthEnd = year*100+9;
					break;				
			}
		}


		
		protected override void GetLocationList() 
		{
			
		}	
		
	}
}
