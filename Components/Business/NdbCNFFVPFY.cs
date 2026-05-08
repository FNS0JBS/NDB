using System;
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
	/// <summary>
	/// Summary description for NdbCNFFVPFY.
	/// </summary>
	public class NdbCNFFVPFY:NdbReport
	{
		string year;
		string FYHeader;
		string reportDate, reportTime;
		protected int sheetNumber;		
		protected int forCYMonthEnd, forCYMonthStart,OnCYMonthEnd;
		protected int preforCYMonthEnd, preOnCYMonthEnd;
		protected int totalSheetNumber;
		bool ndata = false;		//if no data for selected criteria
		int it = 0;		//step count		
		private string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST","SOUTHWEST","MOUNTAIN","WESTERN"};

		public NdbCNFFVPFY()
		{
			this.ReportName = "CNFFVPFY";
		}
		public override SAExcelApplication GenerateWorkBook() 
		{
			FYHeader = "GRANT YEAR " + year ;
				
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/CNFFVPFY.xlsx", false);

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
				totalSheetNumber=8;
				for(int j=1; j<8;j++)
				{
					xlApp.Worksheets[1].Copy();
				}
				for(int i=1; i<9;i++)
				{
					xlApp.Worksheets[i].ShowGridlines=0;
					xlApp.Worksheets[i].Cells[3,2].Value=FYHeader;
				}
				xlApp.Worksheets[8].Cells[6,2].Value = "NATIONAL TOTAL";
				xlApp.Worksheets[8].Cells[2,1].Value="NATIONAL";
				xlApp.Worksheets[8].Name="US";

				for (int l = -8; l < -1; l++)
				{	
					if(forCYMonthEnd>=200912)
					{
						ShowData425(l.ToString(),forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
					}
					else 
					{
                         ShowData269S(l.ToString(),forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
					}
				}
				//US total
				if(forCYMonthEnd>=200912)
				{
					ShowData425("0",forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
				}
				else 
				{
                   ShowData269S("0",forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd); 
				}
			}
			
			else if (location.Equals("0")) 
			{
				xlApp.Worksheets[1].Cells[6,2].Value = "NATIONAL TOTAL";
				xlApp.Worksheets[1].Cells[2,1].Value="NATIONAL";
				xlApp.Worksheets[1].Cells[3,2].Value=FYHeader;
				xlApp.Worksheets[1].Name="US";
				totalSheetNumber=1;
				if(forCYMonthEnd>=200912)
				{
					ShowData425("0",forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
				}
				else
				{
                   ShowData269S("0",forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
				}
			}
			else if (Convert.ToInt32(location) < 0) 
			{
				/**********
				 Region
				***********/
				DataSet ds;	
				int count;
				if (forCYMonthEnd>=200912) 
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
						xlApp.Worksheets[i].Cells[3,2].Value=FYHeader;
					}
					xlApp.Worksheets[2].Cells[6,2].Value = "NATIONAL TOTAL";
					xlApp.Worksheets[2].Cells[2,1].Value="NATIONAL";
					xlApp.Worksheets[2].Name="US";
				}
				else 
				{
					count=1;
					totalSheetNumber=1;
					xlApp.Worksheets[1].ShowGridlines=0;
					xlApp.Worksheets[1].Cells[3,2].Value=FYHeader;
				}

				if(forCYMonthEnd>=200912)
				{
					ShowData425(location,forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);				
					if (count>1)
					{
						ShowData425("0",forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
					}
				}
				else 
				{
					
					ShowData269S(location,forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);				
					if (count>1)
					{
						ShowData269S("0",forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
					}
				}
				
			}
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
				if (forCYMonthEnd>=200912) 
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
						xlApp.Worksheets[i].Cells[3,2].Value=FYHeader;
					}
					xlApp.Worksheets[2].Cells[6,2].Value = "NATIONAL TOTAL";
					xlApp.Worksheets[2].Cells[2,1].Value="NATIONAL";
					xlApp.Worksheets[2].Name="US";
				}
				else 
				{
					count=1;
					totalSheetNumber=1;
					xlApp.Worksheets[1].ShowGridlines=0;
					xlApp.Worksheets[1].Cells[3,2].Value=FYHeader;
				}
				if(forCYMonthEnd>=200912)
				{
					//State and Regional total only
					ShowData425(location,forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd); 
					//US total
					if (count>1)
					{
						ShowData425("0",forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
					}
				}
				else 
				{
					//State and Regional total only
					ShowData269S(location,forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd); 
					//US total
					if (count>1)
					{
						ShowData269S("0",forCYMonthStart,forCYMonthEnd,OnCYMonthEnd,preforCYMonthEnd,preOnCYMonthEnd);
					}
				}
			}

	
			return xlApp;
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

		// the data for page format for form 269a

		private DataSet GetPage269S(string location, int endForCYmonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT distinct APFW.AgencyId, S.NAME STATE, A.NAME, S.Shortname, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid = '269S' and
				(Programid = 'CN-FFVP' or Programid='CN-FFVP-ITO') AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd) APFW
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
         
		
		
  
		
		//get STATE data
		private DataSet GetData269S(string location, int stForCYmonth, int endForCYmonth, int endOnCYMonth)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FD.CELLVALUE, FD.REGIONID, FD.AGENCYID,FD.STATE,FD.NAME, FD.FORCYMONTH, FD.SUBMISSIONTYPEID, FD.REVISION, FD.ONCYMonth FROM
			(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.FORCYMONTH, SU.ONCYMonth, SU.SUBMISSIONTYPEID, SU.REVISION FROM
			TSUBMISSIONDATA269S SD, 
			(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH, RI.OnCYMonth,RI.SUBMISSIONTYPEID, RI.REVISION FROM 
			(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, SUBMISSIONTYPEID, REVISION,
			TS.FORCYMONTH,TS.ONCYMonth FROM TSUBMISSION269S TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where (Programid = 'CN-FFVP' or Programid='CN-FFVP-ITO')  and $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND (TS.PROGRAMID='CN-FFVP' or TS.ProgramID='CN-FFVP-ITO') AND TS.FORCYMONTH BETWEEN $SM$ AND $EM$ and TS.OnCYmonth between $SM$ and $CM$
			)RI, (select MX.AGENCYID, MX.SubmissionTypeID, MX.ForCYMonth, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID, TS.ForCYMonth, TS.SUBMISSIONTYPEID,
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			FROM TSUBMISSION269S TS,  (SELECT APFW.AgencyId FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where (Programid = 'CN-FFVP' or Programid='CN-FFVP-ITO') AND $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND (TS.PROGRAMID='CN-FFVP' or TS.ProgramID='CN-FFVP-ITO') and TS.OnCYmonth between $SM$ and $CM$  and TS.FORCYMONTH BETWEEN $SM$ AND $EM$
			) MX GROUP BY AGENCYID, ForCYMonth, SubmissionTypeID) MA 
			WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT and MA.SubmissionTypeID=RI.SubmissionTypeID and MA.ForCYmonth=RI.ForCYmonth 
			)SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			and Columnnumber IN('3') ORDER BY AGENCYID,ForCYMonth,ROWNUMBER
			");
			if (location == "ALL")
				sql.Replace("$LO$", "");
			else if (Convert.ToInt32(location) < 0)	//Region
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
			else	//State
				sql.Replace("$LO$", " WHERE S.StateId = " + location.ToString());
				
			sql.Replace("$CM$", endOnCYMonth.ToString());
			sql.Replace("$SM$",stForCYmonth.ToString());
			sql.Replace("$EM$", endForCYmonth.ToString());
			
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		} 
         
		//get regional or US total for Form 269A
		private DataSet GetReData269S(string location, int stForCYmonth, int endForCYmonth, int endOnCYMonth)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FD.ForCYmonth, FD.SubmissionTypeID,FD.CELLVALUE FROM
			(select formcellid, ForCYMonth, SubmissionTypeID,sum(cellvalue) cellvalue from 
			(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.FORCYMONTH, SU.SubmissionTypeID  FROM
			TSUBMISSIONDATA269S SD, 
			(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH,RI.SubmissionTypeID FROM 
			(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, 
             TS.FORCYMONTH,TS.SubmissionTYPEID 
			 FROM TSUBMISSION269S TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where (Programid = 'CN-FFVP' or Programid='CN-FFVP-ITO') AND formID='269s' and $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND (TS.PROGRAMID='CN-FFVP' or TS.Programid='CN-FFVP-ITO') AND TS.FORCYMONTH BETWEEN $SM$ AND $EM$ and TS.OnCYmonth between $SM$ and $CM$
			)RI, (select MX.AGENCYID, MX.SubmissionTypeID, MX.ForCYMonth, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID,TS.ForCYMonth, TS.SUBMISSIONTYPEID,
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			FROM TSUBMISSION269S TS,  (SELECT APFW.AgencyId FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where (Programid = 'CN-FFVP' or Programid='CN-FFVP-ITO') AND FormID='269s' and $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND (TS.PROGRAMID='CN-FFVP' or TS.Programid='CN-FFVP-ITO') and TS.OnCYmonth between $SM$ and $CM$ and TS.FORCYMONTH BETWEEN $SM$ AND $EM$
			) MX GROUP BY AGENCYID, ForCYMonth, SubmissionTypeID) MA 
			WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT and MA.SubmissionTypeID=RI.SubmissionTypeID and MA.ForCYmonth=RI.ForCYmonth 
			)SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID)
			TT Group by formcellid,ForCYMonth, SubmissionTypeID
			) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			and Columnnumber IN('3')
			ORDER BY ROWNUMBER
			");
			
			if(location.Equals("0"))
				sql.Replace("$LO$", "");
			else
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
			
			sql.Replace("$CM$", endOnCYMonth.ToString());	
			sql.Replace("$SM$",stForCYmonth.ToString());
			sql.Replace("$EM$", endForCYmonth.ToString());
			
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}  

		//show data on pages
		private void ShowData269S(string location, int stForCYmonth, int endForCYmonth, int endOnCYMonth, int preEndForCYMonth, int preEndOnCYmonth)
		{
			DataSet dspage,ds;
			DataTable table1;
            
			dspage = GetPage269S(location,endForCYmonth);	
			table1 = dspage.Tables[0];	
			int count = table1.Rows.Count;									
			if(!location.Equals("0"))	//not US total
			{
				if(count ==0)	//no agency for report
				{
					SAWorksheet sheet;
					sheet = createOneSheet();
					sheet.Cells[1,9].Value = reportDate;
					sheet.Cells[2,9].Value = reportTime;
					
				    if(Convert.ToInt32(location)>0) 
					{
							DataSet dRegion=GetRegion(location);
							sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(dRegion.Tables[0].Rows[0].ItemArray.GetValue(0))];
							sheet.Cells[6,2].Value = "REGIONAL TOTAL";
							sheet.Name = regionName[8+Convert.ToInt32(dRegion.Tables[0].Rows[0].ItemArray.GetValue(0))];
					}
					else if (Convert.ToInt32(location)<0)
					{
							sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(location)];
							sheet.Cells[6,2].Value = "REGIONAL TOTAL";
							sheet.Name = regionName[8+Convert.ToInt32(location)];
					}
					if(totalSheetNumber>2) 
					{
						sheet.Cells[7,2].Value = "There is no data.";
						for(int j = 0; j< 5; j++)	//clean page 
						{
							sheet.Cells[6+j,3].Value = null;
							sheet.Cells[6+j,4].Value = null;
						}
					}
					else 
					{
						sheet.Cells[7,2].Value = "There is no data for the selected criteria.";
						for(int j = 0; j< 5; j++)	//clean page 
						{
							sheet.Cells[6+j,3].Value = null;
							sheet.Cells[6+j,4].Value = null;
						}
					}
											
					ndata = true;
					return;
				}
				else 
					ndata = false;
			} 
			
			if(location.Equals("0") && ndata==true)
			{
				SAWorksheet sheet;
				sheet = createOneSheet();
				
				// Report Header
				sheet.Cells[3,2].Value = FYHeader;
				sheet.Cells[1,9].Value = reportDate;
				sheet.Cells[2,9].Value = reportTime;
				sheet.Cells[2,1].Value = "NATIONAL";
				sheet.Cells[6,2].Value = "NATIONAL TOTAL";									
				sheet.Name = "US";
				DataSet dsre = GetReData269S(location,stForCYmonth, endForCYmonth, endOnCYMonth);	//region or US total data
					
				DataTable table3 = dsre.Tables[0];
					
				DataView dv3 = table3.DefaultView;
				FormatData(sheet);										
				
				foreach (DataRowView row in dv3)	//loop starts here
				{
					string rw = row[0].ToString();
					double cellvalue = Convert.ToDouble(row[3]);													
					if (row[2].ToString().Equals("CLOSE"))
					{
						switch(rw.ToUpper())
						{
							case "10D": sheet.Cells[6+it,9].Value=cellvalue;
								break;
							case "10E": sheet.Cells[7+it,9].Value=cellvalue;
								break;
							case "10F": sheet.Cells[8+it,9].Value=cellvalue;
								break;
							case "10G": sheet.Cells[9+it,9].Value=cellvalue;
								break;
							case "10H": sheet.Cells[10+it,9].Value=cellvalue;
								break;
						}								
					}
					else 
					{
						string strQtr=(row[1].ToString().Substring(4,2));
						if (strQtr.Equals("12"))
						{
							switch(rw.ToUpper())
							{
								case "10D": sheet.Cells[6+it,5].Value=cellvalue;
									break;
								case "10E": sheet.Cells[7+it,5].Value=cellvalue;
									break;
								case "10F": sheet.Cells[8+it,5].Value=cellvalue;
									break;
								case "10G": sheet.Cells[9+it,5].Value=cellvalue;
									break;
								case "10H": sheet.Cells[10+it,5].Value=cellvalue;
									break;
							}
						}
						else if (strQtr.Equals("03"))
						{
							switch(rw.ToUpper())
							{
								case "10D": sheet.Cells[6+it,6].Value=cellvalue;
									break;
								case "10E": sheet.Cells[7+it,6].Value=cellvalue;
									break;
								case "10F": sheet.Cells[8+it,6].Value=cellvalue;
									break;
								case "10G": sheet.Cells[9+it,6].Value=cellvalue;
									break;
								case "10H": sheet.Cells[10+it,6].Value=cellvalue;
									break;
							}
						}
						else if (strQtr.Equals("06"))
						{
							switch(rw.ToUpper())
							{
								case "10D": sheet.Cells[6+it,7].Value=cellvalue;
									break;
								case "10E": sheet.Cells[7+it,7].Value=cellvalue;
									break;
								case "10F": sheet.Cells[8+it,7].Value=cellvalue;
									break;
								case "10G": sheet.Cells[9+it,7].Value=cellvalue;
									break;
								case "10H": sheet.Cells[10+it,7].Value=cellvalue;
									break;
							}
						}
						else if (strQtr.Equals("09"))
						{
							switch(rw.ToUpper())
							{
								case "10D": sheet.Cells[6+it,8].Value=cellvalue;
									break;
								case "10E": sheet.Cells[7+it,8].Value=cellvalue;
									break;
								case "10F": sheet.Cells[8+it,8].Value=cellvalue;
									break;
								case "10G": sheet.Cells[9+it,8].Value=cellvalue;
									break;
								case "10H": sheet.Cells[10+it,8].Value=cellvalue;
									break;
							}
						}
								 
					}
					                                         			
				}                								
				it = 0;
						
			}
			if(!ndata)	//if there is data
			{
				SAWorksheet sheet;
				sheet = createOneSheet();
				ds = GetData269S(location, stForCYmonth, endForCYmonth, endOnCYMonth);	//state data
				// Report Header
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
						sheet.Cells[6+it,1].Value = (string) table1.Rows[i].ItemArray.GetValue(0);		//agencyid						
						sheet.Cells[6+it,2].Value = (string) table1.Rows[i].ItemArray.GetValue(2);		//name
			             
						DataView dv = table2.DefaultView;

						FormatData(sheet);

						foreach (DataRowView row in dv)	//loop starts here
						{
							string rw = row[0].ToString();
							double cellvalue = Convert.ToDouble(row[1]);							
							if (row[7].ToString().Equals("CLOSE"))
							{
								switch(rw.ToUpper())
								{
									case "10H": sheet.Cells[6+it,9].Value=cellvalue;
										break;
									case "10C": sheet.Cells[7+it,9].Value=cellvalue;
										break;
									case "10F": sheet.Cells[8+it,9].Value=cellvalue;
										break;
									case "10G": sheet.Cells[9+it,9].Value=cellvalue;
										break;
									case "10I": sheet.Cells[10+it,9].Value=cellvalue;
										break;
								}								
							}
							else 
							{
								string strQtr=(row[6].ToString().Substring(4,2));
								if (strQtr.Equals("12"))
								{
									switch(rw.ToUpper())
									{
										case "10H": sheet.Cells[6+it,5].Value=cellvalue;
											break;
										case "10C": sheet.Cells[7+it,5].Value=cellvalue;
											break;
										case "10F": sheet.Cells[8+it,5].Value=cellvalue;
											break;
										case "10G": sheet.Cells[9+it,5].Value=cellvalue;
											break;
										case "10I": sheet.Cells[10+it,5].Value=cellvalue;
											break;
									}
								}
								else if (strQtr.Equals("03"))
								{
									switch(rw.ToUpper())
									{
										case "10H": sheet.Cells[6+it,6].Value=cellvalue;
											break;
										case "10C": sheet.Cells[7+it,6].Value=cellvalue;
											break;
										case "10F": sheet.Cells[8+it,6].Value=cellvalue;
											break;
										case "10G": sheet.Cells[9+it,6].Value=cellvalue;
											break;
										case "10I": sheet.Cells[10+it,6].Value=cellvalue;
											break;
									}
								}
								else if (strQtr.Equals("06"))
								{
									switch(rw.ToUpper())
									{
										case "10H": sheet.Cells[6+it,7].Value=cellvalue;
											break;
										case "10C": sheet.Cells[7+it,7].Value=cellvalue;
											break;
										case "10F": sheet.Cells[8+it,7].Value=cellvalue;
											break;
										case "10G": sheet.Cells[9+it,7].Value=cellvalue;
											break;
										case "10I": sheet.Cells[10+it,7].Value=cellvalue;
											break;
									}
								}
								else if (strQtr.Equals("09"))
								{
									switch(rw.ToUpper())
									{
										case "10H": sheet.Cells[6+it,8].Value=cellvalue;
											break;
										case "10C": sheet.Cells[7+it,8].Value=cellvalue;
											break;
										case "10F": sheet.Cells[8+it,8].Value=cellvalue;
											break;
										case "10G": sheet.Cells[9+it,8].Value=cellvalue;
											break;
										case "10I": sheet.Cells[10+it,8].Value=cellvalue;
											break;
									}
								}
								 
							}																																																						
						}
						                         
						it =it + 6;		//next state												
					
					}

					if (Convert.ToInt32(location)> 0)
						location = (string) table1.Rows[0].ItemArray.GetValue(4).ToString();	//get regionid
				}//end of state loop
				
				
				dsre = GetReData269S(location,stForCYmonth, endForCYmonth, endOnCYMonth);	//region or US total data
					
				DataTable table3 = dsre.Tables[0];
					
				DataView dv3 = table3.DefaultView;
				FormatData(sheet);										
				
				foreach (DataRowView row in dv3)	//loop starts here
				{
					string rw = row[0].ToString();
					double cellvalue = Convert.ToDouble(row[3]);													
					if (row[2].ToString().Equals("CLOSE"))
					{
						switch(rw.ToUpper())
						{
							case "10H": sheet.Cells[6+it,9].Value=cellvalue;
								break;
							case "10C": sheet.Cells[7+it,9].Value=cellvalue;
								break;
							case "10F": sheet.Cells[8+it,9].Value=cellvalue;
								break;
							case "10G": sheet.Cells[9+it,9].Value=cellvalue;
								break;
							case "10I": sheet.Cells[10+it,9].Value=cellvalue;
								break;
						}								
					}
					else 
					{
						string strQtr=(row[1].ToString().Substring(4,2));
						if (strQtr.Equals("12"))
						{
							switch(rw.ToUpper())
							{
								case "10H": sheet.Cells[6+it,5].Value=cellvalue;
									break;
								case "10C": sheet.Cells[7+it,5].Value=cellvalue;
									break;
								case "10F": sheet.Cells[8+it,5].Value=cellvalue;
									break;
								case "10G": sheet.Cells[9+it,5].Value=cellvalue;
									break;
								case "10I": sheet.Cells[10+it,5].Value=cellvalue;
									break;
							}
						}
						else if (strQtr.Equals("03"))
						{
							switch(rw.ToUpper())
							{
								case "10H": sheet.Cells[6+it,6].Value=cellvalue;
									break;
								case "10C": sheet.Cells[7+it,6].Value=cellvalue;
									break;
								case "10F": sheet.Cells[8+it,6].Value=cellvalue;
									break;
								case "10G": sheet.Cells[9+it,6].Value=cellvalue;
									break;
								case "10I": sheet.Cells[10+it,6].Value=cellvalue;
									break;
							}
						}
						else if (strQtr.Equals("06"))
						{
							switch(rw.ToUpper())
							{
								case "10H": sheet.Cells[6+it,7].Value=cellvalue;
									break;
								case "10C": sheet.Cells[7+it,7].Value=cellvalue;
									break;
								case "10F": sheet.Cells[8+it,7].Value=cellvalue;
									break;
								case "10G": sheet.Cells[9+it,7].Value=cellvalue;
									break;
								case "10I": sheet.Cells[10+it,7].Value=cellvalue;
									break;
							}
						}
						else if (strQtr.Equals("09"))
						{
							switch(rw.ToUpper())
							{
								case "10H": sheet.Cells[6+it,8].Value=cellvalue;
									break;
								case "10C": sheet.Cells[7+it,8].Value=cellvalue;
									break;
								case "10F": sheet.Cells[8+it,8].Value=cellvalue;
									break;
								case "10G": sheet.Cells[9+it,8].Value=cellvalue;
									break;
								case "10I": sheet.Cells[10+it,8].Value=cellvalue;
									break;
							}
						}
								 
					}
					                                         			
				}
                									
				if(location.Equals("0"))	//US total
					sheet.Cells[6,2].Value = "NATIONAL TOTAL";									
				else
					sheet.Cells[6+it,2].Value = "REGIONAL TOTAL";
					
				it = 0;
			}//end of no data
				
		}//end of void


		//the data for page format for form 425 
		private DataSet GetPage425(string location, int endForCYmonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
				SELECT distinct APFW.AgencyId, S.NAME STATE, A.NAME, S.Shortname, S.REGIONID FROM
				(Select Agencyid FROM TAgency_Program_FormWhen where Formid = '425' and
				Programid = 'CN-FFVP' AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd) APFW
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

		//get STATE data
		private DataSet GetData425(string location, int stForCYmonth, int endForCYmonth, int endOnCYMonth)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FD.CELLVALUE, FD.REGIONID, FD.AGENCYID,FD.STATE,FD.NAME, FD.FORCYMONTH, FD.SUBMISSIONTYPEID, FD.REVISION, FD.ONCYMonth FROM
			(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.FORCYMONTH, SU.ONCYMonth, SU.SUBMISSIONTYPEID, SU.REVISION FROM
			TSUBMISSIONDATA425 SD, 
			(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH, RI.OnCYMonth,RI.SUBMISSIONTYPEID, RI.REVISION FROM 
			(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, SUBMISSIONTYPEID, REVISION,
			TS.FORCYMONTH,TS.ONCYMonth FROM TSUBMISSION425 TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'CN-FFVP' AND $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='CN-FFVP'  AND TS.FORCYMONTH BETWEEN $SM$ AND $EM$ and TS.OnCYmonth between $SM$ and $CM$
			)RI, (select MX.AGENCYID, MX.SubmissionTypeID, MX.ForCYMonth, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID, TS.ForCYMonth, TS.SUBMISSIONTYPEID,
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			FROM TSUBMISSION425 TS,  (SELECT APFW.AgencyId FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'CN-FFVP'  AND $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='CN-FFVP'  and TS.OnCYmonth between $SM$ and $CM$  and TS.FORCYMONTH BETWEEN $SM$ AND $EM$
			) MX GROUP BY AGENCYID, ForCYMonth, SubmissionTypeID) MA 
			WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT and MA.SubmissionTypeID=RI.SubmissionTypeID and MA.ForCYmonth=RI.ForCYmonth 
			)SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			and Columnnumber IN('1') ORDER BY AGENCYID,ForCYMonth,ROWNUMBER
			");
			if (location == "ALL")
				sql.Replace("$LO$", "");
			else if (Convert.ToInt32(location) < 0)	//Region
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
			else	//State
				sql.Replace("$LO$", " WHERE S.StateId = " + location.ToString());
				
			sql.Replace("$CM$", endOnCYMonth.ToString());
			sql.Replace("$SM$",stForCYmonth.ToString());
			sql.Replace("$EM$", endForCYmonth.ToString());
			
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		} 
  
		//get regional or US total for Form 425
		private DataSet GetReData425(string location, int stForCYmonth, int endForCYmonth, int endOnCYMonth)
		{			
			StringBuilder sql = new StringBuilder(@"
			SELECT  FM.ROWNUMBER, FD.ForCYmonth, FD.SubmissionTypeID,FD.CELLVALUE FROM
			(select formcellid, ForCYMonth, SubmissionTypeID,sum(cellvalue) cellvalue from 
			(SELECT SU.AGENCYID, SU.STATE, SU.NAME, SU.REGIONID, SU.SUBMISSIONID,SD.FORMCELLID, SD.CELLVALUE, SU.FORCYMONTH, SU.SubmissionTypeID  FROM
			TSUBMISSIONDATA425 SD, 
			(select RI.AGENCYID, RI.STATE, RI.NAME, RI.REGIONID, RI.SUBMISSIONID, RI.WEIGHT,RI.FORCYMONTH,RI.SubmissionTypeID FROM 
			(SELECT   TS.AGENCYID, AG.STATE, AG.NAME, AG.REGIONID, TS.SUBMISSIONID,  
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight, 
             TS.FORCYMONTH,TS.SubmissionTYPEID 
			 FROM TSUBMISSION425 TS,  
			(SELECT APFW.AgencyId, S.NAME STATE, A.NAME, S.REGIONID FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'CN-FFVP'  AND formID='425' and $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='CN-FFVP' AND TS.FORCYMONTH BETWEEN $SM$ AND $EM$ and TS.OnCYmonth between $SM$ and $CM$
			)RI, (select MX.AGENCYID, MX.SubmissionTypeID, MX.ForCYMonth, MAX(WEIGHT) WEIGHT FROM
			(SELECT   TS.AGENCYID,TS.ForCYMonth, TS.SUBMISSIONTYPEID,
			(CASE when SUBMISSIONTYPEID = 'Close' then (1000000 +ONCYMONTH*10 + REVISION) else (ONCYMONTH*10 + REVISION) end) weight
			FROM TSUBMISSION425 TS,  (SELECT APFW.AgencyId FROM
			(Select Agencyid FROM TAgency_Program_FormWhen where Programid = 'CN-FFVP'  AND formid='425' and $CM$ between CYMonthStart AND CYMonthEnd) APFW
			INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId 
			INNER JOIN TState S ON A.StateId = S.StateId $LO$
			) AG WHERE TS.AGENCYID = AG.AGENCYID AND TS.PROGRAMID='CN-FFVP'  and TS.OnCYmonth between $SM$ and $CM$ and TS.FORCYMONTH BETWEEN $SM$ AND $EM$
			) MX GROUP BY AGENCYID, ForCYMonth, SubmissionTypeID) MA 
			WHERE RI.AGENCYID = MA.AGENCYID AND RI.WEIGHT = MA.WEIGHT and MA.SubmissionTypeID=RI.SubmissionTypeID and MA.ForCYmonth=RI.ForCYmonth 
			)SU WHERE SU.SUBMISSIONID =SD.SUBMISSIONID)
			TT Group by formcellid,ForCYMonth, SubmissionTypeID
			) FD, TFORMCELL FM WHERE FM.FORMCELLID = FD.FORMCELLID 
			and Columnnumber IN('1')
			ORDER BY ROWNUMBER
			");
			
			if(location.Equals("0"))
				sql.Replace("$LO$", "");
			else
				sql.Replace("$LO$", " WHERE S.RegionId = " + location.ToString());
			
			sql.Replace("$CM$", endOnCYMonth.ToString());	
			sql.Replace("$SM$",stForCYmonth.ToString());
			sql.Replace("$EM$", endForCYmonth.ToString());
			
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}  

		//show data on pages
		private void ShowData425(string location, int stForCYmonth, int endForCYmonth, int endOnCYMonth, int preEndForCYMonth, int preEndOnCYmonth)
		{
			DataSet dspage,ds;
			DataTable table1;
            
			dspage = GetPage425(location,endForCYmonth);	
			table1 = dspage.Tables[0];	
			int count = table1.Rows.Count;			
						
			if(!location.Equals("0"))	//not US total
			{
				if(count ==0)	//no agency for report
				{
					SAWorksheet sheet;
					sheet = createOneSheet();
					sheet.Cells[1,9].Value = reportDate;
					sheet.Cells[2,9].Value = reportTime;
					
					
						if(Convert.ToInt32(location)>0) 
						{
							DataSet dRegion=GetRegion(location);
							sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(dRegion.Tables[0].Rows[0].ItemArray.GetValue(0))];
							sheet.Cells[6,2].Value = "REGIONAL TOTAL";
							sheet.Name = regionName[8+Convert.ToInt32(dRegion.Tables[0].Rows[0].ItemArray.GetValue(0))];
						}
						else if (Convert.ToInt32(location)<0)
						{
							sheet.Cells[2,1].Value = "REGION: " + regionName[8+Convert.ToInt32(location)];
							sheet.Cells[6,2].Value = "REGIONAL TOTAL";
							sheet.Name = regionName[8+Convert.ToInt32(location)];
						}
					if(totalSheetNumber>2)
					{
						sheet.Cells[7,2].Value = "There is no data.";
						for(int j = 0; j< 5; j++)	//clean page 
						{
							sheet.Cells[6+j,3].Value = null;
							sheet.Cells[6+j,4].Value = null;
						}
					}
					else 
					{
						sheet.Cells[7,2].Value = "There is no data for the selected criteria.";
						for(int j = 0; j< 5; j++)	//clean page 
						{
							sheet.Cells[6+j,3].Value = null;
							sheet.Cells[6+j,4].Value = null;
						}
					}
					ndata = true;										
					return;
				}
				else 
					ndata = false;
			} 
			
			if(location.Equals("0") && ndata==true)
			{
				SAWorksheet sheet;
				sheet = createOneSheet();
				
				// Report Header
				sheet.Cells[3,2].Value = FYHeader;
				sheet.Cells[1,9].Value = reportDate;
				sheet.Cells[2,9].Value = reportTime;
				sheet.Cells[2,1].Value = "NATIONAL";
				sheet.Cells[6,2].Value = "NATIONAL TOTAL";									
				sheet.Name = "US";
				DataSet dsre = GetReData425(location,stForCYmonth, endForCYmonth, endOnCYMonth);	//region or US total data
					
				DataTable table3 = dsre.Tables[0];
					
				DataView dv3 = table3.DefaultView;
				FormatData(sheet);										
				
				foreach (DataRowView row in dv3)	//loop starts here
				{
					string rw = row[0].ToString();
					double cellvalue = Convert.ToDouble(row[3]);													
					if (row[2].ToString().Equals("CLOSE"))
					{
						switch(rw.ToUpper())
						{
							case "10D": sheet.Cells[6+it,9].Value=cellvalue;
								break;
							case "10E": sheet.Cells[7+it,9].Value=cellvalue;
								break;
							case "10F": sheet.Cells[8+it,9].Value=cellvalue;
								break;
							case "10G": sheet.Cells[9+it,9].Value=cellvalue;
								break;
							case "10H": sheet.Cells[10+it,9].Value=cellvalue;
								break;
						}								
					}
					else 
					{
						string strQtr=(row[1].ToString().Substring(4,2));
						if (strQtr.Equals("12"))
						{
							switch(rw.ToUpper())
							{
								case "10D": sheet.Cells[6+it,5].Value=cellvalue;
									break;
								case "10E": sheet.Cells[7+it,5].Value=cellvalue;
									break;
								case "10F": sheet.Cells[8+it,5].Value=cellvalue;
									break;
								case "10G": sheet.Cells[9+it,5].Value=cellvalue;
									break;
								case "10H": sheet.Cells[10+it,5].Value=cellvalue;
									break;
							}
						}
						else if (strQtr.Equals("03"))
						{
							switch(rw.ToUpper())
							{
								case "10D": sheet.Cells[6+it,6].Value=cellvalue;
									break;
								case "10E": sheet.Cells[7+it,6].Value=cellvalue;
									break;
								case "10F": sheet.Cells[8+it,6].Value=cellvalue;
									break;
								case "10G": sheet.Cells[9+it,6].Value=cellvalue;
									break;
								case "10H": sheet.Cells[10+it,6].Value=cellvalue;
									break;
							}
						}
						else if (strQtr.Equals("06"))
						{
							switch(rw.ToUpper())
							{
								case "10D": sheet.Cells[6+it,7].Value=cellvalue;
									break;
								case "10E": sheet.Cells[7+it,7].Value=cellvalue;
									break;
								case "10F": sheet.Cells[8+it,7].Value=cellvalue;
									break;
								case "10G": sheet.Cells[9+it,7].Value=cellvalue;
									break;
								case "10H": sheet.Cells[10+it,7].Value=cellvalue;
									break;
							}
						}
						else if (strQtr.Equals("09"))
						{
							switch(rw.ToUpper())
							{
								case "10D": sheet.Cells[6+it,8].Value=cellvalue;
									break;
								case "10E": sheet.Cells[7+it,8].Value=cellvalue;
									break;
								case "10F": sheet.Cells[8+it,8].Value=cellvalue;
									break;
								case "10G": sheet.Cells[9+it,8].Value=cellvalue;
									break;
								case "10H": sheet.Cells[10+it,8].Value=cellvalue;
									break;
							}
						}
								 
					}
					                                         			
				}
                								
				it = 0;
						
			}
			if(!ndata)	//if there is data
			{
				SAWorksheet sheet;
				sheet = createOneSheet();
				ds = GetData425(location, stForCYmonth, endForCYmonth, endOnCYMonth);	//state data
				// Report Header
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
						sheet.Cells[6+it,1].Value = (string) table1.Rows[i].ItemArray.GetValue(0);		//agencyid						
						sheet.Cells[6+it,2].Value = (string) table1.Rows[i].ItemArray.GetValue(2);		//name
			             
						DataView dv = table2.DefaultView;

						FormatData(sheet);

						foreach (DataRowView row in dv)	//loop starts here
						{
							string rw = row[0].ToString();
							double cellvalue = Convert.ToDouble(row[1]);							
							if (row[7].ToString().Equals("CLOSE"))
							{
								switch(rw.ToUpper())
								{
									case "10D": sheet.Cells[6+it,9].Value=cellvalue;
										break;
									case "10E": sheet.Cells[7+it,9].Value=cellvalue;
										break;
									case "10F": sheet.Cells[8+it,9].Value=cellvalue;
										break;
									case "10G": sheet.Cells[9+it,9].Value=cellvalue;
										break;
									case "10H": sheet.Cells[10+it,9].Value=cellvalue;
										break;
								}								
							}
							else 
							{
								string strQtr=(row[6].ToString().Substring(4,2));
								if (strQtr.Equals("12"))
								{
									switch(rw.ToUpper())
									{
										case "10D": sheet.Cells[6+it,5].Value=cellvalue;
											break;
										case "10E": sheet.Cells[7+it,5].Value=cellvalue;
											break;
										case "10F": sheet.Cells[8+it,5].Value=cellvalue;
											break;
										case "10G": sheet.Cells[9+it,5].Value=cellvalue;
											break;
										case "10H": sheet.Cells[10+it,5].Value=cellvalue;
											break;
									}
								}
								else if (strQtr.Equals("03"))
								{
									switch(rw.ToUpper())
									{
										case "10D": sheet.Cells[6+it,6].Value=cellvalue;
											break;
										case "10E": sheet.Cells[7+it,6].Value=cellvalue;
											break;
										case "10F": sheet.Cells[8+it,6].Value=cellvalue;
											break;
										case "10G": sheet.Cells[9+it,6].Value=cellvalue;
											break;
										case "10H": sheet.Cells[10+it,6].Value=cellvalue;
											break;
									}
								}
								else if (strQtr.Equals("06"))
								{
									switch(rw.ToUpper())
									{
										case "10D": sheet.Cells[6+it,7].Value=cellvalue;
											break;
										case "10E": sheet.Cells[7+it,7].Value=cellvalue;
											break;
										case "10F": sheet.Cells[8+it,7].Value=cellvalue;
											break;
										case "10G": sheet.Cells[9+it,7].Value=cellvalue;
											break;
										case "10H": sheet.Cells[10+it,7].Value=cellvalue;
											break;
									}
								}
								else if (strQtr.Equals("09"))
								{
									switch(rw.ToUpper())
									{
										case "10D": sheet.Cells[6+it,8].Value=cellvalue;
											break;
										case "10E": sheet.Cells[7+it,8].Value=cellvalue;
											break;
										case "10F": sheet.Cells[8+it,8].Value=cellvalue;
											break;
										case "10G": sheet.Cells[9+it,8].Value=cellvalue;
											break;
										case "10H": sheet.Cells[10+it,8].Value=cellvalue;
											break;
									}
								}
								 
							}
																																									
													
						}						                         
						it =it + 6;		//next state												
					
					}

					if (Convert.ToInt32(location)> 0)
						location = (string) table1.Rows[0].ItemArray.GetValue(4).ToString();	//get regionid
				}//end of state loop
				
				
				dsre = GetReData425(location,stForCYmonth, endForCYmonth, endOnCYMonth);	//region or US total data
					
				DataTable table3 = dsre.Tables[0];
					
				DataView dv3 = table3.DefaultView;
				FormatData(sheet);										
				
				foreach (DataRowView row in dv3)	//loop starts here
				{
					string rw = row[0].ToString();
					double cellvalue = Convert.ToDouble(row[3]);													
					if (row[2].ToString().Equals("CLOSE"))
					{
						switch(rw.ToUpper())
						{
							case "10D": sheet.Cells[6+it,9].Value=cellvalue;
								break;
							case "10E": sheet.Cells[7+it,9].Value=cellvalue;
								break;
							case "10F": sheet.Cells[8+it,9].Value=cellvalue;
								break;
							case "10G": sheet.Cells[9+it,9].Value=cellvalue;
								break;
							case "10H": sheet.Cells[10+it,9].Value=cellvalue;
								break;
						}								
					}
					else 
					{
						string strQtr=(row[1].ToString().Substring(4,2));
						if (strQtr.Equals("12"))
						{
							switch(rw.ToUpper())
							{
								case "10D": sheet.Cells[6+it,5].Value=cellvalue;
									break;
								case "10E": sheet.Cells[7+it,5].Value=cellvalue;
									break;
								case "10F": sheet.Cells[8+it,5].Value=cellvalue;
									break;
								case "10G": sheet.Cells[9+it,5].Value=cellvalue;
									break;
								case "10H": sheet.Cells[10+it,5].Value=cellvalue;
									break;
							}
						}
						else if (strQtr.Equals("03"))
						{
							switch(rw.ToUpper())
							{
								case "10D": sheet.Cells[6+it,6].Value=cellvalue;
									break;
								case "10E": sheet.Cells[7+it,6].Value=cellvalue;
									break;
								case "10F": sheet.Cells[8+it,6].Value=cellvalue;
									break;
								case "10G": sheet.Cells[9+it,6].Value=cellvalue;
									break;
								case "10H": sheet.Cells[10+it,6].Value=cellvalue;
									break;
							}
						}
						else if (strQtr.Equals("06"))
						{
							switch(rw.ToUpper())
							{
								case "10D": sheet.Cells[6+it,7].Value=cellvalue;
									break;
								case "10E": sheet.Cells[7+it,7].Value=cellvalue;
									break;
								case "10F": sheet.Cells[8+it,7].Value=cellvalue;
									break;
								case "10G": sheet.Cells[9+it,7].Value=cellvalue;
									break;
								case "10H": sheet.Cells[10+it,7].Value=cellvalue;
									break;
							}
						}
						else if (strQtr.Equals("09"))
						{
							switch(rw.ToUpper())
							{
								case "10D": sheet.Cells[6+it,8].Value=cellvalue;
									break;
								case "10E": sheet.Cells[7+it,8].Value=cellvalue;
									break;
								case "10F": sheet.Cells[8+it,8].Value=cellvalue;
									break;
								case "10G": sheet.Cells[9+it,8].Value=cellvalue;
									break;
								case "10H": sheet.Cells[10+it,8].Value=cellvalue;
									break;
							}
						}
								 
					}
					                                         			
				}                				
					
				if(location.Equals("0"))	//US total
					sheet.Cells[6,2].Value = "NATIONAL TOTAL";									
				else
					sheet.Cells[6+it,2].Value = "REGIONAL TOTAL";
					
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
				for(int j = 0; j< 5; j++)	//copy cloum 4, 5
				{
					for(int r=1; r<10;r++)
					{
						sheet.Cells[6+it+j,r].Style = sheet.Cells[6+j,r].Style;
						sheet.Cells[6+it+j,r].Format = sheet.Cells[6+j,r].Format;
						if((r==3)||(r==4))
						{
							sheet.Cells[6+it+j,r].Value = sheet.Cells[6+j,r].Value;
						}
					}				
				}	
			}
		}

		
		protected override void GetTimeList() 
		{			
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			this.TimeList = timeIn[0].ToString();
			year = timeIn[0].Substring(0,4);
			int reportYear = Convert.ToInt32(year);
			forCYMonthStart=(reportYear-1)*100+10;
			switch (timeIn[0].Substring(4,2))
			{
				case "Q1":
					forCYMonthEnd = (reportYear-1)*100 + 12; 
					OnCYMonthEnd = (reportYear-1)*100 +12;					
					break;
				case "Q2":
					preforCYMonthEnd=(reportYear-1)*100+12;
					preOnCYMonthEnd=(reportYear-1)*100 +12;
					forCYMonthEnd = reportYear*100 + 3;	
					OnCYMonthEnd = reportYear*100 + 3;					
					break;
				case "Q3":
					preforCYMonthEnd=reportYear*100+3;
					preOnCYMonthEnd=reportYear*100 +3;
					forCYMonthEnd = reportYear*100 +6;	
					OnCYMonthEnd = reportYear*100 + 6;					
					break;
				case "Q4":		
					preforCYMonthEnd=reportYear*100+6;
					preOnCYMonthEnd=reportYear*100 +6;	
					forCYMonthEnd = reportYear*100+9;
					OnCYMonthEnd = reportYear*100+9;
					break;				
			}

		}

		protected override void GetLocationList() 
		{			
		}
		
	}
}

