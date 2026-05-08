/*
 *292A Summary Report
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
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


	public class NdbFDDR2 : NdbReport 
	{
		string year;
		string FYHeader;
		string reportDate, reportTime;
		protected int sheetNumber;
		protected int cyMonthStart;
		protected int cyMonthEnd;	
		int data=0;
		

		
		
		protected decimal totalDollars=0;	

		protected decimal totalCaseValue=0;

		protected decimal totalSumPeoples=0;
		protected decimal totalSumPounds=0;
		protected decimal totalSumDollars=0;

		int summaryRow=12;
        

		private string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST", "SOUTHWEST", "MOUNTAIN", "WESTERN"};
		private string[] sheetName={"NERO","MARO", "SERO","MWRO","SWRO","MPRO","WRO"}; 
		public NdbFDDR2() 
		{
			this.ReportName = "FDDR2";
		}
		
		public override SAExcelApplication GenerateWorkBook() 
		{
		
			
				
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FDDR2.xlsx", false);
		
			
			string location = this.LocationIn.Split(new Char[]{','})[0];
			reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
			
			
			/******************************************
				 ALL - include States, Regions, and US
				*******************************************/
			//
			// Loop through each individual states 
			//
			if(location.Equals("X")) 
			{
				for (int state = 1; state < 55; state++)
				{					
					ShowData(location,state,cyMonthStart, cyMonthEnd);			
				}
			}
			else if (Convert.ToInt32(location)<0)
			{
				DataSet dState=GetState(location);
				for(int i=0; i<dState.Tables[0].Rows.Count;i++)
				{
					ShowData(location,Convert.ToInt32(dState.Tables[0].Rows[i].ItemArray.GetValue(0)),cyMonthStart,cyMonthEnd);
				}

			}
		
			//choose location criteria "All" 
			//set Summary Report sheet name as "US"
			//set report date/time, header and location in the worksheet
			if(location.Equals("X"))
			{
				SAWorksheet sheet;
				sheet=xlApp.Worksheets[1];								
				sheet.Cells[7,2].Value="ALL";
				sheet.Cells[6,2].Value=FYHeader;
				sheet.Cells[2,7].Value = reportDate;
				sheet.Cells[3,7].Value = reportTime;
                sheet.Name="US";

			}
				//choose location criteria "Region" 
				//set Summary Report sheet name as the region Name
				//set report date/time, header and location in the worksheet
			else if (Convert.ToInt32(location)<0)
			{
				SAWorksheet sheet;
				sheet=xlApp.Worksheets[1];							
				sheet.Cells[7,2].Value=sheetName[8+Convert.ToInt32(location)];
				sheet.Cells[6,2].Value=FYHeader;
				sheet.Cells[2,7].Value = reportDate;
				sheet.Cells[3,7].Value = reportTime;
                sheet.Name=sheetName[8+Convert.ToInt32(location)];
			}				
			if(data==0)
			{
			
				SAWorksheet sheet;
				sheet = xlApp.Worksheets[1];	
				sheet.Cells[12,3].Value ="There is no data for the selected criteria";
				sheet.Cells[12,3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;	
				sheet.Cells[12,3].Format.Font.Bold=1;								 
				sheet.Cells[12,3].Format.Font.Color=255;
			}
           
			else
			{
				//choose location criteria "All" 
				if(location.Equals("X"))
				{
					//If summaryRow>9, it means we have to add additional line for summary of 
					// # PEOPLE SERVED, # OF POUNDS, TOTAL DOLLARS
					SAWorksheet sheet;
					sheet=xlApp.Worksheets[1];
					if(this.TimeList.Length==4)
					{
						sheet.Cells[6,1].Value="Fiscal Year:";
					}
					else 
					{
						sheet.Cells[6,1].Value="Month:";
					}
					sheet.Cells[summaryRow,4].Format.Font.Bold=1;
					sheet.Cells[summaryRow,4].Format.HorizontalAlignment=SACellHorizontalAlignment.sahaRight;
					sheet.Cells[summaryRow,4].Value="GRANT TOTALS";
						
					
					//# PEOPLE SERVED
					sheet.Cells[summaryRow,5].Format= sheet.Cells[8,5].Format;
					//# OF POUNDS
					sheet.Cells[summaryRow,6].Format= sheet.Cells[8,6].Format;
					//DOLLARS
					sheet.Cells[summaryRow,7].Format= sheet.Cells[8,7].Format;
				
					for (int col=5;col<8;col++)
					{
						sheet.Cells[summaryRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft,SABorderLineStyle.sadgThin);
						sheet.Cells[summaryRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight,SABorderLineStyle.sadgThin);
						sheet.Cells[summaryRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop,SABorderLineStyle.sadgThin);						
						sheet.Cells[summaryRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgThin);											
						sheet.Cells[summaryRow,col].Format.Font.Bold=1;   
					}
					// value of # POEPLE SERVED
					sheet.Cells[summaryRow,5].Value=totalSumPeoples;
					// value of # OF POUNDS
					sheet.Cells[summaryRow,6].Value=totalSumPounds;
					// value of TOTAL DOLLARS
					sheet.Cells[summaryRow,7].Value=totalSumDollars;												

																   
					
				}
					//choose location criteria "Region" 
				else if (Convert.ToInt32(location)<0)
				{
					// it means we have to add additional line for summary of 
					// # PEOPLE SERVED, # OF POUNDS, TOTAL DOLLARS
					
					SAWorksheet sheet;
					sheet=xlApp.Worksheets[1];

					if(this.TimeList.Length==4)
					{
						sheet.Cells[6,1].Value="Fiscal Year:";
					}
					else 
					{
						sheet.Cells[6,1].Value="Month:";
					}
					sheet.Cells[summaryRow,4].Value="GRANT TOTALS";
					sheet.Cells[summaryRow,4].Format.Font.Bold=1;
					sheet.Cells[summaryRow,4].Format.HorizontalAlignment=SACellHorizontalAlignment.sahaRight;					
					//# PEOPLE SERVED
					sheet.Cells[summaryRow,5].Format= sheet.Cells[8,5].Format;
					//# OF POUNDS
					sheet.Cells[summaryRow,6].Format= sheet.Cells[8,6].Format;
					//DOLLARS
					sheet.Cells[summaryRow,7].Format= sheet.Cells[8,7].Format;
						
					for (int col=5;col<8;col++)
					{
						sheet.Cells[summaryRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft,SABorderLineStyle.sadgThin);
						sheet.Cells[summaryRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight,SABorderLineStyle.sadgThin);
						sheet.Cells[summaryRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop,SABorderLineStyle.sadgThin);						
						sheet.Cells[summaryRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgThin);											
                        sheet.Cells[summaryRow,col].Format.Font.Bold=1;   
					}

					// value of # POEPLE SERVED
					sheet.Cells[summaryRow,5].Value=totalSumPeoples;
					// value of # OF POUNDS
					sheet.Cells[summaryRow,6].Value=totalSumPounds;
					// value of TOTAL DOLLARS
					sheet.Cells[summaryRow,7].Value=totalSumDollars;
																								
                     					
				}

			} 
			         
			return xlApp;
		}

		
		//get the state name based on StateID  
		private DataSet GetState(string location)
		{
			StringBuilder sql=new StringBuilder(@" 
                                                select stateid
                                                from TState 
                                                where RegionID=$LOCATION$ order by stateid");
			sql.Replace("$LOCATION$",location);
			DataSet ds=SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString,CommandType.Text,sql.ToString());
			return ds;
		}
	
		// Retrieves count of results; cymonth is determined by the end date of the Benefit Period
		private DataSet GetPage(string location, int state, int cyMonthStart,int cyMonthEnd) 
		{
			StringBuilder sql = new StringBuilder(@" 

			If exists(Select  1 from tempdb..sysobjects where name='#TBenefitDate')
			drop table #TBenefitDate

			Create Table #TBenefitDate(SubmissionId decimal(14,0),BDate Varchar(6),OnCyMonth int) 

			Insert into #TBenefitDate(SubmissionId,BDate,OnCyMonth) 
			SELECT S. SubmissionId, Substring(SDR.cellvalue,7,4)+substring(SDR.cellvalue,1,2), S.OnCyMonth
			FROM Tsubmission292A S, TsubmissionDataText292A SDR,  Tformcell FC, TAgency A, TState ST, Tregion R
			Where 
			s.submissionId = sdr.submissionID 
			AND st.regionid= r.regionid 
			AND A.stateid= ST.stateid 
			AND A.StateID = $STATEID$
			AND sdr.formcellID = fc.formcellID 
			AND s.formId=fc.formID
			AND sdr.formid =fc.formID
			AND A.AgencyId=S.AgencyId
			And FC.Rownumber= Substring(fc.formcellid,13,2)+'9' 
			and FC.columnnumber='2'
			

			SELECT Distinct A.AgencyId,  S.NAME STATE, A.NAME, S.Shortname, S.REGIONID , Substring(fc.formcellid,13,1)Page,SB.SubmissionId,sb.revision
			FROM TAgency A, TState S, TSubmission292A SB,TSubmissionDataText292A TSD, Tformcell fc,#TBenefitDate bd
			WHERE A.StateID = S.StateID
			AND bd.SubmissionId = sb.SubmissionId
			AND SB.submissionId = TSD.submissionId
			AND fc.formcellid = tsd.formcellid
			AND sb.revision = (Select MAX(revision)as Revision
			From TSubmission292A S
			Where S.OnCYMonth= BD.OnCyMonth
			And s.agencyId = A.agencyId		
			group by S.OnCyMonth)
			$LOC$
			AND A.StateID = $STATEID$
			AND sb.formId=fc.formID
			AND A.agencyID = SB.agencyID
			AND bd.BDate $CYMONTH$
			Order by A.AgencyID,SB.SubmissionId, Page 
			");	

			sql.Replace("$CYMONTH$", " BETWEEN "+cyMonthStart.ToString()+" AND " +cyMonthEnd.ToString()); 
			sql.Replace("$STATEID$",state.ToString());
			
			if(location=="X")
				sql.Replace("$LOC$", "");
			else
				if(Convert.ToInt32(location)<0)
				sql.Replace("$LOC$"," AND S.RegionId =" +location);
			else
				sql.Replace("$LOC$"," AND S.StateId =" +location);
			
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		} 
		   				
		//Get Data from TSubmissionData292 and TSubmssionDataText292A
		//We will include lists Disaster Date, Period of Issurance to Disaster Relief Recipient From/Through,
		//Total# Persons, Total Dollars, Total Pounds, Remarks, Disaster Name, Disaster Type, Secondary Disaster Type
		//Name of Issueing Agency
		private DataSet GetGrandTotal(string location, string agency, int cyMonthStart, int cyMonthEnd, int p,string submissionId)
		{
			StringBuilder sql = new StringBuilder(@"
                   SELECT  SubString(FC.formcellid,15,len(FC.Formcellid)-13) Row,Convert(varchar,SD.cellvalue), ST.StateId,  A.AgencyId, A.State, A.shortname,S.Note,s.SubmissionId
                   FROM Tsubmission292A S, TsubmissionData292A SD, Tformcell FC, TAgency A, TState ST, Tregion R
                   Where 
                   s.submissionId = sd.submissionID 
                   AND st.regionid= r.regionid 
                   AND A.stateid= ST.stateid 
                   AND s.submissionId = $SUB$
                   AND sd.formcellID = fc.formcellID 
                   AND Substring(FC.formcellid,13,1) =$FCID$
                   AND s.formId=fc.formID
                   AND sd.formid =fc.formID
                   AND A.AgencyId=S.AgencyId
                   UNION ALL

                   SELECT SubString(FC.formcellid,15,len(FC.Formcellid)-13) Row,SDR.cellvalue, ST.StateId,  A.AgencyId, A.State, A.shortname,S.Note,s.SubmissionId
                   FROM Tsubmission292A S, TsubmissionDataText292A SDR,  Tformcell FC, TAgency A, TState ST, Tregion R
                   Where 
                   s.submissionId = sdr.submissionID 
                   AND st.regionid= r.regionid 
                   AND A.stateid= ST.stateid 
                   AND s.submissionId =$SUB$ 
                   AND sdr.formcellID = fc.formcellID 
                   AND Substring(FC.formcellid,13,1) = $FCID$
                   AND s.formId=fc.formID
                   AND sdr.formid =fc.formID
                   AND A.AgencyId=S.AgencyId
                   ORDER BY A.AgencyId,S.SubmissionId,ROW
                    ");
			sql.Replace("$FCID$","'"+p+"'");
			sql.Replace("$SUB$","'"+submissionId+"'");
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;

		}
		
	
		//show data on pages
		private void ShowData(string location,int state, int cymonthStart, int cymonthEnd)
		{

			DataSet dspage, dsTotal;
			string pageS,agency,submissionId;
			int p=0;
			//get submissions for selected criterias
			dspage = GetPage(location, state,cyMonthStart,cyMonthEnd);//layout data 
			DataTable table1 = dspage.Tables[0];	
					
			int count = table1.Rows.Count;
					
			if(count>0)
			{
				data++;				
				string strState= table1.Rows[0].ItemArray.GetValue(3).ToString();
										
				for( int i =0; i < count; i++)		//loop each submission
				{						
					
					//get page number of the submission 
					pageS=table1.Rows[i].ItemArray.GetValue(5).ToString();
					p =Convert.ToInt32(pageS); 
					//Get SubmissionId			
					submissionId=table1.Rows[i].ItemArray.GetValue(6).ToString();
					//get AgencyID
					agency =table1.Rows[i].ItemArray.GetValue(0).ToString();													

					//Get the Grant Total of Benefits Issued 
					dsTotal = GetGrandTotal(location, agency, cymonthStart, cymonthEnd,p,submissionId);
					DataTable table2 = dsTotal.Tables[0];
																													
					DataView dv = table2.DefaultView;
																										
					//if location criteria is "ALL"
					// we will get the data for Summary Report 
					if(location.Equals("X"))
					{												
						//map data into sheet
						SAWorksheet Summarysheet;
						Summarysheet= xlApp.Worksheets[1];		
						foreach(DataRowView row in dv)	//loop starts here
						{
							string rw = row[0].ToString();
							string cellvalue = row[1].ToString();																				
							MapSummaryData(rw,cellvalue,Summarysheet,p);                                
						}
						FormatSummaryData(Summarysheet);								
						Summarysheet.Cells[summaryRow,4].Value = strState;																	
						summaryRow=summaryRow+1;
					}
						//if location criteria is "Region"
						// we will get the data for Summary Report 
					else if (Convert.ToInt32(location)<0)
					{						
						SAWorksheet Summarysheet;
						Summarysheet= xlApp.Worksheets[1];	
						//map data into sheet
						foreach (DataRowView row in dv)	//loop starts here
						{
							string rw = row[0].ToString();
							string cellvalue = row[1].ToString();																						
							MapSummaryData(rw,cellvalue,Summarysheet,p);								
						}
						FormatSummaryData(Summarysheet);
						Summarysheet.Cells[summaryRow,4].Value = strState;
						summaryRow=summaryRow+1;
					}
								
				}
														
			}
						
		
		}//end of void

		/*
		 * Map the data in the formcell to output excel file
		 */
		protected void MapSummaryData(string rw, string cellvalue,SAWorksheet sheet,int p)
		{
			// Map Data			
			switch(rw)
			{	

					//get Disaster Name
					//Row Number is P_1
					//formcellid format:292A.version.P_1.2
				case "1.2":
					sheet.Cells[summaryRow,2].Value=cellvalue;
					break;

					//get Disaster Date
					//Row Number is P_4
					//formcellid format:292A.version.P_4.1

				case "4.1":
					sheet.Cells[summaryRow,1].Value=cellvalue;
					break;

					//get Total People
					//Row Number is P_5.2T
					//formcellid format:292A.version.P_5.2T
				case "5.2T":
                    sheet.Cells[summaryRow, 5].Value = Convert.ToDecimal(cellvalue);
					totalSumPeoples=totalSumPeoples+ Convert.ToDecimal(cellvalue); 
					break;

					//get Disaster Type 
					//Row Number is P_7B.1
					//formcellid format:292A.version.P_7B.1
				case "7B.1":
					if (Convert.ToDouble(cellvalue)==1.0000)
					{
						sheet.Cells[summaryRow,3].Value="Flood";
					}
					else if (Convert.ToDouble(cellvalue)==2.0000)
					{
						sheet.Cells[summaryRow,3].Value="Hurricane";
					}
					else if (Convert.ToDouble(cellvalue)==3.0000)
					{
						sheet.Cells[summaryRow,3].Value="Tornado";
					}
					else if (Convert.ToDouble(cellvalue)==4.0000)
					{
						sheet.Cells[summaryRow,3].Value="Earthquake";
					}
					else if (Convert.ToDouble(cellvalue)==9.0000)
					{
						sheet.Cells[summaryRow,3].Value="Other";
					}
					break;
		
					//get detail Disaster Type for Disaster Type "Other"
					//Row Number is P_7B.2
					//formcellid format:292A.version.P_7B.2
				case "7B.2":
					sheet.Cells[summaryRow,3].Value="Other - " +cellvalue;
					break;
					//get Total Pounds 
					//Row Number is P_10.6T
					//formcellid format: 292A.version.P_10.6T
				case "10.6T":
                    sheet.Cells[summaryRow, 6].Value = Convert.ToDecimal(cellvalue);
					totalSumPounds=totalSumPounds+Convert.ToDecimal(cellvalue);					
					break;

					//get Total Dollars
					//Row Number is P_10.7T
					//formcellid format: 292A.version.P_10.7T
				case "10.7T":
                    sheet.Cells[summaryRow, 7].Value = Convert.ToDecimal(cellvalue);
					totalSumDollars=totalSumDollars+Convert.ToDecimal(cellvalue);										
					break;	
			
			}				

		}
		/*
		 *Format the Summary Report format 
		 */
		protected void FormatSummaryData(SAWorksheet sheet)
		{

			for(int col=1;col<8;col++)
			{				
				sheet.Cells[summaryRow,col].Format= sheet.Cells[8,col].Format;
				sheet.Cells[summaryRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop,SABorderLineStyle.sadgThin);						
				sheet.Cells[summaryRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgThin);						
				sheet.Cells[summaryRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft,SABorderLineStyle.sadgThin);
				sheet.Cells[summaryRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight,SABorderLineStyle.sadgThin);						
			}
			
		}
		
		

		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			this.TimeList = timeIn[0].ToString();
			if (this.TimeList.Length==6)
			{
								
				cyMonthStart=Convert.ToInt32(this.TimeList);
				cyMonthEnd=Convert.ToInt32(this.TimeList);
				switch(timeIn[0].Substring(4,2))
				{
					case "10":
						year = Convert.ToString(Convert.ToInt32(timeIn[0].Substring(0,4))+1);
						FYHeader = "FY" + year + " Oct" ;
						break;
					case "11":
						year = Convert.ToString(Convert.ToInt32(timeIn[0].Substring(0,4))+1);
						FYHeader = "FY" + year + " Nov" ;
						break;
					case "12":
						year = Convert.ToString(Convert.ToInt32(timeIn[0].Substring(0,4))+1);
						FYHeader = "FY " + year + " Dec" ;
						break;
					case "01":
						year = timeIn[0].Substring(0,4);
						FYHeader = "FY " + year + " Jan" ;
						break;
					case "02":
						year = timeIn[0].Substring(0,4);
						FYHeader = "FY " + year + " Feb" ;
						break;
					case "03":
						year = timeIn[0].Substring(0,4);
						FYHeader = "FY " + year + " Mar" ;
						break;
					case "04":
						year = timeIn[0].Substring(0,4);
						FYHeader = "FY " + year + " Apr" ;
						break;
					case "05":
						year = timeIn[0].Substring(0,4);
						FYHeader = "FY " + year + " May" ;
						break;
					case "06":
						year = timeIn[0].Substring(0,4);
						FYHeader = "FY " + year + " Jun" ;
						break;
					case "07":
						year = timeIn[0].Substring(0,4);
						FYHeader = "FY " + year + " Jul" ;
						break;
					case "08":
						year = timeIn[0].Substring(0,4);
						FYHeader = "FY " + year + " Aug" ;
						break;
					case "09":
						year = timeIn[0].Substring(0,4);
						FYHeader = "FY " + year + " Sept" ;
						break;
					
				}

			}
			else 
			{
				
				year=this.TimeList;
				FYHeader = "FY " + year ;
				string cyStart = (Convert.ToInt32(year)-1) +"10";
				cyMonthStart = Convert.ToInt32(cyStart);
				string cyEnd = year + "09";
				cyMonthEnd = Convert.ToInt32(cyEnd);
			}
		}
		

		protected override void GetLocationList()
		{
		}

	}
}