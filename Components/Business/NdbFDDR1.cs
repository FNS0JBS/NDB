/*
 *292A Event Report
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


	public class NdbFDDR1 : NdbReport 
	{
		string year;
		string FYHeader;
		string reportDate, reportTime;
		int listCounty=0; //Count of rows in Ln5 
		int listC = 0; //count of rows in ln10
		

		//numL1 is the list of Total # Persons in the first tables
		//numL2 is the list of  D.O.Number in the second tables 
		//numL3 is the list of # of Cases  in the second tables 
		//numL4 is the list of Case Weight in the second tables 
		//numL5 is the list of Case Value  in the second tables 
		//numL6 is the list of Total Pounds in the second tables 
		//numL7 is the list of Total Value  in the second tables 

		int numL1=0,numL2=0,numL3=0,numL4=0,numL5=0,numL6=0,numL7=0; //numbers count; each variable corresponds to a column under row 10
		string benefitFrom="";
		string strAgencyName="";
		string strOtherAgencyName="";
		string strSecDisasterName="";
		string strSecOtherDisaster="";
		
		
		protected int sheetNumber;
		protected int cyMonthStart;
		protected int cyMonthEnd;	
		int data=0;
		int it = 0;		//step count
		int sRows = 20; //first 21 static rows		
		int tot2=0; // second total rows
		int space1 = 3; //space between two tables
		int title2 = 2; // rows for title of second table
		int totRemark=2;//seperate between Remarks and Total

		
		
		protected decimal totalDollars=0;	

		protected decimal totalCaseValue=0;

		protected decimal totalSumPeoples=0;
		protected decimal totalSumPounds=0;
		protected decimal totalSumDollars=0;

		int summaryRow=12;
        

		private string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST", "SOUTHWEST", "MOUNTAIN", "WESTERN"};
		private string[] sheetName={"NERO","MARO", "SERO","MWRO","SWRO","MPRO","WRO"}; 
		public NdbFDDR1() 
		{
			this.ReportName = "FDDR1";
		}
		
		public override SAExcelApplication GenerateWorkBook() 
		{
		
			
				
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FDDR1.xlsx", false);
		
			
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
			else if (Convert.ToInt32(location)>0)
			{
				ShowData(location,Convert.ToInt32(location),cyMonthStart,cyMonthEnd);
			}
			//choose location criteria "All" 
			//set Summary Report sheet name as "US"
			//set report date/time, header and location in the worksheet
			if(location.Equals("X"))
			{
				SAWorksheet sheet;
				sheet=xlApp.Worksheets[2];								
				sheet.Cells[7,2].Value="ALL";
				sheet.Cells[6,2].Value=FYHeader;
				sheet.Cells[2,7].Value = reportDate;
				sheet.Cells[3,7].Value = reportTime;

			}
				//choose location criteria "Region" 
				//set Summary Report sheet name as the region Name
				//set report date/time, header and location in the worksheet
			else if (Convert.ToInt32(location)<0)
			{
				SAWorksheet sheet;
				sheet=xlApp.Worksheets[2];							
				sheet.Cells[7,2].Value=sheetName[8+Convert.ToInt32(location)];
				sheet.Cells[6,2].Value=FYHeader;
				sheet.Cells[2,7].Value = reportDate;
				sheet.Cells[3,7].Value = reportTime;
			}
				//choose location criteria "State"
				//Hide the summary report sheet
			else if (Convert.ToInt32(location)>0)
			{
				SAWorksheet sheet;
				sheet=xlApp.Worksheets[2];
				sheet.Visible=SAXlSheetVisibility.saxlSheetVeryHidden;	
			}


			if(data==0)
			{
			
				SAWorksheet sheet;
				sheet = createOneSheet();
				sheet.Cells[21,4].Value ="There is no data for the selected criteria";
				sheet.Cells[21,4].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
				sheet.Cells[21,4].Format.Font.Bold=1;
				sheet.Cells[21,4].Format.Font.Color=255;
				sheet.Name = "No Data";
				for(int row = 25; row<28; row++)
					for(int col =1;col<12; col++)
						sheet.Cells[row,col].Value="";
				xlApp.Worksheets[2].Visible=SAXlSheetVisibility.saxlSheetVeryHidden;
				
			 
			}
           
			else
			{
				//choose location criteria "All" 
				if(location.Equals("X"))
				{
					//If summaryRow>9, it means we have to add additional line for summary of 
					// # PEOPLE SERVED, # OF POUNDS, TOTAL DOLLARS
					    SAWorksheet sheet;
						sheet=xlApp.Worksheets[2];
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
					sheet.Visible=SAXlSheetVisibility.saxlSheetVeryHidden;
					SAWorksheet sheetUS;					
					sheetUS=sheet.Copy();							
					sheetUS.Visible = SAXlSheetVisibility.saxlSheetVisible;
					sheetUS.Name="US";											   
					
				}
					//choose location criteria "Region" 
				else if (Convert.ToInt32(location)<0)
				{
					// it means we have to add additional line for summary of 
					// # PEOPLE SERVED, # OF POUNDS, TOTAL DOLLARS
					
						SAWorksheet sheet;
						sheet=xlApp.Worksheets[2];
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
								
					sheet.Visible=SAXlSheetVisibility.saxlSheetVeryHidden;
					SAWorksheet sheetUS;					
					sheetUS=sheet.Copy();							
					sheetUS.Visible=SAXlSheetVisibility.saxlSheetVisible;						
					sheetUS.Name=sheetName[8+Convert.ToInt32(location)];
                     					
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


		// gets data from TsubmissionDataRow292A and TsubmissionDataTextRow292A
		// We will include lists of County and Total Persons.
		private DataSet GetCountyData( string location, string agency, int cyMonthStart, int cyMonthEnd, int p,string submissionId)
		{			
			StringBuilder sql = new StringBuilder(@"
			
			SELECT Right(FC.Formcellid,3) as row,convert(varchar,SDR.cellvalue), R.regionId,  A.AgencyId, A.State, A.shortname,S.Note, sdr.rowidentifier,s.SubmissionId
			FROM Tsubmission292A S, TsubmissionDataRow292A SDR,  Tformcell FC, TAgency A, TState ST, Tregion R
			Where 
			s.submissionId = sdr.submissionID 
			AND s.submissionId = $SUB$
			AND st.regionid= r.regionid 
			AND A.stateid= ST.stateid 
			AND Substring(FC.formcellid,13,1) = $FCID$
            And (Right(FC.Formcellid,3)='5.1' or Right(FC.Formcellid,3)='5.2')
			AND sdr.formcellID = fc.formcellID 
			AND s.formId=fc.formID
			AND sdr.formid =fc.formID
			AND A.AgencyId=S.AgencyId


			UNION ALL

			SELECT  Right(FC.Formcellid,3) as row,SDT.cellvalue, R.regionId,  A.AgencyId, A.State, A.shortname,S.Note,sdt.rowidentifier,s.SubmissionId
			FROM Tsubmission292A S, TsubmissionDataTextRow292A SDT,  Tformcell FC, TAgency A, TState ST, Tregion R
			Where 
			s.submissionId = sdt.submissionID 
			AND s.submissionId = $SUB$
			AND st.regionid= r.regionid 
			AND A.stateid= ST.stateid 
			AND Substring(FC.formcellid,13,1)=$FCID$
            And (Right(FC.Formcellid,3)='5.1' or Right(FC.Formcellid,3)='5.2')
			AND sdt.formcellID = fc.formcellID 
			AND s.formId=fc.formID
			AND sdt.formid =fc.formID
			AND A.AgencyId=S.AgencyId			
			ORDER BY A.AgencyId,S.SubmissionId,Row,sdr.rowidentifier

			");	
			
			sql.Replace("$SUB$","'"+submissionId+"'");		
			sql.Replace("$FCID$","'"+p+"'");
			
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}    
   

		// gets data from TsubmissionDataText292B and TsubmissionDataTextRow292B
		// We will include lists of Commodity Code & Description, D.O.Number, # of Cases, Case Weight, Case Value,
		// Total Pounds, total Value, and exclude County and Total Persons.
		private DataSet GetData( string location, string agency, int cyMonthStart, int cyMonthEnd, int p,string submissionId)
		{			
			StringBuilder sql = new StringBuilder(@"
									
			SELECT (''+Right(FC.Rownumber,2)+Right(FC.formcellid,1)) Row,convert(varchar,SDR.cellvalue), R.regionId,  A.AgencyId, A.State, A.shortname,S.Note, sdr.rowidentifier,s.SubmissionId
			FROM Tsubmission292A S, TsubmissionDataRow292A SDR,  Tformcell FC, TAgency A, TState ST, Tregion R
			Where 
			s.submissionId = sdr.submissionID 
			AND s.submissionId = $SUB$
			AND st.regionid= r.regionid 
			AND A.stateid= ST.stateid 
			AND Substring(FC.formcellid,13,1) = $FCID$
            And (Right(FC.Formcellid,3)<>'5.1' and Right(FC.Formcellid,3)<>'5.2')
			AND sdr.formcellID = fc.formcellID 
			AND s.formId=fc.formID
			AND sdr.formid =fc.formID
			AND A.AgencyId=S.AgencyId


			UNION ALL

			SELECT  (''+Right(FC.Rownumber,2)+Right(FC.formcellid,1)) Row,convert(varchar,SDT.cellvalue), R.regionId,  A.AgencyId, A.State, A.shortname,S.Note,sdt.rowidentifier,s.SubmissionId
			FROM Tsubmission292A S, TsubmissionDataTextRow292A SDT,  Tformcell FC, TAgency A, TState ST, Tregion R
			Where 
			s.submissionId = sdt.submissionID 
			AND s.submissionId = $SUB$
			AND st.regionid= r.regionid 
			AND A.stateid= ST.stateid 
			AND Substring(FC.formcellid,13,1)=$FCID$
            And (Right(FC.Formcellid,3)<>'5.1' and Right(FC.Formcellid,3)<>'5.2')
			AND sdt.formcellID = fc.formcellID 
			AND s.formId=fc.formID
			AND sdt.formid =fc.formID
			AND A.AgencyId=S.AgencyId	
			AND SDT.FormCellId NOT LIKE '292A.%.%_10.1%'
	
			UNION ALL
		
			SELECT  '101' Row, SDT.cellvalue + ' ' + SDT2.CellValue, R.regionId,  A.AgencyId, 
			A.State, A.shortname,S.Note,sdt.rowidentifier,s.SubmissionId
			FROM Tsubmission292A S
			INNER JOIN TsubmissionDataTextRow292A SDT ON S.submissionId = SDT.submissionID 
			INNER JOIN TsubmissionDataTextRow292A SDT2 ON S.submissionId = SDT2.submissionID 
			INNER JOIN Tformcell FC ON SDT.formcellID = FC.formcellID AND S.formId=FC.formID AND SDT.formid =FC.formID
			INNER JOIN TAgency A ON A.AgencyId=S.AgencyId
			INNER JOIN TState ST ON A.stateid= ST.stateid 
			INNER JOIN Tregion R ON st.regionid= r.regionid 
			Where S.submissionId = $SUB$ AND SDT.FormCellId LIKE '292A.%.%_10.1'
			AND SDT2.FormCellId LIKE '292A.%.%_10.1a'  
			AND SDT.RowIdentifier = SDT2.RowIdentifier
			AND Substring(SDT.formcellid,13,1)=$FCID$ AND Substring(SDT2.formcellid,13,1)=$FCID$
		
			ORDER BY A.AgencyId,S.SubmissionId,Row,sdr.rowidentifier

			");	
			
			sql.Replace("$SUB$","'"+submissionId+"'");
			//p is page number 
			sql.Replace("$FCID$","'"+p+"'");
			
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

			DataSet dspage,ds,dslist,dsTotal;
			string pageS,agency,submissionId;
			int p=0;
			//get submissions for selected criterias
			dspage = GetPage(location, state,cyMonthStart,cyMonthEnd);//layout data 
			DataTable table1 = dspage.Tables[0];	
					
			int count = table1.Rows.Count;
			int listCP=0;		
			if(count>0)
			{
				data++;

				SAWorksheet sheet;
				sheet = createOneSheet();
					
				// Report Header
				sheet.Cells[4,3].Value = FYHeader;
				sheet.Cells[2,7].Value = reportDate;
				sheet.Cells[3,7].Value = reportTime;
						
				sheet.Cells[5,2].Value = sheetName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];

				sheet.Cells[6,2].Value = table1.Rows[0].ItemArray.GetValue(3).ToString();
				sheet.Name = table1.Rows[0].ItemArray.GetValue(1).ToString();
				string strState= table1.Rows[0].ItemArray.GetValue(3).ToString();
				 listCP = 0;					
				for( int i =0; i < count; i++)		//loop each submission
				{						
					listC = 0; //list count of Commodity Distribution Detail
					listCounty=0;//List Count of County
					tot2=0;

                    //numL2 is the list of  D.O.Number 
					//numL3 is the list of # of Cases
					//numL4 is the list of Case Weight
					//numL5 is the list of Case Value 
					//numL6 is the list of Total Pounds
					//numL7 is the list of Total Value 
					numL2=0;numL3=0;numL4=0;numL5=0;numL6=0;numL7=0; //numbers count; each variable corresponds to a column under row 11
					numL1=0;
					benefitFrom=""; 
					strAgencyName="";
					strSecDisasterName="";
					strSecOtherDisaster="";
					strOtherAgencyName="";
								
					//get page number of the submission 
					pageS=table1.Rows[i].ItemArray.GetValue(5).ToString();
					p =Convert.ToInt32(pageS); 
					//Get SubmissionId			
					submissionId=table1.Rows[i].ItemArray.GetValue(6).ToString();
					//get AgencyID
					agency =table1.Rows[i].ItemArray.GetValue(0).ToString();
								
					//get County data 
					ds =GetCountyData(location, agency,cymonthStart,cymonthEnd,p,submissionId);
					DataTable table2 = ds.Tables[0];						

					//Get the Commodity Distribution Detail data
					dslist = GetData(location, agency,cymonthStart,cymonthEnd,p,submissionId);	
					DataTable table3 = dslist.Tables[0];

					//Get the Grant Total of Benefits Issued 
                    dsTotal = GetGrandTotal(location, agency, cymonthStart, cymonthEnd,p,submissionId);
					DataTable table4 = dsTotal.Tables[0];
																			
					//map headers into sheet
					
					sheet.Cells[8+it,4].Value = table1.Rows[i].ItemArray.GetValue(0).ToString() +"      "+ table1.Rows[i].ItemArray.GetValue(2).ToString();//agency ID		
							

					DataView dv = table2.DefaultView;
					DataView dv2 = table3.DefaultView;
					DataView dv3 = table4.DefaultView;
							

					//map data into sheet
					foreach (DataRowView row in dv)	//loop starts here
					{
						string rw = row[0].ToString();
						string cellvalue = row[1].ToString();						
						MapData(rw,cellvalue,sheet,p);
								
	
					}

					foreach (DataRowView row in dv2)	//loop starts here
					{
						string rw = row[0].ToString();
						string cellvalue = row[1].ToString();	
						MapData(rw,cellvalue,sheet,p);
					}

							
					foreach(DataRowView row in dv3)
					{
						string rw = row[0].ToString();
						string cellvalue = row[1].ToString();	
						MapData(rw,cellvalue,sheet,p);
					}
						
					//dynamic expand lines when AgencyName is longer 1 line can hold
					string AgencyNameContents = (strAgencyName+ strOtherAgencyName).Replace("\r", "").Replace("\n", "").Trim();					
					int AgencyNameLength = 0;
					int AgencyNameLines = 0;
					double AgencyNameStandardHeight;							
					AgencyNameStandardHeight = sheet.Cells.StandardHeight;
					AgencyNameLength = AgencyNameContents.Length;
					AgencyNameLines = AgencyNameLength /25 + 1;
					sheet.Cells.set_RowHeight(16+it, AgencyNameLines * AgencyNameStandardHeight);					
                    sheet.Cells[16+it,4].Value=strAgencyName+ strOtherAgencyName;
                    
					//dynamic expand lines when Secondary Disaster Type is longer 1 line can hold
					string SecondaryDisasterContents = (strSecDisasterName+strSecOtherDisaster).Replace("\r", "").Replace("\n", "").Trim();					
					int SecondaryDisasterLength = 0;
					int SecondaryDisasterLines = 0;
					double SecondaryDisasterStandardHeight;							
					SecondaryDisasterStandardHeight = sheet.Cells.StandardHeight;
					SecondaryDisasterLength = SecondaryDisasterContents.Length;
					SecondaryDisasterLines = SecondaryDisasterLength /25 + 1;
					sheet.Cells.set_RowHeight(13+it, SecondaryDisasterLines * SecondaryDisasterStandardHeight);
					sheet.Cells[13+it,4].Value=strSecDisasterName+strSecOtherDisaster;
							
                    FormatData(sheet);

					// it is rows to be skipped before next agency is mapped in sheet				
					it =it +sRows+listC+listCounty+tot2+title2+space1+totRemark-1;//next agency
					//printing area for each cell
					listCP=listCP +sRows+listCounty+space1+title2+listC+tot2+totRemark+1;
									
					//if location criteria is "ALL"
					// we will get the data for Summary Report 
					if(location.Equals("X"))
					{												
						//map data into sheet
						SAWorksheet Summarysheet;
						Summarysheet= xlApp.Worksheets[2];		
						foreach(DataRowView row in dv3)	//loop starts here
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
						Summarysheet= xlApp.Worksheets[2];	
						//map data into sheet
						foreach (DataRowView row in dv3)	//loop starts here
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
						
				//set printing area
				sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,listCP,9);
							
				it = 0;
				//	printI = 0;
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
					sheet.Cells[summaryRow,2].Value= cellvalue;
					break;

					//get Disaster Date
					//Row Number is P_4
					//formcellid format:292A.version.P_4.1

				case "4.1":
                    sheet.Cells[summaryRow, 1].Value = cellvalue;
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

		protected void FormatData(SAWorksheet sheet)
		{																						
			
			// borders on first menu
			for(int row = sRows+1+it; row<=sRows+listCounty+it ; row++)
			{
				for(int col=3; col<5; col++)
				{
				 sheet.Cells[row,col].Format=sheet.Cells[sRows+1+it,col].Format;
				 sheet.Cells[row,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft,SABorderLineStyle.sadgThin);
                 sheet.Cells[row,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight,SABorderLineStyle.sadgThin);
				 sheet.Cells[row,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop,SABorderLineStyle.sadgThin);						
				 sheet.Cells[row,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgThin);
				 sheet.Cells[row,col].Format.Font.Bold=0;						
				}
			}
			
			
			//second menu title row Commodity Distribution Detail 			
			sheet.Cells.MergeCells(sRows+space1+listCounty+it+1,4,1,4);
			sheet.Cells[sRows+space1+listCounty+it+1,4].Value = xlApp.Worksheets[1].Cells[25,4].Value;
			sheet.Cells[sRows+space1+listCounty+it+1,4].Format = sheet.Cells[19,2].Format;
		

			//Menu Title Name corresponding to Column 26
            sheet.Cells.set_RowHeight(sRows+2+space1+listCounty+it,xlApp.Worksheets[1].Cells.get_RowHeight(26));
			for(int i = 3; i<10; i++)
			{				
				sheet.Cells[sRows+space1+2+listCounty+it,i].Format = sheet.Cells[19,i].Format;
                sheet.Cells[sRows+space1+2+listCounty+it,i].Format.HorizontalAlignment =SACellHorizontalAlignment.sahaCenter; 
				sheet.Cells[sRows+space1+2+listCounty+it,i].Value = xlApp.Worksheets[1].Cells[26,i].Value;
				sheet.Cells[sRows+space1+2+listCounty+it,i].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop,SABorderLineStyle.sadgThin);						
			    sheet.Cells[sRows+space1+2+listCounty+it,i].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgThin);						
				sheet.Cells[sRows+space1+2+listCounty+it,i].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft,SABorderLineStyle.sadgThin);
				sheet.Cells[sRows+space1+2+listCounty+it,i].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight,SABorderLineStyle.sadgThin);
			}
	
			//borders second menu 28
			int r=sRows+space1+title2+1+listCounty+it;
			for(int c=0;c<listC;c++)
			{		
				for(int col=3; col<10; col++)
				{
				sheet.Cells[r+c,col].Format=sheet.Cells[18,col].Format;
				sheet.Cells[r+c,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft,SABorderLineStyle.sadgThin);
				sheet.Cells[r+c,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight,SABorderLineStyle.sadgThin);									
                sheet.Cells[r+c,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgThin);
				sheet.Cells[r+c,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgThin);															
				}

			}

			sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,6].Format=sheet.Cells[18,6].Format;
            sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,6].Format.HorizontalAlignment=SACellHorizontalAlignment.sahaRight; 
            sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,6].Format.Font.Bold=1;
			
			sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,7].Format=sheet.Cells[18,7].Format;
			sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,7].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgThin); 
			sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,7].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft,SABorderLineStyle.sadgThin); 
			sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,7].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight,SABorderLineStyle.sadgThin); 
			sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,7].Format.Font.Bold=1;

			sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,8].Format=sheet.Cells[18,8].Format;            
			sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,8].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgThin); 
			sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,8].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft,SABorderLineStyle.sadgThin); 
            sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,8].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight,SABorderLineStyle.sadgThin); 
            sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,8].Format.Font.Bold=1;

			sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,9].Format=sheet.Cells[18,9].Format;
			sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,9].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgThin); 
			sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,9].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft,SABorderLineStyle.sadgThin); 
			sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,9].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight,SABorderLineStyle.sadgThin); 
             sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2,9].Format.Font.Bold=1;

			
        
			sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2+totRemark+1,3].Format.HorizontalAlignment=SACellHorizontalAlignment.sahaRight;
			sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2+totRemark+1,3].Format.VerticalAlignment=SACellVerticalAlignment.savaTop;
			sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2+totRemark+1,3].Format.Font.Bold=1;
			sheet.Cells[sRows+it+space1+listCounty+title2+listC+tot2+totRemark+1,3].Value="REMARKS:";
 
			// Format fields
			if(it!=0)
			{												
				for(int s=8;s<17;s++)
				{
					sheet.Cells[s+it,3].Value = sheet.Cells[s,3].Value;
					sheet.Cells[s+it,3].Format = sheet.Cells[s,3].Format;
					sheet.Cells[s+it,4].Format = sheet.Cells[s,4].Format;					
				}
				
				// Grand Total Cell
                //sheet.Cells.MergeCells(10+it,5,1,2); CR 2022
                sheet.Cells[10 + it, 5].Format = sheet.Cells[10, 5].Format;
                sheet.Cells.MergeCells(10 + it, 5, 1, 2);
                sheet.Cells[10+it,5].Value = sheet.Cells[10,5].Value;


				//Dollars column in the Grand Total tables
				sheet.Cells[11+it,5].Format=sheet.Cells[11,5].Format;
				sheet.Cells[11+it,5].Value=sheet.Cells[11,5].Value;
                sheet.Cells[11+it,6].Format=sheet.Cells[11,6].Format;
				
				//Pounds column in the Grand Total Tables
				sheet.Cells[12+it,5].Format=sheet.Cells[12,5].Format;
				sheet.Cells[12+it,5].Value=sheet.Cells[12,5].Value;
                sheet.Cells[12+it,6].Format=sheet.Cells[12,6].Format;

				//People column in the Grand Total Tables
				sheet.Cells[13+it,5].Format=sheet.Cells[13,5].Format;
				sheet.Cells[13+it,5].Value=sheet.Cells[13,5].Value;
				sheet.Cells[13+it,6].Format=sheet.Cells[13,6].Format;
		
				//Total # of Person Receiving Commodity, by County:
                //sheet.Cells.MergeCells(19+it,3,1,2); CR 2022
                sheet.Cells[19 + it, 3].Format = sheet.Cells[19, 3].Format;
                sheet.Cells.MergeCells(19 + it, 3, 1, 2);
				sheet.Cells[19+it,3].Value = sheet.Cells[19,3].Value;
		
				// first table 
				for(int i = 3; i<5; i++)
				{					
					sheet.Cells[20+it,i].Format = sheet.Cells[20,i].Format;
					sheet.Cells[20+it,i].Value = sheet.Cells[20,i].Value;	
					sheet.Cells[21+it,i].Format = sheet.Cells[21,i].Format;
					
				}
												
			}
		}

		protected void MapData(string rw, string cellvalue,SAWorksheet sheet,int p)
		{
			// Map Data			
			switch(rw)
			{	
				//get the County Name 
				// Row number is p_5 and columnumber is 1
				//formcellid format is: 292A.Version.p_5.1
				case "5.1":
                    sheet.Cells[sRows + it + 1 + listCounty, 3].Value = cellvalue;
					listCounty=listCounty+1;
					break;

			    //get the Total # Persons  
				// Row number is p_5 and columnumber is 2
				//formcellid format is: 292A.Version.p_5.2
				case "5.2":
                    sheet.Cells[sRows + 1 + it + numL1, 4].Value = Convert.ToDecimal(cellvalue);
					numL1=numL1+1;
                    break;

				//get the Commodity Code 
				// Row number is p_10 and columnumber is 1
				//formcellid format is: 292A.Version.p_10.1 
				case "101":

					int CommodityLength = 0;
					int CommodityLines = 0;
					double CommodityStandardHeight;							
					CommodityStandardHeight = sheet.Cells.StandardHeight;
					CommodityLength = cellvalue.Length;
					CommodityLines = CommodityLength /30 + 1;
					sheet.Cells.set_RowHeight(it+sRows+listCounty+space1+title2+1+listC, CommodityLines * CommodityStandardHeight);					
                    sheet.Cells[it+sRows+listCounty+space1+title2+1+listC,3].Value=cellvalue;
                    listC=listC+1;
					break;

				//get the D.O.Number
				//Row Number is P_10
				//forcellid format is: 292A.Version.P_10.2
				case "102":
                    sheet.Cells[it + sRows + listCounty + space1 + title2 + 1 + numL2, 4].Value = cellvalue;
					numL2=numL2+1;
					break;

				//get the # of Cases
				//Row Number is P_10
				//forcellid format is: 292A.Version.P_10.3
				case "103":
                    sheet.Cells[it + sRows + listCounty + space1 + title2 + 1 + numL3, 5].Value = Convert.ToDecimal(cellvalue);
					numL3=numL3+1;
					break;
                 
				//get Case Weight
				//Row Number is P_10
				//forcellid format is: 292A.Version.P_10.4
				case "104":
                    sheet.Cells[it + sRows + listCounty + space1 + title2 + 1 + numL4, 6].Value = Convert.ToDecimal(cellvalue);
					numL4=numL4+1;
					break;
 
				//get Case Value
				//Row Number is P_10
				//forcellid format is: 292A.Version.P_10.5
				case "105":
					totalCaseValue=totalCaseValue+Convert.ToDecimal(cellvalue);
                    sheet.Cells[it + sRows + listCounty + space1 + title2 + 1 + numL5, 7].Value = Convert.ToDecimal(cellvalue);
					numL5=numL5+1;
					break;

				//get Total Pounds
				//Row Number is P_10
				//forcellid format is: 292A.Version.P_10.6
				case "106":
                    sheet.Cells[it + sRows + listCounty + space1 + title2 + 1 + numL6, 8].Value = Convert.ToDecimal(cellvalue);
					numL6=numL6+1;
					break;

				//get Total Value
				//Row Number is P_10
				//forcellid format is: 292A.Version.P_10.7
				case "107":
                    sheet.Cells[it + sRows + listCounty + space1 + title2 + 1 + numL7, 9].Value = Convert.ToDecimal(cellvalue);
					numL7=numL7+1;
					break;


				//get Disaster Name
				//Row Number is P_1
				//formcellid format:292A.version.P_1.2
				case "1.2":

					string DisasterNameContents = cellvalue.Replace("\r", "").Replace("\n", "").Trim();
					//dynamic expand lines when remark is longer 1 line can hold
					int DisasterNameLength = 0;
					int DisasterLines = 0;
					double DisasterStandardHeight;							
					DisasterStandardHeight = sheet.Cells.StandardHeight;
					DisasterNameLength = DisasterNameContents.Length;
					DisasterLines = DisasterNameLength /25 + 1;
					sheet.Cells.set_RowHeight(11+it, DisasterLines * DisasterStandardHeight);					
					sheet.Cells[11+it,4].Format.WrapText=1;
                    sheet.Cells[11 + it, 4].Value = cellvalue;
					break;

				//get Disaster Date
			    //Row Number is P_4
				//formcellid format:292A.version.P_4.1

				case "4.1":
                    sheet.Cells[10 + it, 4].Value = cellvalue;

					break;

				//get Total People
				//Row Number is P_5.2T
				//formcellid format:292A.version.P_5.2T
				case "5.2T":
                    sheet.Cells[13 + it, 6].Value = Convert.ToDecimal(cellvalue);					 
					break;

				//get Disaster Type 
				//Row Number is P_7B.1
				//formcellid format:292A.version.P_7B.1
				case "7B.1":
					if (Convert.ToDouble(cellvalue)==1.0000)
					{
						sheet.Cells[12+it,4].Value="Flood";
					}
					else if (Convert.ToDouble(cellvalue)==2.0000)
					{
						sheet.Cells[12+it,4].Value="Hurricane";
					}
					else if (Convert.ToDouble(cellvalue)==3.0000)
					{
						sheet.Cells[12+it,4].Value="Tornado";
					}
					else if (Convert.ToDouble(cellvalue)==4.0000)
					{
						sheet.Cells[12+it,4].Value="Earthquake";
					}
					else if (Convert.ToDouble(cellvalue)==9.0000)
					{						
                       sheet.Cells[12+it,4].Value="Other";
					}					
					break;

				//get detail Disaster Type for Disaster Type "Other"
				//Row Number is P_7B.2
				//formcellid format:292A.version.P_7B.2
				case "7B.2":
                   sheet.Cells[12+it,4].Value="Other - " +cellvalue;
					break;

				//get Secondary Disaster Type for Flood 
				//Row Number is P_7C.1
				//formcellid format:292A.version.P_7C.1
				case "7C.1":
					if (strSecDisasterName.Length==0)
					{
						strSecDisasterName="Flood";
					}
					else 
					{
                       strSecDisasterName= strSecDisasterName+ " & Flood";
					}
					//sheet.Cells[13+it,4].Value="Flood";					
					break;

			    //get Secondary Disaster Type for Hurricane 
				//Row Number is P_7C.2
				//formcellid format:292A.version.P_7C.2
				case "7C.2":	
				
					if (strSecDisasterName.Length==0)
					{
						strSecDisasterName="Hurricane";	
					}
					else 
					{
						strSecDisasterName= strSecDisasterName+  " & Hurricane";	
					}
					//sheet.Cells[13+it,4].Value="Hurricane";					
					break;

				//get Secondary Disaster Type for Tornado
				//Row Number is P_7C.3
				//formcellid format:292A.version.P_7C.3
				case "7C.3":	
					if (strSecDisasterName.Length==0)
					{
						strSecDisasterName="Tornado";	
					}
					else 
					{
						strSecDisasterName= strSecDisasterName+  " & Tornado";	
					}
					//sheet.Cells[13+it,4].Value="Tornado";					
					break;

				//get Secondary Disaster Type for Earthquake
				//Row Number is P_7C.4
				//formcellid format:292A.version.P_7C.4
				case "7C.4":		
					if (strSecDisasterName.Length==0)
					{
						strSecDisasterName="Earthquake";	
					}
					else 
					{
						strSecDisasterName= strSecDisasterName+  " & Earthquake";	
					}
					//sheet.Cells[13+it,4].Value="Earthquake";					
					break;

				//get Secondary Disaster Type for Other
				//Row Number is P_7C.5
				//formcellid format:292A.version.P_7C.5
				case "7C.5":
					
					if (strSecDisasterName.Length==0)
					{
						strSecDisasterName="Other";	
					}
					else 
					{
						strSecDisasterName= strSecDisasterName+  " & Other";	
					}
					//sheet.Cells[13+it,4].Value="Other";					
					break;

				//get detail disaster type for Secondary Disaster Type "Other" 
				//Row Number is P_7D.1 or P_7D.2 or P_7D.3 or P_7D.4 or P_7D.5 or P_7D.6
				//formcellid format:292A.version.P_7D.1 or 292A.version.P_7D.2 or 292A.version.P_7D.3
				//292A.version.P_7D.4 or 292A.version.P_7D.5 or 292A.version.P_7D.6
				case "7D.1":
                case "7D.2":
                case "7D.3": 
                case "7D.4": 
                case "7D.5": 
                case "7D.6":
					if(strSecOtherDisaster.Length==0)
					{
						strSecOtherDisaster=" - " + cellvalue;
					}
					else
					{
                        strSecOtherDisaster=strSecOtherDisaster+ " & " + cellvalue;
					}
                     //sheet.Cells[13+it,4].Value="Other - " + cellvalue ;	
		             break;

				//get the Name of Issueing Agency
				//Row Number is P_8A.1 
				//formcellid format: 292A.version.P_8A.1
				case "8A.1": 
					if (strAgencyName.Length==0)
					{
						strAgencyName="American Red Cross";
					}
					else 
					{
						strAgencyName=strAgencyName+ " & American Red Cross";
					}
					//sheet.Cells[16+it,4].Value="American Red Cross";
					break;
              
				//get the Name of Issueing Agency
				//Row Number is P_8A.2
				//formcellid format: 292A.version.P_8A.2
				case "8A.2": 
                   
					if (strAgencyName.Length==0)
					{
						strAgencyName="Salvation Army";
					}
					else 
					{
						strAgencyName=strAgencyName+ " & Salvation Army";
					}
					//sheet.Cells[16+it,4].Value="Salvation Army";
					break;

				//get the Name of Issueing Agency
				//Row Number is P_8A.3
				//formcellid format: 292A.version.P_8A.3
				case "8A.3": 
					
					if (strAgencyName.Length==0)
					{
						strAgencyName="Other - ";
					}
					else 
					{
						strAgencyName=strAgencyName+ " & Other - ";
					}

					//sheet.Cells[16+it,4].Value="Other";
					break;

				//get the Name of Issueing Agency
				//Row Number is P_8B.1,P_8B.2,P_8B.3,P_8B.4,P_8B.5,
				//P_8C.1,P_8C.2,P_8C.3,P_8C.4,P_8C.5,
				//P_8D.1,P_8D.3,P_8D.3,P_8D.4,P_8D.5
				//formcellid format: 
				//292A.version.P_8B.1,292A.version.P_8B.2,292A.version.P_8B.3,292A.version.P_8B.4,292A.version.P_8B.5,
				//292A.version.P_8C.1,292A.version.P_8C.2, 292A.version.P_8C.3,292A.version.P_8C.4,292A.version.P_8C.5,
				//292A.version.P_8D.1,292A.version.P_8D.2,292A.version.P_8D.3,292A.version.P_8D.4,292A.version.P_8D.5,
				case "8B.1":
				case "8B.2":
				case "8B.3":    
				case "8B.4":
				case "8B.5":
				case "8C.1":
				case "8C.2":
				case "8C.3":
				case "8C.4":
				case "8C.5":
				case "8D.1":
				case "8D.2":
				case "8D.3":
				case "8D.4":
				case "8D.5":
					if(strOtherAgencyName.Length==0)
					{
                        strOtherAgencyName= cellvalue;
					}
					else 
					{
						strOtherAgencyName= strOtherAgencyName+ "  &  " + cellvalue;
					}
					//sheet.Cells[16+it,4].Value="Other - " +cellvalue;
					break;

				//get the benfefit period of Issurance from 
				//Row Number is P_9.1
				//formcellid format:292A.version.P_9.1 
				case "9.1":		
					benefitFrom = cellvalue.ToString();
					break;
				//get the benfefit period of Issurance through
				//Row Number is P_9.2
				//formcellid format:292A.version.P_9.2 
				case "9.2":		
					sheet.Cells[15+it,4].Value = benefitFrom +" - "+ cellvalue;
					break;

			    //get Total Pounds 
				//Row Number is P_10.6T
				//formcellid format: 292A.version.P_10.6T
				case "10.6T":
                    sheet.Cells[12 + it, 6].Value = Convert.ToDecimal(cellvalue);
					tot2=1;
					sheet.Cells[it+sRows+listCounty+space1+title2+numL4+tot2,6].Value="Total";
					sheet.Cells[it+sRows+listCounty+space1+title2+numL5+tot2,7].Value=Convert.ToDecimal(totalCaseValue);
                    sheet.Cells[it + sRows + listCounty + space1 + title2 + numL6 + tot2, 8].Value = Convert.ToDecimal(cellvalue);
					break;

				//get Total Dollars
				//Row Number is P_10.7T
				//formcellid format: 292A.version.P_10.7T
				case "10.7T":
					tot2=1;
                    sheet.Cells[11 + it, 6].Value = Convert.ToDecimal(cellvalue);
					sheet.Cells[it+sRows+listCounty+space1+title2+numL4+tot2,6].Value="Total";
					sheet.Cells[it+sRows+listCounty+space1+title2+numL5+tot2,7].Value=Convert.ToDecimal(totalCaseValue);
                    sheet.Cells[it + sRows + listCounty + space1 + title2 + numL7 + tot2, 9].Value = Convert.ToDecimal(cellvalue);
					break;

				//get Remarks
				//Row Number is P_11.1
				//formcellid format: 292A.version.P_11.1
				case "11.1": 	
					string remarkContents = cellvalue.Replace("\r", "").Replace("\n", "").Trim();
					//dynamic expand lines when remark is longer 1 line can hold
					int remarkLength = 0;
					int lines = 0;
					double standardHeight;							
					standardHeight = sheet.Cells.StandardHeight;
					remarkLength = remarkContents.Length;
					lines = remarkLength /114 + 1;							
					sheet.Cells.MergeCells(sRows+space1+title2+listCounty+listC+it+tot2+totRemark+1,4,1,6);
					sheet.Cells.set_RowHeight(sRows+space1+title2+listCounty+listC+it+tot2+totRemark+1, lines * standardHeight);					
					sheet.Cells[sRows+space1+title2+listCounty+listC+it+tot2+totRemark+1,4].Format.WrapText=1;
					sheet.Cells[sRows+space1+title2+listCounty+listC+it+tot2+totRemark+1,4].Format.HorizontalAlignment=SACellHorizontalAlignment.sahaLeft;
                    sheet.Cells[sRows + space1 + title2 + listCounty + listC + it + tot2 + totRemark + 1, 4].Value = cellvalue;					 
                      break;
				
			}
					
			


		}

		
		private SAWorksheet createOneSheet() 
		{
			if (sheetNumber == 0 ) 
			{
				sheetNumber=1;
				SAWorksheet sheet0 = xlApp.Worksheets[sheetNumber];
				sheet0.ShowGridlines = 0;

				
				sheetNumber=3;
				SAWorksheet sheet = xlApp.Worksheets[sheetNumber];
                //CR 2022
                //for(int i=1;i<22;i++)
                //    for(int j=1;j<12;j++)
                    //{
                    //    sheet.Cells[i, j].Format = xlApp.Worksheets[1].Cells[i, j].Format;
                    //}
				sheet.ShowGridlines = 0;				

				sheet0.Visible=SAXlSheetVisibility.saxlSheetVeryHidden;	
		
				return sheet; 
			}
			else 
            {
            //    if (sheetNumber > 0)
            //        xlApp.Worksheets[sheetNumber].Copy();
            //    sheetNumber++;
            //    SAWorksheet sheet = xlApp.Worksheets[sheetNumber]; 
                sheetNumber++;	 
                SAWorksheet sheet =xlApp.Worksheets[1].Copy();
				sheet.ShowGridlines = 0;	
				sheet.Visible=SAXlSheetVisibility.saxlSheetVisible;				
				for(int j=3; j<11;j++)
					for( int i=22;i<29;i++)
					{
						sheet.Cells[i,j].Value="";					    

					}					
            
		
				return sheet; 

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