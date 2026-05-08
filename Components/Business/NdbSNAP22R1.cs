/*
 *292B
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


	public class NdbSNAP22R1 : NdbReport 
	{
		string year;
		string FYHeader;
		string reportDate, reportTime;
		int listC = 0; //count of rows in ln 11 form 292B
		int numL2=0,numL3=0,numL4=0,numL5=0,numL6=0,numL7=0, numL8=0; //numbers count; each variable corresponds to a column under row 11
		string benefitFrom="";
		string applicationFrom="";

		protected int sheetNumber;
		protected int cyMonthStart;
		protected int cyMonthEnd;	
		int data=0;
		int it = 0;		//step count
		int sRows = 20; //first 20 static rows
		int tot1 = 1; int tot2=1; //first and second total rows
		int space1 = 3; //space between two tables
		int title2 = 3; // rows for title of second table		

		protected decimal  totalProjAreas=0;				

		protected decimal totalNewHouseHolds=0;
        protected decimal totalNewPersons=0;
		protected decimal totalNewBenefits=0;

		
		protected decimal totalOngoingHouseHolds=0;
		protected decimal totalOngoingPersons=0;
		protected decimal totalOngoingBenefits=0;
		
		protected decimal totalBenefits=0;
		protected decimal totalHouseHolds=0;
		protected decimal totalRegorUsprojectAreas=0;
		protected decimal totalPersons=0;	

		protected decimal totalRowBenefits=0;
		int summaryRow=9;
        

		private string[] regionName = {"NORTHEAST", "MIDATLANTIC", "SOUTHEAST", "MIDWEST", "SOUTHWEST", "MOUNTAIN", "WESTERN"};
		private string[] sheetName={"NERO","MARO", "SERO","MWRO","SWRO","MPRO","WRO"}; 
		public NdbSNAP22R1() 
		{
			this.ReportName = "SNAP22R1";
		}
		
		public override SAExcelApplication GenerateWorkBook() 
		{
		
			FYHeader = "FISCAL YEAR " + year ;
				
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAP22R1.xls", false);
		
			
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
				for (int state = 1; state < 57; state++)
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
				sheet.Cells[3,1].Value="Location:";
				sheet.Cells[3,2].Value=" US";
				sheet.Cells[4,3].Value=FYHeader;
				sheet.Cells[2,11].Value = reportDate;
				sheet.Cells[3,11].Value = reportTime;

			}
				//choose location criteria "Region" 
				//set Summary Report sheet name as the region Name
				//set report date/time, header and location in the worksheet
			else if (Convert.ToInt32(location)<0)
			{
				SAWorksheet sheet;
				sheet=xlApp.Worksheets[2];				
				sheet.Cells[3,1].Value="Region:";
				sheet.Cells[3,2].Value=regionName[8+Convert.ToInt32(location)];
				sheet.Cells[4,3].Value=FYHeader;
				sheet.Cells[2,11].Value = reportDate;
				sheet.Cells[3,11].Value = reportTime;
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
				sheet.Cells[1,1].Value ="There is no data for the selected criteria";
				sheet.Cells[1,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
				sheet.Name = "No Data";
				for(int row = 23; row<25; row++)
					for(int col =1;col<8; col++)
						sheet.Cells[row,col].Value="";

				xlApp.Worksheets[2].Visible=SAXlSheetVisibility.saxlSheetVeryHidden;
			 
			}
			else
			{
				//choose location criteria "All" 
				if(location.Equals("X"))
				{
					//If summaryRow>9, it means we have to add additional line for summary of 
					// # project areas, New Approved Households, New approved Persons, New Approved 
					// Benefits, Ongoing Approved Households, Ongoing approved Persons, Ongoing Approved
					//Benefits, and  New+Ongoing Approved Benefits
					if (summaryRow>9)
					{
						SAWorksheet sheet;
						sheet=xlApp.Worksheets[2];
						sheet.Cells[summaryRow,3].Value="TOTAL";
						sheet.Cells[summaryRow,3].Format.Font.Bold=1;
						sheet.Cells[summaryRow,3].Format.HorizontalAlignment=SACellHorizontalAlignment.sahaRight;

					   //# project areas format
						sheet.Cells[summaryRow,4].Format= sheet.Cells[summaryRow-1,4].Format;
						//New Approved Households format
						sheet.Cells[summaryRow,5].Format= sheet.Cells[summaryRow-1,5].Format;
						//New approved Persons format
						sheet.Cells[summaryRow,6].Format= sheet.Cells[summaryRow-1,6].Format;
						//New Approved  Benefits format
						sheet.Cells[summaryRow,7].Format= sheet.Cells[summaryRow-1,7].Format;
						//Ongoing Approved Households format
						sheet.Cells[summaryRow,8].Format= sheet.Cells[summaryRow-1,8].Format;
						//Ongoing approved Persons format
						sheet.Cells[summaryRow,9].Format= sheet.Cells[summaryRow-1,9].Format;
						//Ongoing Approved Benefits format
						sheet.Cells[summaryRow,10].Format= sheet.Cells[summaryRow-1,10].Format;
						//New+Ongoing Approved Benefits format
						sheet.Cells[summaryRow,11].Format= sheet.Cells[summaryRow-1,11].Format;	

						// value of # project areas
						sheet.Cells[summaryRow,4].Value=totalRegorUsprojectAreas;
						// value of New Approved Households
						sheet.Cells[summaryRow,5].Value=totalNewHouseHolds;
						// value of New approved Persons
						sheet.Cells[summaryRow,6].Value=totalNewPersons;
						// value of New Approved  Benefits
                        sheet.Cells[summaryRow,7].Value=totalNewBenefits;
						// value of Ongoing Approved Households
                        sheet.Cells[summaryRow,8].Value=totalOngoingHouseHolds;
						// value of Ongoing approved Persons
                        sheet.Cells[summaryRow,9].Value=totalOngoingPersons;
						// value of Ongoing Approved Benefits
                        sheet.Cells[summaryRow,10].Value=totalOngoingBenefits;
						// value of New+Ongoing Approved Benefits
						sheet.Cells[summaryRow,11].Value=totalBenefits;

					    sheet.Visible=SAXlSheetVisibility.saxlSheetVeryHidden;
						SAWorksheet sheetUS;					
						sheetUS=sheet.Copy();							
					    //sheetUS.Visible=SAXlSheetVisibility.saxlSheetVisible;
                        sheetUS.Visible = 2;
						sheetUS.Name="US";
						
					   
					}
				}
                //choose location criteria "Region" 
				else if (Convert.ToInt32(location)<0)
				{
					//If summaryRow>9, it means we have to add additional line for summary of 
					// # project areas, New Approved Households, New approved Persons, New Approved 
					// Benefits, Ongoing Approved Households, Ongoing approved Persons, Ongoing Approved
					//Benefits, and  New+Ongoing Approved Benefits

					if (summaryRow>9)
					{
						SAWorksheet sheet;
						sheet=xlApp.Worksheets[2];
						sheet.Cells[summaryRow,3].Value="TOTAL";
						sheet.Cells[summaryRow,3].Format.Font.Bold=1;
                        sheet.Cells[summaryRow,3].Format.HorizontalAlignment=SACellHorizontalAlignment.sahaRight;

						//# project areas format
						sheet.Cells[summaryRow,4].Format= sheet.Cells[summaryRow-1,4].Format;
						//New Approved Households format
						sheet.Cells[summaryRow,5].Format= sheet.Cells[summaryRow-1,5].Format;
						//New approved Persons format
						sheet.Cells[summaryRow,6].Format= sheet.Cells[summaryRow-1,6].Format;
						//New Approved  Benefits format
						sheet.Cells[summaryRow,7].Format= sheet.Cells[summaryRow-1,7].Format;
						//Ongoing Approved Households format
						sheet.Cells[summaryRow,8].Format= sheet.Cells[summaryRow-1,8].Format;
						//Ongoing approved Persons format
						sheet.Cells[summaryRow,9].Format= sheet.Cells[summaryRow-1,9].Format;
						//Ongoing Approved Benefits format
						sheet.Cells[summaryRow,10].Format= sheet.Cells[summaryRow-1,10].Format;
						//New+Ongoing Approved Benefits format
						sheet.Cells[summaryRow,11].Format= sheet.Cells[summaryRow-1,11].Format;	

						// value of # project areas
						sheet.Cells[summaryRow,4].Value=totalRegorUsprojectAreas;
						// value of New Approved Households
						sheet.Cells[summaryRow,5].Value=totalNewHouseHolds;
						// value of New approved Persons
						sheet.Cells[summaryRow,6].Value=totalNewPersons;
						// value of New Approved  Benefits
						sheet.Cells[summaryRow,7].Value=totalNewBenefits;
						// value of Ongoing Approved Households
						sheet.Cells[summaryRow,8].Value=totalOngoingHouseHolds;
						// value of Ongoing approved Persons
						sheet.Cells[summaryRow,9].Value=totalOngoingPersons;
						// value of Ongoing Approved Benefits
						sheet.Cells[summaryRow,10].Value=totalOngoingBenefits;
						// value of New+Ongoing Approved Benefits
						sheet.Cells[summaryRow,11].Value=totalBenefits;

						sheet.Visible=SAXlSheetVisibility.saxlSheetVeryHidden;
                        SAWorksheet sheetUS;						
						sheetUS=sheet.Copy();							
						//sheetUS.Visible=SAXlSheetVisibility.saxlSheetVisible;
                        sheetUS.Visible = 2;
						sheetUS.Name=sheetName[8+Convert.ToInt32(location)];
                     
					}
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
			FROM Tsubmission292B S, TsubmissionDataText292B SDR,  Tformcell FC, TAgency A, TState ST, Tregion R
			Where 
			s.submissionId = sdr.submissionID 
			AND st.regionid= r.regionid 
			AND A.stateid= ST.stateid 
			AND A.StateID = $STATEID$
			AND sdr.formcellID = fc.formcellID 
			AND s.formId=fc.formID
			AND sdr.formid =fc.formID
			AND A.AgencyId=S.AgencyId
			And FC.Rownumber= Substring(fc.formcellid,13,2)+'4' 
			and FC.columnnumber='1'
			AND S.ForCyMoNTH $CYMONTH$

			SELECT Distinct A.AgencyId,  S.NAME STATE, A.NAME, S.Shortname, S.REGIONID , Substring(fc.formcellid,13,1)Page,SB.SubmissionId,sb.revision
			FROM TAgency A, TState S, TSubmission292B SB,TSubmissionDataText292B TSD, Tformcell fc,#TBenefitDate bd
			WHERE A.StateID = S.StateID
			AND bd.SubmissionId = sb.SubmissionId
			AND SB.submissionId = TSD.submissionId
			AND fc.formcellid = tsd.formcellid
			AND sb.revision = (Select MAX(revision)as Revision
			From TSubmission292B S
			Where S.OnCYMonth= BD.OnCyMonth
			And s.agencyId = A.agencyId	
            AND SB.ForCyMoNTH $CYMONTH$
			group by S.OnCyMonth)
			$LOC$
			AND A.StateID = $STATEID$
			AND sb.formId=fc.formID
			AND A.agencyID = SB.agencyID
			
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


		// gets data from TsubmissionDataText292B and TsubmissionDataTextRow292B
		private DataSet GetData( string location, string agency, int cyMonthStart, int cyMonthEnd, int p,string submissionId)
		{			
			StringBuilder sql = new StringBuilder(@"
			
			
			
			SELECT (''+FC.Rownumber+Lower(FC.columnnumber)) Row,convert(varchar,SDR.cellvalue), R.regionId,  A.AgencyId, A.State, A.shortname,S.Note, sdr.rowidentifier,s.SubmissionId
			FROM Tsubmission292B S, TsubmissionDataRow292B SDR,  Tformcell FC, TAgency A, TState ST, Tregion R
			Where 
			s.submissionId = sdr.submissionID 
			AND s.submissionId = $SUB$
			AND st.regionid= r.regionid 
			AND A.stateid= ST.stateid 
			AND Substring(FC.formcellid,13,1) = $FCID$
			AND sdr.formcellID = fc.formcellID 
			AND s.formId=fc.formID
			AND sdr.formid =fc.formID
			AND A.AgencyId=S.AgencyId


			UNION ALL

			SELECT  (''+FC.Rownumber+Lower(FC.columnnumber)) Row,SDT.cellvalue, R.regionId,  A.AgencyId, A.State, A.shortname,S.Note,sdt.rowidentifier,s.SubmissionId
			FROM Tsubmission292B S, TsubmissionDataTextRow292B SDT,  Tformcell FC, TAgency A, TState ST, Tregion R
			Where 
			s.submissionId = sdt.submissionID 
			AND s.submissionId = $SUB$
			AND st.regionid= r.regionid 
			AND A.stateid= ST.stateid 
			AND Substring(FC.formcellid,13,1)=$FCID$
			AND sdt.formcellID = fc.formcellID 
			AND s.formId=fc.formID
			AND sdt.formid =fc.formID
			AND A.AgencyId=S.AgencyId
			
			ORDER BY A.AgencyId,S.SubmissionId,Row,sdr.rowidentifier


			");	
			
			sql.Replace("$SUB$","'"+submissionId+"'");
			//p is page number  ROWNUM is row number for Benefit end date Column = 2
			//sql.Replace("$ROWNUM$","'"+p+"_9'");
			sql.Replace("$FCID$","'"+p+"'");
			
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}    
   
		//get data from TsubmissionData292B and TsubmissionDataText292B
		private DataSet GetListData(string location,string agency, int cyMonthStart, int cyMonthEnd, int p,string submissionId)
		{
			StringBuilder sql = new StringBuilder(@"
			
			

			SELECT (''+FC.Rownumber+Lower(FC.columnnumber)) Row,Convert(varchar,SD.cellvalue), ST.StateId,  A.AgencyId, A.State, A.shortname,S.Note,s.SubmissionId
			FROM Tsubmission292B S, TsubmissionData292B SD, Tformcell FC, TAgency A, TState ST, Tregion R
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

			SELECT (''+FC.Rownumber+Lower(FC.columnnumber)) Row,SDR.cellvalue, ST.StateId,  A.AgencyId, A.State, A.shortname,S.Note,s.SubmissionId
			FROM Tsubmission292B S, TsubmissionDataText292B SDR,  Tformcell FC, TAgency A, TState ST, Tregion R
			Where 
			s.submissionId = sdr.submissionID 
			AND st.regionid= r.regionid 
			AND A.stateid= ST.stateid 
			AND s.submissionId = $SUB$
			AND sdr.formcellID = fc.formcellID 
			AND Substring(FC.formcellid,13,1) = $FCID$
			AND s.formId=fc.formID
			AND sdr.formid =fc.formID
			AND A.AgencyId=S.AgencyId
		

			ORDER BY A.AgencyId,S.SubmissionId,ROW
			");

			//p is page number  ROWNUM is row number for Benefit end date Column = 2			
			sql.Replace("$FCID$","'"+p+"'");
			sql.Replace("$SUB$","'"+submissionId+"'");
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;

	
		}
		
		// Calculates the Grand Total for agency
		private DataSet GetGrandTotal(string location, string agency, int cyMonthStart, int cyMonthEnd, int p,string submissionId)
		{
			StringBuilder sql = new StringBuilder(@"
			SELECT (''+FC.Rownumber+Lower(FC.columnnumber)) Row,SUM(SDR.cellvalue)
			FROM Tsubmission292B S, TsubmissionDataRow292B SDR,  Tformcell FC, TAgency A, TState ST, Tregion R
			Where 
			s.submissionId = sdr.submissionID
			AND s.submissionId=$SUB$ 
			AND st.regionid= r.regionid 
			AND A.stateid= ST.stateid 
			AND A.AgencyId = $AGENCYID$
			AND Substring(SDR.FormCellId,13,6) = $FCID$
			AND sdr.formcellID = fc.formcellID 
			AND s.formId=fc.formID
			AND sdr.formid =fc.formID
			AND A.AgencyId=S.AgencyId
			AND s.onCYmonth $CM$
			AND s.revision = (Select MAX(revision)as Revision
			From TSubmission292B S 
			Where S.agencyId= A.agencyID
			group by S.AgencyId)	
			Group by FC.Rownumber,FC.columnnumber");
			
			sql.Replace("$CM$"," BETWEEN "+cyMonthStart.ToString()+" AND " +cyMonthEnd.ToString());
			sql.Replace("$AGENCYID$","'"+agency+"'");
			//grand total formcellId = 292B.200804."+p+"_11.9, p is page number
			//sql.Replace("$FCID$","'292B.200804."+p+"_11.9'");
			sql.Replace("$FCID$","'"+p+"_11.9'");
			sql.Replace("$SUB$","'"+submissionId+"'");
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		
		}
		
		// Calculates the Summary Total for agency
		// including not only Total HouseHolds, Total Persons, Total Benefits in New Approving,
		// but also Total HouseHolds, Total Persons, Total Benefits in Ongoing Approved
		private DataSet GetSummaryTotal(string location, string agency, int cyMonthStart, int cyMonthEnd, int p,string submissionId)
		{

			StringBuilder sql = new StringBuilder(@"
			SELECT (''+FC.Rownumber+Lower(FC.columnnumber)) Row,SDR.cellvalue
			FROM Tsubmission292B S, TsubmissionData292B SDR,  Tformcell FC, TAgency A, TState ST, Tregion R
			Where 
			s.submissionId = sdr.submissionID
			AND s.submissionId=$SUB$ 
			AND st.regionid= r.regionid 
			AND A.stateid= ST.stateid 
			AND A.AgencyId = $AGENCYID$
			AND Substring(SDR.FormCellId,13,6) = $FCID$
			AND sdr.formcellID = fc.formcellID 
			AND s.formId=fc.formID
			AND sdr.formid =fc.formID
			AND A.AgencyId=S.AgencyId						
            Union All
            SELECT  
            (''+FC.Rownumber+Lower(FC.columnnumber)) Row,Count(SDT.cellvalue)
            FROM Tsubmission292B S, TsubmissionDataTextRow292B SDT,  Tformcell FC, TAgency A, TState ST, Tregion R
            Where 
             s.submissionId = sdt.submissionID 
             AND s.submissionId = $SUB$
             AND st.regionid= r.regionid 
             AND A.stateid= ST.stateid 
             AND Substring(FC.formcellid,13,1) = $FCID1$
             AND sdt.formcellID = fc.formcellID 
             AND s.formId=fc.formID
             AND sdt.formid =fc.formID
             AND A.AgencyId=S.AgencyId
             group by FC.RowNumber, FC.COlumnNumber
          
             Union All
 
             Select 
             (''+FC.Rownumber+Lower(FC.columnnumber)) Row,SDT.cellvalue
            FROM Tsubmission292B S, TsubmissionData292B SDT,  Tformcell FC, TAgency A, TState ST, Tregion R
            Where 
             s.submissionId = sdt.submissionID 
             AND s.submissionId = $SUB$
             AND st.regionid= r.regionid 
             AND A.stateid= ST.stateid 
             AND Substring(FC.formcellid,13,6) = $FCID2$
             AND sdt.formcellID = fc.formcellID 
             AND s.formId=fc.formID
             AND sdt.formid =fc.formID
             AND A.AgencyId=S.AgencyId
             
             Union All
            SELECT  
            (''+FC.Rownumber+Lower(FC.columnnumber)) Row,Convert(int,Substring(SDT.cellvalue,7,4)+substring(SDT.cellvalue,1,2))
            FROM Tsubmission292B S, TsubmissionDataText292B SDT,  Tformcell FC, TAgency A, TState ST, Tregion R
            Where 
             s.submissionId = sdt.submissionID 
             AND s.submissionId = $SUB$
             AND st.regionid= r.regionid 
             AND A.stateid= ST.stateid 
             AND Substring(FC.formcellid,13,5) = $FCID3$
             AND sdt.formcellID = fc.formcellID 
             AND s.formId=fc.formID
             AND sdt.formid =fc.formID
             AND A.AgencyId=S.AgencyId             
           ");
						
			sql.Replace("$AGENCYID$","'"+agency+"'");

			/*
			sql.Replace("$FCID$","'292B.200804."+p+"_11T.%'");
            sql.Replace("$FCID1$","'292B.200804."+p+"%'");
			sql.Replace("$FCID2$","'292B.200804."+p+"_7A.1'");
			sql.Replace("$FCID3$","'292B.200804."+p+"_9.2'");
			sql.Replace("$SUB$","'"+submissionId+"'");
			*/
			sql.Replace("$FCID$","'"+p+"_11T.'");
			sql.Replace("$FCID1$","'"+p+"'");
			sql.Replace("$FCID2$","'"+p+"_7A.1'");
			sql.Replace("$FCID3$","'"+p+"_9.2'");
			sql.Replace("$SUB$","'"+submissionId+"'");
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;

		}

      
		//show data on pages
		private void ShowData(string location,int state, int cymonthStart, int cymonthEnd)
		{

					DataSet dspage,ds,dslist,dsTotal,dsRegorUSTotal;
					string pageS,agency,submissionId;
					int p=0;
					//get submissions for selected criterias
					dspage = GetPage(location, state,cyMonthStart,cyMonthEnd);//layout data 
					DataTable table1 = dspage.Tables[0];	
					
					int count = table1.Rows.Count;
					
					if(count>0)
					{
						data++;

						SAWorksheet sheet;
						sheet = createOneSheet();
					
						// Report Header
						sheet.Cells[4,3].Value = FYHeader;
						sheet.Cells[2,7].Value = reportDate;
						sheet.Cells[3,7].Value = reportTime;
						
						sheet.Cells[3,2].Value = regionName[8+Convert.ToInt32(table1.Rows[0].ItemArray.GetValue(4))];

						sheet.Cells[4,2].Value = table1.Rows[0].ItemArray.GetValue(1).ToString();
						sheet.Name = table1.Rows[0].ItemArray.GetValue(1).ToString();
						string strState= table1.Rows[0].ItemArray.GetValue(1).ToString();
						
						int listCP = 0;
							for( int i =0; i < count; i++)		//loop each submission
							{						
								listC = 0; //list count
								numL2=0;numL3=0;numL4=0;numL5=0;numL6=0;numL7=0; numL8=0; //numbers count; each variable corresponds to a column under row 11
								benefitFrom=""; applicationFrom="";
								
								//get page number of the submission 
								pageS=table1.Rows[i].ItemArray.GetValue(5).ToString();
								p =Convert.ToInt32(pageS); 
								
								submissionId=table1.Rows[i].ItemArray.GetValue(6).ToString();
								agency =table1.Rows[i].ItemArray.GetValue(0).ToString();
								

								//get data
								ds = GetData(location, agency,cymonthStart,cymonthEnd,p,submissionId);	
								DataTable table2 = ds.Tables[0];						

								dslist = GetListData(location, agency,cymonthStart,cymonthEnd,p,submissionId);
								DataTable table3 = dslist.Tables[0];

								dsTotal = GetGrandTotal(location, agency, cymonthStart, cymonthEnd,p,submissionId);
								DataTable table4 = dsTotal.Tables[0];
								
								
								
								//map headers into sheet
								table2.DefaultView.RowFilter = "AgencyId = '" + table1.Rows[i].ItemArray.GetValue(0).ToString() + "'";
								sheet.Cells[7+it,4].Value = table1.Rows[i].ItemArray.GetValue(0).ToString() +"          "+ table1.Rows[i].ItemArray.GetValue(2).ToString();//agency ID		
							

								DataView dv = table2.DefaultView;
								DataView dv2 = table3.DefaultView;
								DataView dv3 = table4.DefaultView;
							

								//map data into sheet
								foreach (DataRowView row in dv)	//loop starts here
								{
									string rw = row[0].ToString();
									string cellvalue = row[1].ToString();
									//double cellvalue = Convert.ToDouble(cellvalueS);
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
							

							
								FormatData(sheet);

								// it is rows to be skipped before next agency is mapped in sheet
								// it = it + static rows (20) + line 11 rows in 2 tables (2*listC) + title and total rows(5) + space (5) 
								it =it +sRows+(2*listC)+tot1+tot2+title2+space1;//next agency
							
		
						//printing area for each cell
						listCP=listCP + ((2*listC)+sRows+tot1+tot2+space1+title2+2);
						//if location criteria is "ALL"
					   // we will get the data for Summary Report 
                        if(location.Equals("X"))
					    {
							 dsRegorUSTotal=GetSummaryTotal(location,agency,cymonthStart,cymonthEnd,p,submissionId);
                             DataTable table5 = dsRegorUSTotal.Tables[0];
							 DataView dv4 = table5.DefaultView;
							//map data into sheet
							SAWorksheet Summarysheet;
							Summarysheet= xlApp.Worksheets[2];		
							foreach (DataRowView row in dv4)	//loop starts here
							{
								string rw = row[0].ToString();
								string cellvalue = row[1].ToString();
								//double cellvalue = Convert.ToDouble(cellvalueS);
														
								MapSummaryData(rw,cellvalue,Summarysheet,p);                                
							}
							FormatSummaryData(Summarysheet);								
							Summarysheet.Cells[summaryRow,2].Value = strState;
							Summarysheet.Cells[summaryRow,11].Value=totalRowBenefits;
							totalRowBenefits=0;							
							summaryRow=summaryRow+1;
						 }
							//if location criteria is "Region"
							// we will get the data for Summary Report 
					     else if (Convert.ToInt32(location)<0)
						 {
							 dsRegorUSTotal=GetSummaryTotal(location,agency,cymonthStart,cymonthEnd,p,submissionId);
							 DataTable table5 = dsRegorUSTotal.Tables[0];  
							 DataView dv4 = table5.DefaultView;
							SAWorksheet Summarysheet;
							Summarysheet= xlApp.Worksheets[2];	
							//map data into sheet
							foreach (DataRowView row in dv4)	//loop starts here
							{
								string rw = row[0].ToString();
								string cellvalue = row[1].ToString();
								//double cellvalue = Convert.ToDouble(cellvalueS);
															
								MapSummaryData(rw,cellvalue,Summarysheet,p);								
							}
							FormatSummaryData(Summarysheet);
							Summarysheet.Cells[summaryRow,2].Value = strState;
							Summarysheet.Cells[summaryRow,11].Value=totalRowBenefits;
							totalRowBenefits=0;
							summaryRow=summaryRow+1;
						 }
								
						}
						
						//set printing area
						sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,listCP,7);
							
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
			
			string row = rw.Substring(2);
			switch(row)
			{	
				//Disaster type
				case "7A1":
					if(cellvalue=="1.000000")
						sheet.Cells[summaryRow,3].Value = "Flood";
					if(cellvalue=="2.000000")
						sheet.Cells[summaryRow,3].Value = "Hurricane";
					if(cellvalue=="3.000000")
						sheet.Cells[summaryRow,3].Value = "Tornado";
					if(cellvalue=="4.000000")
						sheet.Cells[summaryRow,3].Value = "Earthquake";
					if(cellvalue=="5.000000")
						sheet.Cells[summaryRow,3].Value = "Winter Storm";
					if(cellvalue=="6.000000")
						sheet.Cells[summaryRow,3].Value = "Wildfire";
					if(cellvalue=="9.000000")
						sheet.Cells[summaryRow,3].Value = "Other";
					break;									
                // # project Areas
				case "111":
                    sheet.Cells[summaryRow, 4].Value = Convert.ToDecimal(cellvalue);
					totalRegorUsprojectAreas =totalRegorUsprojectAreas+Convert.ToDecimal(cellvalue);
					break;
               // New approved Households
				case "11T1":
                    sheet.Cells[summaryRow, 5].Value = Convert.ToDecimal(cellvalue);
					totalNewHouseHolds=totalNewHouseHolds+Convert.ToDecimal(cellvalue);
					totalHouseHolds=totalHouseHolds+Convert.ToDecimal(cellvalue);
					break;
			   //New approved Persons		
				case "11T2":
                    sheet.Cells[summaryRow, 6].Value = Convert.ToDecimal(cellvalue);
					totalNewPersons=totalNewPersons+Convert.ToDecimal(cellvalue);
                    totalPersons=totalPersons+Convert.ToDecimal(cellvalue);
					break;
                //New approved Benefits
				case "11T3":
                    sheet.Cells[summaryRow, 7].Value = Convert.ToDecimal(cellvalue);
					totalNewBenefits=totalNewBenefits+Convert.ToDecimal(cellvalue);
					totalRowBenefits=totalRowBenefits+Convert.ToDecimal(cellvalue);
                    totalBenefits=totalBenefits+Convert.ToDecimal(cellvalue);
					break;
                //Ongoing HouseHolds
				case "11T5":
                    sheet.Cells[summaryRow, 8].Value = Convert.ToDecimal(cellvalue);
					totalOngoingHouseHolds=totalOngoingHouseHolds+Convert.ToDecimal(cellvalue); 
					totalHouseHolds=totalHouseHolds+Convert.ToDecimal(cellvalue); 
					break;
                //Ongoing Persons
				case "11T6":
                    sheet.Cells[summaryRow, 9].Value = Convert.ToDecimal(cellvalue);
					totalOngoingPersons=totalOngoingPersons+Convert.ToDecimal(cellvalue);
					totalPersons=totalPersons+Convert.ToDecimal(cellvalue);
					break;
               //Ongoing Benefits
				case "11T7":
                    sheet.Cells[summaryRow, 10].Value = Convert.ToDecimal(cellvalue);
					totalOngoingBenefits=totalOngoingBenefits+ Convert.ToDecimal(cellvalue);
					totalBenefits=totalBenefits+Convert.ToDecimal(cellvalue);
					totalRowBenefits=totalRowBenefits+Convert.ToDecimal(cellvalue);
					break;
                //Month-Year
				case "92":	
					
					switch(cellvalue.Substring(4,2))
					{
					  case "01":
					    sheet.Cells[summaryRow,1].Value="Jan - "+cellvalue.Substring(2,2);
					    break;
						case "02":
						  sheet.Cells[summaryRow,1].Value="Feb - "+cellvalue.Substring(2,2);
						  break;
						case "03":
							sheet.Cells[summaryRow,1].Value="Mar - "+cellvalue.Substring(2,2);
							break;
						case "04":
							sheet.Cells[summaryRow,1].Value="Apr - "+cellvalue.Substring(2,2);
							break;
						case "05":
							sheet.Cells[summaryRow,1].Value="May - "+cellvalue.Substring(2,2);
							break;
						case "06":
							sheet.Cells[summaryRow,1].Value="Jun - "+cellvalue.Substring(2,2);
							break;
						case "07":
							sheet.Cells[summaryRow,1].Value="Jul - "+cellvalue.Substring(2,2);
							break;
						case "08":
							sheet.Cells[summaryRow,1].Value="Aug - "+cellvalue.Substring(2,2);
							break;
						case "09":
							sheet.Cells[summaryRow,1].Value="Sep - "+cellvalue.Substring(2,2);
							break;
						case "10":
							sheet.Cells[summaryRow,1].Value="Oct - "+cellvalue.Substring(2,2);
							break;
						case "11":
							sheet.Cells[summaryRow,1].Value="Nov - "+cellvalue.Substring(2,2);
							break;
						case "12":
							sheet.Cells[summaryRow,1].Value="Dec - "+cellvalue.Substring(2,2);
							break;
					}	
					break;			
			
			    }				

		}
        /*
		 *Format the Summary Report format 
		 */
		protected void FormatSummaryData(SAWorksheet sheet)
		{

			if(summaryRow>9)
			{
				//"Month-Year" column
				sheet.Cells[summaryRow,1].Format= sheet.Cells[summaryRow-1,1].Format;
				//"State" column
				sheet.Cells[summaryRow,2].Format= sheet.Cells[summaryRow-1,2].Format;
				//"Type of Disaster" column 
				sheet.Cells[summaryRow,3].Format= sheet.Cells[summaryRow-1,3].Format;
				//"# Project Areas" column
				sheet.Cells[summaryRow,4].Format= sheet.Cells[summaryRow-1,4].Format;
				//"New Approved Households" column
				sheet.Cells[summaryRow,5].Format= sheet.Cells[summaryRow-1,5].Format;
				//"New Approved Persons" column
				sheet.Cells[summaryRow,6].Format= sheet.Cells[summaryRow-1,6].Format;
				//"New Approved Total Benefits" column
				sheet.Cells[summaryRow,7].Format= sheet.Cells[summaryRow-1,7].Format;
                //"Ongoing Approved Households" column
				sheet.Cells[summaryRow,8].Format= sheet.Cells[summaryRow-1,8].Format;
				//"Ongoing Approved Persons" column
				sheet.Cells[summaryRow,9].Format= sheet.Cells[summaryRow-1,9].Format;
				//"Ongoing Approved Benefits" column
				sheet.Cells[summaryRow,10].Format= sheet.Cells[summaryRow-1,10].Format;
				//"Total New+Ongoing Benefits" column
				sheet.Cells[summaryRow,11].Format= sheet.Cells[summaryRow-1,11].Format;				
			}
		}

		protected void FormatData(SAWorksheet sheet)
		{
			
			// borders on first menu
			for(int row = sRows+1+it; row<=sRows+listC+it ; row++)
			{
				sheet.Cells[row,3].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft,SABorderLineStyle.sadgThin);
				sheet.Cells[row,7].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight,SABorderLineStyle.sadgThin);
					
				if(row==listC+it+sRows)
				{
					for(int col=3; col<8; col++)
					{
						sheet.Cells[row,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgThin);
						sheet.Cells[row+1,col].Format.Font.Bold = 1;
					}
				}
			}
			
			//second menu title row
			sheet.Cells.MergeCells(sRows+tot1+space1+listC+it+1,2,1,2);
			 sheet.Cells[sRows+tot1+space1+listC+it+1,2].Value = xlApp.Worksheets[1].Cells[23,2].Value;
			 sheet.Cells[sRows+tot1+space1+listC+it+1,2].Format = sheet.Cells[18,2].Format;
			
			for(int i = 3; i<7; i++)
			{
				sheet.Cells.MergeCells(sRows+tot1+space1+2+listC+it,i,2,1);
				 sheet.Cells[sRows+tot1+space1+2+listC+it,i].Format = sheet.Cells[19,i].Format;
				sheet.Cells[sRows+tot1+space1+2+listC+it,i].Value = xlApp.Worksheets[1].Cells[24,i].Value;
			
			}

			


			//borders second menu 28
			int r=sRows+tot1+space1+title2+1+listC+it;
			for(int c=0;c<listC;c++)
			{
				sheet.Cells[r+c,3].Value = sheet.Cells[21+it+c,3].Value;
				sheet.Cells[r+c,3].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft,SABorderLineStyle.sadgThin);
				sheet.Cells[r+c,6].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight,SABorderLineStyle.sadgThin);
									
				if(c==listC-1)
					for(int col=3; col<7; col++)
					{
						sheet.Cells[r+c,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom,SABorderLineStyle.sadgThin);;
						sheet.Cells[r+c+1,col].Format.Font.Bold = 1;

						
					}
			}


			// Format fields
			if(it!=0)
			{

				//header
				sheet.Cells[7+it,7].Format= sheet.Cells[2,7].Format;
				sheet.Cells[8+it,7].Format = sheet.Cells[3,7].Format;
				sheet.Cells[7+it,7].Value = sheet.Cells[2,7].Value;
				sheet.Cells[8+it,7].Value = sheet.Cells[3,7].Value;
			
				sheet.Cells[7+it,1].Format = sheet.Cells[3,1].Format;	
				sheet.Cells[7+it,2].Format = sheet.Cells[3,2].Format;
				sheet.Cells[7+it,1].Value = sheet.Cells[3,1].Value;	
				sheet.Cells[7+it,2].Value = sheet.Cells[3,2].Value;

				sheet.Cells[8+it,1].Format = sheet.Cells[4,1].Format;	
				sheet.Cells[8+it,2].Format = sheet.Cells[4,2].Format;
				sheet.Cells[8+it,1].Value = sheet.Cells[4,1].Value;	
				sheet.Cells[8+it,2].Value = sheet.Cells[4,2].Value;

				
				// agency name format

				sheet.Cells[7+it,5].Format= sheet.Cells[7,5].Format;

				// row 7 through 19 formatting	
				for(int s=7;s<18;s++)
				{
					sheet.Cells[s+it,3].Value = sheet.Cells[s,3].Value;
					sheet.Cells[s+it,3].Format = sheet.Cells[s,3].Format;
					sheet.Cells[s+it,4].Format = sheet.Cells[s,4].Format;
					Debug.WriteLine("s+it= "+ (s+it) );
				}
				//Presidential Declaration
				sheet.Cells[9+it,5].Value = sheet.Cells[9,5].Value;
				sheet.Cells[9+it,5].Format = sheet.Cells[9,5].Format;
				sheet.Cells[9+it,6].Format = sheet.Cells[9,6].Format;

				sheet.Cells[7+it,4].Format = sheet.Cells[7,4].Format;
			
				//New Applicant Households Approved title
				sheet.Cells[18+it,2].Format = sheet.Cells[18,2].Format;
				sheet.Cells[18+it,2].Value = sheet.Cells[18,2].Value;
		


				// first menu
				for(int i = 3; i<8; i++)
				{
					sheet.Cells.MergeCells(19+it,i,2,1);
					sheet.Cells[19+it,i].Format = sheet.Cells[19,i].Format;
					sheet.Cells[19+it,i].Value = sheet.Cells[19,i].Value;	
				}
				
				// Grand Total Cell
				sheet.Cells.MergeCells(11+it,6,2,2);
				sheet.Cells[11+it,6].Format = sheet.Cells[11,6].Format;
				sheet.Cells[11+it,6].Value = sheet.Cells[11,6].Value;

				sheet.Cells.MergeCells(13+it,6,1,2);
				sheet.Cells[13+it,6].Format = sheet.Cells[13,6].Format;
				sheet.Cells[13+it,7].Format = sheet.Cells[13,7].Format;
				
			}
			
		}

		protected void MapData(string rw, string cellvalue,SAWorksheet sheet,int p)
		{
			// Map Data
			
			string row = rw.Substring(2);
				switch(row)
				{	
					case "10A1":
						if(cellvalue=="1.000000")
						sheet.Cells[14+it,4].Value = "1 Month Maximum Allotment";
						break;

					case "10D1":
						if(cellvalue=="1.000000")
						sheet.Cells[15+it,4].Value = "Supplement Up to the Max. Allotment";
						break;

					case "10G1":
						if(cellvalue=="1.000000")
						sheet.Cells[16+it,4].Value = "YES";
						if(cellvalue=="0.000000")
							sheet.Cells[16+it,4].Value = "NO";
						break;
					
					case "61":
						if(cellvalue=="1.000000")
							sheet.Cells[9+it,6].Value = "YES";
						if(cellvalue=="0.000000")
							sheet.Cells[9+it,6].Value = "NO";
						break;
					case "7A1":
						if(cellvalue=="1.000000")
						sheet.Cells[10+it,4].Value = "Flood";
						if(cellvalue=="2.000000")
						sheet.Cells[10+it,4].Value = "Hurricane";
						if(cellvalue=="3.000000")
						sheet.Cells[10+it,4].Value = "Tornado";
						if(cellvalue=="4.000000")
						sheet.Cells[10+it,4].Value = "Earthquake";
						if(cellvalue=="5.000000")
						sheet.Cells[10+it,4].Value = "Winter Storm";
						if(cellvalue=="6.000000")
						sheet.Cells[10+it,4].Value = "Wildfire";
						if(cellvalue=="9.000000")
						sheet.Cells[10+it,4].Value = "Other";
						break;

					case "7A2":
						sheet.Cells[10+it,4].Value = "Other - " +cellvalue; 
						break;

					case"112":
                        sheet.Cells[sRows + 1 + it + numL2, 4].Value = Convert.ToDecimal(cellvalue);
						numL2++;
						break;
					case"113":
                        sheet.Cells[sRows + 1 + it + numL3, 5].Value = Convert.ToDecimal(cellvalue);
						numL3++;
						break;
					case"114":
                        sheet.Cells[sRows + 1 + it + numL4, 6].Value = Convert.ToDecimal(cellvalue);
						numL4++;
						break;
					case"115":
                        sheet.Cells[sRows + 1 + it + numL5, 7].Value = Convert.ToDecimal(cellvalue);
						numL5++;
						break;
					case"116":
                        sheet.Cells[sRows + tot1 + space1 + title2 + 1 + listC + it + numL6, 4].Value = Convert.ToDecimal(cellvalue);
						numL6++;
						break;
					case"117":
                        sheet.Cells[sRows + tot1 + space1 + title2 + 1 + listC + it + numL7, 5].Value = Convert.ToDecimal(cellvalue);
						numL7++;
						break;
					case"118":
                        sheet.Cells[sRows + tot1 + space1 + title2 + 1 + listC + it + numL8, 6].Value = Convert.ToDecimal(cellvalue);
						numL8++;
						break;
					case"11T8":
                        sheet.Cells[13 + it, 6].Value = Convert.ToDecimal(cellvalue);
						break;
					

					case "111":
                        sheet.Cells[sRows + 1 + it + listC, 3].Value = cellvalue;
						listC++;
						break;

					case "11T1":	
						sheet.Cells[sRows+1+it+listC,3].Value = "TOTAL";
                        sheet.Cells[sRows + 1 + it + listC, 4].Value = Convert.ToDecimal(cellvalue);
						break;
					
					case "11T2":
                        sheet.Cells[sRows + 1 + it + listC, 5].Value = Convert.ToDecimal(cellvalue);
						break;

					case "11T3":
                        sheet.Cells[sRows + 1 + it + listC, 6].Value = Convert.ToDecimal(cellvalue);
						break;

					case "11T4":
                        sheet.Cells[sRows + 1 + it + listC, 7].Value = Convert.ToDecimal(cellvalue);
						break;


					case "11T5":
                        sheet.Cells[sRows + tot1 + space1 + title2 + 1 + (2 * listC) + it, 4].Value = Convert.ToDecimal(cellvalue);
						sheet.Cells[sRows+tot1+space1+title2+1+(2*listC)+it,3].Value = "TOTAL";
						break;

					case "11T6":
                        sheet.Cells[sRows + tot1 + space1 + title2 + 1 + listC + it + listC, 5].Value = Convert.ToDecimal(cellvalue);
						break;

					case "11T7":
                        sheet.Cells[sRows + tot1 + space1 + title2 + 1 + listC + it + listC, 6].Value = Convert.ToDecimal(cellvalue);
						break;

					case "41":
                        sheet.Cells[9 + it, 4].Value = cellvalue;
						break;
					case "91":		
						benefitFrom = cellvalue.ToString();
						break;
					case "92":		
						sheet.Cells[11+it,4].Value = benefitFrom +" - "+ cellvalue;
						break;
					case "81":		
						applicationFrom = cellvalue.ToString();
						break;
					case "82":		
						sheet.Cells[12+it,4].Value = applicationFrom +" - "+ cellvalue;
						break;
				}
			//When 10A or 10D are 'Other'
			if(row.Length>2)
			{
				string rowO = rw.Substring(2,3);
			
				switch(rowO)
				{
					case "10B":
						sheet.Cells[14+it,4].Value = "Other";
						break;
			
					case "10E":
						sheet.Cells[15+it,4].Value = "Other";
						break;
				}
			}
					
			


		}

		protected void MapListData(string rw, string cellvalue,SAWorksheet sheet)
		{
			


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
				sheet.ShowGridlines = 0;
				sheet.Cells[23,2].Value="";

				sheet0.Visible=SAXlSheetVisibility.saxlSheetVeryHidden;	
		
				return sheet; 
			}
			else 
			{
				sheetNumber++;	 
				SAWorksheet sheet =xlApp.Worksheets[1].Copy();
				sheet.ShowGridlines = 0;	
				sheet.Visible=SAXlSheetVisibility.saxlSheetVisible;
				
				//clean sheet
				for ( int i=7; i<17; i++)
				sheet.Cells[i,4].Value="";

				for(int j=3; j<8;j++)
					for( int i=21;i<29;i++)
					{
						sheet.Cells[i,j].Value="";
					
					}

				for(int j=3; j<7;j++)
					for( int i=35;i<43;i++)
					{
						sheet.Cells[i,j].Value="";
						
					}
				
				sheet.Cells[23,2].Value="";

				return sheet; 

			}

		}

		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			this.TimeList = timeIn[0].ToString();
			year = timeIn[0].Substring(0,4);
			string cyStart = (Convert.ToInt32(year)-1) +"10";
			cyMonthStart = Convert.ToInt32(cyStart);
			string cyEnd = year + "09";
			cyMonthEnd = Convert.ToInt32(cyEnd);
		}
		

		protected override void GetLocationList()
		{}

	}
}