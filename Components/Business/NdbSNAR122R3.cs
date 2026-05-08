
using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Collections;
using System.Diagnostics;
using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business 
{

	public class NdbSNAR122R3 : NdbReport 
	{

		int firstloop;
		string statesql;
		int region_sa;
		int region_ito;
		int region_saito;
		/*string saito_forRegion;
		string ito_forRegion;
		string sa_forRegion;
		
		string saito_us;
		string ito_us;*/
		string sa_us;	
		string month_cy;

		DataSet dssub_query;
		//DataSet dsmaxquery;
		DataSet dsstateData;
		DataSet dsUSData;
		DataTable dt;
		//DataDet dsRegionDate;

		string EndMonth;

		string stringforRegionalCol18;
		//		int UptoThisMonth;
		string locationStr;
		//		string Stateloc;
		int reportYear,fiscalyear;
		int cutoffMonth;
		int cutoffFY; 
		string timeStr;
		string MonthAbbr;
		string location_Id;
		string form_CellId;
		//		string FormCellId;
		ArrayList nonITOArray = new ArrayList();
		ArrayList ITOArray = new ArrayList();
		//		int MonthCount;
		int month_Count;
		int notnull;
		double sumforRegionalcol18=0.0;
		//		double sumforcol18=0.0;
		double sumforcol19=0.0;
		string[] tmpStr;
		decimal[] a = new decimal[12];
		decimal[] b = new decimal[12];
		decimal[] col18val = new decimal[12]; 
		//		string tempp1;
		//		string tempp2;
		//		string tempp3;
		//		string tempp4;
		//		string tempp5;
		//		string tempp1_AFFO;
		//		string tempp2_AFFO;
		//		string tempp3_AFFO;
		//		string tempp4_AFFO;
		//		string tempp5_AFFO;

		string agency_list;
		string IT_agency_list;
		string total_agenices;
		string Sheet_Name;
		int IT_AGENCY;
		int all_region_agenices;
		int US_nonITO;
		int US_ITO;
		int US;
		int USDisplay;
		//		double noofrows = 0;
		DataSet USds;
		double total_col18=0.0;
		double count_month=0.0;
		//col15Total/notnullcol15
		int row1,row2,row3,row4,row5,row6,row7,row8,row9,row10,row11,row12;
		


		int Regional_nonITO;
		int Regional_ITO;
		int Regional_SA_IT;
		int USnonITO;
		int USITO;
		int US_nonITO_ITO;
		
		





		
		//		int DataColumnNumber = 6;
		protected string[] timeArray;
		private string sqlTime, sqlLocation;
		//static int counter=0;

		
		string  cymonthJuly;
		string CYMonthStart,CYMonthEnd, FYCYMonthEnd;

		string year;
		
		//Variables used in this program

		int [] couponTotal = new int[36];
		int [] couponStateTotal = new int[36];
		int [] couponRegionTotal = new int[36];
		double [] coupon_US_Total = new double[36];
		string monthbymonth = ""; 
		SAWorksheet newsheet;
		SAWorksheet sheet;

		
		int clearRow;
		int worksheetCount;

		string FYHeader = "";

		public NdbSNAR122R3() 
		{
			//this.ReportName = "SC12";
			this.ReportName = "SNAR122R3";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{

			string sqlHeaderLoc, Region;//, State;
			//			string sqlTest;
			//			MonthCount = 12;			
			timeStr = this.TimeIn.Split(new Char[]{','})[0];
			string projectStr = this.ProjectIn;		
			
			reportYear = Convert.ToInt32(timeStr.Substring(0,4));

			cymonthJuly = (reportYear) + "07";

			year = Convert.ToString(reportYear);

			CYMonthStart = (reportYear-1) + "10";	
			
			CYMonthEnd = timeStr;
			if(timeStr.Length ==4 )
			{
				CYMonthEnd = reportYear.ToString() + "09";
				FYCYMonthEnd=reportYear.ToString() + "09";
				//				MonthCount = 12;
				FYHeader = "FISCAL YEAR : " + reportYear.ToString();
				//FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU SEP " + reportYear.ToString();
			}
			else if (timeStr.Length == 6 )
			{
				if (Convert.ToInt32(timeStr.Substring(4,2)) > 9)
				{
					reportYear = Convert.ToInt32(timeStr.Substring(0,4));
					CYMonthStart = reportYear.ToString() + "10";
					fiscalyear = reportYear+1;
					FYCYMonthEnd=fiscalyear.ToString() + "09";
				}
				else
				{
					reportYear = Convert.ToInt32(timeStr.Substring(0,4));
					CYMonthStart = Convert.ToString(reportYear-1) + "10";
					fiscalyear = reportYear;
					FYCYMonthEnd=fiscalyear.ToString() + "09";
				}				

				//Commented on March 20	
				CYMonthEnd = timeStr;
				//CYMonthEnd = timeStr.Substring(0,4) + "09";
				//string test = timeStr.Substring(4);
				
				//
				//				MonthCount = 3 + Convert.ToInt32(timeStr.Substring(4,2));
				MonthAbbr = GetMonthAbbreviation(timeStr.Substring(4,2)).ToUpper();
				FYHeader = "FISCAL YEAR : " + fiscalyear.ToString();
				//FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU " + MonthAbbr +" "+ reportYear.ToString();
			}		

			sqlTime = "CYMONTH BETWEEN '" + CYMonthStart + "' AND '" +
				CYMonthEnd + "'";
			
			for ( int monthGroup = Convert.ToInt32(CYMonthStart); monthGroup <= Convert.ToInt32(CYMonthEnd); monthGroup++)
			{
				monthbymonth = monthbymonth + monthGroup + ",";
				//int len = monthbymonth.Length;
				if ( (monthGroup % 100) ==12 )
				{
					monthGroup = monthGroup + 88;
				}
			}


			xlApp = new SAExcelApplication();
			//MAmara CER1617
			if(Convert.ToInt32(CYMonthStart) >= 200910)
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR122R3_09.xlsx",false);
			else	
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR122R3.xlsx",false);

			/*
			 * 
			 */
			locationStr = this.LocationIn.Split(new Char[]{','})[0];


			if ( locationStr == "X")
			{	
				//string USALL = "Select * from TRegion where RegionId NOT IN ('-1','-2')";
				string USALL = "Select * from TRegion where RegionId IN (-8,-7,-6,-5,-4,-3,-2)";
				DataSet  ds_USALL = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, USALL);

				for(int ALL=0;ALL<ds_USALL.Tables[0].Rows.Count;ALL++)
				{
					agency_list = "";
					IT_agency_list="";
					sumforRegionalcol18=0.0;
					for (int z=0;z<12;z++)
					{
						col18val[z]=0;
						a[z]=0;}


					locationStr = ds_USALL.Tables[0].Rows[ALL][0].ToString();
					string statebystate = "Select * from TState where RegionId="+ locationStr;
					DataSet  ds_statebystate = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, statebystate);

					// RUN STORED PROCEDURE FOR STATE
					string stateData = " Exec POutputReportSNAR122 @RegionId='" + locationStr + "'" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
					dsstateData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, stateData);

					
					//for NonIndian Tribes
					for (int i=0 ; i<ds_statebystate.Tables[0].Rows.Count; i++)
					{
						//Getting Complete DataSet for one location
						DataSet ds = GetSubmission798Data(ds_statebystate.Tables[0].Rows[i][0].ToString());
						//Build pages of non-Indian SAs
						nonITOstate(ds,ds_statebystate.Tables[0].Rows[i][2].ToString(),ds_statebystate.Tables[0].Rows[i][0].ToString());

						DataSet dsAgenciesfor_State = GetAgencyIdforStateOnly (ds_statebystate.Tables[0].Rows[i][0].ToString());
						for ( int j=0; j<dsAgenciesfor_State.Tables[0].Rows.Count; j++)
						{
							string non_ITagencyds = dsAgenciesfor_State.Tables[0].Rows[j][1].ToString();
							if (non_ITagencyds.Substring(2,3)!= "990")
							{								
								agency_list = agency_list + "'"+ dsAgenciesfor_State.Tables[0].Rows[j][1].ToString()+"',";
								//Sheet_Name =  ds_USALL.Tables[0].Rows[0][2].ToString()+ "SA";
							}
						}
						agency_list = agency_list.Trim();
					}
					agency_list = agency_list.TrimEnd(',');
					total_agenices = agency_list;
					agency_list = "(" + agency_list + ")";
					Sheet_Name =  ds_USALL.Tables[0].Rows[ALL][2].ToString()+ "SA";
					//NON-ITO(SA) Region Sheet
					region_sa++;
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);

					//Check for any Indian Tribes in region
					string ITO_COUNT =	" select APFW.agencyid  from tagency_program_formwhen APFW INNER JOIN TAgency A ON " +
						" APFW.AgencyId = A.AgencyId  AND APFW.FormId = '798'  AND APFW.ProgramId = 'WIC'  and " +
						" APFW.cymonthstart <= " + CYMonthEnd + " and APFW.cymonthend >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId " +
						" AND S.RegionId = " + locationStr+ " AND A.AGENCYID LIKE '__990%'";
							
					DataSet dsITO_COUNT = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ITO_COUNT);
					if(dsITO_COUNT.Tables[0].Rows.Count !=0)
					{				

						//for Indian Tribes
						for (int i=0 ; i<ds_statebystate.Tables[0].Rows.Count; i++)
						{
							//Geeting Complete DataSet for one location
							DataSet ds = GetSubmission798Data(ds_statebystate.Tables[0].Rows[i][0].ToString());
							//Build pages of non-Indian SAs
							ITOstate(ds,ds_statebystate.Tables[0].Rows[i][2].ToString(),ds_statebystate.Tables[0].Rows[i][0].ToString());

							DataSet dsAgenciesfor_State = GetAgencyIdforStateOnly (ds_statebystate.Tables[0].Rows[i][0].ToString());
							for ( int j=0; j<dsAgenciesfor_State.Tables[0].Rows.Count; j++)
							{
								string ITagencyds = dsAgenciesfor_State.Tables[0].Rows[j][1].ToString();
								if (ITagencyds.Substring(2,3)== "990")
								{
								
									IT_AGENCY++;
									IT_agency_list = IT_agency_list + "'" + dsAgenciesfor_State.Tables[0].Rows[j][1].ToString()+ "'"+",";
									IT_agency_list = IT_agency_list.Trim();
									
								}
							}
						
						}
						IT_agency_list = IT_agency_list.TrimEnd(',');
						total_agenices = total_agenices + "," + IT_agency_list;
						IT_agency_list = "(" + IT_agency_list + ")";
						//function for IT region
						Sheet_Name = ds_USALL.Tables[0].Rows[ALL][2].ToString()+ "ITO";
						
						region_ito++;
						nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
						IT_AGENCY=0;
					
						total_agenices = "(" + total_agenices + ")";	
						//function for summing IT and nonITO
						all_region_agenices++;
						Sheet_Name = ds_USALL.Tables[0].Rows[ALL][2].ToString()+ "TOTAL";
						
						region_saito++;
						nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
						all_region_agenices=0;
					}
				}
					
				string USALLData = " Exec POutputReportSNAR122 @AllRegion=1" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
				dsUSData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, USALLData);
				//US Total for nonITO's
				US_nonITO++;
				Sheet_Name = "US SA";
				nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
				US_nonITO=0;

				//US Total for ITO's
				US_ITO++;
				Sheet_Name = "US ITO";
				nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
				US_ITO=0;

				//US TOTAL(SA and ITO)
				US++;
				Sheet_Name = "US TOTAL";
				nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
				US=0;
				





						

			}  //for individual states
			else if ( Convert.ToInt32(locationStr) > 0 && Convert.ToInt32(locationStr) < 80 )
			{
				
				//Geeting Complete DataSet for one location
				DataSet ds = GetSubmission798Data(locationStr);
				string shortstatename = "Select * from tstate where stateid=" + locationStr;
				DataSet dsshortstatename = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, shortstatename);

				// RUN STORED PROCEDURE FOR STATE
				//string stateData = " Exec POutputReportSNAR122 @StateId='" + locationStr + "'";
				string stateData = " Exec POutputReportSNAR122 @StateId='" + locationStr + "'" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
				dsstateData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, stateData);



				//Build pages of non-Indian SAs
				nonITOstate(ds,dsshortstatename.Tables[0].Rows[0][2].ToString(),locationStr);
				
				//Build pages of ITO
				ITOstate(ds,dsshortstatename.Tables[0].Rows[0][2].ToString(),locationStr);

				
					
				//COMMMENTED ON JAN 11 FOR TESTING CT ONLY
					
				//US Total for nonITO's
				string USALLData = " Exec POutputReportSNAR122 @AllRegion=1" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
				dsUSData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, USALLData);
				US_nonITO++;
				Sheet_Name = "US SA";
				nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
				US_nonITO=0;
					
				
				//US Total for ITO's
				US_ITO++;
				Sheet_Name = "US ITO";
				nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
				US_ITO=0;
					
					
				//US TOTAL(SA and ITO)
				US++;
				Sheet_Name = "US TOTAL";
				nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
				US=0;
					
					

				
			}
				//for states included inside DOD
			else if ( Convert.ToInt32(locationStr) > 79 && Convert.ToInt32(locationStr) <100 )
			{
				
				

			}
				//This loop is for any substates and substates agencies (Result of CER 1330)
			else if ( locationStr.Length >=7 )
			{

				// RUN STORED PROCEDURE FOR STATE
				string RegionData = " Exec POutputReportSNAR122 @StateId='" + locationStr.Substring(0,2).Trim() + "'" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
				dsstateData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RegionData);				

				DataSet ds = GetSubmission798Data(locationStr.Substring(0,2).Trim());
				
				string agencylist = " SELECT AGENCYID,AGENCYPARENT FROM TAGENCY WHERE " +
					" AGENCYPARENT='" + locationStr+"'";
				DataSet dsagencylist = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, agencylist);				

				if (dsagencylist.Tables[0].Rows.Count==0)
				{
					DataSet checkdataSet = checkdatainsubstate(locationStr);					
					worksheetCount++;
					newsheet = createOneSheet();
					if (checkdataSet.Tables[0].Rows.Count==0)
					{
						newsheet.Cells[6,1].Value = "NO DATA FOUND FOR THE SELECTION CRITERIA"; 
						newsheet.Name = locationStr;
					}
					else
					{
						worksheetCount++;
						newsheet = createOneSheet();
						newsheet.Name = locationStr;
						DataView dv = ds.Tables[0].DefaultView;
						BindData(dv,newsheet,locationStr,Convert.ToInt32(locationStr.Substring(0,2).Trim()));
					}
				}
				else // IF THERE ARE MULTIPLE RECORDS FOR AGNECY LISTING
				{
					DataSet checkdataSet = checkdatainsubstate(locationStr);
					
					worksheetCount++;
					newsheet = createOneSheet();
					newsheet.Name = locationStr;
					if (checkdataSet.Tables[0].Rows.Count==0)
					{
						newsheet.Cells[6,1].Value = "NO DATA FOUND FOR THE SELECTION CRITERIA"; 
						newsheet.Name = locationStr;
					}
					else
					{
						DataView dv = ds.Tables[0].DefaultView;
						BindData(dv,newsheet,locationStr,Convert.ToInt32(locationStr.Substring(0,2).Trim()));
					}
					
					// FOR CHILD AGENCIES
					for (int list=0;list<dsagencylist.Tables[0].Rows.Count;list++)
					{
						//Checking if Child agnecy is different then Parent agency 
						if ( dsagencylist.Tables[0].Rows[list]["AGENCYID"].ToString().Trim() != dsagencylist.Tables[0].Rows[list]["AGENCYPARENT"].ToString().Trim() )
						{
							for ( int k=0; k<ds.Tables[0].Rows.Count;k++)
							{
								if (dsagencylist.Tables[0].Rows[list]["AGENCYID"].ToString().Trim()==ds.Tables[0].Rows[k]["AgencyId"].ToString().Trim())
								{
									firstloop++;
									if(firstloop==1)
									{
									

										//if ( checkdataSet.Tables[0].Rows.Count>0 &&
										worksheetCount++;
										newsheet = createOneSheet();
										newsheet.Name = locationStr;
										DataView dv1 = ds.Tables[0].DefaultView;
										BindData(dv1,newsheet,dsagencylist.Tables[0].Rows[list]["AGENCYID"].ToString().Trim(),Convert.ToInt32(locationStr.Substring(0,2).Trim()));
									}
								}
								firstloop=0;

							}//CLOSING INNER FOR
						}
						

					}//CLOSING OUTER FOR

				}//CLOSING ELSE

			}//CLOSING ELSE IF

			else if (Convert.ToInt32(locationStr) < 0) 
			{

				sqlLocation = "RegionId = " + locationStr;
			
				sqlHeaderLoc = "SELECT Name FROM TRegion WHERE RegionId = " + locationStr;
				DataSet dataHL = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlHeaderLoc);
				Region = dataHL.Tables[0].Rows[0][0].ToString();
				Region = "Region:" + Region.Replace(" Region", "");
				//				State ="";

				//DOD Region
				if ( Convert.ToInt32(locationStr)==-1)
				{
					worksheetCount++;
					newsheet = createOneSheet();
					

					newsheet.Name = "DOD";
					newsheet.Cells[4,4].Value = "NO DATA FOUND FOR THE SELECTION CRITERIA";					
				}
				
				// Western Region
				if(Convert.ToInt32(locationStr)==-2)
				{
					string statebystate = "Select * from TState where RegionId="+ locationStr;
					DataSet  ds_statebystate = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, statebystate);

					// RUN STORED PROCEDURE FOR STATE
					string RegionData = " Exec POutputReportSNAR122 @RegionId='" + locationStr + "'" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
					dsstateData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RegionData);
					
					//for NonIndian Tribes
					for (int i=0 ; i<ds_statebystate.Tables[0].Rows.Count; i++)
					{
						//Geeting Complete DataSet for one location
						DataSet ds = GetSubmission798Data(ds_statebystate.Tables[0].Rows[i][0].ToString());
						//Build pages of non-Indian SAs
						nonITOstate(ds,ds_statebystate.Tables[0].Rows[i][2].ToString(),ds_statebystate.Tables[0].Rows[i][0].ToString());

						DataSet dsAgenciesfor_State = GetAgencyIdforStateOnly (ds_statebystate.Tables[0].Rows[i][0].ToString());
						for ( int j=0; j<dsAgenciesfor_State.Tables[0].Rows.Count; j++)
						{
							string non_ITagencyds = dsAgenciesfor_State.Tables[0].Rows[j][1].ToString();
							if (non_ITagencyds.Substring(2,3)!= "990")
							{								
								agency_list = agency_list + "'"+ dsAgenciesfor_State.Tables[0].Rows[j][1].ToString()+"'"+",";
							}
						}
						agency_list = agency_list.Trim();
					}
					agency_list = agency_list.TrimEnd(',');
					total_agenices = agency_list;
					agency_list = "(" + agency_list + ")";
					Sheet_Name = "WRO SA";
					region_sa++;
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					
					//Check for any Indian Tribes in region
					string ITO_COUNT =	" select APFW.agencyid  from tagency_program_formwhen APFW INNER JOIN TAgency A ON " +
						" APFW.AgencyId = A.AgencyId  AND APFW.FormId = '798'  AND APFW.ProgramId = 'WIC'  and " +
						" APFW.cymonthstart <= " + CYMonthEnd + " and APFW.cymonthend >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId " +
						" AND S.RegionId = " + locationStr+ " AND A.AGENCYID LIKE '__990%'";
							
					DataSet dsITO_COUNT = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ITO_COUNT);
					if(dsITO_COUNT.Tables[0].Rows.Count !=0)
					{				

						//for Indian Tribes
						for (int i=0 ; i<ds_statebystate.Tables[0].Rows.Count; i++)
						{
							//Geeting Complete DataSet for one location
							DataSet ds = GetSubmission798Data(ds_statebystate.Tables[0].Rows[i][0].ToString());
							//Build pages of non-Indian SAs
							ITOstate(ds,ds_statebystate.Tables[0].Rows[i][2].ToString(),ds_statebystate.Tables[0].Rows[i][0].ToString());

							DataSet dsAgenciesfor_State = GetAgencyIdforStateOnly (ds_statebystate.Tables[0].Rows[i][0].ToString());
							for ( int j=0; j<dsAgenciesfor_State.Tables[0].Rows.Count; j++)
							{
								string ITagencyds = dsAgenciesfor_State.Tables[0].Rows[j][1].ToString();
								if (ITagencyds.Substring(2,3)== "990")
								{
								
									IT_AGENCY++;
									IT_agency_list = IT_agency_list + "'" + dsAgenciesfor_State.Tables[0].Rows[j][1].ToString()+"'"+",";
									IT_agency_list = IT_agency_list.Trim();
								}
							}
						
						}
						IT_agency_list = IT_agency_list.TrimEnd(',');
						total_agenices = total_agenices + "," + IT_agency_list;
						IT_agency_list = "(" + IT_agency_list + ")";
						//function for IT region
						Sheet_Name = "WRO ITO";
						region_ito++;
						nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
						IT_AGENCY=0;
					
						total_agenices = "(" + total_agenices + ")";	
						//function for summing IT and nonITO
						all_region_agenices++;
						Sheet_Name = "WRO TOTAL";
						region_saito++;
						nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
						all_region_agenices=0;
					}
					
					//US Total for nonITO's
					string USALLData = " Exec POutputReportSNAR122 @AllRegion=1" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
					dsUSData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, USALLData);
					//US Total for nonITO's
					US_nonITO++;
					Sheet_Name = "US SA";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US_nonITO=0;

					//US Total for ITO's
					US_ITO++;
					Sheet_Name = "US ITO";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US_ITO=0;

					//US TOTAL(SA and ITO)
					US++;
					Sheet_Name = "US TOTAL";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US=0;
					
				}

			
				//Mountain Plains

				if(Convert.ToInt32(locationStr)==-3)
				{	
					string statebystate = "Select * from TState where RegionId="+ locationStr;
					DataSet  ds_statebystate = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, statebystate);

					// RUN STORED PROCEDURE FOR STATE
					string RegionData = " Exec POutputReportSNAR122 @RegionId='" + locationStr + "'" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
					dsstateData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RegionData);

					
					//for NonIndian Tribes
					for (int i=0 ; i<ds_statebystate.Tables[0].Rows.Count; i++)
					{
						//Geeting Complete DataSet for one location
						DataSet ds = GetSubmission798Data(ds_statebystate.Tables[0].Rows[i][0].ToString());
						//Build pages of non-Indian SAs
						nonITOstate(ds,ds_statebystate.Tables[0].Rows[i][2].ToString(),ds_statebystate.Tables[0].Rows[i][0].ToString());

						DataSet dsAgenciesfor_State = GetAgencyIdforStateOnly (ds_statebystate.Tables[0].Rows[i][0].ToString());
						for ( int j=0; j<dsAgenciesfor_State.Tables[0].Rows.Count; j++)
						{
							string non_ITagencyds = dsAgenciesfor_State.Tables[0].Rows[j][1].ToString();
							if (non_ITagencyds.Substring(2,3)!= "990")
							{								
								agency_list = agency_list + "'" + dsAgenciesfor_State.Tables[0].Rows[j][1].ToString()+"'"+",";
							}
						}
						agency_list = agency_list.Trim();
					}
					agency_list = agency_list.TrimEnd(',');
					total_agenices = agency_list;
					agency_list = "(" + agency_list + ")";
					Sheet_Name = "MPRO SA";
					region_sa++;
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);

					//Check for any Indian Tribes in region
					string ITO_COUNT =	" select APFW.agencyid  from tagency_program_formwhen APFW INNER JOIN TAgency A ON " +
						" APFW.AgencyId = A.AgencyId  AND APFW.FormId = '798'  AND APFW.ProgramId = 'WIC'  and " +
						" APFW.cymonthstart <= " + CYMonthEnd + " and APFW.cymonthend >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId " +
						" AND S.RegionId = " + locationStr+ " AND A.AGENCYID LIKE '__990%'";
							
					DataSet dsITO_COUNT = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ITO_COUNT);
					if(dsITO_COUNT.Tables[0].Rows.Count !=0)
					{				

						//for Indian Tribes
						for (int i=0 ; i<ds_statebystate.Tables[0].Rows.Count; i++)
						{
							//Geeting Complete DataSet for one location
							DataSet ds = GetSubmission798Data(ds_statebystate.Tables[0].Rows[i][0].ToString());
							//Build pages of non-Indian SAs
							ITOstate(ds,ds_statebystate.Tables[0].Rows[i][2].ToString(),ds_statebystate.Tables[0].Rows[i][0].ToString());

							DataSet dsAgenciesfor_State = GetAgencyIdforStateOnly (ds_statebystate.Tables[0].Rows[i][0].ToString());
							for ( int j=0; j<dsAgenciesfor_State.Tables[0].Rows.Count; j++)
							{
								string ITagencyds = dsAgenciesfor_State.Tables[0].Rows[j][1].ToString();
								if (ITagencyds.Substring(2,3)== "990")
								{
								
									IT_AGENCY++;
									IT_agency_list = IT_agency_list + "'" + dsAgenciesfor_State.Tables[0].Rows[j][1].ToString()+"'"+",";
									IT_agency_list = IT_agency_list.Trim();
								}
							}
						
						}
						IT_agency_list = IT_agency_list.TrimEnd(',');
						total_agenices = total_agenices + "," + IT_agency_list;
						IT_agency_list = "(" + IT_agency_list + ")";
						//function for IT region
						Sheet_Name = "MPRO ITO";
						region_ito++;
						nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
						IT_AGENCY=0;
					
						total_agenices = "(" + total_agenices + ")";	
						//function for summing IT and nonITO
						all_region_agenices++;
						Sheet_Name = "MPRO TOTAL";
						region_saito++;
						nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
						all_region_agenices=0;
					}
					
					//US Total for nonITO's
					string USALLData = " Exec POutputReportSNAR122 @AllRegion=1" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
					dsUSData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, USALLData);
					//US Total for nonITO's
					US_nonITO++;
					Sheet_Name = "US SA";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US_nonITO=0;

					//US Total for ITO's
					US_ITO++;
					Sheet_Name = "US ITO";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US_ITO=0;

					//US TOTAL(SA and ITO)
					US++;
					Sheet_Name = "US TOTAL";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US=0;
				}

				
	
				// Southwest Region
				if(Convert.ToInt32(locationStr)==-4)
				{
					string statebystate = "Select * from TState where RegionId="+ locationStr;
					DataSet  ds_statebystate = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, statebystate);

					// RUN STORED PROCEDURE FOR STATE
					string RegionData = " Exec POutputReportSNAR122 @RegionId='" + locationStr + "'" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
					dsstateData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RegionData);
					
					//for NonIndian Tribes
					for (int i=0 ; i<ds_statebystate.Tables[0].Rows.Count; i++)
					{
						//Geeting Complete DataSet for one location
						DataSet ds = GetSubmission798Data(ds_statebystate.Tables[0].Rows[i][0].ToString());
						//Build pages of non-Indian SAs
						nonITOstate(ds,ds_statebystate.Tables[0].Rows[i][2].ToString(),ds_statebystate.Tables[0].Rows[i][0].ToString());

						DataSet dsAgenciesfor_State = GetAgencyIdforStateOnly (ds_statebystate.Tables[0].Rows[i][0].ToString());
						for ( int j=0; j<dsAgenciesfor_State.Tables[0].Rows.Count; j++)
						{
							string non_ITagencyds = dsAgenciesfor_State.Tables[0].Rows[j][1].ToString();
							if (non_ITagencyds.Substring(2,3)!= "990")
							{								
								agency_list = agency_list + "'"+ dsAgenciesfor_State.Tables[0].Rows[j][1].ToString()+"'"+",";
							}
						}
						agency_list = agency_list.Trim();
					}
					agency_list = agency_list.TrimEnd(',');
					total_agenices = agency_list;
					agency_list = "(" + agency_list + ")";
					Sheet_Name = "SWRO SA";
					region_sa++;
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);

					//Check for any Indian Tribes in region
					string ITO_COUNT =	" select APFW.agencyid  from tagency_program_formwhen APFW INNER JOIN TAgency A ON " +
						" APFW.AgencyId = A.AgencyId  AND APFW.FormId = '798'  AND APFW.ProgramId = 'WIC'  and " +
						" APFW.cymonthstart <= " + CYMonthEnd + " and APFW.cymonthend >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId " +
						" AND S.RegionId = " + locationStr+ " AND A.AGENCYID LIKE '__990%'";
							
					DataSet dsITO_COUNT = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ITO_COUNT);
					if(dsITO_COUNT.Tables[0].Rows.Count !=0)
					{				

						//for Indian Tribes
						for (int i=0 ; i<ds_statebystate.Tables[0].Rows.Count; i++)
						{
							//Geeting Complete DataSet for one location
							DataSet ds = GetSubmission798Data(ds_statebystate.Tables[0].Rows[i][0].ToString());
							//Build pages of non-Indian SAs
							ITOstate(ds,ds_statebystate.Tables[0].Rows[i][2].ToString(),ds_statebystate.Tables[0].Rows[i][0].ToString());

							DataSet dsAgenciesfor_State = GetAgencyIdforStateOnly (ds_statebystate.Tables[0].Rows[i][0].ToString());
							for ( int j=0; j<dsAgenciesfor_State.Tables[0].Rows.Count; j++)
							{
								string ITagencyds = dsAgenciesfor_State.Tables[0].Rows[j][1].ToString();
								if (ITagencyds.Substring(2,3)== "990")
								{
								
									IT_AGENCY++;
									IT_agency_list = IT_agency_list + "'"+ dsAgenciesfor_State.Tables[0].Rows[j][1].ToString()+"'"+",";
									IT_agency_list = IT_agency_list.Trim();
								}
							}
						
						}
						IT_agency_list = IT_agency_list.TrimEnd(',');
						total_agenices = total_agenices + "," + IT_agency_list;
						IT_agency_list = "(" + IT_agency_list + ")";
						//function for IT region
						Sheet_Name = "SWRO ITO";
						region_ito++;
						nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
						IT_AGENCY=0;
					
						total_agenices = "(" + total_agenices + ")";	
						//function for summing IT and nonITO
						all_region_agenices++;
						Sheet_Name = "SWRO TOTAL";
						region_saito++;
						nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
						all_region_agenices=0;
					}
					
					//US Total for nonITO's
					string USALLData = " Exec POutputReportSNAR122 @AllRegion=1" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
					dsUSData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, USALLData);
					//US Total for nonITO's
					US_nonITO++;
					Sheet_Name = "US SA";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US_nonITO=0;

					//US Total for ITO's
					US_ITO++;
					Sheet_Name = "US ITO";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US_ITO=0;

					//US TOTAL(SA and ITO)
					US++;
					Sheet_Name = "US TOTAL";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US=0;
				}

				
				// Midwest Region
				if(Convert.ToInt32(locationStr)==-5)
				{
					string statebystate = "Select * from TState where RegionId="+ locationStr;
					DataSet  ds_statebystate = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, statebystate);

					// RUN STORED PROCEDURE FOR STATE
					string RegionData = " Exec POutputReportSNAR122 @RegionId='" + locationStr + "'" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
					dsstateData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RegionData);
					
					
					//for NonIndian Tribes
					for (int i=0 ; i<ds_statebystate.Tables[0].Rows.Count; i++)
					{
						//Geeting Complete DataSet for one location
						DataSet ds = GetSubmission798Data(ds_statebystate.Tables[0].Rows[i][0].ToString());
						//Build pages of non-Indian SAs
						nonITOstate(ds,ds_statebystate.Tables[0].Rows[i][2].ToString(),ds_statebystate.Tables[0].Rows[i][0].ToString());

						DataSet dsAgenciesfor_State = GetAgencyIdforStateOnly (ds_statebystate.Tables[0].Rows[i][0].ToString());
						for ( int j=0; j<dsAgenciesfor_State.Tables[0].Rows.Count; j++)
						{
							string non_ITagencyds = dsAgenciesfor_State.Tables[0].Rows[j][1].ToString();
							if (non_ITagencyds.Substring(2,3)!= "990")
							{								
								agency_list = agency_list + "'"+ dsAgenciesfor_State.Tables[0].Rows[j][1].ToString()+"'"+",";
							}
						}
						agency_list = agency_list.Trim();
					}
					agency_list = agency_list.TrimEnd(',');
					total_agenices = agency_list;
					agency_list = "(" + agency_list + ")";
					Sheet_Name = "MWRO SA";
					region_sa++;
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					
					//Check for any Indian Tribes in region
					string ITO_COUNT =	" select APFW.agencyid  from tagency_program_formwhen APFW INNER JOIN TAgency A ON " +
						" APFW.AgencyId = A.AgencyId  AND APFW.FormId = '798'  AND APFW.ProgramId = 'WIC'  and " +
						" APFW.cymonthstart <= " + CYMonthEnd + " and APFW.cymonthend >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId " +
						" AND S.RegionId = " + locationStr+ " AND A.AGENCYID LIKE '__990%'";
							
					DataSet dsITO_COUNT = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ITO_COUNT);
					if(dsITO_COUNT.Tables[0].Rows.Count !=0)
					{				

						//for Indian Tribes
						for (int i=0 ; i<ds_statebystate.Tables[0].Rows.Count; i++)
						{
							//Geeting Complete DataSet for one location
							DataSet ds = GetSubmission798Data(ds_statebystate.Tables[0].Rows[i][0].ToString());
							//Build pages of non-Indian SAs
							ITOstate(ds,ds_statebystate.Tables[0].Rows[i][2].ToString(),ds_statebystate.Tables[0].Rows[i][0].ToString());

							DataSet dsAgenciesfor_State = GetAgencyIdforStateOnly (ds_statebystate.Tables[0].Rows[i][0].ToString());
							for ( int j=0; j<dsAgenciesfor_State.Tables[0].Rows.Count; j++)
							{
								string ITagencyds = dsAgenciesfor_State.Tables[0].Rows[j][1].ToString();
								if (ITagencyds.Substring(2,3)== "990")
								{
								
									IT_AGENCY++;
									IT_agency_list = IT_agency_list +"'"+ dsAgenciesfor_State.Tables[0].Rows[j][1].ToString()+"'"+",";
									IT_agency_list = IT_agency_list.Trim();
								}
							}
						
						}
						IT_agency_list = IT_agency_list.TrimEnd(',');
						total_agenices = total_agenices + "," + IT_agency_list;
						IT_agency_list = "(" + IT_agency_list + ")";
						//function for IT region
						Sheet_Name = "MWRO ITO";
						region_ito++;
						nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
						IT_AGENCY=0;
					
						total_agenices = "(" + total_agenices + ")";	
						//function for summing IT and nonITO
						all_region_agenices++;
						Sheet_Name = "MWRO TOTAL";
						region_saito++;
						nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
						all_region_agenices=0;
					}
					
					//US Total for nonITO's
					string USALLData = " Exec POutputReportSNAR122 @AllRegion=1" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
					dsUSData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, USALLData);
					//US Total for nonITO's
					US_nonITO++;
					Sheet_Name = "US SA";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US_nonITO=0;

					//US Total for ITO's
					US_ITO++;
					Sheet_Name = "US ITO";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US_ITO=0;

					//US TOTAL(SA and ITO)
					US++;
					Sheet_Name = "US TOTAL";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US=0;
				}


				// Southeast Region
				if(Convert.ToInt32(locationStr)==-6)
				{
					string statebystate = "Select * from TState where RegionId="+ locationStr;
					DataSet  ds_statebystate = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, statebystate);

					// RUN STORED PROCEDURE FOR STATE
					string RegionData = " Exec POutputReportSNAR122 @RegionId='" + locationStr + "'" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
					dsstateData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RegionData);
					
					//for NonIndian Tribes
					for (int i=0 ; i<ds_statebystate.Tables[0].Rows.Count; i++)
					{
						//Geeting Complete DataSet for one location
						DataSet ds = GetSubmission798Data(ds_statebystate.Tables[0].Rows[i][0].ToString());
						//Build pages of non-Indian SAs
						nonITOstate(ds,ds_statebystate.Tables[0].Rows[i][2].ToString(),ds_statebystate.Tables[0].Rows[i][0].ToString());

						DataSet dsAgenciesfor_State = GetAgencyIdforStateOnly (ds_statebystate.Tables[0].Rows[i][0].ToString());
						for ( int j=0; j<dsAgenciesfor_State.Tables[0].Rows.Count; j++)
						{
							string non_ITagencyds = dsAgenciesfor_State.Tables[0].Rows[j][1].ToString();
							if (non_ITagencyds.Substring(2,3)!= "990")
							{								
								agency_list = agency_list +"'"+ dsAgenciesfor_State.Tables[0].Rows[j][1].ToString()+"'"+",";
							}
						}
						agency_list = agency_list.Trim();
					}
					agency_list = agency_list.TrimEnd(',');
					total_agenices = agency_list;
					agency_list = "(" + agency_list + ")";
					Sheet_Name = "SERO SA";
					region_sa++;
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);

					//Check for any Indian Tribes in region
					string ITO_COUNT =	" select APFW.agencyid  from tagency_program_formwhen APFW INNER JOIN TAgency A ON " +
						" APFW.AgencyId = A.AgencyId  AND APFW.FormId = '798'  AND APFW.ProgramId = 'WIC'  and " +
						" APFW.cymonthstart <= " + CYMonthEnd + " and APFW.cymonthend >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId " +
						" AND S.RegionId = " + locationStr+ " AND A.AGENCYID LIKE '__990%'";
							
					DataSet dsITO_COUNT = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ITO_COUNT);
					if(dsITO_COUNT.Tables[0].Rows.Count !=0)
					{				

						//for Indian Tribes
						for (int i=0 ; i<ds_statebystate.Tables[0].Rows.Count; i++)
						{
							//Geeting Complete DataSet for one location
							DataSet ds = GetSubmission798Data(ds_statebystate.Tables[0].Rows[i][0].ToString());
							//Build pages of non-Indian SAs
							ITOstate(ds,ds_statebystate.Tables[0].Rows[i][2].ToString(),ds_statebystate.Tables[0].Rows[i][0].ToString());

							DataSet dsAgenciesfor_State = GetAgencyIdforStateOnly (ds_statebystate.Tables[0].Rows[i][0].ToString());
							for ( int j=0; j<dsAgenciesfor_State.Tables[0].Rows.Count; j++)
							{
								string ITagencyds = dsAgenciesfor_State.Tables[0].Rows[j][1].ToString();
								if (ITagencyds.Substring(2,3)== "990")
								{
								
									IT_AGENCY++;
									IT_agency_list = IT_agency_list + "'" + dsAgenciesfor_State.Tables[0].Rows[j][1].ToString()+"'"+",";
									IT_agency_list = IT_agency_list.Trim();
								}
							}
						
						}
						IT_agency_list = IT_agency_list.TrimEnd(',');
						total_agenices = total_agenices + "," + IT_agency_list;
						IT_agency_list = "(" + IT_agency_list + ")";
						//function for IT region
						Sheet_Name = "SERO ITO";
						region_ito++;
						nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
						IT_AGENCY=0;
					
						total_agenices = "(" + total_agenices + ")";	
						//function for summing IT and nonITO
						all_region_agenices++;
						Sheet_Name = "SERO TOTAL";
						region_saito++;
						nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
						all_region_agenices=0;
					}
					
					//US Total for nonITO's
					string USALLData = " Exec POutputReportSNAR122 @AllRegion=1" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
					dsUSData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, USALLData);
					//US Total for nonITO's
					US_nonITO++;
					Sheet_Name = "US SA";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US_nonITO=0;

					//US Total for ITO's
					US_ITO++;
					Sheet_Name = "US ITO";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US_ITO=0;

					//US TOTAL(SA and ITO)
					US++;
					Sheet_Name = "US TOTAL";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US=0;	
					
					
				}



				// Mid Atlantic Region
				if(Convert.ToInt32(locationStr)==-7)
				{
					string statebystate = "Select * from TState where RegionId="+ locationStr;
					DataSet  ds_statebystate = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, statebystate);

					// RUN STORED PROCEDURE FOR STATE
					string RegionData = " Exec POutputReportSNAR122 @RegionId='" + locationStr + "'" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
					dsstateData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RegionData);
					
					//for NonIndian Tribes
					for (int i=0 ; i<ds_statebystate.Tables[0].Rows.Count; i++)
					{
						//Geeting Complete DataSet for one location
						DataSet ds = GetSubmission798Data(ds_statebystate.Tables[0].Rows[i][0].ToString());
						//Build pages of non-Indian SAs
						nonITOstate(ds,ds_statebystate.Tables[0].Rows[i][2].ToString(),ds_statebystate.Tables[0].Rows[i][0].ToString());

						DataSet dsAgenciesfor_State = GetAgencyIdforStateOnly (ds_statebystate.Tables[0].Rows[i][0].ToString());
						for ( int j=0; j<dsAgenciesfor_State.Tables[0].Rows.Count; j++)
						{
							string non_ITagencyds = dsAgenciesfor_State.Tables[0].Rows[j][1].ToString();
							if (non_ITagencyds.Substring(2,3)!= "990")
							{								
								agency_list = agency_list + "'" + dsAgenciesfor_State.Tables[0].Rows[j][1].ToString()+"'"+",";
							}
						}
						agency_list = agency_list.Trim();
					}
					agency_list = agency_list.TrimEnd(',');
					total_agenices = agency_list;
					agency_list = "(" + agency_list + ")";
					Sheet_Name = "MARO SA";
					region_sa++;
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					
					//Check for any Indian Tribes in region
					string ITO_COUNT =	" select APFW.agencyid  from tagency_program_formwhen APFW INNER JOIN TAgency A ON " +
						" APFW.AgencyId = A.AgencyId  AND APFW.FormId = '798'  AND APFW.ProgramId = 'WIC'  and " +
						" APFW.cymonthstart <= " + CYMonthEnd + " and APFW.cymonthend >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId " +
						" AND S.RegionId = " + locationStr+ " AND A.AGENCYID LIKE '__990%'";
							
					DataSet dsITO_COUNT = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ITO_COUNT);
					if(dsITO_COUNT.Tables[0].Rows.Count !=0)
					{				
						//for Indian Tribes
						for (int i=0 ; i<ds_statebystate.Tables[0].Rows.Count; i++)
						{
							//Geeting Complete DataSet for one location
							DataSet ds = GetSubmission798Data(ds_statebystate.Tables[0].Rows[i][0].ToString());
							//Build pages of non-Indian SAs
							ITOstate(ds,ds_statebystate.Tables[0].Rows[i][2].ToString(),ds_statebystate.Tables[0].Rows[i][0].ToString());

							DataSet dsAgenciesfor_State = GetAgencyIdforStateOnly (ds_statebystate.Tables[0].Rows[i][0].ToString());
							for ( int j=0; j<dsAgenciesfor_State.Tables[0].Rows.Count; j++)
							{
								string ITagencyds = dsAgenciesfor_State.Tables[0].Rows[j][1].ToString();
								if (ITagencyds.Substring(2,3)== "990")
								{
								
									IT_AGENCY++;
									IT_agency_list = IT_agency_list +"'"+ dsAgenciesfor_State.Tables[0].Rows[j][1].ToString()+"'"+",";
									IT_agency_list = IT_agency_list.Trim();
								}
							}
						
						}
						IT_agency_list = IT_agency_list.TrimEnd(',');
						total_agenices = total_agenices + "," + IT_agency_list;
						IT_agency_list = "(" + IT_agency_list + ")";
						//function for IT region
						Sheet_Name = "MARO ITO";
						region_ito++;
						nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
						IT_AGENCY=0;
					
						total_agenices = "(" + total_agenices + ")";	
						//function for summing IT and nonITO
						all_region_agenices++;
						Sheet_Name = "MARO TOTAL";
						region_saito++;
						nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
						all_region_agenices=0;
					}

					
					//US Total for nonITO's
					string USALLData = " Exec POutputReportSNAR122 @AllRegion=1" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
					dsUSData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, USALLData);
					//US Total for nonITO's
					US_nonITO++;
					Sheet_Name = "US SA";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US_nonITO=0;

					//US Total for ITO's
					US_ITO++;
					Sheet_Name = "US ITO";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US_ITO=0;

					//US TOTAL(SA and ITO)
					US++;
					Sheet_Name = "US TOTAL";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US=0;	
							
				}

				//Northeast Region
				if(Convert.ToInt32(locationStr)==-8)
				{
					string statebystate = "Select * from TState where RegionId="+ locationStr;
					DataSet  ds_statebystate = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, statebystate);
					
					
					// RUN STORED PROCEDURE FOR STATE
					string RegionData = " Exec POutputReportSNAR122 @RegionId='" + locationStr + "'" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
					dsstateData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, RegionData);
					//for NonIndian Tribes
					for (int i=0 ; i<ds_statebystate.Tables[0].Rows.Count; i++)
					{
						//Geeting Complete DataSet for one location
						
						//commented on 14th feb
						DataSet ds = GetSubmission798Data(ds_statebystate.Tables[0].Rows[i][0].ToString());
						
						//Build pages of non-Indian SAs
						nonITOstate(ds,ds_statebystate.Tables[0].Rows[i][2].ToString(),ds_statebystate.Tables[0].Rows[i][0].ToString());
						

						DataSet dsAgenciesfor_State = GetAgencyIdforStateOnly (ds_statebystate.Tables[0].Rows[i][0].ToString());
						for ( int j=0; j<dsAgenciesfor_State.Tables[0].Rows.Count; j++)
						{
							string non_ITagencyds = dsAgenciesfor_State.Tables[0].Rows[j][1].ToString();
							if (non_ITagencyds.Substring(2,3)!= "990")
							{								
								agency_list = agency_list + "'" + dsAgenciesfor_State.Tables[0].Rows[j][1].ToString()+"'"+",";
							}
						}
						agency_list = agency_list.Trim();
					}
					
					agency_list = agency_list.TrimEnd(',');
					total_agenices = agency_list;
					agency_list = "(" + agency_list + ")";
					Sheet_Name = "NERO SA";
					region_sa++;
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					
					//Check for any Indian Tribes in region
					string ITO_COUNT =	" select APFW.agencyid  from tagency_program_formwhen APFW INNER JOIN TAgency A ON " +
						" APFW.AgencyId = A.AgencyId  AND APFW.FormId = '798'  AND APFW.ProgramId = 'WIC'  and " +
						" APFW.cymonthstart <= " + CYMonthEnd + " and APFW.cymonthend >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId " +
						" AND S.RegionId = " + locationStr+ " AND A.AGENCYID LIKE '__990%'";
							
					DataSet dsITO_COUNT = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ITO_COUNT);
					if(dsITO_COUNT.Tables[0].Rows.Count !=0)
					{				

						//for Indian Tribes
						for (int i=0 ; i<ds_statebystate.Tables[0].Rows.Count; i++)
						{
							//Geeting Complete DataSet for one location
							//commented on 14thfeb
							DataSet ds = GetSubmission798Data(ds_statebystate.Tables[0].Rows[i][0].ToString());

							//Build pages of non-Indian SAs
							ITOstate(ds,ds_statebystate.Tables[0].Rows[i][2].ToString(),ds_statebystate.Tables[0].Rows[i][0].ToString());

							DataSet dsAgenciesfor_State = GetAgencyIdforStateOnly (ds_statebystate.Tables[0].Rows[i][0].ToString());
							for ( int j=0; j<dsAgenciesfor_State.Tables[0].Rows.Count; j++)
							{
								string ITagencyds = dsAgenciesfor_State.Tables[0].Rows[j][1].ToString();
								if (ITagencyds.Substring(2,3)== "990")
								{
								
									IT_AGENCY++;
									IT_agency_list = IT_agency_list +"'" + dsAgenciesfor_State.Tables[0].Rows[j][1].ToString()+"'"+",";
									IT_agency_list = IT_agency_list.Trim();
								}
							}
						
						}
						IT_agency_list = IT_agency_list.TrimEnd(',');
						total_agenices = total_agenices + "," + IT_agency_list;
						IT_agency_list = "(" + IT_agency_list + ")";
						//function for IT region
						Sheet_Name = "NERO ITO";
						region_ito++;
						nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
						IT_AGENCY=0;
				
						total_agenices = "(" + total_agenices + ")";	
						//function for summing IT and nonITO
						all_region_agenices++;
						Sheet_Name = "NERO TOTAL";
						region_saito++;
						nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
						all_region_agenices=0;
						
					}
					
					
					
					string USALLData = " Exec POutputReportSNAR122 @AllRegion=1" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
					dsUSData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, USALLData);
					//US Total for nonITO's
					US_nonITO++;
					Sheet_Name = "US SA";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US_nonITO=0;
					
					//US Total for ITO's
					US_ITO++;
					Sheet_Name = "US ITO";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US_ITO=0;
					
					//US TOTAL(SA and ITO)
					US++;
					Sheet_Name = "US TOTAL";
					nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
					US=0;

				}
			}
				// US Only
			else
			{
				string USALLData = " Exec POutputReportSNAR122 @AllRegion=1" + "," + " @Cymonthstart= " + CYMonthStart + ", @Cymonthend=" + CYMonthEnd;
				dsUSData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, USALLData);
				//US Total for nonITO's
				USDisplay++;
				US_nonITO++;
				Sheet_Name = "US SA";
				nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
				US_nonITO=0;

				//US Total for ITO's
				US_ITO++;
				Sheet_Name = "US ITO";
				nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
				US_ITO=0;

				//US TOTAL(SA and ITO)
				US++;
				Sheet_Name = "US TOTAL";
				nonITOregiontotal(CYMonthEnd,locationStr,Sheet_Name);
				US=0;
				
			}
				
		

			
			return xlApp;
		}

		private DataSet checkdatainsubstate(string agency_Id_passed)
		{
			string agencysql =" Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48028') " +
				" and agencyid = '"+ agency_Id_passed+ "'  and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate union " +
				" Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48030') " +
				" and agencyid = '"+ agency_Id_passed+ "'  and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate union " +
				" Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48132') " +
				" and agencyid = '"+ agency_Id_passed+ "'  and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate union " +
				"Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48134') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate union " +
				"Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48032') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate union " +
				"Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48034') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate union " +
				"Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48136') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate union " +
				"Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48138') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate union " +
				"Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48140') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate union " +
				" Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48036') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate union " +
				"Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48038') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate union " +
				" Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48023') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate union " +
				" Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48001') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate union " +
				" Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48003') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate union " +
				" Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48005') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate union " +
				" Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48025') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate order by cymonth " ;

			

			DataSet dscheckagency = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, agencysql);

			return dscheckagency;
		}

		//Function used by ITRegion,Summing IT AND nonITO
		private void nonITOregiontotal( string CYMonthEnd, string location_Str,string Name_Passed )
		{
	
			if(IT_AGENCY >0)
			{
				agency_list = IT_agency_list;
			}
			if(all_region_agenices>0)
			{
				agency_list = total_agenices;
			}
			
			string nonITOregtotal= "DECLARE @MaxRevision TABLE (AgencyId varchar(10), ForCYMonth int, " +
				"OnCYMonth int, SubmissionTypeId varchar(10), Revision int) " +
				"INSERT INTO @MaxRevision " +
				"SELECT S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId, MAX(S2.Revision) AS Revision " +
				"FROM TSubmission798 S2 " +
				"INNER JOIN " +
				"( " +
				" select S3.agencyId, S4.ForCYMonth, MAX(OnCYMonth) AS OnCYMonth " +
				" FROM TSubmission798 S3 " +
				" INNER JOIN " +
				" ( " +
				" select agencyId, Max(ForCYMonth) AS ForCYMonth " +
				" FROM TSubmission798 " +
				" WHERE AgencyId IN " +
				"( " +
				" select APFW.agencyid "+
				" from tagency_program_formwhen APFW " +
				"INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId " +
				" AND APFW.FormId = '798' "+
				" AND APFW.ProgramId = 'WIC' " +
				" and APFW.cymonthstart <= " + CYMonthEnd +" and APFW.cymonthend >=" + CYMonthStart +
				" INNER JOIN TState S ON A.StateId = S.StateId " +
				" $AGENCYLIST$ " +                               
				" ) " +
				" AND ForCYMonth BETWEEN " + CYMonthStart +"  AND " + CYMonthEnd + "  AND STATUSID='P' " +
				"GROUP BY AgencyId " +
				" ) S4 ON S3.agencyId = S4.agencyId " +
				" AND S3.ForCYMonth = S4.ForCYMonth AND S3.STATUSID='P' " +
				" group by S3.AgencyId, S4.ForCYMonth " +
				" ) S5 " +
				" on S2.AgencyId = S5.AgencyId " +
				" and S2.ForCYMonth = S5.ForCYMonth " +
				" and S2.OnCYMonth = S5.OnCYMonth AND S2.STATUSID='P' " +
				" group by S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId " +
				" ORDER BY S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId " +
				" declare @AgencyId varchar(10), @NextAgencyId varchar(10) " +
				" SET @AgencyId = ''; " +
				" declare maxrevision_cursor CURSOR FOR "+
				" SELECT AgencyId FROM @MaxRevision " +
				" OPEN maxrevision_cursor " +
				" FETCH NEXT FROM maxrevision_cursor " +
				" INTO @NextAgencyId " +
				" WHILE @@FETCH_STATUS = 0 " +
				" BEGIN " +
				" IF @AgencyId = @NextAgencyId " +
				" BEGIN " +
				" DELETE @MaxRevision " +
				" WHERE CURRENT of maxrevision_cursor " +
				" END " +
				" SET @AgencyId = @NextAgencyId " +
				" FETCH NEXT FROM maxrevision_cursor " +
				" INTO @NextAgencyId " +
				" END " +
				" CLOSE maxrevision_cursor " +
				" DEALLOCATE maxrevision_cursor " +
				" Select tf.sumvalue,tf.FormCellId, TC.RowNumber,TC.ColumnNumber " +
				" FROM ( " +
				" Select sum(cellvalue) sumvalue, t3.FormCellId " +
				" from( SELECT SD.CellValue, SD.FormCellId " +
				" FROM TSubmission798 S1 " +
				" INNER JOIN @MaxRevision S6 " +
				" ON S1.AgencyId = S6.AgencyId " +
				" AND S1.ForCYMonth = S6.ForCYMonth " +
				" AND S1.OnCYMonth = S6.OnCYMonth " +
				" AND S1.SubmissionTypeId = S6.SubmissionTypeId " +
				" AND S1.Revision = S6.Revision AND S1.STATUSID='P' " +
				" INNER JOIN TSubmissionData798 SD "+
				" ON S1.SubmissionId = SD.SubmissionId " +     
				" INNER JOIN TAgency A ON S1.AgencyId = A.AgencyId " +
				" INNER JOIN TState S ON A.StateId = S.StateId " +
				" ) t3 group by t3.FormCellId ) tf " +
				" INNER JOIN TFormCell TC ON tf.FormCellId = TC.FormCellId";

            
			if(US_nonITO>0)
			{
				nonITOregtotal = nonITOregtotal.Replace("$AGENCYLIST$","AND A.AGENCYID NOT LIKE '__990%'");
			}
			else if(US_ITO>0)
			{
				nonITOregtotal = nonITOregtotal.Replace("$AGENCYLIST$","AND A.AGENCYID LIKE '__990%'");
			}
			else if(US>0)
			{
				nonITOregtotal = nonITOregtotal.Replace("$AGENCYLIST$","");
			}			
			else
			{
				nonITOregtotal = nonITOregtotal.Replace("$AGENCYLIST$", "AND A.AGENCYID IN" + agency_list);
			}

			DataSet dsnonITOregtotal = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, nonITOregtotal);

			//IT_AGENCY=0;
			worksheetCount++;
			newsheet = createOneSheet();

			

			newsheet.Name = Name_Passed;
		
			
				
			DataView dvRegTotal = dsnonITOregtotal.Tables[0].DefaultView;
			

			
			
			BindDataforRegion(dsnonITOregtotal,dvRegTotal,newsheet,agency_list,Convert.ToInt32(location_Str));		

		}

		private void checkestimate_region(SAWorksheet sheet)
		{
			string checkestimate_region=" Select cellvalue,cymonth,IsUserEstimate,IsSystemEstimate " +
				" from S1..TMeasure048 where ElementId in " +
				"('48028','48030','48132','48134','48032','48034','48136','48138','48140','48036','48038') "+
				" AND REGIONID= '" + locationStr + "' "+
				" and cymonth between " +CYMonthStart +" and  "+ CYMonthEnd +
				" order by cymonth,IsSystemEstimate,IsUserEstimate "+
				" Select cellvalue,cymonth,IsUserEstimate,IsSystemEstimate " +
				" from S1..TMeasure048 where ElementId in " +
				"('48001','48003','48005') "+
				" AND REGIONID= '" + locationStr + "' "+
				" and cymonth between " +CYMonthStart +" and  "+ CYMonthEnd +
				" order by cymonth,IsSystemEstimate,IsUserEstimate ";

			DataSet dscheckestimate_region = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, checkestimate_region);

			DataView dvcheckestimate_region = dscheckestimate_region.Tables[0].DefaultView;
			foreach (DataRowView  row in dvcheckestimate_region)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1 ){sheet.Cells[9,1].Value = "OCT *";sheet.Cells[28,1].Value = "OCT *";}
							   else{sheet.Cells[9,1].Value = "OCT ";sheet.Cells[28,1].Value = "OCT ";}
						break;
					case "11": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1 ){sheet.Cells[10,1].Value = "NOV *";sheet.Cells[29,1].Value = "NOV *";}
							   else{sheet.Cells[10,1].Value = "NOV ";sheet.Cells[29,1].Value = "NOV ";}
						break;
					case "12": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[11,1].Value = "DEC *";sheet.Cells[30,1].Value = "DEC *";}
							   else{sheet.Cells[11,1].Value = "DEC ";sheet.Cells[30,1].Value = "DEC ";}
						break;
					case "01": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[12,1].Value = "JAN *";sheet.Cells[31,1].Value = "JAN *";}
							   else{sheet.Cells[12,1].Value = "JAN ";sheet.Cells[31,1].Value = "JAN ";}
						break;
					case "02": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[13,1].Value = "FEB *";sheet.Cells[32,1].Value = "FEB*";}
							   else{sheet.Cells[13,1].Value = "FEB ";sheet.Cells[32,1].Value = "FEB";}
						break;
					case "03": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[14,1].Value = "MAR *";sheet.Cells[33,1].Value = "MAR*";}
							   else{sheet.Cells[14,1].Value = "MAR ";sheet.Cells[33,1].Value = "MAR";}
						break;
					case "04": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[15,1].Value = "APR *";sheet.Cells[34,1].Value = "APR *";}
							   else{sheet.Cells[15,1].Value = "APR ";sheet.Cells[34,1].Value = "APR ";}
						break;
					case "05": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[16,1].Value = "MAY *";sheet.Cells[35,1].Value = "MAY *";}
							   else{sheet.Cells[16,1].Value = "MAY ";sheet.Cells[35,1].Value = "MAY ";}
						break;
					case "06": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[17,1].Value = "JUN *";sheet.Cells[36,1].Value = "JUN *";}
							   else{sheet.Cells[17,1].Value = "JUN ";sheet.Cells[36,1].Value = "JUN ";}
						break;
					case "07": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[18,1].Value = "JUL *" ;sheet.Cells[37,1].Value = "JUL *";}
							   else{sheet.Cells[18,1].Value = "JUL " ;sheet.Cells[37,1].Value = "JUL ";}
						break;
					case "08": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[19,1].Value = "AUG *";sheet.Cells[38,1].Value = "AUG *";}
							   else{sheet.Cells[19,1].Value = "AUG ";sheet.Cells[38,1].Value = "AUG ";}
						break;
					case "09": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[20,1].Value = "SEP *";sheet.Cells[39,1].Value = "SEP *";}
							   else{sheet.Cells[20,1].Value = "SEP ";sheet.Cells[39,1].Value = "SEP ";}
						break;
				}
			}

			DataView dv1checkestimate_region = dscheckestimate_region.Tables[1].DefaultView;
			foreach (DataRowView  row in dv1checkestimate_region)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[56,1].Value = "OCT *";sheet.Cells[74,1].Value = "OCT *";}
							   else{sheet.Cells[56,1].Value = "OCT";sheet.Cells[74,1].Value = "OCT";}
						break;
					case "11": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[57,1].Value = "NOV *";sheet.Cells[75,1].Value = "NOV *";}
							   else{sheet.Cells[57,1].Value = "NOV ";sheet.Cells[75,1].Value = "NOV ";}
						break;
					case "12": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[58,1].Value = "DEC *";sheet.Cells[76,1].Value = "DEC *";}
							   else{sheet.Cells[58,1].Value = "DEC ";sheet.Cells[76,1].Value = "DEC ";}
						break;
					case "01": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[59,1].Value = "JAN *";sheet.Cells[77,1].Value = "JAN *";}
							   else{sheet.Cells[59,1].Value = "JAN ";sheet.Cells[77,1].Value = "JAN ";}
						break;
					case "02": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[60,1].Value = "FEB *";sheet.Cells[78,1].Value = "FEB *";}
							   else{sheet.Cells[60,1].Value = "FEB ";sheet.Cells[78,1].Value = "FEB ";}
						break;
					case "03": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[61,1].Value = "MAR *";sheet.Cells[79,1].Value = "MAR *";}
							   else{sheet.Cells[61,1].Value = "MAR ";sheet.Cells[79,1].Value = "MAR ";}
						break;
					case "04": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[62,1].Value = "APR *";sheet.Cells[80,1].Value = "APR *";}
							   else{sheet.Cells[62,1].Value = "APR ";sheet.Cells[80,1].Value = "APR ";}
						break;
					case "05": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[63,1].Value = "MAY *";sheet.Cells[81,1].Value = "MAY *";}
							   else{sheet.Cells[63,1].Value = "MAY ";sheet.Cells[81,1].Value = "MAY ";}
						break;
					case "06": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[64,1].Value = "JUN *";sheet.Cells[82,1].Value = "JUN *";}
							   else{sheet.Cells[64,1].Value = "JUN ";sheet.Cells[82,1].Value = "JUN ";}
						break;
					case "07": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[65,1].Value = "JUL *";sheet.Cells[83,1].Value = "JUL *";}
							   else{sheet.Cells[65,1].Value = "JUL ";sheet.Cells[83,1].Value = "JUL ";}
						break;
					case "08": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[66,1].Value = "AUG *";sheet.Cells[84,1].Value = "AUG *";}
							   else{sheet.Cells[66,1].Value = "AUG ";sheet.Cells[84,1].Value = "AUG ";}
						break;
					case "09": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[67,1].Value = "SEP *";sheet.Cells[85,1].Value = "SEP *";}
							   else{sheet.Cells[67,1].Value = "SEP ";sheet.Cells[85,1].Value = "SEP ";}
						break;
					
				}
			}



		}//closing check_estimate_region
		
		private void checkestimate_region_ito(SAWorksheet sheet)
		{
			string checkestimate_region_ito=" Select cellvalue,cymonth,IsUserEstimate,IsSystemEstimate " +
				" from S1..TMeasure048 where ElementId in " +
				"('48028','48030','48132','48134','48032','48034','48136','48138','48140','48036','48038') "+
				" AND REGIONID= '" + locationStr + "' "+
				" AND AGENCYID LIKE '__990%' " +
				" and cymonth between " +CYMonthStart +" and  "+ CYMonthEnd +
				" order by cymonth,IsSystemEstimate,IsUserEstimate "+
				" Select cellvalue,cymonth,IsUserEstimate,IsSystemEstimate " +
				" from S1..TMeasure048 where ElementId in " +
				"('48001','48003','48005') "+
				" AND REGIONID= '" + locationStr + "' "+
				" AND AGENCYID  LIKE '__990%' " +
				" and cymonth between " +CYMonthStart +" and  "+ CYMonthEnd +
				" order by cymonth,IsSystemEstimate,IsUserEstimate ";

			DataSet dscheckestimate_region_ito = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, checkestimate_region_ito);

			DataView dvcheckestimate_region_ito = dscheckestimate_region_ito.Tables[0].DefaultView;
			foreach (DataRowView  row in dvcheckestimate_region_ito)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1 ){sheet.Cells[9,1].Value = "OCT *";sheet.Cells[28,1].Value = "OCT *";}
							   else{sheet.Cells[9,1].Value = "OCT ";sheet.Cells[28,1].Value = "OCT ";}
						break;
					case "11": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1 ){sheet.Cells[10,1].Value = "NOV *";sheet.Cells[29,1].Value = "NOV *";}
							   else{sheet.Cells[10,1].Value = "NOV ";sheet.Cells[29,1].Value = "NOV ";}
						break;
					case "12": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[11,1].Value = "DEC *";sheet.Cells[30,1].Value = "DEC *";}
							   else{sheet.Cells[11,1].Value = "DEC ";sheet.Cells[30,1].Value = "DEC ";}
						break;
					case "01": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[12,1].Value = "JAN *";sheet.Cells[31,1].Value = "JAN *";}
							   else{sheet.Cells[12,1].Value = "JAN ";sheet.Cells[31,1].Value = "JAN ";}
						break;
					case "02": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[13,1].Value = "FEB *";sheet.Cells[32,1].Value = "FEB*";}
							   else{sheet.Cells[13,1].Value = "FEB ";sheet.Cells[32,1].Value = "FEB";}
						break;
					case "03": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[14,1].Value = "MAR *";sheet.Cells[33,1].Value = "MAR*";}
							   else{sheet.Cells[14,1].Value = "MAR ";sheet.Cells[33,1].Value = "MAR";}
						break;
					case "04": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[15,1].Value = "APR *";sheet.Cells[34,1].Value = "APR *";}
							   else{sheet.Cells[15,1].Value = "APR ";sheet.Cells[34,1].Value = "APR ";}
						break;
					case "05": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[16,1].Value = "MAY *";sheet.Cells[35,1].Value = "MAY *";}
							   else{sheet.Cells[16,1].Value = "MAY ";sheet.Cells[35,1].Value = "MAY ";}
						break;
					case "06": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[17,1].Value = "JUN *";sheet.Cells[36,1].Value = "JUN *";}
							   else{sheet.Cells[17,1].Value = "JUN ";sheet.Cells[36,1].Value = "JUN ";}
						break;
					case "07": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[18,1].Value = "JUL *" ;sheet.Cells[37,1].Value = "JUL *";}
							   else{sheet.Cells[18,1].Value = "JUL " ;sheet.Cells[37,1].Value = "JUL ";}
						break;
					case "08": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[19,1].Value = "AUG *";sheet.Cells[38,1].Value = "AUG *";}
							   else{sheet.Cells[19,1].Value = "AUG ";sheet.Cells[38,1].Value = "AUG ";}
						break;
					case "09": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[20,1].Value = "SEP *";sheet.Cells[39,1].Value = "SEP *";}
							   else{sheet.Cells[20,1].Value = "SEP ";sheet.Cells[39,1].Value = "SEP ";}
						break;
				}
			}
			
			DataView dv1checkestimate_region_ito = dscheckestimate_region_ito.Tables[1].DefaultView;
			foreach (DataRowView  row in dv1checkestimate_region_ito)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[56,1].Value = "OCT *";sheet.Cells[74,1].Value = "OCT *";}
							   else{sheet.Cells[56,1].Value = "OCT";sheet.Cells[74,1].Value = "OCT";}
						break;
					case "11": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[57,1].Value = "NOV *";sheet.Cells[75,1].Value = "NOV *";}
							   else{sheet.Cells[57,1].Value = "NOV ";sheet.Cells[75,1].Value = "NOV ";}
						break;
					case "12": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[58,1].Value = "DEC *";sheet.Cells[76,1].Value = "DEC *";}
							   else{sheet.Cells[58,1].Value = "DEC ";sheet.Cells[76,1].Value = "DEC ";}
						break;
					case "01": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[59,1].Value = "JAN *";sheet.Cells[77,1].Value = "JAN *";}
							   else{sheet.Cells[59,1].Value = "JAN ";sheet.Cells[77,1].Value = "JAN ";}
						break;
					case "02": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[60,1].Value = "FEB *";sheet.Cells[78,1].Value = "FEB *";}
							   else{sheet.Cells[60,1].Value = "FEB ";sheet.Cells[78,1].Value = "FEB ";}
						break;
					case "03": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[61,1].Value = "MAR *";sheet.Cells[79,1].Value = "MAR *";}
							   else{sheet.Cells[61,1].Value = "MAR ";sheet.Cells[79,1].Value = "MAR ";}
						break;
					case "04": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[62,1].Value = "APR *";sheet.Cells[80,1].Value = "APR *";}
							   else{sheet.Cells[62,1].Value = "APR ";sheet.Cells[80,1].Value = "APR ";}
						break;
					case "05": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[63,1].Value = "MAY *";sheet.Cells[81,1].Value = "MAY *";}
							   else{sheet.Cells[63,1].Value = "MAY ";sheet.Cells[81,1].Value = "MAY ";}
						break;
					case "06": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[64,1].Value = "JUN *";sheet.Cells[82,1].Value = "JUN *";}
							   else{sheet.Cells[64,1].Value = "JUN ";sheet.Cells[82,1].Value = "JUN ";}
						break;
					case "07": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[65,1].Value = "JUL *";sheet.Cells[83,1].Value = "JUL *";}
							   else{sheet.Cells[65,1].Value = "JUL ";sheet.Cells[83,1].Value = "JUL ";}
						break;
					case "08": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[66,1].Value = "AUG *";sheet.Cells[84,1].Value = "AUG *";}
							   else{sheet.Cells[66,1].Value = "AUG ";sheet.Cells[84,1].Value = "AUG ";}
						break;
					case "09": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[67,1].Value = "SEP *";sheet.Cells[85,1].Value = "SEP *";}
							   else{sheet.Cells[67,1].Value = "SEP ";sheet.Cells[85,1].Value = "SEP ";}
						break;
					
				}
			}

		}//Closing checkestimate_region_ito
		private void checkestimate_region_nonito(SAWorksheet sheet)
		{
			string checkestimate_region_nonito=" Select cellvalue,cymonth,IsUserEstimate,IsSystemEstimate " +
				" from S1..TMeasure048 where ElementId in " +
				"('48028','48030','48132','48134','48032','48034','48136','48138','48140','48036','48038') "+
				" AND REGIONID= '" + locationStr + "' "+
				" AND AGENCYID NOT LIKE '__990%' " +
				" and cymonth between " +CYMonthStart +" and  "+ CYMonthEnd +
				" order by cymonth,IsSystemEstimate,IsUserEstimate "+
				" Select cellvalue,cymonth,IsUserEstimate,IsSystemEstimate " +
				" from S1..TMeasure048 where ElementId in " +
				"('48001','48003','48005') "+
				" AND REGIONID= '" + locationStr + "' "+
				" AND AGENCYID NOT LIKE '__990%' " +
				" and cymonth between " +CYMonthStart +" and  "+ CYMonthEnd +
				" order by cymonth,IsSystemEstimate,IsUserEstimate ";

			DataSet dscheckestimate_region_nonito = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, checkestimate_region_nonito);

			
			DataView dvcheckestimate_region_nonito = dscheckestimate_region_nonito.Tables[0].DefaultView;
			foreach (DataRowView  row in dvcheckestimate_region_nonito)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1 ){sheet.Cells[9,1].Value = "OCT *";sheet.Cells[28,1].Value = "OCT *";}
							   else{sheet.Cells[9,1].Value = "OCT ";sheet.Cells[28,1].Value = "OCT ";}
						break;
					case "11": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1 ){sheet.Cells[10,1].Value = "NOV *";sheet.Cells[29,1].Value = "NOV *";}
							   else{sheet.Cells[10,1].Value = "NOV ";sheet.Cells[29,1].Value = "NOV ";}
						break;
					case "12": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[11,1].Value = "DEC *";sheet.Cells[30,1].Value = "DEC *";}
							   else{sheet.Cells[11,1].Value = "DEC ";sheet.Cells[30,1].Value = "DEC ";}
						break;
					case "01": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[12,1].Value = "JAN *";sheet.Cells[31,1].Value = "JAN *";}
							   else{sheet.Cells[12,1].Value = "JAN ";sheet.Cells[31,1].Value = "JAN ";}
						break;
					case "02": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[13,1].Value = "FEB *";sheet.Cells[32,1].Value = "FEB*";}
							   else{sheet.Cells[13,1].Value = "FEB ";sheet.Cells[32,1].Value = "FEB";}
						break;
					case "03": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[14,1].Value = "MAR *";sheet.Cells[33,1].Value = "MAR*";}
							   else{sheet.Cells[14,1].Value = "MAR ";sheet.Cells[33,1].Value = "MAR";}
						break;
					case "04": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[15,1].Value = "APR *";sheet.Cells[34,1].Value = "APR *";}
							   else{sheet.Cells[15,1].Value = "APR ";sheet.Cells[34,1].Value = "APR ";}
						break;
					case "05": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[16,1].Value = "MAY *";sheet.Cells[35,1].Value = "MAY *";}
							   else{sheet.Cells[16,1].Value = "MAY ";sheet.Cells[35,1].Value = "MAY ";}
						break;
					case "06": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[17,1].Value = "JUN *";sheet.Cells[36,1].Value = "JUN *";}
							   else{sheet.Cells[17,1].Value = "JUN ";sheet.Cells[36,1].Value = "JUN ";}
						break;
					case "07": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[18,1].Value = "JUL *" ;sheet.Cells[37,1].Value = "JUL *";}
							   else{sheet.Cells[18,1].Value = "JUL " ;sheet.Cells[37,1].Value = "JUL ";}
						break;
					case "08": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[19,1].Value = "AUG *";sheet.Cells[38,1].Value = "AUG *";}
							   else{sheet.Cells[19,1].Value = "AUG ";sheet.Cells[38,1].Value = "AUG ";}
						break;
					case "09": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[20,1].Value = "SEP *";sheet.Cells[39,1].Value = "SEP *";}
							   else{sheet.Cells[20,1].Value = "SEP ";sheet.Cells[39,1].Value = "SEP ";}
						break;
				}
			}
			
			DataView dv1checkestimate_region_nonito = dscheckestimate_region_nonito.Tables[1].DefaultView;
			foreach (DataRowView  row in dv1checkestimate_region_nonito)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[56,1].Value = "OCT *";sheet.Cells[74,1].Value = "OCT *";}
							   else{sheet.Cells[56,1].Value = "OCT";sheet.Cells[74,1].Value = "OCT";}
						break;
					case "11": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[57,1].Value = "NOV *";sheet.Cells[75,1].Value = "NOV *";}
							   else{sheet.Cells[57,1].Value = "NOV ";sheet.Cells[75,1].Value = "NOV ";}
						break;
					case "12": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[58,1].Value = "DEC *";sheet.Cells[76,1].Value = "DEC *";}
							   else{sheet.Cells[58,1].Value = "DEC ";sheet.Cells[76,1].Value = "DEC ";}
						break;
					case "01": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[59,1].Value = "JAN *";sheet.Cells[77,1].Value = "JAN *";}
							   else{sheet.Cells[59,1].Value = "JAN ";sheet.Cells[77,1].Value = "JAN ";}
						break;
					case "02": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[60,1].Value = "FEB *";sheet.Cells[78,1].Value = "FEB *";}
							   else{sheet.Cells[60,1].Value = "FEB ";sheet.Cells[78,1].Value = "FEB ";}
						break;
					case "03": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[61,1].Value = "MAR *";sheet.Cells[79,1].Value = "MAR *";}
							   else{sheet.Cells[61,1].Value = "MAR ";sheet.Cells[79,1].Value = "MAR ";}
						break;
					case "04": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[62,1].Value = "APR *";sheet.Cells[80,1].Value = "APR *";}
							   else{sheet.Cells[62,1].Value = "APR ";sheet.Cells[80,1].Value = "APR ";}
						break;
					case "05": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[63,1].Value = "MAY *";sheet.Cells[81,1].Value = "MAY *";}
							   else{sheet.Cells[63,1].Value = "MAY ";sheet.Cells[81,1].Value = "MAY ";}
						break;
					case "06": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[64,1].Value = "JUN *";sheet.Cells[82,1].Value = "JUN *";}
							   else{sheet.Cells[64,1].Value = "JUN ";sheet.Cells[82,1].Value = "JUN ";}
						break;
					case "07": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[65,1].Value = "JUL *";sheet.Cells[83,1].Value = "JUL *";}
							   else{sheet.Cells[65,1].Value = "JUL ";sheet.Cells[83,1].Value = "JUL ";}
						break;
					case "08": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[66,1].Value = "AUG *";sheet.Cells[84,1].Value = "AUG *";}
							   else{sheet.Cells[66,1].Value = "AUG ";sheet.Cells[84,1].Value = "AUG ";}
						break;
					case "09": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[67,1].Value = "SEP *";sheet.Cells[85,1].Value = "SEP *";}
							   else{sheet.Cells[67,1].Value = "SEP ";sheet.Cells[85,1].Value = "SEP ";}
						break;
					
				}
			}

		}//closing checkestimate_region_nonito

		private void checkestimate_US( SAWorksheet sheet)
		{
			string checkestimateUS=" Select cellvalue,cymonth,IsUserEstimate,IsSystemEstimate " +
				" from S1..TMeasure048 where ElementId in " +
				"('48028','48030','48132','48134','48032','48034','48136','48138','48140','48036','48038') "+
				" and cymonth between " +CYMonthStart +" and  "+ CYMonthEnd +
				" order by cymonth,IsSystemEstimate,IsUserEstimate "+
				" Select cellvalue,cymonth,IsUserEstimate,IsSystemEstimate " +
				" from S1..TMeasure048 where ElementId in " +
				"('48001','48003','48005') "+
				" and cymonth between " +CYMonthStart +" and  "+ CYMonthEnd +
				" order by cymonth,IsSystemEstimate,IsUserEstimate ";

			DataSet dscheckestimateUS = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, checkestimateUS);

			
			DataView dvcheckestimateUS = dscheckestimateUS.Tables[0].DefaultView;
			foreach (DataRowView  row in dvcheckestimateUS)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1 ){sheet.Cells[9,1].Value = "OCT *";sheet.Cells[28,1].Value = "OCT *";}
							   else{sheet.Cells[9,1].Value = "OCT ";sheet.Cells[28,1].Value = "OCT ";}
						break;
					case "11": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1 ){sheet.Cells[10,1].Value = "NOV *";sheet.Cells[29,1].Value = "NOV *";}
							   else{sheet.Cells[10,1].Value = "NOV ";sheet.Cells[29,1].Value = "NOV ";}
						break;
					case "12": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[11,1].Value = "DEC *";sheet.Cells[30,1].Value = "DEC *";}
							   else{sheet.Cells[11,1].Value = "DEC ";sheet.Cells[30,1].Value = "DEC ";}
						break;
					case "01": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[12,1].Value = "JAN *";sheet.Cells[31,1].Value = "JAN *";}
							   else{sheet.Cells[12,1].Value = "JAN ";sheet.Cells[31,1].Value = "JAN ";}
						break;
					case "02": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[13,1].Value = "FEB *";sheet.Cells[32,1].Value = "FEB*";}
							   else{sheet.Cells[13,1].Value = "FEB ";sheet.Cells[32,1].Value = "FEB";}
						break;
					case "03": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[14,1].Value = "MAR *";sheet.Cells[33,1].Value = "MAR*";}
							   else{sheet.Cells[14,1].Value = "MAR ";sheet.Cells[33,1].Value = "MAR";}
						break;
					case "04": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[15,1].Value = "APR *";sheet.Cells[34,1].Value = "APR *";}
							   else{sheet.Cells[15,1].Value = "APR ";sheet.Cells[34,1].Value = "APR ";}
						break;
					case "05": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[16,1].Value = "MAY *";sheet.Cells[35,1].Value = "MAY *";}
							   else{sheet.Cells[16,1].Value = "MAY ";sheet.Cells[35,1].Value = "MAY ";}
						break;
					case "06": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1)
							   {sheet.Cells[17,1].Value = "JUN *";sheet.Cells[36,1].Value = "JUN *";}
							   else{sheet.Cells[17,1].Value = "JUN ";sheet.Cells[36,1].Value = "JUN ";}
						break;
					case "07": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[18,1].Value = "JUL *" ;sheet.Cells[37,1].Value = "JUL *";}
							   else{sheet.Cells[18,1].Value = "JUL " ;sheet.Cells[37,1].Value = "JUL ";}
						break;
					case "08": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[19,1].Value = "AUG *";sheet.Cells[38,1].Value = "AUG *";}
							   else{sheet.Cells[19,1].Value = "AUG ";sheet.Cells[38,1].Value = "AUG ";}
						break;
					case "09": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[20,1].Value = "SEP *";sheet.Cells[39,1].Value = "SEP *";}
							   else{sheet.Cells[20,1].Value = "SEP ";sheet.Cells[39,1].Value = "SEP ";}
						break;
				}
			}

			DataView dv1checkestimateUS = dscheckestimateUS.Tables[1].DefaultView;
			foreach (DataRowView  row in dv1checkestimateUS)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[56,1].Value = "OCT *";sheet.Cells[74,1].Value = "OCT *";}
							   else{sheet.Cells[56,1].Value = "OCT";sheet.Cells[74,1].Value = "OCT";}
						break;
					case "11": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[57,1].Value = "NOV *";sheet.Cells[75,1].Value = "NOV *";}
							   else{sheet.Cells[57,1].Value = "NOV ";sheet.Cells[75,1].Value = "NOV ";}
						break;
					case "12": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[58,1].Value = "DEC *";sheet.Cells[76,1].Value = "DEC *";}
							   else{sheet.Cells[58,1].Value = "DEC ";sheet.Cells[76,1].Value = "DEC ";}
						break;
					case "01": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[59,1].Value = "JAN *";sheet.Cells[77,1].Value = "JAN *";}
							   else{sheet.Cells[59,1].Value = "JAN ";sheet.Cells[77,1].Value = "JAN ";}
						break;
					case "02": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[60,1].Value = "FEB *";sheet.Cells[78,1].Value = "FEB *";}
							   else{sheet.Cells[60,1].Value = "FEB ";sheet.Cells[78,1].Value = "FEB ";}
						break;
					case "03": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[61,1].Value = "MAR *";sheet.Cells[79,1].Value = "MAR *";}
							   else{sheet.Cells[61,1].Value = "MAR ";sheet.Cells[79,1].Value = "MAR ";}
						break;
					case "04": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[62,1].Value = "APR *";sheet.Cells[80,1].Value = "APR *";}
							   else{sheet.Cells[62,1].Value = "APR ";sheet.Cells[80,1].Value = "APR ";}
						break;
					case "05": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[63,1].Value = "MAY *";sheet.Cells[81,1].Value = "MAY *";}
							   else{sheet.Cells[63,1].Value = "MAY ";sheet.Cells[81,1].Value = "MAY ";}
						break;
					case "06": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[64,1].Value = "JUN *";sheet.Cells[82,1].Value = "JUN *";}
							   else{sheet.Cells[64,1].Value = "JUN ";sheet.Cells[82,1].Value = "JUN ";}
						break;
					case "07": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[65,1].Value = "JUL *";sheet.Cells[83,1].Value = "JUL *";}
							   else{sheet.Cells[65,1].Value = "JUL ";sheet.Cells[83,1].Value = "JUL ";}
						break;
					case "08": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[66,1].Value = "AUG *";sheet.Cells[84,1].Value = "AUG *";}
							   else{sheet.Cells[66,1].Value = "AUG ";sheet.Cells[84,1].Value = "AUG ";}
						break;
					case "09": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[67,1].Value = "SEP *";sheet.Cells[85,1].Value = "SEP *";}
							   else{sheet.Cells[67,1].Value = "SEP ";sheet.Cells[85,1].Value = "SEP ";}
						break;
					
				}
			}


		}//closing checkestimate_US

		private void checkestimate_ITO(SAWorksheet sheet)
		{
			string checkestimateito=" Select cellvalue,cymonth,IsUserEstimate,IsSystemEstimate " +
				" from S1..TMeasure048 where ElementId in " +
				"('48028','48030','48132','48134','48032','48034','48136','48138','48140','48036','48038') "+
				" AND AGENCYID LIKE '__990%' " +
				" and cymonth between " +CYMonthStart +" and  "+ CYMonthEnd +
				" order by cymonth,IsSystemEstimate,IsUserEstimate "+
				" Select cellvalue,cymonth,IsUserEstimate,IsSystemEstimate " +
				" from S1..TMeasure048 where ElementId in " +
				"('48001','48003','48005') "+
				" AND AGENCYID LIKE '__990%' " +
				" and cymonth between " +CYMonthStart +" and  "+ CYMonthEnd +
				" order by cymonth,IsSystemEstimate,IsUserEstimate ";

			DataSet dscheckestimateito = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, checkestimateito);

			
			DataView dvcheckestimateito = dscheckestimateito.Tables[0].DefaultView;
			foreach (DataRowView  row in dvcheckestimateito)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1 ){sheet.Cells[9,1].Value = "OCT *";sheet.Cells[28,1].Value = "OCT *";}
							   else{sheet.Cells[9,1].Value = "OCT ";sheet.Cells[28,1].Value = "OCT ";}
						break;
					case "11": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1 ){sheet.Cells[10,1].Value = "NOV *";sheet.Cells[29,1].Value = "NOV *";}
							   else{sheet.Cells[10,1].Value = "NOV ";sheet.Cells[29,1].Value = "NOV ";}
						break;
					case "12": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[11,1].Value = "DEC *";sheet.Cells[30,1].Value = "DEC *";}
							   else{sheet.Cells[11,1].Value = "DEC ";sheet.Cells[30,1].Value = "DEC ";}
						break;
					case "01": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[12,1].Value = "JAN *";sheet.Cells[31,1].Value = "JAN *";}
							   else{sheet.Cells[12,1].Value = "JAN ";sheet.Cells[31,1].Value = "JAN ";}
						break;
					case "02": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[13,1].Value = "FEB *";sheet.Cells[32,1].Value = "FEB*";}
							   else{sheet.Cells[13,1].Value = "FEB ";sheet.Cells[32,1].Value = "FEB";}
						break;
					case "03": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[14,1].Value = "MAR *";sheet.Cells[33,1].Value = "MAR*";}
							   else{sheet.Cells[14,1].Value = "MAR ";sheet.Cells[33,1].Value = "MAR";}
						break;
					case "04": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[15,1].Value = "APR *";sheet.Cells[34,1].Value = "APR *";}
							   else{sheet.Cells[15,1].Value = "APR ";sheet.Cells[34,1].Value = "APR ";}
						break;
					case "05": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[16,1].Value = "MAY *";sheet.Cells[35,1].Value = "MAY *";}
							   else{sheet.Cells[16,1].Value = "MAY ";sheet.Cells[35,1].Value = "MAY ";}
						break;
					case "06": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[17,1].Value = "JUN *";sheet.Cells[36,1].Value = "JUN *";}
							   else{sheet.Cells[17,1].Value = "JUN ";sheet.Cells[36,1].Value = "JUN ";}
						break;
					case "07": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[18,1].Value = "JUL *" ;sheet.Cells[37,1].Value = "JUL *";}
							   else{sheet.Cells[18,1].Value = "JUL " ;sheet.Cells[37,1].Value = "JUL ";}
						break;
					case "08": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[19,1].Value = "AUG *";sheet.Cells[38,1].Value = "AUG *";}
							   else{sheet.Cells[19,1].Value = "AUG ";sheet.Cells[38,1].Value = "AUG ";}
						break;
					case "09": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[20,1].Value = "SEP *";sheet.Cells[39,1].Value = "SEP *";}
							   else{sheet.Cells[20,1].Value = "SEP ";sheet.Cells[39,1].Value = "SEP ";}
						break;
				}
			}

			DataView dv1checkestimateito = dscheckestimateito.Tables[1].DefaultView;
			foreach (DataRowView  row in dv1checkestimateito)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[56,1].Value = "OCT *";sheet.Cells[74,1].Value = "OCT *";}
							   else{sheet.Cells[56,1].Value = "OCT";sheet.Cells[74,1].Value = "OCT";}
						break;
					case "11": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[57,1].Value = "NOV *";sheet.Cells[75,1].Value = "NOV *";}
							   else{sheet.Cells[57,1].Value = "NOV ";sheet.Cells[75,1].Value = "NOV ";}
						break;
					case "12": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[58,1].Value = "DEC *";sheet.Cells[76,1].Value = "DEC *";}
							   else{sheet.Cells[58,1].Value = "DEC ";sheet.Cells[76,1].Value = "DEC ";}
						break;
					case "01": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[59,1].Value = "JAN *";sheet.Cells[77,1].Value = "JAN *";}
							   else{sheet.Cells[59,1].Value = "JAN ";sheet.Cells[77,1].Value = "JAN ";}
						break;
					case "02": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[60,1].Value = "FEB *";sheet.Cells[78,1].Value = "FEB *";}
							   else{sheet.Cells[60,1].Value = "FEB ";sheet.Cells[78,1].Value = "FEB ";}
						break;
					case "03": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[61,1].Value = "MAR *";sheet.Cells[79,1].Value = "MAR *";}
							   else{sheet.Cells[61,1].Value = "MAR ";sheet.Cells[79,1].Value = "MAR ";}
						break;
					case "04": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[62,1].Value = "APR *";sheet.Cells[80,1].Value = "APR *";}
							   else{sheet.Cells[62,1].Value = "APR ";sheet.Cells[80,1].Value = "APR ";}
						break;
					case "05": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[63,1].Value = "MAY *";sheet.Cells[81,1].Value = "MAY *";}
							   else{sheet.Cells[63,1].Value = "MAY ";sheet.Cells[81,1].Value = "MAY ";}
						break;
					case "06": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[64,1].Value = "JUN *";sheet.Cells[82,1].Value = "JUN *";}
							   else{sheet.Cells[64,1].Value = "JUN ";sheet.Cells[82,1].Value = "JUN ";}
						break;
					case "07": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[65,1].Value = "JUL *";sheet.Cells[83,1].Value = "JUL *";}
							   else{sheet.Cells[65,1].Value = "JUL ";sheet.Cells[83,1].Value = "JUL ";}
						break;
					case "08": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[66,1].Value = "AUG *";sheet.Cells[84,1].Value = "AUG *";}
							   else{sheet.Cells[66,1].Value = "AUG ";sheet.Cells[84,1].Value = "AUG ";}
						break;
					case "09": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[67,1].Value = "SEP *";sheet.Cells[85,1].Value = "SEP *";}
							   else{sheet.Cells[67,1].Value = "SEP ";sheet.Cells[85,1].Value = "SEP ";}
						break;
					
				}
			}
			
		}//CLOSING checkestimate_ITO

		private void checkestimate_nonITO(SAWorksheet sheet)
		{
			string checkestimatenonito=" Select cellvalue,cymonth,IsUserEstimate,IsSystemEstimate " +
				" from S1..TMeasure048 where ElementId in " +
				"('48028','48030','48132','48134','48032','48034','48136','48138','48140','48036','48038') "+
				" AND AGENCYID NOT LIKE '__990%' " +
				" and cymonth between " +CYMonthStart +" and  "+ CYMonthEnd +
				" order by cymonth,IsSystemEstimate,IsUserEstimate "+
				" Select cellvalue,cymonth,IsUserEstimate,IsSystemEstimate " +
				" from S1..TMeasure048 where ElementId in " +
				"('48001','48003','48005') "+
				" AND AGENCYID NOT LIKE '__990%' " +
				" and cymonth between " +CYMonthStart +" and  "+ CYMonthEnd +
				" order by cymonth,IsSystemEstimate,IsUserEstimate ";

			DataSet dscheckestimatenonito = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, checkestimatenonito);

			
			DataView dvcheckestimatenonito = dscheckestimatenonito.Tables[0].DefaultView;
			foreach (DataRowView  row in dvcheckestimatenonito)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1 ){sheet.Cells[9,1].Value = "OCT *";sheet.Cells[28,1].Value = "OCT *";}
							   else{sheet.Cells[9,1].Value = "OCT ";sheet.Cells[28,1].Value = "OCT ";}
						break;
					case "11": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1 ){sheet.Cells[10,1].Value = "NOV *";sheet.Cells[29,1].Value = "NOV *";}
							   else{sheet.Cells[10,1].Value = "NOV ";sheet.Cells[29,1].Value = "NOV ";}
						break;
					case "12": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[11,1].Value = "DEC *";sheet.Cells[30,1].Value = "DEC *";}
							   else{sheet.Cells[11,1].Value = "DEC ";sheet.Cells[30,1].Value = "DEC ";}
						break;
					case "01": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[12,1].Value = "JAN *";sheet.Cells[31,1].Value = "JAN *";}
							   else{sheet.Cells[12,1].Value = "JAN ";sheet.Cells[31,1].Value = "JAN ";}
						break;
					case "02": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[13,1].Value = "FEB *";sheet.Cells[32,1].Value = "FEB*";}
							   else{sheet.Cells[13,1].Value = "FEB ";sheet.Cells[32,1].Value = "FEB";}
						break;
					case "03": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[14,1].Value = "MAR *";sheet.Cells[33,1].Value = "MAR*";}
							   else{sheet.Cells[14,1].Value = "MAR ";sheet.Cells[33,1].Value = "MAR";}
						break;
					case "04": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[15,1].Value = "APR *";sheet.Cells[34,1].Value = "APR *";}
							   else{sheet.Cells[15,1].Value = "APR ";sheet.Cells[34,1].Value = "APR ";}
						break;
					case "05": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[16,1].Value = "MAY *";sheet.Cells[35,1].Value = "MAY *";}
							   else{sheet.Cells[16,1].Value = "MAY ";sheet.Cells[35,1].Value = "MAY ";}
						break;
					case "06": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[17,1].Value = "JUN *";sheet.Cells[36,1].Value = "JUN *";}
							   else{sheet.Cells[17,1].Value = "JUN ";sheet.Cells[36,1].Value = "JUN ";}
						break;
					case "07": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[18,1].Value = "JUL *" ;sheet.Cells[37,1].Value = "JUL *";}
							   else{sheet.Cells[18,1].Value = "JUL " ;sheet.Cells[37,1].Value = "JUL ";}
						break;
					case "08": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[19,1].Value = "AUG *";sheet.Cells[38,1].Value = "AUG *";}
							   else{sheet.Cells[19,1].Value = "AUG ";sheet.Cells[38,1].Value = "AUG ";}
						break;
					case "09": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[20,1].Value = "SEP *";sheet.Cells[39,1].Value = "SEP *";}
							   else{sheet.Cells[20,1].Value = "SEP ";sheet.Cells[39,1].Value = "SEP ";}
						break;
				}
			}

			DataView dv1checkestimatenonito = dscheckestimatenonito.Tables[1].DefaultView;
			foreach (DataRowView  row in dv1checkestimatenonito)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[56,1].Value = "OCT *";sheet.Cells[74,1].Value = "OCT *";}
							   else{sheet.Cells[56,1].Value = "OCT";sheet.Cells[74,1].Value = "OCT";}
						break;
					case "11": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[57,1].Value = "NOV *";sheet.Cells[75,1].Value = "NOV *";}
							   else{sheet.Cells[57,1].Value = "NOV ";sheet.Cells[75,1].Value = "NOV ";}
						break;
					case "12": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[58,1].Value = "DEC *";sheet.Cells[76,1].Value = "DEC *";}
							   else{sheet.Cells[58,1].Value = "DEC ";sheet.Cells[76,1].Value = "DEC ";}
						break;
					case "01": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[59,1].Value = "JAN *";sheet.Cells[77,1].Value = "JAN *";}
							   else{sheet.Cells[59,1].Value = "JAN ";sheet.Cells[77,1].Value = "JAN ";}
						break;
					case "02": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[60,1].Value = "FEB *";sheet.Cells[78,1].Value = "FEB *";}
							   else{sheet.Cells[60,1].Value = "FEB ";sheet.Cells[78,1].Value = "FEB ";}
						break;
					case "03": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[61,1].Value = "MAR *";sheet.Cells[79,1].Value = "MAR *";}
							   else{sheet.Cells[61,1].Value = "MAR ";sheet.Cells[79,1].Value = "MAR ";}
						break;
					case "04": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[62,1].Value = "APR *";sheet.Cells[80,1].Value = "APR *";}
							   else{sheet.Cells[62,1].Value = "APR ";sheet.Cells[80,1].Value = "APR ";}
						break;
					case "05": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[63,1].Value = "MAY *";sheet.Cells[81,1].Value = "MAY *";}
							   else{sheet.Cells[63,1].Value = "MAY ";sheet.Cells[81,1].Value = "MAY ";}
						break;
					case "06": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[64,1].Value = "JUN *";sheet.Cells[82,1].Value = "JUN *";}
							   else{sheet.Cells[64,1].Value = "JUN ";sheet.Cells[82,1].Value = "JUN ";}
						break;
					case "07": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[65,1].Value = "JUL *";sheet.Cells[83,1].Value = "JUL *";}
							   else{sheet.Cells[65,1].Value = "JUL ";sheet.Cells[83,1].Value = "JUL ";}
						break;
					case "08": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[66,1].Value = "AUG *";sheet.Cells[84,1].Value = "AUG *";}
							   else{sheet.Cells[66,1].Value = "AUG ";sheet.Cells[84,1].Value = "AUG ";}
						break;
					case "09": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[67,1].Value = "SEP *";sheet.Cells[85,1].Value = "SEP *";}
							   else{sheet.Cells[67,1].Value = "SEP ";sheet.Cells[85,1].Value = "SEP ";}
						break;
					
				}
			}
		}//closing checkestmate_nonITO

		private void USLEVEL(SAWorksheet sheet)
		{
		
		}//END OD USLEVEL

		//Populating Region Sheet
		private void BindDataforRegion ( DataSet US_ds,DataView Rdv, SAWorksheet sheet, string Ragency_Id_passed,int Rlocation_checking)
		{
			int k=0;
			if(Rlocation_checking==-8)
			{
				sheet.Cells[3,1].Value = "NORTHEAST";
				sheet.Cells[50,1].Value = "NORTHEAST";sheet.Cells[96,1].Value = "NORTHEAST";}
			if(Rlocation_checking==-7)
			{
				sheet.Cells[3,1].Value = "MIDATLANTIC";
				sheet.Cells[50,1].Value = "MIDATLANTIC";sheet.Cells[96,1].Value = "MIDATLANTIC";}
			if(Rlocation_checking==-6)
			{
				sheet.Cells[3,1].Value = "SOUTHEAST";
				sheet.Cells[50,1].Value = "SOUTHEAST";sheet.Cells[96,1].Value = "SOUTHEAST";}
			if(Rlocation_checking==-5)
			{
				sheet.Cells[3,1].Value = "MIDWEST";
				sheet.Cells[50,1].Value = "MIDWEST";sheet.Cells[96,1].Value = "MIDWEST";}
			if(Rlocation_checking==-4)
			{
				sheet.Cells[3,1].Value = "SOUTHWEST";
				sheet.Cells[50,1].Value = "SOUTHWEST";sheet.Cells[96,1].Value = "SOUTHWEST";}
			if(Rlocation_checking==-3)
			{
				sheet.Cells[3,1].Value = "MOUNTAIN PLAINS";
				sheet.Cells[50,1].Value = "MOUNTAIN PLAINS";sheet.Cells[96,1].Value = "MOUNTAIN PLAINS";}
			if(Rlocation_checking==-2)
			{
				sheet.Cells[3,1].Value = "WESTERN";
				sheet.Cells[50,1].Value = "WESTERN";sheet.Cells[96,1].Value = "WESTERN";}

			//IF loop displaying Header Information for US sheet when USONLY is displayed
			if(USDisplay>0)
			{
				

				if(Convert.ToInt32(CYMonthEnd)<200910)
				{
					//Displaying Header Information
					sheet.Cells[3,4].Value = "FOR REPORT YEAR/MONTH : "+reportYear.ToString() +"  "+ MonthAbbr;
					sheet.Cells[4,4].Value = FYHeader;
					sheet.Cells[50,4].Value = "FOR REPORT YEAR/MONTH : "+reportYear.ToString() +"  "+ MonthAbbr;
					sheet.Cells[51,4].Value = FYHeader;
					sheet.Cells[96,4].Value = "FOR REPORT YEAR/MONTH : "+reportYear.ToString() +"  "+ MonthAbbr;
					sheet.Cells[97,4].Value = FYHeader;
					
					//Displaying Date and Time
					sheet.Cells[1,9].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
					sheet.Cells[2,9].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
					sheet.Cells[48,9].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
					sheet.Cells[49,9].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
					sheet.Cells[94,9].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
					sheet.Cells[95,9].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				}
				else
				{
					//Displaying Header Information
					sheet.Cells[3,5].Value = "FOR REPORT YEAR/MONTH : "+reportYear.ToString() +"  "+ MonthAbbr;
					sheet.Cells[4,5].Value = FYHeader;
					sheet.Cells[50,5].Value = "FOR REPORT YEAR/MONTH : "+reportYear.ToString() +"  "+ MonthAbbr;
					sheet.Cells[51,5].Value = FYHeader;
					sheet.Cells[96,5].Value = "FOR REPORT YEAR/MONTH : "+reportYear.ToString() +"  "+ MonthAbbr;
					sheet.Cells[97,5].Value = FYHeader;
				
					//Displaying Date and Time
					sheet.Cells[1,11].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
					sheet.Cells[2,11].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
					sheet.Cells[48,11].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
					sheet.Cells[49,11].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
					sheet.Cells[94,11].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
					sheet.Cells[95,11].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				}
					

				USDisplay=0;
			}





			USds = US_ds;		
			
			//Commented on 23 March to Change US sheet only from S2(Preload)
			

			
			//USLEVEL(sheet);
			//US SA

			/* 
			* Women Pregnant (15a)  elementID : 48028 
			* Women Breastfeeding(15b before FY2010)  elementID: 48030
			* Women Fully BreastFeeding (15b during and after FY2010) elementID: 48132
			* Women Partially Breastfeeding (15c during and after FY2010) elementID: 48134
			* Women Postpartum (15d during and after FY2010 and 15c before FY2010) elementID: 48032
			* Total Women (15e during and after FY2010 and 15d before FY2010) elementID: 48034
			* Infants Fully Breastfed (16a during and after FY2010) elementID: 48136
			* Infants Partially Breastfed(16b during and after FY2010) elementID:48138
			* Infants Fully Formula-Fed (16c during and after FY2010) elementID:48140 
			* Total Infants (16d during and after FY2010 and 16 before FY2010) elementID:48036
			* Children (17 before, during and after FY2010) elementID: 48038
			* Total (18 before, during and after FY2010) elementID: 48023
			* Adjusted Gross Obligations(line 1) elementID: 480001. In here, we will get 12 months values 
			* Estimated Rebates(line 2) elementID: 48003. In here, we will get 12 months values
			* Net Federal Obligations (line 3) elementID: 48005. 			           
			*/
			if( US_nonITO==1)
			{
				sa_us=" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48028') " +
					" and agencyid NOT LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48030') " +
					" and agencyid NOT LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48132') " +
					" and agencyid NOT LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48134') " +
					" and agencyid NOT LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48032') " +
					" and agencyid NOT LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48034') " +
					" and agencyid NOT LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48136') " +
					" and agencyid NOT LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48138') " +
					" and agencyid NOT LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48140') " +
					" and agencyid NOT LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48036') " +
					" and agencyid NOT LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48038') " +
					" and agencyid NOT LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48023') " +
					" and agencyid NOT LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48001') " +
					" and agencyid NOT LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48003') " +
					" and agencyid NOT LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48005') " +
					" and agencyid NOT LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth order by cymonth " ;

				checkestimate_nonITO(sheet);
			}

			
			/* 
			* Women Pregnant (15a)  elementID : 48028 
			* Women Breastfeeding(15b before FY2010)  elementID: 48030
			* Women Fully BreastFeeding (15b during and after FY2010) elementID: 48132
			* Women Partially Breastfeeding (15c during and after FY2010) elementID: 48134
			* Women Postpartum (15d during and after FY2010 and 15c before FY2010) elementID: 48032
			* Total Women (15e during and after FY2010 and 15d before FY2010) elementID: 48034
			* Infants Fully Breastfed (16a during and after FY2010) elementID: 48136
			* Infants Partially Breastfed(16b during and after FY2010) elementID:48138
			* Infants Fully Formula-Fed (16c during and after FY2010) elementID:48140 
			* Total Infants (16d during and after FY2010 and 16 before FY2010) elementID:48036
			* Children (17 before, during and after FY2010) elementID: 48038
			* Total (18 before, during and after FY2010) elementID: 48023
			* Adjusted Gross Obligations(line 1) elementID: 480001. In here, we will get 12 months values 
			* Estimated Rebates(line 2) elementID: 48003. In here, we will get 12 months values
			* Net Federal Obligations (line 3) elementID: 48005. 			           
			*/

			if (US_ITO==1)
			{
				sa_us=" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48028') " +
					" and agencyid LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48030') " +
					" and agencyid LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48132') " +
					" and agencyid LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48134') " +
					" and agencyid LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48032') " +
					" and agencyid LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48034') " +
					" and agencyid LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48136') " +
					" and agencyid LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48138') " +
					" and agencyid LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48140') " +
					" and agencyid LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48036') " +
					" and agencyid LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48038') " +
					" and agencyid LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48023') " +
					" and agencyid LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48001') " +
					" and agencyid LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth order by cymonth " +
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48003') " +
					" and agencyid LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth order by cymonth "+
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48005') " +
					" and agencyid LIKE '__990%' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth order by cymonth " ;	
				checkestimate_ITO( sheet);
			}

			/* 
			* Women Pregnant (15a)  elementID : 48028 
			* Women Breastfeeding(15b before FY2010)  elementID: 48030
			* Women Fully BreastFeeding (15b during and after FY2010) elementID: 48132
			* Women Partially Breastfeeding (15c during and after FY2010) elementID: 48134
			* Women Postpartum (15d during and after FY2010 and 15c before FY2010) elementID: 48032
			* Total Women (15e during and after FY2010 and 15d before FY2010) elementID: 48034
			* Infants Fully Breastfed (16a during and after FY2010) elementID: 48136
			* Infants Partially Breastfed(16b during and after FY2010) elementID:48138
			* Infants Fully Formula-Fed (16c during and after FY2010) elementID:48140 
			* Total Infants (16d during and after FY2010 and 16 before FY2010) elementID:48036
			* Children (17 before, during and after FY2010) elementID: 48038
			* Total (18 before, during and after FY2010) elementID: 48023
			* Adjusted Gross Obligations(line 1) elementID: 480001. In here, we will get 12 months values 
			* Estimated Rebates(line 2) elementID: 48003. In here, we will get 12 months values
			* Net Federal Obligations (line 3) elementID: 48005. 			           
			*/
			if (US==1)
			{
				sa_us=" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48028') " +
					" and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48030') " +
					" and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48132') " +
					" and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48134') " +
					" and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48032') " +
					" and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48034') " +
					" and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48136') " +
					" and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48138') " +
					" and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48140') " +
					" and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48036') " +
					" and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48038') " +
					" and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48023') " +
					" and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48001') " +
					" and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth order by cymonth " +
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48003') " +
					" and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth order by cymonth " +
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48005') " +
					" and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth order by cymonth " ;	
				checkestimate_US( sheet);
			}

			/* 
			* Women Pregnant (15a)  elementID : 48028 
			* Women Breastfeeding(15b before FY2010)  elementID: 48030
			* Women Fully BreastFeeding (15b during and after FY2010) elementID: 48132
			* Women Partially Breastfeeding (15c during and after FY2010) elementID: 48134
			* Women Postpartum (15d during and after FY2010 and 15c before FY2010) elementID: 48032
			* Total Women (15e during and after FY2010 and 15d before FY2010) elementID: 48034
			* Infants Fully Breastfed (16a during and after FY2010) elementID: 48136
			* Infants Partially Breastfed(16b during and after FY2010) elementID:48138
			* Infants Fully Formula-Fed (16c during and after FY2010) elementID:48140 
			* Total Infants (16d during and after FY2010 and 16 before FY2010) elementID:48036
			* Children (17 before, during and after FY2010) elementID: 48038
			* Total (18 before, during and after FY2010) elementID: 48023
			* Adjusted Gross Obligations(line 1) elementID: 480001. In here, we will get 12 months values 
			* Estimated Rebates(line 2) elementID: 48003. In here, we will get 12 months values
			* Net Federal Obligations (line 3) elementID: 48005. 			           
			*/
			if (region_sa ==1 )
			{
				sa_us=" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48028') " +
					" and agencyid NOT LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48030') " +
					" and agencyid NOT LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48132') " +
					" and agencyid NOT LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					"Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48134') " +
					" and agencyid NOT LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48032') " +
					" and agencyid NOT LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					"Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48034') " +
					" and agencyid NOT LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48136') " +
					" and agencyid NOT LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					"Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48138') " +
					" and agencyid NOT LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48140') " +
					" and agencyid NOT LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48036') " +
					" and agencyid NOT LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48038') " +
					" and agencyid NOT LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48023') " +
					" and agencyid NOT LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48001') " +
					" and agencyid NOT LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48003') " +
					" and agencyid NOT LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48005') " +
					" and agencyid NOT LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth  order by cymonth " ;
				
			}

			/* 
			* Women Pregnant (15a)  elementID : 48028 
			* Women Breastfeeding(15b before FY2010)  elementID: 48030
			* Women Fully BreastFeeding (15b during and after FY2010) elementID: 48132
			* Women Partially Breastfeeding (15c during and after FY2010) elementID: 48134
			* Women Postpartum (15d during and after FY2010 and 15c before FY2010) elementID: 48032
			* Total Women (15e during and after FY2010 and 15d before FY2010) elementID: 48034
			* Infants Fully Breastfed (16a during and after FY2010) elementID: 48136
			* Infants Partially Breastfed(16b during and after FY2010) elementID:48138
			* Infants Fully Formula-Fed (16c during and after FY2010) elementID:48140 
			* Total Infants (16d during and after FY2010 and 16 before FY2010) elementID:48036
			* Children (17 before, during and after FY2010) elementID: 48038
			* Total (18 before, during and after FY2010) elementID: 48023
			* Adjusted Gross Obligations(line 1) elementID: 480001. In here, we will get 12 months values 
			* Estimated Rebates(line 2) elementID: 48003. In here, we will get 12 months values
			* Net Federal Obligations (line 3) elementID: 48005. 			           
			*/
			if (region_ito ==1 )
			{
				sa_us=" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48028') " +
					" and agencyid LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48030') " +
					" and agencyid LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48132') " +
					" and agencyid LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48134') " +
					" and agencyid LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48032') " +
					" and agencyid LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48034') " +
					" and agencyid LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48136') " +
					" and agencyid LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48138') " +
					" and agencyid LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48140') " +
					" and agencyid LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48036') " +
					" and agencyid LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48038') " +
					" and agencyid LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48023') " +
					" and agencyid LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48001') " +
					" and agencyid LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48003') " +
					" and agencyid LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48005') " +
					" and agencyid LIKE '__990%' and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth order by cymonth " ;
				
			}


			/* 
			* Women Pregnant (15a)  elementID : 48028 
			* Women Breastfeeding(15b before FY2010)  elementID: 48030
			* Women Fully BreastFeeding (15b during and after FY2010) elementID: 48132
			* Women Partially Breastfeeding (15c during and after FY2010) elementID: 48134
			* Women Postpartum (15d during and after FY2010 and 15c before FY2010) elementID: 48032
			* Total Women (15e during and after FY2010 and 15d before FY2010) elementID: 48034
			* Infants Fully Breastfed (16a during and after FY2010) elementID: 48136
			* Infants Partially Breastfed(16b during and after FY2010) elementID:48138
			* Infants Fully Formula-Fed (16c during and after FY2010) elementID:48140 
			* Total Infants (16d during and after FY2010 and 16 before FY2010) elementID:48036
			* Children (17 before, during and after FY2010) elementID: 48038
			* Total (18 before, during and after FY2010) elementID: 48023
			* Adjusted Gross Obligations(line 1) elementID: 480001. In here, we will get 12 months values 
			* Estimated Rebates(line 2) elementID: 48003. In here, we will get 12 months values
			* Net Federal Obligations (line 3) elementID: 48005. 			           
			*/
			
			if (region_saito ==1 )
			{
				sa_us=" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48028') " +
					" and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48030') " +
					" and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48132') " +
					" and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48134') " +
					" and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48032') " +
					" and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48034') " +
					" and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48136') " +
					" and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48138') " +
					" and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48140') " +
					" and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48036') " +
					" and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48038') " +
					" and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48023') " +
					" and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48001') " +
					" and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48003') " +
					" and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth  order by cymonth " +
					" Select sum(cellvalue),cymonth  from S1..TMeasure048 where ElementId in ('48005') " +
					" and regionid= '" + locationStr + "' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
					" group by cymonth order by cymonth " ;

				
			}


			
			DataSet dssa_us = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sa_us);
			

			//Women Pregnant
			DataView dvsa_us_col0 = dssa_us.Tables[0].DefaultView;
			foreach (DataRowView  row in dvsa_us_col0)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": 
						sheet.Cells[9,2].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "11": 
						sheet.Cells[10,2].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "12":
						sheet.Cells[11,2].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "01": 
						sheet.Cells[12,2].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "02": 
						sheet.Cells[13,2].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "03": 
						sheet.Cells[14,2].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "04": 
						sheet.Cells[15,2].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "05": 
						sheet.Cells[16,2].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "06": 
						sheet.Cells[17,2].Value = Convert.ToDecimal(row[0].ToString());break;
					case "07": 
						sheet.Cells[18,2].Value = Convert.ToDecimal(row[0].ToString());break;
					case "08":
						sheet.Cells[19,2].Value = Convert.ToDecimal(row[0].ToString());break;
					case "09": 
						sheet.Cells[20,2].Value = Convert.ToDecimal(row[0].ToString());break;

				}
			}
			//MAmara CER1617
			if(Convert.ToInt32(month_cy)<200910)
			{
				//Women BreastFeeding
				DataView dvsa_us_col = dssa_us.Tables[1].DefaultView;
				foreach (DataRowView  row in dvsa_us_col)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
                        case "10": sheet.Cells[9, 3].Value = Convert.ToDecimal(row[0].ToString()); break;
                        case "11": sheet.Cells[10, 3].Value = Convert.ToDecimal(row[0].ToString()); break;
                        case "12": sheet.Cells[11, 3].Value = Convert.ToDecimal(row[0].ToString()); break;
                        case "01": sheet.Cells[12, 3].Value = Convert.ToDecimal(row[0].ToString()); break;
                        case "02": sheet.Cells[13, 3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,3].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}

				//Women BreastPostPartum
				dvsa_us_col = dssa_us.Tables[4].DefaultView;
				foreach (DataRowView  row in dvsa_us_col)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
                        case "10": sheet.Cells[9, 4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,4].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				//Total Women
				dvsa_us_col = dssa_us.Tables[5].DefaultView;
				foreach (DataRowView  row in dvsa_us_col)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
                        case "10": sheet.Cells[9, 5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,5].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				//Infants
				dvsa_us_col = dssa_us.Tables[9].DefaultView;
				foreach (DataRowView  row in dvsa_us_col)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
                        case "10": sheet.Cells[9, 6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,6].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				//Children
				dvsa_us_col = dssa_us.Tables[10].DefaultView;
				foreach (DataRowView  row in dvsa_us_col)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
                        case "10": sheet.Cells[9, 7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,7].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}

			}

			else
			{
				//Women fully BreastFeeding
				DataView dvsa_us_col = dssa_us.Tables[2].DefaultView;
				foreach (DataRowView  row in dvsa_us_col)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
                        case "10": sheet.Cells[9, 3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,3].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				
				
				//Women Partially Breastfeading
				dvsa_us_col = dssa_us.Tables[3].DefaultView;
				foreach (DataRowView  row in dvsa_us_col )
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
                        case "10": sheet.Cells[9, 4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,4].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				//BreastPostPartum
				dvsa_us_col = dssa_us.Tables[4].DefaultView;
				foreach (DataRowView  row in dvsa_us_col )
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
                        case "10": sheet.Cells[9, 5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,5].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				//Total Women
				dvsa_us_col = dssa_us.Tables[5].DefaultView;
				foreach (DataRowView  row in dvsa_us_col )
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
                        case "10": sheet.Cells[9, 6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,6].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				//Infants fully breasfeading
				dvsa_us_col = dssa_us.Tables[6].DefaultView;
				foreach (DataRowView  row in dvsa_us_col )
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
                        case "10": sheet.Cells[9, 7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,7].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				//Infants partially breasfeading
				dvsa_us_col = dssa_us.Tables[7].DefaultView;
				foreach (DataRowView  row in dvsa_us_col )
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
                        case "10": sheet.Cells[9, 8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,8].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				
				//Infants fully formula
				dvsa_us_col = dssa_us.Tables[8].DefaultView;
				foreach (DataRowView  row in dvsa_us_col )
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
                        case "10": sheet.Cells[9, 9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,9].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}


				//Total Infants
				dvsa_us_col = dssa_us.Tables[9].DefaultView;
				foreach (DataRowView  row in dvsa_us_col )
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
                        case "10": sheet.Cells[9, 10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,10].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}

				//Children
				dvsa_us_col = dssa_us.Tables[10].DefaultView;
				foreach (DataRowView  row in dvsa_us_col )
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
                        case "10": sheet.Cells[9, 11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,11].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}

			}
			
			
			//Net Federal Outlays col38 (also coming from s2 Preload)
			DataView dvsa_us_col1 = dssa_us.Tables[11].DefaultView;
			foreach (DataRowView  row in dvsa_us_col1 )
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": sheet.Cells[120,9].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "11": sheet.Cells[121,9].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "12": sheet.Cells[122,9].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "01": sheet.Cells[123,9].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "02": sheet.Cells[124,9].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "03": sheet.Cells[125,9].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "04": sheet.Cells[126,9].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "05": sheet.Cells[127,9].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "06": sheet.Cells[128,9].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "07": sheet.Cells[129,9].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "08": sheet.Cells[130,9].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "09": sheet.Cells[131,9].Value = Convert.ToDecimal(row[0].ToString()); break;

				}
			}
			//Adjusted Gross Food Oblig col15 (also coming from s2 Preload)
			dvsa_us_col1 = dssa_us.Tables[12].DefaultView;
			foreach (DataRowView  row in dvsa_us_col1 )
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": 
						sheet.Cells[56,2].Value = Convert.ToDecimal(row[0].ToString());break;
					case "11": 
						sheet.Cells[57,2].Value = Convert.ToDecimal(row[0].ToString());break;
					case "12": 
						sheet.Cells[58,2].Value = Convert.ToDecimal(row[0].ToString());break;
					case "01": 
						sheet.Cells[59,2].Value = Convert.ToDecimal(row[0].ToString());break;
					case "02": 
						sheet.Cells[60,2].Value = Convert.ToDecimal(row[0].ToString());break;
					case "03": 
						sheet.Cells[61,2].Value = Convert.ToDecimal(row[0].ToString());break;
					case "04": 
						sheet.Cells[62,2].Value = Convert.ToDecimal(row[0].ToString());break;
					case "05": 
						sheet.Cells[63,2].Value = Convert.ToDecimal(row[0].ToString());break;
					case "06": 
						sheet.Cells[64,2].Value = Convert.ToDecimal(row[0].ToString());break;
					case "07": 
						sheet.Cells[65,2].Value = Convert.ToDecimal(row[0].ToString());break;
					case "08": 
						sheet.Cells[66,2].Value = Convert.ToDecimal(row[0].ToString());break;
					case "09": 
						sheet.Cells[67,2].Value = Convert.ToDecimal(row[0].ToString());break;

				}
			}
			//Estimated Rebates col16 (also coming from s2 Preload)
			dvsa_us_col1 = dssa_us.Tables[13].DefaultView;
			foreach (DataRowView  row in dvsa_us_col1 )
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": sheet.Cells[56,3].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "11": sheet.Cells[57,3].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "12": sheet.Cells[58,3].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "01": sheet.Cells[59,3].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "02": sheet.Cells[60,3].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "03": sheet.Cells[61,3].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "04": sheet.Cells[62,3].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "05": sheet.Cells[63,3].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "06": sheet.Cells[64,3].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "07": sheet.Cells[65,3].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "08": sheet.Cells[66,3].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "09": sheet.Cells[67,3].Value = Convert.ToDecimal(row[0].ToString()); break;

				}
			}
			//Net Food Obligation col17 (also coming from s2 Preload)
			dvsa_us_col1 = dssa_us.Tables[14].DefaultView;
			foreach (DataRowView  row in dvsa_us_col1 )
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": sheet.Cells[56,4].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "11": sheet.Cells[57,4].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "12": sheet.Cells[58,4].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "01": sheet.Cells[59,4].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "02": sheet.Cells[60,4].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "03": sheet.Cells[61,4].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "04": sheet.Cells[62,4].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "05": sheet.Cells[63,4].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "06": sheet.Cells[64,4].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "07": sheet.Cells[65,4].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "08": sheet.Cells[66,4].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "09": sheet.Cells[67,4].Value = Convert.ToDecimal(row[0].ToString()); break;

				}
			}


			if(region_sa==1)
			{
				region_sa=0;

				checkestimate_region_nonito(sheet);
			}
			
				if(region_ito==1)
			{
				
				region_ito=0;
				checkestimate_region_ito(sheet);
			}
			
				if(region_saito==1)
			{
				region_saito=0;
				checkestimate_region(sheet);
			}


			//CODE ADDED ON 22 March (Mean Calculation)
			if (timeStr.Length ==6 )
			{
				if ( timeStr.Substring(4) == "10")
				{ 				
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/1)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/1)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/1)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/1)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/1)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/1)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/1)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/1)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/1)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/1)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/1)";
					
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/1)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/1)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/1)";
				}
				if ( timeStr.Substring(4) == "11")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/2)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/2)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/2)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/2)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/2)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/2)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/2)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/2)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/2)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/2)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/2)";
					
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/2)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/2)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/2)";
					
				}
				if ( timeStr.Substring(4) == "12")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/3)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/3)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/3)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/3)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/3)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/3)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/3)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/3)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/3)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/3)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/3)";
					
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/3)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/3)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/3)";
					
				}
				if ( timeStr.Substring(4) == "01")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/4)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/4)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/4)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/4)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/4)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/4)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/4)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/4)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/4)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/4)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/4)";
					
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/4)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/4)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/4)";
					
					
				}
				if ( timeStr.Substring(4) == "02")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/5)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/5)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/5)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/5)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/5)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/5)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/5)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/5)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/5)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/5)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/5)";
				
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/5)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/5)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/5)";
					
				}
				if ( timeStr.Substring(4) == "03")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/6)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/6)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/6)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/6)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/6)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/6)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/6)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/6)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/6)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/6)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/6)";
				
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/6)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/6)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/6)";
				}
				if ( timeStr.Substring(4) == "04")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/7)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/7)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/7)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/7)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/7)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/7)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/7)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/7)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/7)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/7)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/7)";
				
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/7)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/7)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/7)";
//					
				}
				if ( timeStr.Substring(4) == "05")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/8)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/8)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/8)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/8)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/8)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/8)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/8)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/8)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/8)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/8)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/8)";
				
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/8)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/8)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/8)";
				}
				if ( timeStr.Substring(4) == "06")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/9)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/9)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/9)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/9)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/9)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/9)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/9)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/9)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/9)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/9)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/9)";
				
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/9)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/9)";
					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/9)";
					
				}
				if ( timeStr.Substring(4) == "07")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/10)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/10)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/10)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/10)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/10)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/10)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/10)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/10)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/10)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/10)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/10)";
				
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/10)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/10)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/10)";
					
				}
				if ( timeStr.Substring(4) == "08")
				{ 					
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/11)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/11)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/11)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/11)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/11)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/11)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/11)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/11)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/11)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/11)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/11)";
				
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/11)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/11)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/11)";
				}
				if ( timeStr.Substring(4) == "09")
				{ 					
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/12)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/12)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/12)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/12)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/12)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/12)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/12)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/12)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/12)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/12)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/12)";
				
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/12)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/12)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/12)";
				}
									
			}
			else //when complete fiscal year is selected
			{
				if ( timeStr.Length == 4)
				{ 					
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/12)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/12)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/12)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/12)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/12)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/12)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/12)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/12)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/12)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/12)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/12)";
				
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/12)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/12)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/12)";
				}              
              
			}
			
			/*
			 * Calculate the sum/Mean of Adjusted Gross Food Oblig, Estimated Rebates col16,  Net Food Obligation col17
			 * */

			 k=0;
			for(int i=56;i<68;i++)
			{
				if (sheet.Cells[i,2]!=null)
				{
					if(sheet.Cells[i,2].Value.ToString().Length>0)
					{
						k=k+1;
					}
				}
			}
			if(k>0)
			{
				sheet.Cells[68,2].Formula = "=sum(B56:B67)";				
				if(k==1)
				{
					sheet.Cells[69,2].Formula = "=B68/1";
				}
				else if(k==2)
				{
					sheet.Cells[69,2].Formula = "=B68/2";
				}
				else if(k==3)
				{
					sheet.Cells[69,2].Formula = "=B68/3";
				}
				else if(k==4)
				{
					sheet.Cells[69,2].Formula = "=B68/4";
				}
				else if(k==5)
				{
					sheet.Cells[69,2].Formula = "=B68/5";
				}
				else if(k==6)
				{
					sheet.Cells[69,2].Formula = "=B68/6";
				}
				else if(k==7)
				{
					sheet.Cells[69,2].Formula = "=B68/7";
				}
				else if(k==8)
				{
					sheet.Cells[69,2].Formula = "=B68/8";
				}
				else if(k==9)
				{
					sheet.Cells[69,2].Formula = "=B68/9";
				}
				else if(k==10)
				{
					sheet.Cells[69,2].Formula = "=B68/10";
				}
				else if(k==11)
				{
					sheet.Cells[69,2].Formula = "=B68/11";
				}
				else if(k==12)
				{
					sheet.Cells[69,2].Formula = "=B68/12";
				}
			}

			k=0;
			for(int i=56;i<68;i++)
			{
				if (sheet.Cells[i,3]!=null)
				{
					if(sheet.Cells[i,3].Value.ToString().Length>0)
					{
						k=k+1;
					}
				}
			}
			if(k>0)
			{
				sheet.Cells[68,3].Formula = "=sum(C56:C67)";				
				if(k==1)
				{
					sheet.Cells[69,3].Formula = "=C68/1";
				}
				else if(k==2)
				{
					sheet.Cells[69,3].Formula = "=C68/2";
				}
				else if(k==3)
				{
					sheet.Cells[69,3].Formula = "=C68/3";
				}
				else if(k==4)
				{
					sheet.Cells[69,3].Formula = "=C68/4";
				}
				else if(k==5)
				{
					sheet.Cells[69,3].Formula = "=C68/5";
				}
				else if(k==6)
				{
					sheet.Cells[69,3].Formula = "=C68/6";
				}
				else if(k==7)
				{
					sheet.Cells[69,3].Formula = "=C68/7";
				}
				else if(k==8)
				{
					sheet.Cells[69,3].Formula = "=C68/8";
				}
				else if(k==9)
				{
					sheet.Cells[69,3].Formula = "=C68/9";
				}
				else if(k==10)
				{
					sheet.Cells[69,3].Formula = "=C68/10";
				}
				else if(k==11)
				{
					sheet.Cells[69,3].Formula = "=C68/11";
				}
				else if(k==12)
				{
					sheet.Cells[69,3].Formula = "=C68/12";
				}
			}			

			k=0;
			for(int i=56;i<68;i++)
			{
				if (sheet.Cells[i,4]!=null)
				{
					if(sheet.Cells[i,4].Value.ToString().Length>0)
					{
						k=k+1;
					}
				}
			}
			if(k>0)
			{
				sheet.Cells[68,4].Formula = "=sum(D56:D67)";				
				if(k==1)
				{
					sheet.Cells[69,4].Formula = "=D68/1";
				}
				else if(k==2)
				{
					sheet.Cells[69,4].Formula = "=D68/2";
				}
				else if(k==3)
				{
					sheet.Cells[69,4].Formula = "=D68/3";
				}
				else if(k==4)
				{
					sheet.Cells[69,4].Formula = "=D68/4";
				}
				else if(k==5)
				{
					sheet.Cells[69,4].Formula = "=D68/5";
				}
				else if(k==6)
				{
					sheet.Cells[69,4].Formula = "=D68/6";
				}
				else if(k==7)
				{
					sheet.Cells[69,4].Formula = "=D68/7";
				}
				else if(k==8)
				{
					sheet.Cells[69,4].Formula = "=D68/8";
				}
				else if(k==9)
				{
					sheet.Cells[69,4].Formula = "=D68/9";
				}
				else if(k==10)
				{
					sheet.Cells[69,4].Formula = "=D68/10";
				}
				else if(k==11)
				{
					sheet.Cells[69,4].Formula = "=D68/11";
				}
				else if(k==12)
				{
					sheet.Cells[69,4].Formula = "=D68/12";
				}
			}	
           		

			// Total US(SA and ITO) 
			//for col 18 and 21
			if(US>0)
			{
				
				sheet.Cells[3,1].Value = "NATIONAL TOTAL";
				sheet.Cells[50,1].Value = "NATIONAL TOTAL";
				sheet.Cells[96,1].Value = "NATIONAL TOTAL";
				sheet.Cells[4,1].Value = "TOTAL STATES & IND. TRIBES";
				sheet.Cells[51,1].Value = "TOTAL STATES & IND. TRIBES";
				sheet.Cells[97,1].Value = "TOTAL STATES & IND. TRIBES";

				string US_Agencies="select APFW.agencyid  from tagency_program_formwhen APFW INNER JOIN TAgency A " +
					" ON APFW.AgencyId = A.AgencyId  AND APFW.FormId = '798'  AND APFW.ProgramId = 'WIC'  and " +
					" APFW.cymonthstart <= " + CYMonthEnd +" and APFW.cymonthend >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId";
				//" AND A.AGENCYID NOT LIKE '__990%' "; 
				DataSet ds_US_Agencies = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, US_Agencies);

				double datasetRowCount = Convert.ToDouble(ds_US_Agencies.Tables[0].Rows.Count);


				//for third Page of US (nonITO + ITO) Total Sheet
				US_nonITO_ITO++;
				//actualrebatesBilled(sheet,"");

				//for third Page of US (nonITO + ITO) Total Sheet
				US_nonITO_ITO++;
				//actualfederalfood(sheet,"");

				//call US SA here
				//for third Page
				actualrebatesBilled_Prod(sheet,"USSAITO",dsUSData);
				//for third Page
				actualfederalfood_Prod(sheet,"USSAITO",dsUSData);
				

				// FOR COL18 AND 21 IN US TOTAL STATE AGENCIES SHEET
				
				
				foreach (DataRowView  row in Rdv)
				{
					if(CYMonthEnd.Substring(4) == "10")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if(CYMonthEnd.Substring(4) == "11")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													// sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if(CYMonthEnd.Substring(4) == "12")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													// sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													// sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if(CYMonthEnd.Substring(4) == "01")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if(CYMonthEnd.Substring(4) == "02")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if(CYMonthEnd.Substring(4) == "03")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													// sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if(CYMonthEnd.Substring(4) == "04")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 //sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
									
						
							case "13.7": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if(CYMonthEnd.Substring(4) == "05")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
									
						
							case "13.7": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.8": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if(CYMonthEnd.Substring(4) == "06")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
									
						
							case "13.7": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.8": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.9": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if(CYMonthEnd.Substring(4) == "07")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
									
						
							case "13.7": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.8": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.9": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.10": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											  }
										  }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if(CYMonthEnd.Substring(4) == "08")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
									
						
							case "13.7": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.8": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.9": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.10": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											  }
										  }
								break;
							case "13.11": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 11.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[66,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[66,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 11.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[66,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[66,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											  }
										  }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if(CYMonthEnd.Substring(4) == "09")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
									
						
							case "13.7": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.8": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.9": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.10": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											  }
										  }
								break;
							case "13.11": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 11.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[66,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[66,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 11.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[66,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[66,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											  }
										  }
								break;
							case "13.12": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 12.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[67,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[67,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 12.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[67,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[67,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++; break; }
											  }
										  }
								break;				
						
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					
				}// End of Foreach loop

				 k=0;
				for(int i=56;i<68;i++)
				{
					if (sheet.Cells[i,5]!=null)
					{
						if(sheet.Cells[i,5].Value.ToString().Length>0)
						{
							k=k+1;
						}
					}
				}
				if(k>0) 
				{
                   sheet.Cells[69,5].Value=total_col18/k;
				}


				//Query added on 23 March after talking to Celia  col18 should be from preload
				string ussaito_col18= " Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48026') " +
					" and cymonth  between  " + CYMonthStart + " and " + FYCYMonthEnd +
					" group by cymonth order by cymonth ";

				DataSet ds_ussaito_col18 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ussaito_col18);

				DataView dv_ussaito_col18 = ds_ussaito_col18.Tables[0].DefaultView;
				foreach (DataRowView  row in dv_ussaito_col18)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
							// col18: US Total
						case "10": sheet.Cells[56,5].Value = Convert.ToDecimal(row[0].ToString());break;
						case "11": sheet.Cells[57,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[58,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[59,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[60,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[61,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[62,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[63,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[64,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[65,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[66,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[67,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					}
				}
			

				//US ALL code added on 20March for col18
//				if (timeStr.Length ==4 )
//				{
//					count_month = 12;
//					sheet.Cells[68,5].Formula = "=sum(E56:E67)";
//					sheet.Cells[69,5].Formula = "=E68/12";
//				}
				total_col18=0;
				/*DataView dv_new = USds.Tables[0].DefaultView;
					foreach (DataRowView  row in dv_new)
					{
						FormCellId = row[1].ToString();
						switch(FormCellId.Substring(11).Trim())
						{					
								// col18: US Total
							case "14.1": sheet.Cells[56,5].Value = row[0].ToString();break;
							case "14.2": sheet.Cells[57,5].Value = row[0].ToString(); break;
							case "14.3": sheet.Cells[58,5].Value = row[0].ToString(); break;
							case "14.4": sheet.Cells[59,5].Value = row[0].ToString(); break;
							case "14.5": sheet.Cells[60,5].Value = row[0].ToString(); break;
							case "14.6": sheet.Cells[61,5].Value = row[0].ToString(); break;
							case "14.7": sheet.Cells[62,5].Value = row[0].ToString(); break;
							case "14.8": sheet.Cells[63,5].Value = row[0].ToString(); break;
							case "14.9": sheet.Cells[64,5].Value = row[0].ToString(); break;
							case "14.10": sheet.Cells[65,5].Value = row[0].ToString(); break;
							case "14.11": sheet.Cells[66,5].Value = row[0].ToString(); break;
							case "14.12": sheet.Cells[67,5].Value = row[0].ToString(); break;
						}
					}
					*/

//				if (timeStr.Length ==6 )
//				{
//					if ( timeStr.Substring(4) == "10")
//					{ 
//						for ( int col_num=0;col_num<11;col_num++)
//						{sheet.Cells[57+col_num,5].Value ="";count_month=1;}
//						sheet.Cells[68,5].Formula = "=E56";
//						//sheet.Cells[69,5].Formula = "=E68/1";
//					}
//					if ( timeStr.Substring(4) == "11")
//					{ 
//						for ( int col_num=0;col_num<10;col_num++)
//						{sheet.Cells[58+col_num,5].Value ="";count_month=2;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E57)";
//						sheet.Cells[69,5].Formula = "=E68/2";
//					}
//					if ( timeStr.Substring(4) == "12")
//					{ 
//						for ( int col_num=0;col_num<9;col_num++)
//						{sheet.Cells[59+col_num,5].Value ="";count_month=3;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E58)";
//						sheet.Cells[69,5].Formula = "=E68/3";
//					}
//					if ( timeStr.Substring(4) == "01")
//					{ 
//						for ( int col_num=0;col_num<8;col_num++)
//						{
//							sheet.Cells[60+col_num,5].Value ="";count_month=4;
//							sheet.Cells[68,5].Formula = "=sum(E56:E59)";}
//						sheet.Cells[69,5].Formula = "=E68/4";
//					}
//					if ( timeStr.Substring(4) == "02")
//					{ 
//						for ( int col_num=0;col_num<7;col_num++)
//						{sheet.Cells[61+col_num,5].Value ="";count_month=5;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E60)";
//						sheet.Cells[69,5].Formula = "=E68/5";
//					}
//					if ( timeStr.Substring(4) == "03")
//					{ 
//						for ( int col_num=0;col_num<6;col_num++)
//						{sheet.Cells[62+col_num,5].Value ="";count_month=6;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E61)";
//						sheet.Cells[69,5].Formula = "=E68/6";
//					}
//					if ( timeStr.Substring(4) == "04")
//					{ 
//						for ( int col_num=0;col_num<5;col_num++)
//						{sheet.Cells[63+col_num,5].Value ="";count_month=7;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E62)";
//						sheet.Cells[69,5].Formula = "=E68/7";
//					}
//					if ( timeStr.Substring(4) == "05")
//					{ 
//						for ( int col_num=0;col_num<4;col_num++)
//						{sheet.Cells[64+col_num,5].Value ="";count_month=8;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E63)";
//						sheet.Cells[69,5].Formula = "=E68/8";
//					}
//					if ( timeStr.Substring(4) == "06")
//					{ 
//						for ( int col_num=0;col_num<3;col_num++)
//						{sheet.Cells[65+col_num,5].Value ="";count_month=9;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E64)";
//						sheet.Cells[69,5].Formula = "=E68/9";
//					}
//					if ( timeStr.Substring(4) == "07")
//					{ 
//						for ( int col_num=0;col_num<2;col_num++)
//						{sheet.Cells[66+col_num,5].Value ="";count_month=10;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E65)";
//						sheet.Cells[69,5].Formula = "=E68/10";
//					}
//					if ( timeStr.Substring(4) == "08")
//					{ 
//						for ( int col_num=0;col_num<1;col_num++)
//						{sheet.Cells[67+col_num,5].Value ="";count_month=11;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E66)";
//						sheet.Cells[69,5].Formula = "=E68/11";
//					}
//					if ( timeStr.Substring(4) == "09")
//					{ 
//						count_month=12;
//						sheet.Cells[68,5].Formula = "=sum(E56:E67)";
//						sheet.Cells[69,5].Formula = "=E68/12";
//					}
//
//					
//				}
				 k=0;
				for(int i=56;i<68;i++)
				{
					if (sheet.Cells[i,5]!=null)
					{
						if(sheet.Cells[i,5].Value.ToString().Length>0)
						{
							k=k+1;
						}
					}
				}
				if(k>0) 
				{
					sheet.Cells[68,5].Formula = "=sum(E56:E67)";
					if(k==1)
					{
						sheet.Cells[69,5].Formula = "=E68/1";
					}
					else if(k==2)
					{
						sheet.Cells[69,5].Formula = "=E68/2";
					}
					else if(k==3)
					{
						sheet.Cells[69,5].Formula = "=E68/3";
					}
					else if(k==4)
					{
						sheet.Cells[69,5].Formula = "=E68/4";
					}
					else if(k==5)
					{
						sheet.Cells[69,5].Formula = "=E68/5";
					}
					else if(k==6)
					{
						sheet.Cells[69,5].Formula = "=E68/6";
					}
					else if(k==7)
					{
						sheet.Cells[69,5].Formula = "=E68/7";
					}
					else if(k==8)
					{
						sheet.Cells[69,5].Formula = "=E68/8";
					}
					else if(k==9)
					{
						sheet.Cells[69,5].Formula = "=E68/9";
					}
					else if(k==10)
					{
						sheet.Cells[69,5].Formula = "=E68/10";
					}
					else if(k==11)
					{
						sheet.Cells[69,5].Formula = "=E68/11";
					}
					else if(k==12)
					{
						sheet.Cells[69,5].Formula = "=E68/12";
					}
				}


				

					
				
					



										

				total_col18=0.0;
				count_month=0.0;



				// Function used for US TOTAL STATE AGENCIES, US TOTAL ITO and US TOTAL
				for(int i=0;i<12;i++){b[i]=0;}

				//commented on 14thfeb
				BindData_USCol19(sheet);
				//commented on 14feb

			
			}

				//Loop for US TOTAL nonITOs
			else if (US_nonITO>0)
			{
				sheet.Cells[3,1].Value = "NATIONAL TOTAL";
				sheet.Cells[50,1].Value = "NATIONAL TOTAL";
				sheet.Cells[96,1].Value = "NATIONAL TOTAL";
				sheet.Cells[4,1].Value = "TOTAL STATES AGENCIES";
				sheet.Cells[51,1].Value = "TOTAL STATES AGENCIES";
				sheet.Cells[97,1].Value = "TOTAL STATES AGENCIES";

				string USAgencies_nonITOs="select APFW.agencyid  from tagency_program_formwhen APFW INNER JOIN TAgency A " +
					" ON APFW.AgencyId = A.AgencyId  AND APFW.FormId = '798'  AND APFW.ProgramId = 'WIC'  and " +
					" APFW.cymonthstart <= " + CYMonthEnd +" and APFW.cymonthend >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId "+
					" AND A.AGENCYID NOT LIKE '__990%' "; 
				DataSet ds_USAgencies_nonITOs = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, USAgencies_nonITOs);

				double datasetRowCount = Convert.ToDouble(ds_USAgencies_nonITOs.Tables[0].Rows.Count);
				
				//for third Page of US nonITO Sheet
				USnonITO++;
				//actualrebatesBilled(sheet,"");

				//for third Page of US nonITO Sheet
				USnonITO++;
				//actualfederalfood(sheet,"");

				//call US SA here
				//for third Page
				actualrebatesBilled_Prod(sheet,"USSA",dsUSData);
				//for third Page
				actualfederalfood_Prod(sheet,"USSA",dsUSData);

				
				// FOR COL18 AND 21 IN US TOTAL STATE AGENCIES SHEET
				foreach (DataRowView  row in Rdv)
				{
					if ( CYMonthEnd.Substring(4) == "10")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean
					}
					if ( CYMonthEnd.Substring(4) == "11")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean
					}
					if ( CYMonthEnd.Substring(4) == "12")
					{			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean
					}
					if ( CYMonthEnd.Substring(4) == "01")
					{			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
												   {
													   for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
													   {
														   if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
														   {
															   sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//															   sheet.Cells[59,8].Value = "N";
															   total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
														   }
													   }
												   }
												   else
												   {
													   for(int i=0; i<USds.Tables[0].Rows.Count; i++)
													   {
														   if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
														   {
															   sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//															   sheet.Cells[59,8].Value = "Y";		                    
															   total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
													   }
												   }
										  break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean
					}
					if ( CYMonthEnd.Substring(4) == "02")
					{			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
												   {
													   for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
													   {
														   if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
														   {
															   sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//															   sheet.Cells[59,8].Value = "N";
															   total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
														   }
													   }
												   }
												   else
												   {
													   for(int i=0; i<USds.Tables[0].Rows.Count; i++)
													   {
														   if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
														   {
															   sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//															   sheet.Cells[59,8].Value = "Y";		                    
															   total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
													   }
												   }
										  break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean
					}
					if ( CYMonthEnd.Substring(4) == "03")
					{			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
												   {
													   for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
													   {
														   if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
														   {
															   sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//															   sheet.Cells[59,8].Value = "N";
															   total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
														   }
													   }
												   }
												   else
												   {
													   for(int i=0; i<USds.Tables[0].Rows.Count; i++)
													   {
														   if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
														   {
															   sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//															   sheet.Cells[59,8].Value = "Y";		                    
															   total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
													   }
												   }
										  break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean
					}
					if ( CYMonthEnd.Substring(4) == "04")
					{			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
												   {
													   for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
													   {
														   if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
														   {
															   sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//															   sheet.Cells[59,8].Value = "N";
															   total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
														   }
													   }
												   }
												   else
												   {
													   for(int i=0; i<USds.Tables[0].Rows.Count; i++)
													   {
														   if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
														   {
															   sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//															   sheet.Cells[59,8].Value = "Y";		                    
															   total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
													   }
												   }
										  break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.7": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean
					}
					if ( CYMonthEnd.Substring(4) == "06")
					{			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
												   {
													   for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
													   {
														   if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
														   {
															   sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//															   sheet.Cells[59,8].Value = "N";
															   total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
														   }
													   }
												   }
												   else
												   {
													   for(int i=0; i<USds.Tables[0].Rows.Count; i++)
													   {
														   if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
														   {
															   sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//															   sheet.Cells[59,8].Value = "Y";		                    
															   total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
													   }
												   }
										  break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.7": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.8": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.9": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean
					}
					if ( CYMonthEnd.Substring(4) == "07")
					{			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
												   {
													   for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
													   {
														   if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
														   {
															   sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//															   sheet.Cells[59,8].Value = "N";
															   total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
														   }
													   }
												   }
												   else
												   {
													   for(int i=0; i<USds.Tables[0].Rows.Count; i++)
													   {
														   if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
														   {
															   sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//															   sheet.Cells[59,8].Value = "Y";		                    
															   total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
													   }
												   }
										  break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.7": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.8": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.9": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.10": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											  }
										  }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean
					}
					if ( CYMonthEnd.Substring(4) == "08")
					{			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
												   {
													   for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
													   {
														   if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
														   {
															   sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//															   sheet.Cells[59,8].Value = "N";
															   total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
														   }
													   }
												   }
												   else
												   {
													   for(int i=0; i<USds.Tables[0].Rows.Count; i++)
													   {
														   if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
														   {
															   sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//															   sheet.Cells[59,8].Value = "Y";		                    
															   total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
													   }
												   }
										  break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.7": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.8": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.9": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.10": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											  }
										  }
								break;
							case "13.11": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 11.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[66,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[66,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 11.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[66,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[66,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											  }
										  }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean
					}
					if ( CYMonthEnd.Substring(4) == "09")
					{			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
												   {
													   for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
													   {
														   if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
														   {
															   sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//															   sheet.Cells[59,8].Value = "N";
															   total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
														   }
													   }
												   }
												   else
												   {
													   for(int i=0; i<USds.Tables[0].Rows.Count; i++)
													   {
														   if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
														   {
															   sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//															   sheet.Cells[59,8].Value = "Y";		                    
															   total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
													   }
												   }
										  break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.7": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.8": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.9": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.10": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											  }
										  }
								break;
							case "13.11": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 11.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[66,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[66,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 11.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[66,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[66,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											  }
										  }
								break;
							case "13.12": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 12.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[67,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[67,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 12.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[67,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[67,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++; break; }
											  }
										  }
								break;				
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean
					}
                   
				}// End of Foreach loop
				
				 k=0;
				for(int i=56;i<68;i++)
				{
					if (sheet.Cells[i,5]!=null)
					{
						if(sheet.Cells[i,5].Value.ToString().Length>0)
						{
							k=k+1;
						}
					}
				}
				if(k>0) 
				{
					sheet.Cells[69,5].Value=total_col18/k;
				}
								

				/*					
					}// End of Switch
					*/
				//					sheet.Cells[68,5].Value = total_col18; //Total
				//					sheet.Cells[69,5].Value = total_col18/count_month; //Mean							
					
				
				total_col18=0.0;
				count_month=0.0;
				
				//Query added on 23 March after talking to Celia  col18 should be from preload
				string ussa_col18= " Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48026') " +
					" and agencyid not like '__990__' and cymonth  between  " + CYMonthStart + " and " + FYCYMonthEnd +
					" group by cymonth order by cymonth ";

				DataSet ds_ussa_col18 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, ussa_col18);

				DataView dv_ussa_col18 = ds_ussa_col18.Tables[0].DefaultView;
				foreach (DataRowView  row in dv_ussa_col18)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
							// col18: US Total
						case "10": sheet.Cells[56,5].Value = Convert.ToDecimal(row[0].ToString());break;
						case "11": sheet.Cells[57,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[58,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[59,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[60,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[61,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[62,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[63,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[64,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[65,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[66,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[67,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					}
				}


//				if (timeStr.Length ==4 )
//				{
//					count_month = 12;
//					sheet.Cells[68,5].Formula = "=sum(E56:E67)";
//					sheet.Cells[69,5].Formula = "=E68/12";
//				}


//				if (timeStr.Length ==6 )
//				{
//					if ( timeStr.Substring(4) == "10")
//					{ 
//						for ( int col_num=0;col_num<11;col_num++)
//						{sheet.Cells[57+col_num,5].Value ="";count_month=1;}
//						sheet.Cells[68,5].Formula = "=E56";
//						sheet.Cells[69,5].Formula = "=E68/1";
//					}
//					if ( timeStr.Substring(4) == "11")
//					{ 
//						for ( int col_num=0;col_num<10;col_num++)
//						{sheet.Cells[58+col_num,5].Value ="";count_month=2;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E57)";
//						sheet.Cells[69,5].Formula = "=E68/2";
//					}
//					if ( timeStr.Substring(4) == "12")
//					{ 
//						for ( int col_num=0;col_num<9;col_num++)
//						{sheet.Cells[59+col_num,5].Value ="";count_month=3;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E58)";
//						sheet.Cells[69,5].Formula = "=E68/3";
//					}
//					if ( timeStr.Substring(4) == "01")
//					{ 
//						for ( int col_num=0;col_num<8;col_num++)
//						{
//							sheet.Cells[60+col_num,5].Value ="";count_month=4;
//							sheet.Cells[68,5].Formula = "=sum(E56:E59)";}
//						sheet.Cells[69,5].Formula = "=E68/4";
//					}
//					if ( timeStr.Substring(4) == "02")
//					{ 
//						for ( int col_num=0;col_num<7;col_num++)
//						{sheet.Cells[61+col_num,5].Value ="";count_month=5;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E60)";
//						sheet.Cells[69,5].Formula = "=E68/5";
//					}
//					if ( timeStr.Substring(4) == "03")
//					{ 
//						for ( int col_num=0;col_num<6;col_num++)
//						{sheet.Cells[62+col_num,5].Value ="";count_month=6;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E61)";
//						sheet.Cells[69,5].Formula = "=E68/6";
//					}
//					if ( timeStr.Substring(4) == "04")
//					{ 
//						for ( int col_num=0;col_num<5;col_num++)
//						{sheet.Cells[63+col_num,5].Value ="";count_month=7;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E62)";
//						sheet.Cells[69,5].Formula = "=E68/7";
//					}
//					if ( timeStr.Substring(4) == "05")
//					{ 
//						for ( int col_num=0;col_num<4;col_num++)
//						{sheet.Cells[64+col_num,5].Value ="";count_month=8;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E63)";
//						sheet.Cells[69,5].Formula = "=E68/8";
//					}
//					if ( timeStr.Substring(4) == "06")
//					{ 
//						for ( int col_num=0;col_num<3;col_num++)
//						{sheet.Cells[65+col_num,5].Value ="";count_month=9;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E64)";
//						sheet.Cells[69,5].Formula = "=E68/9";
//					}
//					if ( timeStr.Substring(4) == "07")
//					{ 
//						for ( int col_num=0;col_num<2;col_num++)
//						{sheet.Cells[66+col_num,5].Value ="";count_month=10;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E65)";
//						sheet.Cells[69,5].Formula = "=E68/10";
//					}
//					if ( timeStr.Substring(4) == "08")
//					{ 
//						for ( int col_num=0;col_num<1;col_num++)
//						{sheet.Cells[67+col_num,5].Value ="";count_month=11;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E66)";
//						sheet.Cells[69,5].Formula = "=E68/11";
//					}
//
//					
//				}
//				

				k=0;
				for(int i=56;i<68;i++)
				{
					if (sheet.Cells[i,5]!=null)
					{
						if(sheet.Cells[i,5].Value.ToString().Length>0)
						{
							k=k+1;
						}
					}
				}
				if(k>0)
				{
					sheet.Cells[68,5].Formula = "=sum(E56:E67)";				
					if(k==1)
					{
						sheet.Cells[69,5].Formula = "=E68/1";
					}
					else if(k==2)
					{
						sheet.Cells[69,5].Formula = "=E68/2";
					}
					else if(k==3)
					{
						sheet.Cells[69,5].Formula = "=E68/3";
					}
					else if(k==4)
					{
						sheet.Cells[69,5].Formula = "=E68/4";
					}
					else if(k==5)
					{
						sheet.Cells[69,5].Formula = "=E68/5";
					}
					else if(k==6)
					{
						sheet.Cells[69,5].Formula = "=E68/6";
					}
					else if(k==7)
					{
						sheet.Cells[69,5].Formula = "=E68/7";
					}
					else if(k==8)
					{
						sheet.Cells[69,5].Formula = "=E68/8";
					}
					else if(k==9)
					{
						sheet.Cells[69,5].Formula = "=E68/9";
					}
					else if(k==10)
					{
						sheet.Cells[69,5].Formula = "=E68/10";
					}
					else if(k==11)
					{
						sheet.Cells[69,5].Formula = "=E68/11";
					}
					else if(k==12)
					{
						sheet.Cells[69,5].Formula = "=E68/12";
					}
				}	
				

				// Function used for US TOTAL STATE AGENCIES, US TOTAL ITO and US TOTAL
				//commented on 14th feb
				BindData_USCol19(sheet);
				//commented on 14th feb
			}
			else if(US_ITO>0)
			{

				sheet.Cells[3,1].Value = "NATIONAL TOTAL";
				sheet.Cells[4,1].Value = "TOTAL INDIAN TRIBES";
				sheet.Cells[51,1].Value = "TOTAL INDIAN TRIBES";
				sheet.Cells[97,1].Value = "TOTAL INDIAN TRIBES";
				sheet.Cells[96,1].Value = "NATIONAL TOTAL";
				sheet.Cells[50,1].Value = "NATIONAL TOTAL";

				string USAgencies_ITOs="select APFW.agencyid  from tagency_program_formwhen APFW INNER JOIN TAgency A " +
					" ON APFW.AgencyId = A.AgencyId  AND APFW.FormId = '798'  AND APFW.ProgramId = 'WIC'  and " +
					" APFW.cymonthstart <= " + CYMonthEnd +" and APFW.cymonthend >= " + CYMonthStart + " INNER JOIN TState S ON A.StateId = S.StateId "+
					" AND A.AGENCYID LIKE '__990%' "; 
				DataSet ds_USAgencies_ITOs = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, USAgencies_ITOs);

				double datasetRowCount = Convert.ToDouble(ds_USAgencies_ITOs.Tables[0].Rows.Count);
				total_col18=0.0;
				count_month=0.0;

				//for third Page of US ITO Sheet
				USITO++;
				//actualrebatesBilled(sheet,"");

				//for third Page of US ITO Sheet
				USITO++;
				//actualfederalfood(sheet,"");

				//call US ITO here
				//for third Page
				actualrebatesBilled_Prod(sheet,"USITO",dsUSData);
				//for third Page
				actualfederalfood_Prod(sheet,"USITO",dsUSData);


				

				// FOR COL18 AND 21 IN US TOTAL STATE AGENCIES SHEET
				foreach (DataRowView  row in Rdv)
				{
					if (CYMonthEnd.Substring(4) == "10")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if (CYMonthEnd.Substring(4) == "11")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if (CYMonthEnd.Substring(4) == "12")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if (CYMonthEnd.Substring(4) == "01")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if (CYMonthEnd.Substring(4) == "02")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if (CYMonthEnd.Substring(4) == "03")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if (CYMonthEnd.Substring(4) == "04")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.7": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if (CYMonthEnd.Substring(4) == "05")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.7": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.8": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if (CYMonthEnd.Substring(4) == "06")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.7": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.8": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.9": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if (CYMonthEnd.Substring(4) == "07")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.7": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.8": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.9": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.10": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											  }
										  }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if (CYMonthEnd.Substring(4) == "08")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.7": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.8": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.9": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.10": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											  }
										  }
								break;
							case "13.11": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 11.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[66,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[66,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 11.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[66,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[66,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											  }
										  }
								break;
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
					if (CYMonthEnd.Substring(4) == "09")
					{
			
						form_CellId = row[1].ToString();
						switch(form_CellId.Substring(11).Trim())
						{
							case "13.1": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
										
													 //USds.Tables[0].Rows[i].Delete();
													 //USds.Tables[0].AcceptChanges();
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 1.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[56,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[56,8].Value = "Y";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.2": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 2.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[57,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[57,8].Value = "Y";	 
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.3": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;	
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 3.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[58,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[58,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.4": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 4.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[59,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[59,8].Value = "Y";		                    
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.5": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 5.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[60,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[60,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											 }
										 }
								break;
							case "13.6": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "N";	
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 6.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[61,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[61,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.7": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 7.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[62,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[62,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.8": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 8.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[63,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[63,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											 }
										 }
								break;
							case "13.9": if( Convert.ToDouble(row[0]) < datasetRowCount)
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											 {
												 if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "N";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												 }
											 }
										 }
										 else
										 {
											 for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											 {
												 if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 9.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												 {
													 sheet.Cells[64,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													 sheet.Cells[64,8].Value = "Y";
													 total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++;break; }
											 }
										 }
								break;
							case "13.10": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 10.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[65,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[65,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++;break; }
											  }
										  }
								break;
							case "13.11": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 11.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[66,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[66,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 11.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[66,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[66,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));count_month++; break; }
											  }
										  }
								break;
							case "13.12": if( Convert.ToDouble(row[0]) < datasetRowCount)
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++) 
											  {
												  if("3".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 12.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[67,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[67,8].Value = "N";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0));	count_month++;
												  }
											  }
										  }
										  else
										  {
											  for(int i=0; i<USds.Tables[0].Rows.Count; i++)
											  {
												  if("12".Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(2)) && 12.ToString().Equals(USds.Tables[0].Rows[i].ItemArray.GetValue(3)))
												  {
													  sheet.Cells[67,5].Value = USds.Tables[0].Rows[i].ItemArray.GetValue(0);
//													  sheet.Cells[67,8].Value = "Y";
													  total_col18 = total_col18 + Convert.ToDouble(USds.Tables[0].Rows[i].ItemArray.GetValue(0)); count_month++; break; }
											  }
										  }
								break;	
						}
						sheet.Cells[68,5].Value = total_col18; //Total
						//sheet.Cells[69,5].Value = total_col18/count_month; //Mean	
					}
				}// End of Foreach loop
			    
				 k=0;
				for(int i=56;i<68;i++)
				{
					if (sheet.Cells[i,5]!=null)
					{
						if(sheet.Cells[i,5].Value.ToString().Length>0)
						{
							k=k+1;
						}
					}
				}
				if(k>0) 
				{
					sheet.Cells[69,5].Value=total_col18/k;
				}


				/*						
					}// End of Switch
					*/
											
					
				
				total_col18=0.0;
				count_month=0.0;
				
				//commented on 23rd March when added celia's routine
				

				//Query added on 23 March after talking to Celia  col18 should be from preload
				string usito_col18= " Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48026') " +
					" and agencyid like '__990__' and cymonth  between  " + CYMonthStart + " and " + FYCYMonthEnd +
					" group by cymonth order by cymonth ";

				DataSet ds_usito_col18 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, usito_col18);

				DataView dv_usito_col18 = ds_usito_col18.Tables[0].DefaultView;
				foreach (DataRowView  row in dv_usito_col18)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
							// col18: US Total
						case "10": sheet.Cells[56,5].Value = Convert.ToDecimal(row[0].ToString());break;
						case "11": sheet.Cells[57,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[58,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[59,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[60,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[61,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[62,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[63,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[64,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[65,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[66,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[67,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					}
				}


//				if (timeStr.Length ==4 )
//				{
//					count_month = 12;
//					sheet.Cells[68,5].Formula = "=sum(E56:E67)";
//					sheet.Cells[69,5].Formula = "=E68/12";
//				}
//
//
//				if (timeStr.Length ==6 )
//				{
//					if ( timeStr.Substring(4) == "10")
//					{ 
//						for ( int col_num=0;col_num<11;col_num++)
//						{sheet.Cells[57+col_num,5].Value ="";count_month=1;}
//						sheet.Cells[68,5].Formula = "=E56";
//						sheet.Cells[69,5].Formula = "=E68/1";
//					}
//					if ( timeStr.Substring(4) == "11")
//					{ 
//						for ( int col_num=0;col_num<10;col_num++)
//						{sheet.Cells[58+col_num,5].Value ="";count_month=2;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E57)";
//						sheet.Cells[69,5].Formula = "=E68/2";
//					}
//					if ( timeStr.Substring(4) == "12")
//					{ 
//						for ( int col_num=0;col_num<9;col_num++)
//						{sheet.Cells[59+col_num,5].Value ="";count_month=3;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E58)";
//						sheet.Cells[69,5].Formula = "=E68/3";
//					}
//					if ( timeStr.Substring(4) == "01")
//					{ 
//						for ( int col_num=0;col_num<8;col_num++)
//						{
//							sheet.Cells[60+col_num,5].Value ="";count_month=4;
//							sheet.Cells[68,5].Formula = "=sum(E56:E59)";}
//						sheet.Cells[69,5].Formula = "=E68/4";
//					}
//					if ( timeStr.Substring(4) == "02")
//					{ 
//						for ( int col_num=0;col_num<7;col_num++)
//						{sheet.Cells[61+col_num,5].Value ="";count_month=5;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E60)";
//						sheet.Cells[69,5].Formula = "=E68/5";
//					}
//					if ( timeStr.Substring(4) == "03")
//					{ 
//						for ( int col_num=0;col_num<6;col_num++)
//						{sheet.Cells[62+col_num,5].Value ="";count_month=6;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E61)";
//						sheet.Cells[69,5].Formula = "=E68/6";
//					}
//					if ( timeStr.Substring(4) == "04")
//					{ 
//						for ( int col_num=0;col_num<5;col_num++)
//						{sheet.Cells[63+col_num,5].Value ="";count_month=7;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E62)";
//						sheet.Cells[69,5].Formula = "=E68/7";
//					}
//					if ( timeStr.Substring(4) == "05")
//					{ 
//						for ( int col_num=0;col_num<4;col_num++)
//						{sheet.Cells[64+col_num,5].Value ="";count_month=8;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E63)";
//						sheet.Cells[69,5].Formula = "=E68/8";
//					}
//					if ( timeStr.Substring(4) == "06")
//					{ 
//						for ( int col_num=0;col_num<3;col_num++)
//						{sheet.Cells[65+col_num,5].Value ="";count_month=9;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E64)";
//						sheet.Cells[69,5].Formula = "=E68/9";
//					}
//					if ( timeStr.Substring(4) == "07")
//					{ 
//						for ( int col_num=0;col_num<2;col_num++)
//						{sheet.Cells[66+col_num,5].Value ="";count_month=10;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E65)";
//						sheet.Cells[69,5].Formula = "=E68/10";
//					}
//					if ( timeStr.Substring(4) == "08")
//					{ 
//						for ( int col_num=0;col_num<1;col_num++)
//						{sheet.Cells[67+col_num,5].Value ="";count_month=11;}
//						sheet.Cells[68,5].Formula = "=sum(E56:E66)";
//						sheet.Cells[69,5].Formula = "=E68/11";
//					}
//
//					
//				}
				

				k=0;
				for(int i=56;i<68;i++)
				{
					if (sheet.Cells[i,5]!=null)
					{
						if(sheet.Cells[i,5].Value.ToString().Length>0)
						{
							k=k+1;
						}
					}
				}
				if(k>0)
				{
					sheet.Cells[68,5].Formula = "=sum(E56:E67)";				
					if(k==1)
					{
						sheet.Cells[69,5].Formula = "=E68/1";
					}
					else if(k==2)
					{
						sheet.Cells[69,5].Formula = "=E68/2";
					}
					else if(k==3)
					{
						sheet.Cells[69,5].Formula = "=E68/3";
					}
					else if(k==4)
					{
						sheet.Cells[69,5].Formula = "=E68/4";
					}
					else if(k==5)
					{
						sheet.Cells[69,5].Formula = "=E68/5";
					}
					else if(k==6)
					{
						sheet.Cells[69,5].Formula = "=E68/6";
					}
					else if(k==7)
					{
						sheet.Cells[69,5].Formula = "=E68/7";
					}
					else if(k==8)
					{
						sheet.Cells[69,5].Formula = "=E68/8";
					}
					else if(k==9)
					{
						sheet.Cells[69,5].Formula = "=E68/9";
					}
					else if(k==10)
					{
						sheet.Cells[69,5].Formula = "=E68/10";
					}
					else if(k==11)
					{
						sheet.Cells[69,5].Formula = "=E68/11";
					}
					else if(k==12)
					{
						sheet.Cells[69,5].Formula = "=E68/12";
					}
				}	
				




				// Function used for US TOTAL STATE AGENCIES, US TOTAL ITO and US TOTAL
				// EMPTY THE ARRAYS
				for(int i=0;i<12;i++){b[i]=0;}
				//commented on 14th feb
				BindData_USCol19(sheet);
				//commented on 14th feb

			}			
			else
			{

				// For column 19 and column 18 in IT sheet
				if(IT_AGENCY>0 && all_region_agenices==0)
				{
					
					sheet.Cells[4,1].Value = "TOTAL INDIAN TRIBES";
					sheet.Cells[51,1].Value = "TOTAL INDIAN TRIBES";
					sheet.Cells[97,1].Value = "TOTAL INDIAN TRIBES";
					
					//for third Page of nonITO Region Total Sheet
					Regional_ITO++;
					//actualrebatesBilled(sheet,IT_agency_list);
					//for third Page of nonITO Region Total Sheet
					Regional_ITO++;
					//	actualfederalfood(sheet,IT_agency_list);

					//call regional ito here
					//for third Page
					actualrebatesBilled_Prod(sheet,"RegionITO",dsstateData);
					//for third Page
					actualfederalfood_Prod(sheet,"RegionITO",dsstateData);

					for(int i=0;i<12;i++){a[i]=0;col18val[i]=0;} // clearing array

					callingfunction_region_ito(sheet);
					//for(int i=0;i<12;i++){col18val[i];}
					
					//					region_counter=0;
					//sumforRegionalcol18=0.0;

					//col 18
					//Query added on 23 March after talking to Celia  col18 should be from preload
					string regionito_col18= " Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48026') " +
						" and regionid='"+locationStr + "' and  agencyid LIKE '__990%' and cymonth  between  " + CYMonthStart + " and " + FYCYMonthEnd +
						" group by cymonth order by cymonth ";

					DataSet ds_regionito_col18 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, regionito_col18);

					DataView dv_regionito_col18 = ds_regionito_col18.Tables[0].DefaultView;
					foreach (DataRowView  row in dv_regionito_col18)
					{
						month_cy = row[1].ToString();
						switch(month_cy.Substring(4).Trim())
						{
								// col18: US Total
							case "10": sheet.Cells[56,5].Value = Convert.ToDecimal(row[0].ToString());break;
							case "11": sheet.Cells[57,5].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "12": sheet.Cells[58,5].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "01": sheet.Cells[59,5].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "02": sheet.Cells[60,5].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "03": sheet.Cells[61,5].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "04": sheet.Cells[62,5].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "05": sheet.Cells[63,5].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "06": sheet.Cells[64,5].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "07": sheet.Cells[65,5].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "08": sheet.Cells[66,5].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "09": sheet.Cells[67,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						}
					}


//					if (timeStr.Length ==4 )
//					{
//						count_month = 12;
//						sheet.Cells[68,5].Formula = "=sum(E56:E67)";
//						sheet.Cells[69,5].Formula = "=E68/12";
//					}
//
//
//
//					if (timeStr.Length ==6 )
//					{
//						if ( timeStr.Substring(4) == "10")
//						{ 
//							sheet.Cells[68,5].Formula = "=E56";
//							sheet.Cells[69,5].Formula = "=E68/1";
//						}
//						if ( timeStr.Substring(4) == "11")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E57)";
//							sheet.Cells[69,5].Formula = "=E68/2";
//						}
//						if ( timeStr.Substring(4) == "12")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E58)";
//							sheet.Cells[69,5].Formula = "=E68/3";
//						}
//						if ( timeStr.Substring(4) == "01")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E59)";
//							sheet.Cells[69,5].Formula = "=E68/4";
//						}
//						if ( timeStr.Substring(4) == "02")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E60)";
//							sheet.Cells[69,5].Formula = "=E68/5";
//						}
//						if ( timeStr.Substring(4) == "03")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E61)";
//							sheet.Cells[69,5].Formula = "=E68/6";
//						}
//						if ( timeStr.Substring(4) == "04")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E62)";
//							sheet.Cells[69,5].Formula = "=E68/7";
//						}
//						if ( timeStr.Substring(4) == "05")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E63)";
//							sheet.Cells[69,5].Formula = "=E68/8";
//						}
//						if ( timeStr.Substring(4) == "06")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E64)";
//							sheet.Cells[69,5].Formula = "=E68/9";
//						}
//						if ( timeStr.Substring(4) == "07")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E65)";
//							sheet.Cells[69,5].Formula = "=E68/10";
//						}
//						if ( timeStr.Substring(4) == "08")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E66)";
//							sheet.Cells[69,5].Formula = "=E68/11";
//						}
//
//					
//					}

					k=0;
					for(int i=56;i<68;i++)
					{
						if (sheet.Cells[i,5]!=null)
						{
							if(sheet.Cells[i,5].Value.ToString().Length>0)
							{
								k=k+1;
							}
						}
					}
					if(k>0)
					{
						sheet.Cells[68,5].Formula = "=sum(E56:E67)";				
						if(k==1)
						{
							sheet.Cells[69,5].Formula = "=E68/1";
						}
						else if(k==2)
						{
							sheet.Cells[69,5].Formula = "=E68/2";
						}
						else if(k==3)
						{
							sheet.Cells[69,5].Formula = "=E68/3";
						}
						else if(k==4)
						{
							sheet.Cells[69,5].Formula = "=E68/4";
						}
						else if(k==5)
						{
							sheet.Cells[69,5].Formula = "=E68/5";
						}
						else if(k==6)
						{
							sheet.Cells[69,5].Formula = "=E68/6";
						}
						else if(k==7)
						{
							sheet.Cells[69,5].Formula = "=E68/7";
						}
						else if(k==8)
						{
							sheet.Cells[69,5].Formula = "=E68/8";
						}
						else if(k==9)
						{
							sheet.Cells[69,5].Formula = "=E68/9";
						}
						else if(k==10)
						{
							sheet.Cells[69,5].Formula = "=E68/10";
						}
						else if(k==11)
						{
							sheet.Cells[69,5].Formula = "=E68/11";
						}
						else if(k==12)
						{
							sheet.Cells[69,5].Formula = "=E68/12";
						}
					}	
				
					//closing for col 18 routine
				
					//col 19
					string regionito_col19; 
                    /*
					if (Convert.ToInt32(CYMonthEnd)<200910)
					{
						regionito_col19 = "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48549') " +
							" and regionid='"+locationStr + "' and  agencyid LIKE '__990%' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
							" group by cymonth order by cymonth";
					}
					else 
					{
						regionito_col19 = "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48149') " +
							" and regionid='"+locationStr + "' and  agencyid LIKE '__990%' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
							" group by cymonth order by cymonth";
					}
                     */

                    regionito_col19 = "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48549') " +
                            " and regionid='" + locationStr + "' and  agencyid LIKE '__990%' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
                            " group by cymonth order by cymonth";

					DataSet ds_regionito_col19 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,regionito_col19);

					DataView dv_regionito_col19 = ds_regionito_col19.Tables[0].DefaultView;
					foreach (DataRowView  row in dv_regionito_col19)
					{
						month_cy = row[1].ToString();
						switch(month_cy.Substring(4).Trim())
						{
								// col19: US Total
							case "10": sheet.Cells[56,6].Value = Convert.ToDecimal(row[0].ToString());break;
							case "11": sheet.Cells[57,6].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "12": sheet.Cells[58,6].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "01": sheet.Cells[59,6].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "02": sheet.Cells[60,6].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "03": sheet.Cells[61,6].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "04": sheet.Cells[62,6].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "05": sheet.Cells[63,6].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "06": sheet.Cells[64,6].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "07": sheet.Cells[65,6].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "08": sheet.Cells[66,6].Value = Convert.ToDecimal(row[0].ToString()); break;
							case "09": sheet.Cells[67,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						}
					}

                    k=0;
					for(int i=56;i<68;i++)
					{
						if (sheet.Cells[i,6]!=null)
						{
							if(sheet.Cells[i,6].Value.ToString().Length>0)
							{
								k=k+1;
							}
						}
					}
					if(k>0)
					{
						sheet.Cells[68,6].Formula = "=sum(F56:F67)";				
						if(k==1)
						{
							sheet.Cells[69,6].Formula = "=F68/1";
						}
						else if(k==2)
						{
							sheet.Cells[69,6].Formula = "=F68/2";
						}
						else if(k==3)
						{
							sheet.Cells[69,6].Formula = "=F68/3";
						}
						else if(k==4)
						{
							sheet.Cells[69,6].Formula = "=F68/4";
						}
						else if(k==5)
						{
							sheet.Cells[69,6].Formula = "=F68/5";
						}
						else if(k==6)
						{
							sheet.Cells[69,6].Formula = "=F68/6";
						}
						else if(k==7)
						{
							sheet.Cells[69,6].Formula = "=F68/7";
						}
						else if(k==8)
						{
							sheet.Cells[69,6].Formula = "=F68/8";
						}
						else if(k==9)
						{
							sheet.Cells[69,6].Formula = "=F68/9";
						}
						else if(k==10)
						{
							sheet.Cells[69,6].Formula = "=F68/10";
						}
						else if(k==11)
						{
							sheet.Cells[69,6].Formula = "=F68/11";
						}
						else if(k==12)
						{
							sheet.Cells[69,6].Formula = "=F68/12";
						}
					}


//					if (timeStr.Length ==4 )
//					{
//						count_month = 12;
//						sheet.Cells[68,6].Formula = "=sum(F56:F67)";
//						sheet.Cells[69,6].Formula = "=F68/12";
//					}
//
//					if (timeStr.Length ==6 )
//					{
//						if ( timeStr.Substring(4) == "10")
//						{ 
//							sheet.Cells[68,6].Formula = "=F56";
//							sheet.Cells[69,6].Formula = "=F68/1";
//						}
//						if ( timeStr.Substring(4) == "11")
//						{ 				
//							sheet.Cells[68,6].Formula = "=sum(F56:F57)";
//							sheet.Cells[69,6].Formula = "=F68/2";
//						}
//						if ( timeStr.Substring(4) == "12")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F58)";
//							sheet.Cells[69,6].Formula = "=F68/3";//kavitha changed E to F to fix col 19 mean value
//						}
//						if ( timeStr.Substring(4) == "01")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F59)";
//							sheet.Cells[69,6].Formula = "=F68/4";
//						}
//						if ( timeStr.Substring(4) == "02")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F60)";
//							sheet.Cells[69,6].Formula = "=F68/5";
//						}
//						if ( timeStr.Substring(4) == "03")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F61)";
//							sheet.Cells[69,6].Formula = "=F68/6";
//						}
//						if ( timeStr.Substring(4) == "04")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F62)";
//							sheet.Cells[69,6].Formula = "=F68/7";
//						}
//						if ( timeStr.Substring(4) == "05")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F63)";
//							sheet.Cells[69,6].Formula = "=F68/8";
//						}
//						if ( timeStr.Substring(4) == "06")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F64)";
//							sheet.Cells[69,6].Formula = "=F68/9";
//						}
//						if ( timeStr.Substring(4) == "07")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F65)";
//							sheet.Cells[69,6].Formula = "=F68/10";
//						}
//						if ( timeStr.Substring(4) == "08")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F66)";
//							sheet.Cells[69,6].Formula = "=F68/11";
//						}
//				
//					}





					
				}

				
			
			

				if(IT_AGENCY==0)
				{
					if(all_region_agenices>0)
					{
						sheet.Cells[4,1].Value = "TOTAL STATES & IND. TRIBES";
						sheet.Cells[51,1].Value = "TOTAL STATES & IND. TRIBES";
						sheet.Cells[97,1].Value = "TOTAL STATES & IND. TRIBES";
						
						//for third Page of Region Total Sheet
						Regional_SA_IT++;	//sum of SA's and IT
						//actualrebatesBilled(sheet,total_agenices);
						//for third Page of Region Total Sheet
						Regional_SA_IT++;	//sum of SA's and IT
						//actualfederalfood(sheet,total_agenices);

						//call regional sum(sa+ito) here
						//for third Page
						actualrebatesBilled_Prod(sheet,"RegionSAITO",dsstateData);
						//for third Page
						actualfederalfood_Prod(sheet,"RegionSAITO",dsstateData);
						
						//Function Populating col 18,19,21 for Region(sa+ito) total
						callingfunction_region_total(sheet);
						
						//added to check
					
					}
					else
					{
						sheet.Cells[4,1].Value = "TOTAL STATE AGENCIES";
						sheet.Cells[51,1].Value = "TOTAL STATE AGENCIES";
						sheet.Cells[97,1].Value = "TOTAL STATE AGENCIES";

						//call regional sa here
						//for third Page
						actualrebatesBilled_Prod(sheet,"Agency",dsstateData);
						//for third Page
						actualfederalfood_Prod(sheet,"Agency",dsstateData);	
						//}
					

					
						// For column 19 and column 18
						
						
						//region_sa_col21(sheet);
 
						//col 18
						//Query added on 23 March after talking to Celia  col18 should be from preload
						string regionsa_col18= " Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48026') " +
							" and regionid='"+locationStr + "' and  agencyid NOT LIKE '__990%' and cymonth  between  " + CYMonthStart + " and " + FYCYMonthEnd +
							" group by cymonth order by cymonth ";

						DataSet ds_regionsa_col18 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, regionsa_col18);

						DataView dv_regionsa_col18 = ds_regionsa_col18.Tables[0].DefaultView;
						foreach (DataRowView  row in dv_regionsa_col18)
						{
							month_cy = row[1].ToString();
							switch(month_cy.Substring(4).Trim())
							{
									// col18: US Total
								case "10": sheet.Cells[56,5].Value = Convert.ToDecimal(row[0].ToString());break;
								case "11": sheet.Cells[57,5].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "12": sheet.Cells[58,5].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "01": sheet.Cells[59,5].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "02": sheet.Cells[60,5].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "03": sheet.Cells[61,5].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "04": sheet.Cells[62,5].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "05": sheet.Cells[63,5].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "06": sheet.Cells[64,5].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "07": sheet.Cells[65,5].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "08": sheet.Cells[66,5].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "09": sheet.Cells[67,5].Value = Convert.ToDecimal(row[0].ToString()); break;
							}
						}

						//col 19
						string regionsa_col19; 
                        /*
						if (Convert.ToInt32(CYMonthEnd)<200910)
						{
							regionsa_col19= "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48549') " +
								" and regionid='"+locationStr + "' and  agencyid NOT LIKE '__990%' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
								" group by cymonth order by cymonth";
						}
						else 
						{
							regionsa_col19= "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48149') " +
								" and regionid='"+locationStr + "' and  agencyid NOT LIKE '__990%' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
								" group by cymonth order by cymonth";
						}
                        */

                        regionsa_col19 = "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48549') " +
                                " and regionid='" + locationStr + "' and  agencyid NOT LIKE '__990%' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
                                " group by cymonth order by cymonth";
						DataSet ds_regionsa_col19 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,regionsa_col19);

						DataView dv_regionsa_col19 = ds_regionsa_col19.Tables[0].DefaultView;
						foreach (DataRowView  row in dv_regionsa_col19)
						{
							month_cy = row[1].ToString();
							switch(month_cy.Substring(4).Trim())
							{
									// col19: US Total
								case "10": sheet.Cells[56,6].Value = Convert.ToDecimal(row[0].ToString());break;
								case "11": sheet.Cells[57,6].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "12": sheet.Cells[58,6].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "01": sheet.Cells[59,6].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "02": sheet.Cells[60,6].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "03": sheet.Cells[61,6].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "04": sheet.Cells[62,6].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "05": sheet.Cells[63,6].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "06": sheet.Cells[64,6].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "07": sheet.Cells[65,6].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "08": sheet.Cells[66,6].Value = Convert.ToDecimal(row[0].ToString()); break;
								case "09": sheet.Cells[67,6].Value = Convert.ToDecimal(row[0].ToString()); break;
							}
						}

					}// closing state agencies


//					if (timeStr.Length ==4 )
//					{
//						count_month = 12;
//						sheet.Cells[68,5].Formula = "=sum(E56:E67)";
//						sheet.Cells[69,5].Formula = "=E68/12";
//					}
//
//
//
//					if (timeStr.Length ==6 )
//					{
//						if ( timeStr.Substring(4) == "10")
//						{ 
//							sheet.Cells[68,5].Formula = "=E56";
//							sheet.Cells[69,5].Formula = "=E68/1";
//						}
//						if ( timeStr.Substring(4) == "11")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E57)";
//							sheet.Cells[69,5].Formula = "=E68/2";
//						}
//						if ( timeStr.Substring(4) == "12")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E58)";
//							sheet.Cells[69,5].Formula = "=E68/3";
//						}
//						if ( timeStr.Substring(4) == "01")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E59)";
//							sheet.Cells[69,5].Formula = "=E68/4";
//						}
//						if ( timeStr.Substring(4) == "02")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E60)";
//							sheet.Cells[69,5].Formula = "=E68/5";
//						}
//						if ( timeStr.Substring(4) == "03")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E61)";
//							sheet.Cells[69,5].Formula = "=E68/6";
//						}
//						if ( timeStr.Substring(4) == "04")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E62)";
//							sheet.Cells[69,5].Formula = "=E68/7";
//						}
//						if ( timeStr.Substring(4) == "05")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E63)";
//							sheet.Cells[69,5].Formula = "=E68/8";
//						}
//						if ( timeStr.Substring(4) == "06")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E64)";
//							sheet.Cells[69,5].Formula = "=E68/9";
//						}
//						if ( timeStr.Substring(4) == "07")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E65)";
//							sheet.Cells[69,5].Formula = "=E68/10";
//						}
//						if ( timeStr.Substring(4) == "08")
//						{ 
//							sheet.Cells[68,5].Formula = "=sum(E56:E66)";
//							sheet.Cells[69,5].Formula = "=E68/11";
//						}
//
//					
//					}


					k=0;
					for(int i=56;i<68;i++)
					{
						if (sheet.Cells[i,5]!=null)
						{
							if(sheet.Cells[i,5].Value.ToString().Length>0)
							{
								k=k+1;
							}
						}
					}
					if(k>0)
					{
						sheet.Cells[68,5].Formula = "=sum(E56:E67)";				
						if(k==1)
						{
							sheet.Cells[69,5].Formula = "=E68/1";
						}
						else if(k==2)
						{
							sheet.Cells[69,5].Formula = "=E68/2";
						}
						else if(k==3)
						{
							sheet.Cells[69,5].Formula = "=E68/3";
						}
						else if(k==4)
						{
							sheet.Cells[69,5].Formula = "=E68/4";
						}
						else if(k==5)
						{
							sheet.Cells[69,5].Formula = "=E68/5";
						}
						else if(k==6)
						{
							sheet.Cells[69,5].Formula = "=E68/6";
						}
						else if(k==7)
						{
							sheet.Cells[69,5].Formula = "=E68/7";
						}
						else if(k==8)
						{
							sheet.Cells[69,5].Formula = "=E68/8";
						}
						else if(k==9)
						{
							sheet.Cells[69,5].Formula = "=E68/9";
						}
						else if(k==10)
						{
							sheet.Cells[69,5].Formula = "=E68/10";
						}
						else if(k==11)
						{
							sheet.Cells[69,5].Formula = "=E68/11";
						}
						else if(k==12)
						{
							sheet.Cells[69,5].Formula = "=E68/12";
						}
					}	
				
					//closing for col 18 routine
						
					k=0;
					for(int i=56;i<68;i++)
					{
						if (sheet.Cells[i,6]!=null)
						{
							if(sheet.Cells[i,6].Value.ToString().Length>0)
							{
								k=k+1;
							}
						}
					}
					if(k>0)
					{
						sheet.Cells[68,6].Formula = "=sum(F56:F67)";				
						if(k==1)
						{
							sheet.Cells[69,6].Formula = "=F68/1";
						}
						else if(k==2)
						{
							sheet.Cells[69,6].Formula = "=F68/2";
						}
						else if(k==3)
						{
							sheet.Cells[69,6].Formula = "=F68/3";
						}
						else if(k==4)
						{
							sheet.Cells[69,6].Formula = "=F68/4";
						}
						else if(k==5)
						{
							sheet.Cells[69,6].Formula = "=F68/5";
						}
						else if(k==6)
						{
							sheet.Cells[69,6].Formula = "=F68/6";
						}
						else if(k==7)
						{
							sheet.Cells[69,6].Formula = "=F68/7";
						}
						else if(k==8)
						{
							sheet.Cells[69,6].Formula = "=F68/8";
						}
						else if(k==9)
						{
							sheet.Cells[69,6].Formula = "=F68/9";
						}
						else if(k==10)
						{
							sheet.Cells[69,6].Formula = "=F68/10";
						}
						else if(k==11)
						{
							sheet.Cells[69,6].Formula = "=F68/11";
						}
						else if(k==12)
						{
							sheet.Cells[69,6].Formula = "=F68/12";
						}
					}	
				


//					if (timeStr.Length ==4 )
//					{
//						count_month = 12;
//						sheet.Cells[68,6].Formula = "=sum(F56:F67)";
//						sheet.Cells[69,6].Formula = "=F68/12";
//					}
//
//					if (timeStr.Length ==6 )
//					{
//						if ( timeStr.Substring(4) == "10")
//						{ 
//							sheet.Cells[68,6].Formula = "=F56";
//							sheet.Cells[69,6].Formula = "=F68/1";
//						}
//						if ( timeStr.Substring(4) == "11")
//						{ 				
//							sheet.Cells[68,6].Formula = "=sum(F56:F57)";
//							sheet.Cells[69,6].Formula = "=F68/2";
//						}
//						if ( timeStr.Substring(4) == "12")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F58)";
//							sheet.Cells[69,6].Formula = "=F68/3";//kavitha changed E to F to fix col 19 mean value
//						}
//						if ( timeStr.Substring(4) == "01")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F59)";
//							sheet.Cells[69,6].Formula = "=F68/4";
//						}
//						if ( timeStr.Substring(4) == "02")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F60)";
//							sheet.Cells[69,6].Formula = "=F68/5";
//						}
//						if ( timeStr.Substring(4) == "03")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F61)";
//							sheet.Cells[69,6].Formula = "=F68/6";
//						}
//						if ( timeStr.Substring(4) == "04")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F62)";
//							sheet.Cells[69,6].Formula = "=F68/7";
//						}
//						if ( timeStr.Substring(4) == "05")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F63)";
//							sheet.Cells[69,6].Formula = "=F68/8";
//						}
//						if ( timeStr.Substring(4) == "06")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F64)";
//							sheet.Cells[69,6].Formula = "=F68/9";
//						}
//						if ( timeStr.Substring(4) == "07")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F65)";
//							sheet.Cells[69,6].Formula = "=F68/10";
//						}
//						if ( timeStr.Substring(4) == "08")
//						{ 
//							sheet.Cells[68,6].Formula = "=sum(F56:F66)";
//							sheet.Cells[69,6].Formula = "=F68/11";
//						}
//				
//					}

					//}//closing else on "TOTAL STATE AGENCIES


				}
			}
		}

		private void region_sa_col21(SAWorksheet sheet)
		{
			//col21
			string regionsa_col21=" Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48025') " +
				" and regionid='"+locationStr + "' and cymonth  between  " + CYMonthStart + " and " + CYMonthEnd +
				" group by cymonth order by cymonth ";

			DataSet ds_regionsa_col21 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, regionsa_col21);
			DataView dv_regionsa_col21 = ds_regionsa_col21.Tables[0].DefaultView;

			foreach (DataRowView  row in dv_regionsa_col21)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
					case "10": if (Convert.ToInt64(row[0]) > 0 ){sheet.Cells[56,8].Value = "Y";}
							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[56,8].Value = "N";}break;	
					case "11": if (Convert.ToInt64(row[0]) >0 ){sheet.Cells[57,8].Value = "Y";}
							   else if (Convert.ToInt64(row[0])<=0 ){sheet.Cells[57,8].Value = "N";}break;	
					case "12": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[58,8].Value = "Y";}
							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[58,8].Value = "N";}break;	
					case "01": if (Convert.ToInt64(row[0])>0  ){sheet.Cells[59,8].Value = "Y";}
							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[59,8].Value = "N";}break;	
					case "02": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[60,8].Value = "Y";}
							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[60,8].Value = "N";}break;	
					case "03": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[61,8].Value = "Y";}
							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[61,8].Value = "N";}break;	
					case "04": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[62,8].Value = "Y";}
							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[62,8].Value = "N";}break;	
					case "05": if (Convert.ToInt64(row[0])>0){sheet.Cells[63,8].Value = "Y";}
							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[63,8].Value = "N";}break;	
					case "06": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[64,8].Value = "Y";}
							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[64,8].Value = "N";}break;	
					case "07": if (Convert.ToInt64(row[0])>0){sheet.Cells[65,8].Value = "Y";}
							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[65,8].Value = "N";}break;	
					case "08": if (Convert.ToInt64(row[0])>0){sheet.Cells[66,8].Value = "Y";}
							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[66,8].Value = "N";}break;	
					case "09": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[67,8].Value = "Y";}
							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[67,8].Value = "N";}break;	

				}
			}
					

		}
		private void callingfunction_region_ito(SAWorksheet sheet)
		{
			//col21

//			string regionito_col21=" Select sum(cellvalue),cymonth from S1..TMeasure48 where ElementId in ('48025') " +
//				" and regionid='"+locationStr + "' and agencyid like '__990%' and cymonth  between  " + CYMonthStart + " and " + CYMonthEnd +
//				" group by cymonth order by cymonth ";
//
//			DataSet ds_regionito_col21 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, regionito_col21);
//			DataView dv_regionito_col21 = ds_regionito_col21.Tables[0].DefaultView;
//
//			foreach (DataRowView  row in dv_regionito_col21)
//			{
//				month_cy = row[1].ToString();
//				switch(month_cy.Substring(4).Trim())
//				{
//					case "10": if (Convert.ToInt64(row[0]) > 0 ){sheet.Cells[56,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[56,8].Value = "N";}break;	
//					case "11": if (Convert.ToInt64(row[0]) >0 ){sheet.Cells[57,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0 ){sheet.Cells[57,8].Value = "N";}break;	
//					case "12": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[58,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[58,8].Value = "N";}break;	
//					case "01": if (Convert.ToInt64(row[0])>0  ){sheet.Cells[59,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[59,8].Value = "N";}break;	
//					case "02": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[60,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[60,8].Value = "N";}break;	
//					case "03": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[61,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[61,8].Value = "N";}break;	
//					case "04": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[62,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[62,8].Value = "N";}break;	
//					case "05": if (Convert.ToInt64(row[0])>0){sheet.Cells[63,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[63,8].Value = "N";}break;	
//					case "06": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[64,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[64,8].Value = "N";}break;	
//					case "07": if (Convert.ToInt64(row[0])>0){sheet.Cells[65,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[65,8].Value = "N";}break;	
//					case "08": if (Convert.ToInt64(row[0])>0){sheet.Cells[66,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[66,8].Value = "N";}break;	
//					case "09": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[67,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[67,8].Value = "N";}break;	
//
//				}
//			}

			
			//col 18
			//Query added on 23 March after talking to Celia  col18 should be from preload
			string regionito_col18= " Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48026') " +
				" and regionid='"+locationStr + "' and agencyid like '__990%' and cymonth  between  " + CYMonthStart + " and " + FYCYMonthEnd +
				" group by cymonth order by cymonth ";

			DataSet ds_regionito_col18 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, regionito_col18);

			DataView dv_regionito_col18 = ds_regionito_col18.Tables[0].DefaultView;
			foreach (DataRowView  row in dv_regionito_col18)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
						// col18: US Total
					case "10": sheet.Cells[56,5].Value = Convert.ToDecimal(row[0].ToString());break;
					case "11": sheet.Cells[57,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "12": sheet.Cells[58,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "01": sheet.Cells[59,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "02": sheet.Cells[60,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "03": sheet.Cells[61,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "04": sheet.Cells[62,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "05": sheet.Cells[63,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "06": sheet.Cells[64,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "07": sheet.Cells[65,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "08": sheet.Cells[66,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "09": sheet.Cells[67,5].Value = Convert.ToDecimal(row[0].ToString()); break;
				}
			}

			//col 19
			string regionito_col19;
            /*
			if (Convert.ToInt32(CYMonthEnd)<200910)
			{
				regionito_col19= "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48549') " +
					  " and regionid='"+locationStr + "' and agencyid like '__990%'  and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
					  " group by cymonth order by cymonth";
			}
			else 
			{

				regionito_col19= "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48149') " +
					" and regionid='"+locationStr + "' and agencyid like '__990%'  and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth";
			}
            */

            regionito_col19 = "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48549') " +
                      " and regionid='" + locationStr + "' and agencyid like '__990%'  and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
                      " group by cymonth order by cymonth";
			DataSet ds_regionito_col19 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,regionito_col19);

			DataView dv_regionito_col19 = ds_regionito_col19.Tables[0].DefaultView;
			foreach (DataRowView  row in dv_regionito_col19)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
						// col19: US Total
					case "10": sheet.Cells[56,6].Value = Convert.ToDecimal(row[0].ToString());break;
					case "11": sheet.Cells[57,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "12": sheet.Cells[58,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "01": sheet.Cells[59,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "02": sheet.Cells[60,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "03": sheet.Cells[61,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "04": sheet.Cells[62,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "05": sheet.Cells[63,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "06": sheet.Cells[64,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "07": sheet.Cells[65,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "08": sheet.Cells[66,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "09": sheet.Cells[67,6].Value = Convert.ToDecimal(row[0].ToString()); break;
				}
			}

						
//			if (timeStr.Length ==4 )
//			{
//				count_month = 12;
//				sheet.Cells[68,5].Formula = "=sum(E56:E67)";
//				sheet.Cells[69,5].Formula = "=E68/12";
//			}
//
//
//
//			if (timeStr.Length ==6 )
//			{
//				if ( timeStr.Substring(4) == "10")
//				{ 
//					sheet.Cells[68,5].Formula = "=E56";
//					sheet.Cells[69,5].Formula = "=E68/1";
//				}
//				if ( timeStr.Substring(4) == "11")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E57)";
//					sheet.Cells[69,5].Formula = "=E68/2";
//				}
//				if ( timeStr.Substring(4) == "12")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E58)";
//					sheet.Cells[69,5].Formula = "=E68/3";
//				}
//				if ( timeStr.Substring(4) == "01")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E59)";
//					sheet.Cells[69,5].Formula = "=E68/4";
//				}
//				if ( timeStr.Substring(4) == "02")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E60)";
//					sheet.Cells[69,5].Formula = "=E68/5";
//				}
//				if ( timeStr.Substring(4) == "03")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E61)";
//					sheet.Cells[69,5].Formula = "=E68/6";
//				}
//				if ( timeStr.Substring(4) == "04")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E62)";
//					sheet.Cells[69,5].Formula = "=E68/7";
//				}
//				if ( timeStr.Substring(4) == "05")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E63)";
//					sheet.Cells[69,5].Formula = "=E68/8";
//				}
//				if ( timeStr.Substring(4) == "06")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E64)";
//					sheet.Cells[69,5].Formula = "=E68/9";
//				}
//				if ( timeStr.Substring(4) == "07")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E65)";
//					sheet.Cells[69,5].Formula = "=E68/10";
//				}
//				if ( timeStr.Substring(4) == "08")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E66)";
//					sheet.Cells[69,5].Formula = "=E68/11";
//				}
//
//					
//			}
//			if (timeStr.Length ==4 )
//			{
//				count_month = 12;
//				sheet.Cells[68,6].Formula = "=sum(F56:F67)";
//				sheet.Cells[69,6].Formula = "=F68/12";
//			}
//
//			if (timeStr.Length ==6 )
//			{
//				if ( timeStr.Substring(4) == "10")
//				{ 
//					sheet.Cells[68,6].Formula = "=F56";
//					sheet.Cells[69,6].Formula = "=F68/1";
//				}
//				if ( timeStr.Substring(4) == "11")
//				{ 				
//					sheet.Cells[68,6].Formula = "=sum(F56:F57)";
//					sheet.Cells[69,6].Formula = "=F68/2";
//				}
//				if ( timeStr.Substring(4) == "12")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F58)";
//					sheet.Cells[69,6].Formula = "=F68/3";//kavitha changed E to F to fix col 19 mean value
//				}
//				if ( timeStr.Substring(4) == "01")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F59)";
//					sheet.Cells[69,6].Formula = "=F68/4";
//				}
//				if ( timeStr.Substring(4) == "02")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F60)";
//					sheet.Cells[69,6].Formula = "=F68/5";
//				}
//				if ( timeStr.Substring(4) == "03")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F61)";
//					sheet.Cells[69,6].Formula = "=F68/6";
//				}
//				if ( timeStr.Substring(4) == "04")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F62)";
//					sheet.Cells[69,6].Formula = "=F68/7";
//				}
//				if ( timeStr.Substring(4) == "05")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F63)";
//					sheet.Cells[69,6].Formula = "=F68/8";
//				}
//				if ( timeStr.Substring(4) == "06")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F64)";
//					sheet.Cells[69,6].Formula = "=F68/9";
//				}
//				if ( timeStr.Substring(4) == "07")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F65)";
//					sheet.Cells[69,6].Formula = "=F68/10";
//				}
//				if ( timeStr.Substring(4) == "08")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F66)";
//					sheet.Cells[69,6].Formula = "=F68/11";
//				}
//				
//			}

			int k=0;
			for(int i=56;i<68;i++)
			{
				if (sheet.Cells[i,5]!=null)
				{
					if(sheet.Cells[i,5].Value.ToString().Length>0)
					{
						k=k+1;
					}
				}
			}
			if(k>0)
			{
				sheet.Cells[68,5].Formula = "=sum(E56:E67)";
				if(k==1)
				{
					sheet.Cells[69,5].Formula = "=E68/1";
				}
				else if(k==2)
				{
					sheet.Cells[69,5].Formula = "=E68/2";
				}
				else if(k==3)
				{
					sheet.Cells[69,5].Formula = "=E68/3";
				}
				else if(k==4)
				{
					sheet.Cells[69,5].Formula = "=E68/4";
				}
				else if(k==5)
				{
					sheet.Cells[69,5].Formula = "=E68/5";
				}
				else if(k==6)
				{
					sheet.Cells[69,5].Formula = "=E68/6";
				}
				else if(k==7)
				{
					sheet.Cells[69,5].Formula = "=E68/7";
				}
				else if(k==8)
				{
					sheet.Cells[69,5].Formula = "=E68/8";
				}
				else if(k==9)
				{
					sheet.Cells[69,5].Formula = "=E68/9";
				}
				else if(k==10)
				{
					sheet.Cells[69,5].Formula = "=E68/10";
				}
				else if(k==11)
				{
					sheet.Cells[69,5].Formula = "=E68/11";
				}
				else if(k==12)
				{
					sheet.Cells[69,5].Formula = "=E68/12";
				}
			}

			k=0;
			for(int i=56;i<68;i++)
			{
				if (sheet.Cells[i,6]!=null)
				{
					if(sheet.Cells[i,6].Value.ToString().Length>0)
					{
						k=k+1;
					}
				}
			}
			if(k>0)
			{
				sheet.Cells[68,6].Formula = "=sum(F56:F67)";
				if(k==1)
				{
					sheet.Cells[69,6].Formula = "=F68/1";
				}
				else if(k==2)
				{
					sheet.Cells[69,6].Formula = "=F68/2";
				}
				else if(k==3)
				{
					sheet.Cells[69,6].Formula = "=F68/3";
				}
				else if(k==4)
				{
					sheet.Cells[69,6].Formula = "=F68/4";
				}
				else if(k==5)
				{
					sheet.Cells[69,6].Formula = "=F68/5";
				}
				else if(k==6)
				{
					sheet.Cells[69,6].Formula = "=F68/6";
				}
				else if(k==7)
				{
					sheet.Cells[69,6].Formula = "=F68/7";
				}
				else if(k==8)
				{
					sheet.Cells[69,6].Formula = "=F68/8";
				}
				else if(k==9)
				{
					sheet.Cells[69,6].Formula = "=F68/9";
				}
				else if(k==10)
				{
					sheet.Cells[69,6].Formula = "=F68/10";
				}
				else if(k==11)
				{
					sheet.Cells[69,6].Formula = "=F68/11";
				}
				else if(k==12)
				{
					sheet.Cells[69,6].Formula = "=F68/12";
				}
			}




		}//closing callingfunction_region_ito
		private void callingfunction_region_total(SAWorksheet sheet)
		{

			//col21

//			string regionsaito_col21=" Select sum(cellvalue),cymonth from S1..TMeasure48 where ElementId in ('48025') " +
//				" and regionid='"+locationStr + "' and cymonth  between  " + CYMonthStart + " and " + CYMonthEnd +
//				" group by cymonth order by cymonth ";
//
//			DataSet ds_regionsaito_col21 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, regionsaito_col21);
//			DataView dv_regionsaito_col21 = ds_regionsaito_col21.Tables[0].DefaultView;
//
//			foreach (DataRowView  row in dv_regionsaito_col21)
//			{
//				month_cy = row[1].ToString();
//				switch(month_cy.Substring(4).Trim())
//				{
//					case "10": if (Convert.ToInt64(row[0]) > 0 ){sheet.Cells[56,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[56,8].Value = "N";}break;	
//					case "11": if (Convert.ToInt64(row[0]) >0 ){sheet.Cells[57,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0 ){sheet.Cells[57,8].Value = "N";}break;	
//					case "12": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[58,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[58,8].Value = "N";}break;	
//					case "01": if (Convert.ToInt64(row[0])>0  ){sheet.Cells[59,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[59,8].Value = "N";}break;	
//					case "02": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[60,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[60,8].Value = "N";}break;	
//					case "03": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[61,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[61,8].Value = "N";}break;	
//					case "04": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[62,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[62,8].Value = "N";}break;	
//					case "05": if (Convert.ToInt64(row[0])>0){sheet.Cells[63,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[63,8].Value = "N";}break;	
//					case "06": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[64,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[64,8].Value = "N";}break;	
//					case "07": if (Convert.ToInt64(row[0])>0){sheet.Cells[65,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[65,8].Value = "N";}break;	
//					case "08": if (Convert.ToInt64(row[0])>0){sheet.Cells[66,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[66,8].Value = "N";}break;	
//					case "09": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[67,8].Value = "Y";}
//							   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[67,8].Value = "N";}break;	
//
//				}
//			}

			
			//col 18
			//Query added on 23 March after talking to Celia  col18 should be from preload
			string regionsaito_col18= " Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48026') " +
				" and regionid='"+locationStr + "' and cymonth  between  " + CYMonthStart + " and " + FYCYMonthEnd +
				" group by cymonth order by cymonth ";

			DataSet ds_regionsaito_col18 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, regionsaito_col18);

			DataView dv_regionsaito_col18 = ds_regionsaito_col18.Tables[0].DefaultView;
			foreach (DataRowView  row in dv_regionsaito_col18)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
						// col18: US Total
					case "10": sheet.Cells[56,5].Value = Convert.ToDecimal(row[0].ToString());break;
					case "11": sheet.Cells[57,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "12": sheet.Cells[58,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "01": sheet.Cells[59,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "02": sheet.Cells[60,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "03": sheet.Cells[61,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "04": sheet.Cells[62,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "05": sheet.Cells[63,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "06": sheet.Cells[64,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "07": sheet.Cells[65,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "08": sheet.Cells[66,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "09": sheet.Cells[67,5].Value = Convert.ToDecimal(row[0].ToString()); break;
				}
			}

			//col 19
			string regionsaito_col19; 
            /*
			if (Convert.ToInt32(CYMonthEnd)<200910)
			{
				regionsaito_col19= "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48549') " +
					" and regionid='"+locationStr + "' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth";
			}
			else 
			{
				regionsaito_col19= "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48149') " +
					" and regionid='"+locationStr + "' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth";
			}
            */

            regionsaito_col19 = "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48549') " +
                    " and regionid='" + locationStr + "' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
                    " group by cymonth order by cymonth";

			DataSet ds_regionsaito_col19 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,regionsaito_col19);

			DataView dv_regionsaito_col19 = ds_regionsaito_col19.Tables[0].DefaultView;
			foreach (DataRowView  row in dv_regionsaito_col19)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
						// col19: US Total
					case "10": sheet.Cells[56,6].Value = Convert.ToDecimal(row[0].ToString());break;
					case "11": sheet.Cells[57,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "12": sheet.Cells[58,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "01": sheet.Cells[59,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "02": sheet.Cells[60,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "03": sheet.Cells[61,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "04": sheet.Cells[62,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "05": sheet.Cells[63,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "06": sheet.Cells[64,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "07": sheet.Cells[65,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "08": sheet.Cells[66,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "09": sheet.Cells[67,6].Value = Convert.ToDecimal(row[0].ToString()); break;
				}
			}

						
//			if (timeStr.Length ==4 )
//			{
//				count_month = 12;
//				sheet.Cells[68,5].Formula = "=sum(E56:E67)";
//				sheet.Cells[69,5].Formula = "=E68/12";
//			}
//
//
//
//			if (timeStr.Length ==6 )
//			{
//				if ( timeStr.Substring(4) == "10")
//				{ 
//					sheet.Cells[68,5].Formula = "=E56";
//					sheet.Cells[69,5].Formula = "=E68/1";
//				}
//				if ( timeStr.Substring(4) == "11")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E57)";
//					sheet.Cells[69,5].Formula = "=E68/2";
//				}
//				if ( timeStr.Substring(4) == "12")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E58)";
//					sheet.Cells[69,5].Formula = "=E68/3";
//				}
//				if ( timeStr.Substring(4) == "01")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E59)";
//					sheet.Cells[69,5].Formula = "=E68/4";
//				}
//				if ( timeStr.Substring(4) == "02")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E60)";
//					sheet.Cells[69,5].Formula = "=E68/5";
//				}
//				if ( timeStr.Substring(4) == "03")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E61)";
//					sheet.Cells[69,5].Formula = "=E68/6";
//				}
//				if ( timeStr.Substring(4) == "04")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E62)";
//					sheet.Cells[69,5].Formula = "=E68/7";
//				}
//				if ( timeStr.Substring(4) == "05")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E63)";
//					sheet.Cells[69,5].Formula = "=E68/8";
//				}
//				if ( timeStr.Substring(4) == "06")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E64)";
//					sheet.Cells[69,5].Formula = "=E68/9";
//				}
//				if ( timeStr.Substring(4) == "07")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E65)";
//					sheet.Cells[69,5].Formula = "=E68/10";
//				}
//				if ( timeStr.Substring(4) == "08")
//				{ 
//					sheet.Cells[68,5].Formula = "=sum(E56:E66)";
//					sheet.Cells[69,5].Formula = "=E68/11";
//				}
//
//					
//			}
//			if (timeStr.Length ==4 )
//			{
//				count_month = 12;
//				sheet.Cells[68,6].Formula = "=sum(F56:F67)";
//				sheet.Cells[69,6].Formula = "=F68/12";
//			}
//
//			if (timeStr.Length ==6 )
//			{
//				if ( timeStr.Substring(4) == "10")
//				{ 
//					sheet.Cells[68,6].Formula = "=F56";
//					sheet.Cells[69,6].Formula = "=F68/1";
//				}
//				if ( timeStr.Substring(4) == "11")
//				{ 				
//					sheet.Cells[68,6].Formula = "=sum(F56:F57)";
//					sheet.Cells[69,6].Formula = "=F68/2";
//				}
//				if ( timeStr.Substring(4) == "12")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F58)";
//					sheet.Cells[69,6].Formula = "=F68/3";//kavitha changed E to F to fix col 19 mean value
//				}
//				if ( timeStr.Substring(4) == "01")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F59)";
//					sheet.Cells[69,6].Formula = "=F68/4";
//				}
//				if ( timeStr.Substring(4) == "02")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F60)";
//					sheet.Cells[69,6].Formula = "=F68/5";
//				}
//				if ( timeStr.Substring(4) == "03")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F61)";
//					sheet.Cells[69,6].Formula = "=F68/6";
//				}
//				if ( timeStr.Substring(4) == "04")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F62)";
//					sheet.Cells[69,6].Formula = "=F68/7";
//				}
//				if ( timeStr.Substring(4) == "05")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F63)";
//					sheet.Cells[69,6].Formula = "=F68/8";
//				}
//				if ( timeStr.Substring(4) == "06")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F64)";
//					sheet.Cells[69,6].Formula = "=F68/9";
//				}
//				if ( timeStr.Substring(4) == "07")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F65)";
//					sheet.Cells[69,6].Formula = "=F68/10";
//				}
//				if ( timeStr.Substring(4) == "08")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F66)";
//					sheet.Cells[69,6].Formula = "=F68/11";
//				}
//				
//			}

			int k=0;
			for(int i=56;i<68;i++)
			{
				if (sheet.Cells[i,5]!=null)
				{
					if(sheet.Cells[i,5].Value.ToString().Length>0)
					{
						k=k+1;
					}
				}
			}
			if(k>0)
			{
				sheet.Cells[68,5].Formula = "=sum(E56:E67)";
				if(k==1)
				{
					sheet.Cells[69,5].Formula = "=E68/1";
				}
				else if(k==2)
				{
					sheet.Cells[69,5].Formula = "=E68/2";
				}
				else if(k==3)
				{
					sheet.Cells[69,5].Formula = "=E68/3";
				}
				else if(k==4)
				{
					sheet.Cells[69,5].Formula = "=E68/4";
				}
				else if(k==5)
				{
					sheet.Cells[69,5].Formula = "=E68/5";
				}
				else if(k==6)
				{
					sheet.Cells[69,5].Formula = "=E68/6";
				}
				else if(k==7)
				{
					sheet.Cells[69,5].Formula = "=E68/7";
				}
				else if(k==8)
				{
					sheet.Cells[69,5].Formula = "=E68/8";
				}
				else if(k==9)
				{
					sheet.Cells[69,5].Formula = "=E68/9";
				}
				else if(k==10)
				{
					sheet.Cells[69,5].Formula = "=E68/10";
				}
				else if(k==11)
				{
					sheet.Cells[69,5].Formula = "=E68/11";
				}
				else if(k==12)
				{
					sheet.Cells[69,5].Formula = "=E68/12";
				}
			}

			k=0;
			for(int i=56;i<68;i++)
			{
				if (sheet.Cells[i,6]!=null)
				{
					if(sheet.Cells[i,6].Value.ToString().Length>0)
					{
						k=k+1;
					}
				}
			}
			if(k>0)
			{
				sheet.Cells[68,6].Formula = "=sum(F56:F67)";
				if(k==1)
				{
					sheet.Cells[69,6].Formula = "=F68/1";
				}
				else if(k==2)
				{
					sheet.Cells[69,6].Formula = "=F68/2";
				}
				else if(k==3)
				{
					sheet.Cells[69,6].Formula = "=F68/3";
				}
				else if(k==4)
				{
					sheet.Cells[69,6].Formula = "=F68/4";
				}
				else if(k==5)
				{
					sheet.Cells[69,6].Formula = "=F68/5";
				}
				else if(k==6)
				{
					sheet.Cells[69,6].Formula = "=F68/6";
				}
				else if(k==7)
				{
					sheet.Cells[69,6].Formula = "=F68/7";
				}
				else if(k==8)
				{
					sheet.Cells[69,6].Formula = "=F68/8";
				}
				else if(k==9)
				{
					sheet.Cells[69,6].Formula = "=F68/9";
				}
				else if(k==10)
				{
					sheet.Cells[69,6].Formula = "=F68/10";
				}
				else if(k==11)
				{
					sheet.Cells[69,6].Formula = "=F68/11";
				}
				else if(k==12)
				{
					sheet.Cells[69,6].Formula = "=F68/12";
				}
			}



		}//closing callingfunction_region_total


		// Col21 Region Sheet
		private void BindDataforRegionalCol21(SAWorksheet sheet,string A_ID)
		{

			DataSet ds_agencybyagency = GetSubmission798Data(A_ID.Substring(0,2));
			DataView dv_agencybyagency = ds_agencybyagency.Tables[0].DefaultView;
			foreach (DataRowView  row in dv_agencybyagency)
			{
				form_CellId = row[4].ToString();
				switch(form_CellId.Substring(11).Trim())
				{
						//col21: MONTH C/0
						
					case "13.1":if (Convert.ToInt64(row[0]) ==-1 ){row1++;}break;	
					case "13.2": if (Convert.ToInt64(row[0]) ==-1){row2++;}break;	
					case "13.3": if (Convert.ToInt64(row[0])==-1){row3++;}break;	
					case "13.4": if (Convert.ToInt64(row[0]) ==-1){row4++;}break;	
					case "13.5": if (Convert.ToInt64(row[0])==-1){row5++;} break;	
					case "13.6": if (Convert.ToInt64(row[0])==-1){row6++;}break;	
					case "13.7": if (Convert.ToInt64(row[0]) ==-1){row7++;}break;								 
					case "13.8": if (Convert.ToInt64(row[0]) ==-1){row8++;}break;							 
					case "13.9": if (Convert.ToInt64(row[0]) ==-1){row9++;}break;							 
					case "13.10": if (Convert.ToInt64(row[0]) ==-1){row10++;}break;	
					case "13.11": if (Convert.ToInt64(row[0])==-1){row11++;}break;							 	
					case "13.12": if (Convert.ToInt64(row[0]) ==-1){row12++;}break;			
					
				}
			}
//			if ( row1 > 0){sheet.Cells[56,8].Value = "N";}
//			else{sheet.Cells[56,8].Value = "Y";}
//			if ( row2 > 0){sheet.Cells[57,8].Value = "N";}
//			else{sheet.Cells[57,8].Value = "Y";}
//			if ( row3 > 0){sheet.Cells[58,8].Value = "N";}
//			else{sheet.Cells[58,8].Value = "Y";}
//			if ( row4 > 0){sheet.Cells[59,8].Value = "N";}
//			else{sheet.Cells[59,8].Value = "Y";}
//			if ( row5 > 0){sheet.Cells[60,8].Value = "N";}
//			else{sheet.Cells[60,8].Value = "Y";}
//			if ( row6 > 0){sheet.Cells[61,8].Value = "N";}
//			else{sheet.Cells[61,8].Value = "Y";}
//			if ( row7 > 0){sheet.Cells[62,8].Value = "N";}
//			else{sheet.Cells[62,8].Value = "Y";}
//			if ( row8 > 0){sheet.Cells[63,8].Value = "N";}
//			else{sheet.Cells[63,8].Value = "Y";}
//			if ( row9 > 0){sheet.Cells[64,8].Value = "N";}
//			else{sheet.Cells[64,8].Value = "Y";}
//			if ( row10 > 0){sheet.Cells[65,8].Value = "N";}
//			else{sheet.Cells[65,8].Value = "Y";}
//			if ( row11 > 0){sheet.Cells[66,8].Value = "N";}
//			else{sheet.Cells[66,8].Value = "Y";}
//			if ( row12 > 0){sheet.Cells[67,8].Value = "N";}
//			else{sheet.Cells[67,8].Value = "Y";}

		}

		// Col18 Regional sheet
		private void BindDataforRegionalCol18(SAWorksheet sheet,string A_ID)
		{
			//			string stringforRegionalCol18 = "DECLARE @FORMID table (form_cell_Id varchar(20) NOT NULL, cell_val int NOT NULL) " +
			//				" INSERT INTO @FORMID select formcellid, case rownumber when '3' then -1 else 1 end flag " +
			//				" from tformcell	where rownumber in ('3','12') and columnnumber not in ('13') and formid = '798' " +
			//				" Select t6.CellValue,t6.formcellId " +
			//				" from (Select t4.CellValue,t4.formcellId from ( Select * from	( Select sd.CellValue,ts.forcymonth, " + 
			//				" ts.oncymonth, sd.formcellId from dbo.TSubmission798 ts inner join " +
			//				" dbo.TSubmissionData798 sd on ts.SubmissionId = sd.SubmissionId " +
			//				" where ts.agencyid='" + A_ID + "' and ts.forcymonth = " + CYMonthEnd + 
			//				" and oncymonth = (select max(oncymonth) maxmonth from TSubmission798 " +
			//				" where agencyid = " + A_ID + " and forcymonth= " + CYMonthEnd + " )" +
			//				" and ts.revision = (select max(revision) maxrevision from TSubmission798 " +
			//				" where agencyid = " + A_ID + "and forcymonth=" + CYMonthEnd + ") and " + 
			//				" sd.formcellId like '798.%.13.%' ) t1 inner join ( Select * from @FORMID " +
			//				" )t2 on t1.CellValue=t2.cell_val and subString(formcellId,5,6)= subString(form_cell_Id,5,6) " +
			//				" and (subString(formcellId,15,2)= subString(form_cell_Id,15,2) " +
			//				" or subString(formcellId,15,2)= subString(form_cell_Id,14,2)))t3 inner join " +
			//				"(Select sd.CellValue,ts.forcymonth, ts.oncymonth, sd.formcellId from dbo.TSubmission798 ts " +
			//				" inner join dbo.TSubmissionData798 sd on ts.SubmissionId = sd.SubmissionId " +
			//				" where ts.agencyid='" + A_ID +" ' and	ts.forcymonth = " + CYMonthEnd + 
			//				" and oncymonth = (select max(oncymonth) maxmonth from TSubmission798 " +
			//				" where agencyid = " + A_ID + " and forcymonth= " + CYMonthEnd + " )	and " +
			//				" ts.revision = (select max(revision) maxrevision from TSubmission798 " +
			//				" where agencyid = " + A_ID + " and forcymonth= " + CYMonthEnd + ") ) t4 " +
			//				" on t3.form_cell_Id = t4.formcellId ) t6 " +
			//				" inner join (Select * from Tformcell) t7 on t6.formcellId=t7.FormCellId " +
			//				" order by cast(t7.columnnumber as int)";

			
			stringforRegionalCol18="DECLARE @FORMID table (form_cell_Id varchar(20) NOT NULL, cell_val int NOT NULL) " +
				" INSERT INTO @FORMID select formcellid, case rownumber when '3' then -1 else 1 end flag "+
				" from tformcell  where rownumber in ('3','12') and columnnumber in ($COLNUMBER$) and formid = '798' " +
				" DECLARE @MaxRevision TABLE   (AgencyId varchar(10), ForCYMonth int, OnCYMonth int, SubmissionTypeId " +
				" varchar(10), Revision int) " +
				" INSERT INTO @MaxRevision " +
				" SELECT S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId, "+
				" MAX(S2.Revision) AS Revision FROM TSubmission798 S2 " +
				" INNER JOIN " +
				" (select S3.agencyId, S4.ForCYMonth, MAX(OnCYMonth) AS OnCYMonth FROM TSubmission798 S3 " +
				" INNER JOIN " +
				" ( select agencyId, Max(ForCYMonth) AS ForCYMonth FROM TSubmission798 WHERE " +
				" AgencyId IN ( '" + A_ID+ "') AND ForCYMonth BETWEEN " + CYMonthStart+"  AND " +  CYMonthEnd + "  AND STATUSID='P' " +
				" GROUP BY AgencyId )  S4 ON " +
				" S3.agencyId = S4.agencyId AND S3.ForCYMonth = S4.ForCYMonth AND S3.STATUSID='P' " +
				" group by S3.AgencyId, S4.ForCYMonth ) S5 on S2.AgencyId = S5.AgencyId and " +
				" S2.ForCYMonth = S5.ForCYMonth and S2.OnCYMonth = S5.OnCYMonth AND S2.STATUSID='P' "+
				" group by S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId "+
				" ORDER BY S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId " +
				" declare @AgencyId varchar(10), @NextAgencyId varchar(10) SET @AgencyId = ''; " +
				" declare maxrevision_cursor CURSOR FOR  SELECT AgencyId FROM @MaxRevision " +
				" OPEN maxrevision_cursor  FETCH NEXT FROM maxrevision_cursor  INTO @NextAgencyId  " +
				" WHILE @@FETCH_STATUS = 0  BEGIN  IF @AgencyId = @NextAgencyId " +
				" BEGIN  DELETE @MaxRevision  WHERE CURRENT of maxrevision_cursor "+
				" END  "+
				" SET @AgencyId = @NextAgencyId  FETCH NEXT FROM maxrevision_cursor  INTO @NextAgencyId " +
				" END " +
				" CLOSE maxrevision_cursor " +
				" DEALLOCATE maxrevision_cursor " +
				" Select t6.CellValue,t6.formcellId  from (Select t4.CellValue,t4.formcellId from( " +
				" Select * from " +
				" (SELECT SD.CellValue, SD.FormCellId " +
				" FROM TSubmission798 S1  INNER JOIN @MaxRevision S6  ON S1.AgencyId = S6.AgencyId  AND " +
				" S1.ForCYMonth = S6.ForCYMonth  AND S1.OnCYMonth = S6.OnCYMonth  AND  " +
				" S1.SubmissionTypeId = S6.SubmissionTypeId  AND S1.Revision = S6.Revision  AND "+
				" S1.STATUSID='P' INNER JOIN TSubmissionData798 SD  ON S1.SubmissionId = SD.SubmissionId "+
				" AND SD.formcellId like '798.%.13.%'  " +
				" INNER JOIN TAgency A ON S1.AgencyId = A.AgencyId "+
				" INNER JOIN TState S ON A.StateId = S.StateId) t1 "+
				" inner join ( Select * from @FORMID  )t2 on t1.CellValue=t2.cell_val and " +
				" subString(formcellId,5,6)= subString(form_cell_Id,5,6)  and "+
				//" (subString(formcellId,15,2)= subString(form_cell_Id,15,2)  or " +
				" ( subString(formcellId,15,2)= subString(form_cell_Id,15,2) or subString(formcellId,15,2)= subString(form_cell_Id,14,2)) )t3 inner join " +
				//" ( subString(formcellId,15,2)= subString(form_cell_Id,14,2)) )t3 inner join " +
				" ( " +
				" SELECT SD.CellValue, SD.FormCellId "+
				" FROM TSubmission798 S1  INNER JOIN @MaxRevision S6  ON S1.AgencyId = S6.AgencyId  AND " +
				" S1.ForCYMonth = S6.ForCYMonth  AND S1.OnCYMonth = S6.OnCYMonth  AND " +
				" S1.SubmissionTypeId = S6.SubmissionTypeId  AND S1.Revision = S6.Revision  AND "+
				" S1.STATUSID='P' INNER JOIN TSubmissionData798 SD  ON S1.SubmissionId = SD.SubmissionId  " +
				" INNER JOIN TAgency A ON S1.AgencyId = A.AgencyId "+
				" INNER JOIN TState S ON A.StateId = S.StateId "+
				" ) t4  on t3.form_cell_Id = t4.formcellId ) t6 "+
				" inner join (Select * from Tformcell) t7 on t6.formcellId=t7.FormCellId "+
				"order by cast(t7.columnnumber as int)";
			if (timeStr.Length ==4 )
			{
				if ( CYMonthEnd.Substring(4) == "10")
				{ stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1'");	}
				if ( CYMonthEnd.Substring(4) == "11")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2'");}
				if ( CYMonthEnd.Substring(4) == "12")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3'");}
				if ( CYMonthEnd.Substring(4) == "01")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4'");}
				if ( CYMonthEnd.Substring(4) == "02")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4','5'");}
				if ( CYMonthEnd.Substring(4) == "03")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4','5','6'");}
				if ( CYMonthEnd.Substring(4) == "04")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4','5','6','7'");}
				if ( CYMonthEnd.Substring(4) == "05")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4','5','6','7','8'");}
				if ( CYMonthEnd.Substring(4) == "06")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4','5','6','7','8','9'");}
				if ( CYMonthEnd.Substring(4) == "07")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4','5','6','7','8','9','10'");}
				if ( CYMonthEnd.Substring(4) == "08")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4','5','6','7','8','9','10','11'");}
				if ( CYMonthEnd.Substring(4) == "09")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4','5','6','7','8','9','10','11','12'");}
			}
			if (timeStr.Length ==6 )
			{
				if ( timeStr.Substring(4) == "10")
				{ stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1'");	}
				if ( timeStr.Substring(4) == "11")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2'");}
				if ( timeStr.Substring(4) == "12")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3'");}
				if ( timeStr.Substring(4) == "01")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4'");}
				if ( timeStr.Substring(4) == "02")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4','5'");}
				if ( timeStr.Substring(4) == "03")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4','5','6'");}
				if ( timeStr.Substring(4) == "04")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4','5','6','7'");}
				if ( timeStr.Substring(4) == "05")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4','5','6','7','8'");}
				if ( timeStr.Substring(4) == "06")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4','5','6','7','8','9'");}
				if ( timeStr.Substring(4) == "07")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4','5','6','7','8','9','10'");}
				if ( timeStr.Substring(4) == "08")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4','5','6','7','8','9','10','11'");}
				if ( timeStr.Substring(4) == "09")
				{stringforRegionalCol18 = stringforRegionalCol18.Replace("$COLNUMBER$","'1','2','3','4','5','6','7','8','9','10','11','12'");}
			}


			DataSet dsforRegionalcol18 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, stringforRegionalCol18);

			for ( int i=0; i < dsforRegionalcol18.Tables[0].Rows.Count; i++)
			{
				if ( Convert.ToInt64(dsforRegionalcol18.Tables[0].Rows[i][0])!= 0)
				{
					notnull++;
				}		
			
				col18val[i]=col18val[i] +  Convert.ToInt32(dsforRegionalcol18.Tables[0].Rows[i][0]);
				sheet.Cells[56+i,5].Value = col18val[i];
				sumforRegionalcol18 = sumforRegionalcol18 + Convert.ToDouble(col18val[i]);
			}
			sheet.Cells[68,5].Value = sumforRegionalcol18;
			sheet.Cells[69,5].Value = (sumforRegionalcol18/notnull);
			sumforRegionalcol18=0.0;
			notnull=0;
		}	
	
		// COL 19 FOR US TOTAL STATE AGENCIES AND US TOTAL ITO
		private void BindData_USCol19(SAWorksheet sheet)
		{
			
/*	MAmara, CER 1617. the following query is not used.	
			string US_maxcymonth =" select ww1.regionid, ww2.maxoncymonth, ww2.agencyid, ww2.stateid from tstate ww1,  " +
				" (select qq1.stateid, qq2.maxoncymonth, qq2.agencyid from tAgency qq1,  " +
				" (select max(fc2.oncymonth) maxoncymonth, fc1.agencyid from Tsubmission798 fc2, " +
				" (select max(forcymonth) forcymonth, agencyid from Tsubmission798 where agencyid in  " +
				" (SELECT AGENCYID FROM  " +
				" TAgency_Program_FormWhen WHERE FormId = '798' AND " + CYMonthEnd + " BETWEEN CYMonthStart AND CYMonthEnd) " +
				" and statusid ='p' and forcymonth " +
				" between " + CYMonthStart + " and " + CYMonthEnd + " group by agencyid) fc1 where fc2.forcymonth =fc1.forcymonth " +
				" and fc1.agencyid = fc2.agencyid " +
				" group by fc1.agencyid) qq2 where qq1.agencyid = qq2.agencyid) ww2 where ww1.stateid = ww2.stateid " +
				" order by maxoncymonth desc";


			DataSet dsUS_maxcymonth = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,US_maxcymonth);
			
	
			DataSet ds_ds3 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,DeAccRowDataUS(dsUS_maxcymonth.Tables[0].Rows[0][1].ToString()));//tmpStr[i],21));//dsUS_maxcymonth.Tables[0].Rows[0][1].ToString())
				
			Debug.WriteLine(dsUS_maxcymonth.Tables[0].Rows[0][1].ToString());

			
			if(US_nonITO>0) // When US SA
			{
				string maxquery=" select distinct Max(ForCYMonth) AS ForCYMonth " + 
					" FROM TSubmission798 " +
					" Where AgencyId  NOT LIKE '__990%' AND ForCYMonth BETWEEN " + CYMonthStart+" AND " + CYMonthEnd +
					" AND STATUSID='P' GROUP BY AgencyId ORDER BY ForCYMonth desc";

				dsmaxquery = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, maxquery);
			}
			if(US_ITO>0) // When US ITO
			{
				string maxquery=" select distinct Max(ForCYMonth) AS ForCYMonth " + 
					" FROM TSubmission798 " +
					" Where AgencyId  LIKE '__990%' AND ForCYMonth BETWEEN " + CYMonthStart+" AND " + CYMonthEnd +
					" AND STATUSID='P' GROUP BY AgencyId ORDER BY ForCYMonth desc ";

				dsmaxquery = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, maxquery);
			}
			GetMonthList(dsmaxquery.Tables[0].Rows[0][0].ToString());
			
	  for ( int i =0; i<ds_ds3.Tables[0].Rows.Count; i++)

			{
				Debug.WriteLine(ds_ds3.Tables[0].Rows.Count);

				decimal no3;
				if( ((decimal)ds_ds3.Tables[0].Rows.Count!=0))
					no3 = (decimal) ds_ds3.Tables[0].Rows[i][0];
				else
					no3 = 0;
				if(i!=month_Count-1)
				{
					decimal no4;
					if( (decimal)ds_ds3.Tables[0].Rows.Count!=0)
						no4 = (decimal) ds_ds3.Tables[0].Rows[i+1][0];
					else
						no4 = 0;
					if(no3-no4!=0)
					{								
						b[i] = b[i] + no3-no4;
						sheet.Cells[55+month_Count-i,6].Value = b[i];
						sumforcol19 = sumforcol19 + Convert.ToDouble(sheet.Cells[55+month_Count-i,6].Value);
						
					}
					
				}
				else
					if(no3!=0)
				{

					b[i] = b[i] + no3;				
					sheet.Cells[55+month_Count-i,6].Value = b[i];
					sumforcol19 = sumforcol19 + Convert.ToDouble(sheet.Cells[55+month_Count-i,6].Value);					
				}
			}
			//}
			sheet.Cells[68,6].Value = sumforcol19;
			sheet.Cells[69,6].Value = sumforcol19/month_Count;
			sumforcol19=0.0;	
			
	*/	

			//Comment the whole function above
			//Code below added on 23 March after talking to Celia that col19 should come from s2 Preload
			if (US >0)
			{
				string ussaito_col19;

				/*
			  * NSA Expenditures (Blend)( Line 26 Net Federal Outlays & Uniq during and after FY2010) elementID:48549
			  * NSA Expenditures (Blend)( Line 26 Net Federal Outlays & Uniq before FY2010) elementID:48549 (DeAcc elementID) 			  
			  */
                /*
				if (Convert.ToInt32(CYMonthEnd)<200910)
				{
					ussaito_col19= "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48549') " +
						" and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
						" group by cymonth order by cymonth";
				}
				else 
				{
					ussaito_col19= "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48149') " +
						" and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
						" group by cymonth order by cymonth";
				}
                */

                ussaito_col19 = "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48549') " +
                        " and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
                        " group by cymonth order by cymonth";

				DataSet ds_ussaito_col19 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,ussaito_col19);

				DataView dv_ussaito_col19 = ds_ussaito_col19.Tables[0].DefaultView;
				foreach (DataRowView  row in dv_ussaito_col19)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
							// col19: US Total
						case "10": sheet.Cells[56,6].Value = Convert.ToDecimal(row[0].ToString());break;
						case "11": sheet.Cells[57,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[58,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[59,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[60,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[61,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[62,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[63,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[64,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[65,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[66,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[67,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					}
				}

				
			}//CLOSING US>0
			else if (US_nonITO>0)
			{

				string ussa_col19;
				

				/*
			  * NSA Expenditures (Blend)( Line 26 Net Federal Outlays & Uniq during and after FY2010) elementID:48549
			  * NSA Expenditures (Blend)( Line 26 Net Federal Outlays & Uniq before FY2010) elementID:48549 (DeAcc elementID) 			  
			  */
                /*
				if (Convert.ToInt32(CYMonthEnd)<200910)
				{
					ussa_col19= "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48549') " +
						" and agencyid not like '__990__' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
						" group by cymonth order by cymonth";
				}
				else 
				{
					ussa_col19= "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48149') " +
						" and agencyid not like '__990__' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
						" group by cymonth order by cymonth";
				}
                */

                ussa_col19 = "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48549') " +
                        " and agencyid not like '__990__' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
                        " group by cymonth order by cymonth";
				DataSet ds_ussa_col19 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,ussa_col19);

				DataView dv_ussa_col19 = ds_ussa_col19.Tables[0].DefaultView;
				foreach (DataRowView  row in dv_ussa_col19)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
							// col19: US Total
						case "10": sheet.Cells[56,6].Value = Convert.ToDecimal(row[0].ToString());break;
						case "11": sheet.Cells[57,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[58,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[59,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[60,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[61,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[62,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[63,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[64,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[65,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[66,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[67,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					}
				}


			}// CLOSING else if (US_nonITO>0)
			else if (US_ITO>0)
			{
				string usito_col19;
				/*
			  * NSA Expenditures (Blend)( Line 26 Net Federal Outlays & Uniq during and after FY2010) elementID:48549
			  * NSA Expenditures (Blend)( Line 26 Net Federal Outlays & Uniq before FY2010) elementID:48549 (DeAcc elementID) 			  
			  */
                //if (Convert.ToInt32(CYMonthEnd)<200910)
                //{
                //    usito_col19= "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48549') " +
                //        " and agencyid like '__990__' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
                //        " group by cymonth order by cymonth";
                //}
                //else 
                //{
                //    usito_col19= "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48149') " +
                //        " and agencyid like '__990__' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
                //        " group by cymonth order by cymonth";
                //}

                usito_col19= "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48549') " +
                       " and agencyid like '__990__' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
                        " group by cymonth order by cymonth";

				DataSet ds_usito_col19 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,usito_col19);

				DataView dv_usito_col19 = ds_usito_col19.Tables[0].DefaultView;
				foreach (DataRowView  row in dv_usito_col19)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
							// col19: US Total
						case "10": sheet.Cells[56,6].Value = Convert.ToDecimal(row[0].ToString());break;
						case "11": sheet.Cells[57,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[58,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[59,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[60,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[61,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[62,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[63,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[64,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[65,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[66,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[67,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					}
				}


			}// CLOSING else if (US_ITO>0)
//			if (timeStr.Length ==4 )
//			{
//				count_month = 12;
//				sheet.Cells[68,6].Formula = "=sum(F56:F67)";
//				sheet.Cells[69,6].Formula = "=F68/12";
//			}
//
//			if (timeStr.Length ==6 )
//			{
//				if ( timeStr.Substring(4) == "10")
//				{ 
//					sheet.Cells[68,6].Formula = "=F56";
//					sheet.Cells[69,6].Formula = "=F68/1";
//				}
//				if ( timeStr.Substring(4) == "11")
//				{ 				
//					sheet.Cells[68,6].Formula = "=sum(F56:F57)";
//					sheet.Cells[69,6].Formula = "=F68/2";
//				}
//				if ( timeStr.Substring(4) == "12")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F58)";
//					sheet.Cells[69,6].Formula = "=F68/3";//kavitha changed E to F to fix col 19 mean value
//				}
//				if ( timeStr.Substring(4) == "01")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F59)";
//					sheet.Cells[69,6].Formula = "=F68/4";
//				}
//				if ( timeStr.Substring(4) == "02")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F60)";
//					sheet.Cells[69,6].Formula = "=F68/5";
//				}
//				if ( timeStr.Substring(4) == "03")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F61)";
//					sheet.Cells[69,6].Formula = "=F68/6";
//				}
//				if ( timeStr.Substring(4) == "04")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F62)";
//					sheet.Cells[69,6].Formula = "=F68/7";
//				}
//				if ( timeStr.Substring(4) == "05")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F63)";
//					sheet.Cells[69,6].Formula = "=F68/8";
//				}
//				if ( timeStr.Substring(4) == "06")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F64)";
//					sheet.Cells[69,6].Formula = "=F68/9";
//				}
//				if ( timeStr.Substring(4) == "07")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F65)";
//					sheet.Cells[69,6].Formula = "=F68/10";
//				}
//				if ( timeStr.Substring(4) == "08")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F66)";
//					sheet.Cells[69,6].Formula = "=F68/11";
//				}
//				if ( timeStr.Substring(4) == "09")
//				{ 
//					sheet.Cells[68,6].Formula = "=sum(F56:F67)";
//					sheet.Cells[69,6].Formula = "=F68/12";
//				}
//				
//			}
			int k=0;
			for(int i=56;i<68;i++)
			{
				if (sheet.Cells[i,6]!=null)
				{
					if(sheet.Cells[i,6].Value.ToString().Length>0)
					{
						k=k+1;
					}
				}
			}
			if(k>0)
			{
				sheet.Cells[68,6].Formula = "=sum(F56:F67)";				
				if(k==1)
				{
					sheet.Cells[69,6].Formula = "=F68/1";
				}
				else if(k==2)
				{
					sheet.Cells[69,6].Formula = "=F68/2";
				}
				else if(k==3)
				{
					sheet.Cells[69,6].Formula = "=F68/3";
				}
				else if(k==4)
				{
					sheet.Cells[69,6].Formula = "=F68/4";
				}
				else if(k==5)
				{
					sheet.Cells[69,6].Formula = "=F68/5";
				}
				else if(k==6)
				{
					sheet.Cells[69,6].Formula = "=F68/6";
				}
				else if(k==7)
				{
					sheet.Cells[69,6].Formula = "=F68/7";
				}
				else if(k==8)
				{
					sheet.Cells[69,6].Formula = "=F68/8";
				}
				else if(k==9)
				{
					sheet.Cells[69,6].Formula = "=F68/9";
				}
				else if(k==10)
				{
					sheet.Cells[69,6].Formula = "=F68/10";
				}
				else if(k==11)
				{
					sheet.Cells[69,6].Formula = "=F68/11";
				}
				else if(k==12)
				{
					sheet.Cells[69,6].Formula = "=F68/12";
				}
			}	
				











			
		}// close of functions



		//		// Col19 Regional sheet
		private void BindDataforRegionalCol19(SAWorksheet sheet, string A_ID)
		{
			string active_agency = A_ID;

			//EndMonth added on 21 March
			if (timeStr.Length == 6)
			{
				EndMonth = timeStr;
			}
			else {EndMonth = CYMonthEnd;}
		
			//commented on 22nd March
			/*
			string find_maxcymonth_Region= " select max(forcymonth) maxforcymonth from Tsubmission798 where "+
						" agencyid = '" + A_ID +"'" + 
				" and statusid = 'p' and forcymonth  between " + CYMonthStart + " and " + EndMonth;
			DataSet ds_find_maxcymonth_Region = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,find_maxcymonth_Region);
			*/
			//added on 22nd March
			string find_maxcymonth_Region="	select max(forcymonth) maxforcymonth from Tsubmissionestimate where  " +
				" formid='798' and forcymonth  between '" + CYMonthStart + "' and '" +CYMonthEnd +"'";

			DataSet ds_find_maxcymonth_Region = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,find_maxcymonth_Region);

			if ( ds_find_maxcymonth_Region.Tables[0].Rows[0][0].ToString() != "")
			{		
				GetMonthList(ds_find_maxcymonth_Region.Tables[0].Rows[0][0].ToString());
			}

			//GetMonthList();
			//for (int i =0; i<month_Count;i++)
			//{
				
			//tempp1 = tmpStr[i];
			DataSet ds_ds1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,DeAccRowData(active_agency));// ,tmpStr[i],21));
			for ( int i =0; i<ds_ds1.Tables[0].Rows.Count; i++)
			{


				//			if (region_counter==1)
				//			{
				//				firstmonthcount = month_Count;
			

				
				decimal no1;
				if( (decimal)ds_ds1.Tables[0].Rows.Count!=0)
					no1 = (decimal) ds_ds1.Tables[0].Rows[i][0];
				else
					no1 = 0;
				if(i!=month_Count-1)
				{
					decimal no2;
					//tempp2=tmpStr[i+1];
					//DataSet ds_ds2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,DeAccRowData(active_agency ,tmpStr[i+1],21));
					if( (decimal)ds_ds1.Tables[0].Rows.Count!=0)
						no2 = (decimal) ds_ds1.Tables[0].Rows[i+1][0];
					else
						no2 = 0;
					if(no1-no2!=0)
					{								
						a[i] = a[i] + no1-no2;
						sheet.Cells[55+month_Count-i,6].Value = a[i];
						sumforcol19 = sumforcol19 + Convert.ToDouble(sheet.Cells[55+month_Count-i,6].Value);
						
					}
					
				}
				else
					if(no1!=0)
				{

					a[i] = a[i] + no1;				
					sheet.Cells[55+month_Count-i,6].Value = a[i];
					sumforcol19 = sumforcol19 + Convert.ToDouble(sheet.Cells[55+month_Count-i,6].Value);					
				}






				//			}// closing if region_counter==1
				//			else
				//			{
				//				if ( firstmonthcount > month_Count)
				//				{
				//					decimal no1;
				//					if( (decimal)ds_ds1.Tables[0].Rows.Count!=0)
				//						no1 = (decimal) ds_ds1.Tables[0].Rows[i][0];
				//					else
				//						no1 = 0;
				//					if(i!=month_Count-1)
				//					{
				//						decimal no2;
				//						//tempp2=tmpStr[i+1];
				//						//DataSet ds_ds2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,DeAccRowData(active_agency ,tmpStr[i+1],21));
				//						if( (decimal)ds_ds1.Tables[0].Rows.Count!=0)
				//							no2 = (decimal) ds_ds1.Tables[0].Rows[i+1][0];
				//						else
				//							no2 = 0;
				//						if(no1-no2!=0)
				//						{								
				//							a[i] = a[i+1] + no1-no2;
				//							sheet.Cells[55+month_Count-i,6].Value = a[i];
				//							sumforcol19 = sumforcol19 + Convert.ToDouble(sheet.Cells[55+month_Count-i,6].Value);
				//						
				//						}
				//					
				//					}
				//					else
				//						if(no1!=0)
				//					{
				//
				//						a[i] = a[i+1] + no1;				
				//						sheet.Cells[55+month_Count-i,6].Value = a[i];
				//						sumforcol19 = sumforcol19 + Convert.ToDouble(sheet.Cells[55+month_Count-i,6].Value);					
				//					}
				//
				//
				//
				//
				//				
				//				}// closing firstmonthcount > month_Count
				//			
				//			}//closing else












			}
			//}
			sheet.Cells[68,6].Value = sumforcol19;
			sheet.Cells[69,6].Value = sumforcol19/month_Count;
			sumforcol19=0.0;			
		}


		//For Indian Tribes
		private void ITOstate ( DataSet complete_ds, string sheet_name,string check_location)
		{
			DataTable ITO_dt =  complete_ds.Tables[0];
			string ITOagencyId;
			for (int i=0; i< ITO_dt.Rows.Count; i++)
			{
				ITOagencyId = ITO_dt.Rows[i][1].ToString();
				if (ITOagencyId.Substring(2,3)== "990")
				{
					if(!ITOArray.Contains(ITOagencyId))
						ITOArray.Add(ITOagencyId);
				}
			}
			for ( int i=0; i < ITOArray.Count; i++ )
			{
				worksheetCount++;
				sheet = createOneSheet();
				

				sheet.ShowGridlines = 0;
				sheet.Name = ITOArray[i].ToString();
				complete_ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + ITOArray[i].ToString() + "'";
				DataView ITOdv = complete_ds.Tables[0].DefaultView;
				BindData(ITOdv,sheet,ITOArray[i].ToString(),Convert.ToInt32(check_location));
				
			}
			ITOArray.Clear();

		}

		// FOR Non Indian Tribes SAs
		private void nonITOstate ( DataSet completeds, string sheet_name,string check_location)
		{
			
			DataTable dt =  completeds.Tables[0];
			string nonITOagencyId;
            string nonITOagencyIdArray =null;
			for (int i=0; i< dt.Rows.Count; i++)
			{
				nonITOagencyId = dt.Rows[i][1].ToString();
				if (nonITOagencyId.Substring(2,3)!= "990")
				{
                    if (!nonITOArray.Contains(nonITOagencyId))
                    {
                        nonITOArray.Add(nonITOagencyId);
                        nonITOagencyIdArray += "'" + nonITOagencyId + "'" + ",";
                    }
				}
			}
            if (nonITOArray.Count > 1)
            {
                string AgencyIdSort = "Select distinct AgencyId, CYMonthStart from TAgency_Program_FormWhen where formid = '798' and agencyid in (" + nonITOagencyIdArray.Substring(0, nonITOagencyIdArray.Length - 1) + ") order by CYMonthStart";
                DataSet AgencyIdArraySort = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, AgencyIdSort);
                nonITOArray.Clear();
                for (int i=0; i< AgencyIdArraySort.Tables[0].Rows.Count; i++)
                    nonITOArray.Add(AgencyIdArraySort.Tables[0].Rows[i][0].ToString());
            }
			for ( int i=0; i < nonITOArray.Count; i++ )
			{
				
				worksheetCount++;
				newsheet = createOneSheet();


                if (nonITOArray.Count > 1)
                    //newsheet.Name = nonITOArray[i].ToString();
                    newsheet.Name = sheet_name + '(' + (i+1) + ')';
                else
                    newsheet.Name = sheet_name;
				newsheet.ShowGridlines = 0;
                
				completeds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + nonITOArray[i].ToString() + "'";
				DataView dv = completeds.Tables[0].DefaultView;
				BindData(dv,newsheet,nonITOArray[i].ToString(),Convert.ToInt32(check_location));
				//nonITOArray.Clear();
			}
            nonITOArray.Clear();
		}

		private void BindData ( DataView dv, SAWorksheet sheet, string agency_Id_passed,int location_checking)
		{
			//			int col15Total=0;
			//			int col16Total=0;
			//			int col17Total=0;
			//			
			//			int notnullcol15=0;
			//			int notnullcol16=0;
			//			int notnullcol17=0;

			string Agency_Passed = agency_Id_passed;
			
			// Displaying Agency Name 
			if(Convert.ToInt32(location_checking) > 0 && Convert.ToInt32(location_checking) < 80)
			{
				string AgencyDisplay = "Select * from TAgency where agencyid='"+Agency_Passed+"'";
				DataSet dsAgencyDisplay = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, AgencyDisplay);
				sheet.Cells[3,1].Value = "AGENCY : "+dsAgencyDisplay.Tables[0].Rows[0][5];
				sheet.Cells[50,1].Value = "AGENCY : "+dsAgencyDisplay.Tables[0].Rows[0][5];
				sheet.Cells[96,1].Value = "AGENCY : "+dsAgencyDisplay.Tables[0].Rows[0][5];
			}



			//Displaying LOC
			if(Convert.ToInt32(location_checking) > 0 && Convert.ToInt32(location_checking) < 80)
			{
				string LOCDisplay = "Select * from dbo.TLetterOfCredit where "+
					"agencyid='"+ Agency_Passed +"' and ProgramId='WIC' and " + CYMonthEnd +" between "+
					"CYMonthStart and CYMonthEnd";
				DataSet dsLOCDisplay = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, LOCDisplay);
				if(dsLOCDisplay.Tables[0].Rows.Count!=0)
				{
					sheet.Cells[4,1].Value = "LOC : " + dsLOCDisplay.Tables[0].Rows[0][3]+"    " + "ID CODE :"+Agency_Passed;
					sheet.Cells[51,1].Value = "LOC : " + dsLOCDisplay.Tables[0].Rows[0][3]+"    " + "ID CODE :"+Agency_Passed;
					sheet.Cells[97,1].Value = "LOC : " + dsLOCDisplay.Tables[0].Rows[0][3]+"    " + "ID CODE :"+Agency_Passed;
				}
                else
                {
                    //CR 2333 - Ignore LOC.
                    sheet.Cells[4, 1].Value = sheet.Cells[51, 1].Value = sheet.Cells[97, 1].Value = "LOC : " + "    " + "ID CODE :" + Agency_Passed;
                }
			}

		

			if(Convert.ToInt32(CYMonthEnd)<200910)
			{	
				//Displaying Header Information
				sheet.Cells[3,4].Value = "FOR REPORT YEAR/MONTH : "+reportYear.ToString() +"  "+ MonthAbbr;
				sheet.Cells[4,4].Value = FYHeader;
				sheet.Cells[50,4].Value = "FOR REPORT YEAR/MONTH : "+reportYear.ToString() +"  "+ MonthAbbr;
				sheet.Cells[51,4].Value = FYHeader;
				sheet.Cells[96,4].Value = "FOR REPORT YEAR/MONTH : "+reportYear.ToString() +"  "+ MonthAbbr;
				sheet.Cells[97,4].Value = FYHeader;

				//Displaying Date and Time
				sheet.Cells[1,9].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,9].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				sheet.Cells[48,9].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[49,9].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				sheet.Cells[94,9].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[95,9].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
			}
			else
			{	//Displaying Header Information
				sheet.Cells[3,5].Value = "FOR REPORT YEAR/MONTH : "+reportYear.ToString() +"  "+ MonthAbbr;
				sheet.Cells[4,5].Value = FYHeader;
				sheet.Cells[50,5].Value = "FOR REPORT YEAR/MONTH : "+reportYear.ToString() +"  "+ MonthAbbr;
				sheet.Cells[51,5].Value = FYHeader;
				sheet.Cells[96,5].Value = "FOR REPORT YEAR/MONTH : "+reportYear.ToString() +"  "+ MonthAbbr;
				sheet.Cells[97,5].Value = FYHeader;
				
				//Displaying Date and Time
				sheet.Cells[1,11].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,11].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				sheet.Cells[48,11].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[49,11].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
				sheet.Cells[94,11].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[95,11].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
			}
			//commented on 23rd March after talking to Celia that all these columns should come from S2 Preload
		

			//added on 23rd after talking to celia that all these columns should come from S2 Preload

           /* 
			* Women Pregnant (15a)  elementID : 48028 
			* Women Breastfeeding(15b before FY2010)  elementID: 48030
			* Women Fully BreastFeeding (15b during and after FY2010) elementID: 48132
			* Women Partially Breastfeeding (15c during and after FY2010) elementID: 48134
			* Women Postpartum (15d during and after FY2010 and 15c before FY2010) elementID: 48032
			* Total Women (15e during and after FY2010 and 15d before FY2010) elementID: 48034
			* Infants Fully Breastfed (16a during and after FY2010) elementID: 48136
			* Infants Partially Breastfed(16b during and after FY2010) elementID:48138
			* Infants Fully Formula-Fed (16c during and after FY2010) elementID:48140 
			* Total Infants (16d during and after FY2010 and 16 before FY2010) elementID:48036
			* Children (17 before, during and after FY2010) elementID: 48038
			* Total (18 before, during and after FY2010) elementID: 48023
			* Adjusted Gross Obligations(line 1) elementID: 480001. In here, we will get 12 months values 
			* Estimated Rebates(line 2) elementID: 48003. In here, we will get 12 months values
			* Net Federal Obligations (line 3) elementID: 48005. 
			* Month Close Out(Y/N)(line 13) elementID:48025             
			*/
			statesql =" Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48028') " +
				" and agencyid = '"+ agency_Id_passed+ "'  and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate order by cymonth " +
				"Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48030') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate order by cymonth " +
				"Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48132') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate order by cymonth " +
				"Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48134') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate order by cymonth " +
				"Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48032') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate order by cymonth " +
				"Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48034') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate order by cymonth " +
				"Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48136') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate order by cymonth " +
				"Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48138') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate order by cymonth " +
				"Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48140') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate order by cymonth " +
				" Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48036') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate order by cymonth " +
				"Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48038') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate order by cymonth " +
				" Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48023') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate order by cymonth " +
				" Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48001') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate order by cymonth " +
				" Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48003') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate order by cymonth " +
				" Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48005') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + FYCYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate order by cymonth " +
				" Select sum(cellvalue),cymonth,IsSystemEstimate,IsUserEstimate from S1..TMeasure048 where ElementId in ('48025') " +
				" and agencyid = '"+ agency_Id_passed+ "' and cymonth  between " + CYMonthStart + " and  " + CYMonthEnd +
				" group by cymonth,IsSystemEstimate,IsUserEstimate order by cymonth " ;

			

			DataSet dsstatesql = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, statesql);
			
			//Women Pregnant
			DataView dvstatesql_col1 = dsstatesql.Tables[0].DefaultView;
			

			/*	Debug.WriteLine(dsstatesql.Tables.Count);
				for(int i=0; i<dsstatesql.Tables.Count; i++)
				{
					Debug.WriteLine(dsstatesql.Tables[i].Rows.Count);

					foreach (DataRowView  row in dsstatesql.Tables[i].DefaultView)
					{
						Debug.WriteLine(row[0].ToString());
					}
				
				}*/

		

			if(dsstatesql.Tables[0].Rows.Count!=0)
			{
				foreach (DataRowView  row in dvstatesql_col1)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
						case "10": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1 ){sheet.Cells[9,1].Value = "OCT *";sheet.Cells[28,1].Value = "OCT *";}
								   else{sheet.Cells[9,1].Value = "OCT ";sheet.Cells[28,1].Value = "OCT ";}
							sheet.Cells[9,2].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1 ){sheet.Cells[10,1].Value = "NOV *";sheet.Cells[29,1].Value = "NOV *";}
								   else{sheet.Cells[10,1].Value = "NOV ";sheet.Cells[29,1].Value = "NOV ";}
							sheet.Cells[10,2].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[11,1].Value = "DEC *";sheet.Cells[30,1].Value = "DEC *";}
								   else{sheet.Cells[11,1].Value = "DEC ";sheet.Cells[30,1].Value = "DEC ";}
							sheet.Cells[11,2].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[12,1].Value = "JAN *";sheet.Cells[31,1].Value = "JAN *";}
								   else{sheet.Cells[12,1].Value = "JAN ";sheet.Cells[31,1].Value = "JAN ";}
							sheet.Cells[12,2].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[13,1].Value = "FEB *";sheet.Cells[32,1].Value = "FEB*";}
								   else{sheet.Cells[13,1].Value = "FEB ";sheet.Cells[32,1].Value = "FEB";}
							sheet.Cells[13,2].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[14,1].Value = "MAR *";sheet.Cells[33,1].Value = "MAR*";}
								   else{sheet.Cells[14,1].Value = "MAR ";sheet.Cells[33,1].Value = "MAR";}
							sheet.Cells[14,2].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[15,1].Value = "APR *";sheet.Cells[34,1].Value = "APR *";}
								   else{sheet.Cells[15,1].Value = "APR ";sheet.Cells[34,1].Value = "APR ";}
							sheet.Cells[15,2].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": if(Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[16,1].Value = "MAY *";sheet.Cells[35,1].Value = "MAY *";}
								   else{sheet.Cells[16,1].Value = "MAY ";sheet.Cells[35,1].Value = "MAY ";}
							sheet.Cells[16,2].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[17,1].Value = "JUN *";sheet.Cells[36,1].Value = "JUN *";}
								   else{sheet.Cells[17,1].Value = "JUN ";sheet.Cells[36,1].Value = "JUN ";}
							sheet.Cells[17,2].Value = Convert.ToDecimal(row[0].ToString());break;
						case "07": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[18,1].Value = "JUL *" ;sheet.Cells[37,1].Value = "JUL *";}
								   else{sheet.Cells[18,1].Value = "JUL " ;sheet.Cells[37,1].Value = "JUL ";}
							sheet.Cells[18,2].Value = Convert.ToDecimal(row[0].ToString());break;
						case "08": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[19,1].Value = "AUG *";sheet.Cells[38,1].Value = "AUG *";}
								   else{sheet.Cells[19,1].Value = "AUG ";sheet.Cells[38,1].Value = "AUG ";}
							sheet.Cells[19,2].Value = Convert.ToDecimal(row[0].ToString());break;
						case "09": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[20,1].Value = "SEP *";sheet.Cells[39,1].Value = "SEP *";}
								   else{sheet.Cells[20,1].Value = "SEP ";sheet.Cells[39,1].Value = "SEP ";}
							sheet.Cells[20,2].Value = Convert.ToDecimal(row[0].ToString());break;

					}
				}
			}
			//MAmara CER1617
			if(Convert.ToInt32(month_cy)<200910)
			{
				//Women BreastFeeding
				DataView dvsa_us_col2 = dsstatesql.Tables[1].DefaultView;
				foreach (DataRowView  row in dvsa_us_col2)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
                        case "10": sheet.Cells[9, 3].Value = Convert.ToDecimal(row[0].ToString()); break;
                        case "11": sheet.Cells[10, 3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,3].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}

				//Women BreastPostPartum
				DataView dvsa_us_col3 = dsstatesql.Tables[4].DefaultView;
				foreach (DataRowView  row in dvsa_us_col3)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
                        case "10": sheet.Cells[9, 4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,4].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				//Total Women
				DataView dvsa_us_col4 = dsstatesql.Tables[5].DefaultView;
				foreach (DataRowView  row in dvsa_us_col4)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
						case "10": sheet.Cells[9,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,5].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				//Infants
				DataView dvsa_us_col5 = dsstatesql.Tables[9].DefaultView;
				foreach (DataRowView  row in dvsa_us_col5)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
						case "10": sheet.Cells[9,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,6].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				//Children
				DataView dvsa_us_col6 = dsstatesql.Tables[10].DefaultView;
				foreach (DataRowView  row in dvsa_us_col6)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
						case "10": sheet.Cells[9,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,7].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}

			
			}

			else
			{
				//Women fully BreastFeeding
				DataView dvsa_us_col2 = dsstatesql.Tables[2].DefaultView;
				foreach (DataRowView  row in dvsa_us_col2)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
                        case "10": sheet.Cells[9, 3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,3].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				
				
				//Women Partially Breastfeading
				DataView dvsa_us_col3 = dsstatesql.Tables[3].DefaultView;
				foreach (DataRowView  row in dvsa_us_col3)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
						case "10": sheet.Cells[9,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,4].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				//BreastPostPartum
				DataView dvsa_us_col4 = dsstatesql.Tables[4].DefaultView;
				foreach (DataRowView  row in dvsa_us_col4)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
						case "10": sheet.Cells[9,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,5].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,5].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				//Total Women
				DataView dvsa_us_col5 = dsstatesql.Tables[5].DefaultView;
				foreach (DataRowView  row in dvsa_us_col5)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
						case "10": sheet.Cells[9,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,6].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,6].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				//Infants fully breasfeading
				DataView dvsa_us_col6 = dsstatesql.Tables[6].DefaultView;
				foreach (DataRowView  row in dvsa_us_col6)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
						case "10": sheet.Cells[9,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,7].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,7].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				//Infants partially breasfeading
				DataView dvsa_us_col72 = dsstatesql.Tables[7].DefaultView;
				foreach (DataRowView  row in dvsa_us_col72)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
						case "10": sheet.Cells[9,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,8].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,8].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
				
				//Infants fully formula
				DataView dvsa_us_col82 = dsstatesql.Tables[8].DefaultView;
				foreach (DataRowView  row in dvsa_us_col82)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
						case "10": sheet.Cells[9,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,9].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}


				//Total Infants
				DataView dvsa_us_col92 = dsstatesql.Tables[9].DefaultView;
				foreach (DataRowView  row in dvsa_us_col92)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
						case "10": sheet.Cells[9,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,10].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,10].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}

				//Children
				DataView dvsa_us_col102 = dsstatesql.Tables[10].DefaultView;
				foreach (DataRowView  row in dvsa_us_col102)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
						case "10": sheet.Cells[9,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[10,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[11,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[12,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[13,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[14,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[15,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[16,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[17,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[18,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[19,11].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[20,11].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}

				
			}
			//Net Federal Outlays col38 (also coming from s2 Preload)
			DataView dvstatesql_col7 = dsstatesql.Tables[11].DefaultView;
			if(dsstatesql.Tables[11].Rows.Count!=0)
			{
				foreach (DataRowView  row in dvstatesql_col7)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
						case "10": sheet.Cells[120,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[121,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[122,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[123,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[124,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[125,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[126,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[127,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[128,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[129,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[130,9].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[131,9].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
			}
			//Adjusted Gross Food Oblig col15 (also coming from s2 Preload)
			DataView dvstatesql_col8 = dsstatesql.Tables[12].DefaultView;
			if(dsstatesql.Tables[12].Rows.Count!=0)
			{
				foreach (DataRowView  row in dvstatesql_col8)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
						case "10": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[56,1].Value = "OCT *";sheet.Cells[74,1].Value = "OCT *";}
								   else{sheet.Cells[56,1].Value = "OCT";sheet.Cells[74,1].Value = "OCT";}
							sheet.Cells[56,2].Value = Convert.ToDecimal(row[0].ToString());break;
						case "11": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[57,1].Value = "NOV *";sheet.Cells[75,1].Value = "NOV *";}
								   else{sheet.Cells[57,1].Value = "NOV ";sheet.Cells[75,1].Value = "NOV ";}
							sheet.Cells[57,2].Value = Convert.ToDecimal(row[0].ToString());break;
						case "12": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[58,1].Value = "DEC *";sheet.Cells[76,1].Value = "DEC *";}
								   else{sheet.Cells[58,1].Value = "DEC ";sheet.Cells[76,1].Value = "DEC ";}
							sheet.Cells[58,2].Value = Convert.ToDecimal(row[0].ToString());break;
						case "01": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[59,1].Value = "JAN *";sheet.Cells[77,1].Value = "JAN *";}
								   else{sheet.Cells[59,1].Value = "JAN ";sheet.Cells[77,1].Value = "JAN ";}
							sheet.Cells[59,2].Value = Convert.ToDecimal(row[0].ToString());break;
						case "02": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[60,1].Value = "FEB *";sheet.Cells[78,1].Value = "FEB *";}
								   else{sheet.Cells[60,1].Value = "FEB ";sheet.Cells[78,1].Value = "FEB ";}
							sheet.Cells[60,2].Value = Convert.ToDecimal(row[0].ToString());break;
						case "03": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[61,1].Value = "MAR *";sheet.Cells[79,1].Value = "MAR *";}
								   else{sheet.Cells[61,1].Value = "MAR ";sheet.Cells[79,1].Value = "MAR ";}
							sheet.Cells[61,2].Value = Convert.ToDecimal(row[0].ToString());break;
						case "04": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[62,1].Value = "APR *";sheet.Cells[80,1].Value = "APR *";}
								   else{sheet.Cells[62,1].Value = "APR ";sheet.Cells[80,1].Value = "APR ";}
							sheet.Cells[62,2].Value = Convert.ToDecimal(row[0].ToString());break;
						case "05": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[63,1].Value = "MAY *";sheet.Cells[81,1].Value = "MAY *";}
								   else{sheet.Cells[63,1].Value = "MAY ";sheet.Cells[81,1].Value = "MAY ";}
							sheet.Cells[63,2].Value = Convert.ToDecimal(row[0].ToString());break;
						case "06": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[64,1].Value = "JUN *";sheet.Cells[82,1].Value = "JUN *";}
								   else{sheet.Cells[64,1].Value = "JUN ";sheet.Cells[82,1].Value = "JUN ";}
							sheet.Cells[64,2].Value = Convert.ToDecimal(row[0].ToString());break;
						case "07": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[65,1].Value = "JUL *";sheet.Cells[83,1].Value = "JUL *";}
								   else{sheet.Cells[65,1].Value = "JUL ";sheet.Cells[83,1].Value = "JUL ";}
							sheet.Cells[65,2].Value = Convert.ToDecimal(row[0].ToString());break;
						case "08": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[66,1].Value = "AUG *";sheet.Cells[84,1].Value = "AUG *";}
								   else{sheet.Cells[66,1].Value = "AUG ";sheet.Cells[84,1].Value = "AUG ";}
							sheet.Cells[66,2].Value = Convert.ToDecimal(row[0].ToString());break;
						case "09": if (Convert.ToInt32(row[2])==1 || Convert.ToInt32(row[3])==1){sheet.Cells[67,1].Value = "SEP *";sheet.Cells[85,1].Value = "SEP *";}
								   else{sheet.Cells[67,1].Value = "SEP ";sheet.Cells[85,1].Value = "SEP ";}
							sheet.Cells[67,2].Value = Convert.ToDecimal(row[0].ToString());break;

					}
				}
			}
			//Estimated Rebates col16 (also coming from s2 Preload)
			DataView dvstatesql_col9 = dsstatesql.Tables[13].DefaultView;
			if(dsstatesql.Tables[13].Rows.Count!=0)
			{
				foreach (DataRowView  row in dvstatesql_col9)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
						case "10": sheet.Cells[56,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[57,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[58,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[59,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[60,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[61,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[62,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[63,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[64,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[65,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[66,3].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[67,3].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
			}
			//Net Food Obligation col17 (also coming from s2 Preload)
			DataView dvstatesql_col10 = dsstatesql.Tables[14].DefaultView;
			if(dsstatesql.Tables[14].Rows.Count!=0)
			{
				foreach (DataRowView  row in dvstatesql_col10)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
						case "10": sheet.Cells[56,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "11": sheet.Cells[57,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "12": sheet.Cells[58,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "01": sheet.Cells[59,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "02": sheet.Cells[60,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "03": sheet.Cells[61,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "04": sheet.Cells[62,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "05": sheet.Cells[63,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "06": sheet.Cells[64,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "07": sheet.Cells[65,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "08": sheet.Cells[66,4].Value = Convert.ToDecimal(row[0].ToString()); break;
						case "09": sheet.Cells[67,4].Value = Convert.ToDecimal(row[0].ToString()); break;

					}
				}
			}
			

			//col21 y OR n (also coming from s2 Preload)
			DataView dvstatesql_col11 = dsstatesql.Tables[15].DefaultView;
			if(dsstatesql.Tables[15].Rows.Count!=0)
			{
				foreach (DataRowView  row in dvstatesql_col11)
				{
					month_cy = row[1].ToString();
					switch(month_cy.Substring(4).Trim())
					{
						case "10": if (Convert.ToInt64(row[0]) > 0 ){sheet.Cells[56,8].Value = "Y";}
								   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[56,8].Value = "N";}break;	
						case "11": if (Convert.ToInt64(row[0]) >0 ){sheet.Cells[57,8].Value = "Y";}
								   else if (Convert.ToInt64(row[0])<=0 ){sheet.Cells[57,8].Value = "N";}break;	
						case "12": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[58,8].Value = "Y";}
								   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[58,8].Value = "N";}break;	
						case "01": if (Convert.ToInt64(row[0])>0  ){sheet.Cells[59,8].Value = "Y";}
								   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[59,8].Value = "N";}break;	
						case "02": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[60,8].Value = "Y";}
								   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[60,8].Value = "N";}break;	
						case "03": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[61,8].Value = "Y";}
								   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[61,8].Value = "N";}break;	
						case "04": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[62,8].Value = "Y";}
								   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[62,8].Value = "N";}break;	
						case "05": if (Convert.ToInt64(row[0])>0){sheet.Cells[63,8].Value = "Y";}
								   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[63,8].Value = "N";}break;	
						case "06": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[64,8].Value = "Y";}
								   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[64,8].Value = "N";}break;	
						case "07": if (Convert.ToInt64(row[0])>0){sheet.Cells[65,8].Value = "Y";}
								   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[65,8].Value = "N";}break;	
						case "08": if (Convert.ToInt64(row[0])>0){sheet.Cells[66,8].Value = "Y";}
								   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[66,8].Value = "N";}break;	
						case "09": if (Convert.ToInt64(row[0])>0 ){sheet.Cells[67,8].Value = "Y";}
								   else if (Convert.ToInt64(row[0])<=0){sheet.Cells[67,8].Value = "N";}break;	

					}
				}
			}
			//CODE ADDED ON 22 March (Mean Calculation)
			if (timeStr.Length ==6 )
			{
				if ( timeStr.Substring(4) == "10")
				{ 				
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/1)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/1)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/1)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/1)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/1)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/1)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/1)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/1)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/1)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/1)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/1)";
					
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/1)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/1)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/1)";
				}
				if ( timeStr.Substring(4) == "11")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/2)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/2)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/2)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/2)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/2)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/2)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/2)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/2)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/2)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/2)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/2)";

//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/2)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/2)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/2)";
					
				}
				if ( timeStr.Substring(4) == "12")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/3)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/3)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/3)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/3)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/3)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/3)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/3)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/3)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/3)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/3)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/3)";
					
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/3)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/3)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/3)";
//					
				}
				if ( timeStr.Substring(4) == "01")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/4)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/4)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/4)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/4)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/4)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/4)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/4)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/4)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/4)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/4)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/4)";
					
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/4)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/4)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/4)";
					
					
				}
				if ( timeStr.Substring(4) == "02")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/5)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/5)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/5)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/5)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/5)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/5)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/5)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/5)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/5)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/5)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/5)";
				
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/5)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/5)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/5)";
					
				}
				if ( timeStr.Substring(4) == "03")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/6)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/6)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/6)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/6)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/6)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/6)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/6)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/6)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/6)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/6)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/6)";
				
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/6)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/6)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/6)";
				}
				if ( timeStr.Substring(4) == "04")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/7)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/7)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/7)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/7)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/7)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/7)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/7)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/7)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/7)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/7)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/7)";
				
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/7)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/7)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/7)";
					
				}
				if ( timeStr.Substring(4) == "05")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/8)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/8)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/8)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/8)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/8)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/8)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/8)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/8)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/8)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/8)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/8)";
				
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/8)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/8)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/8)";
				}
				if ( timeStr.Substring(4) == "06")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/9)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/9)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/9)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/9)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/9)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/9)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/9)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/9)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/9)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/9)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/9)";
				
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/9)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/9)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/9)";
					
				}
				if ( timeStr.Substring(4) == "07")
				{ 
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/10)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/10)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/10)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/10)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/10)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/10)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/10)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/10)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/10)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/10)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/10)";
				
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/10)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/10)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/10)";
					
				}
				if ( timeStr.Substring(4) == "08")
				{ 					
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/11)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/11)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/11)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/11)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/11)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/11)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/11)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/11)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/11)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/11)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/11)";
				
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/11)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/11)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/11)";
				}
				if ( timeStr.Substring(4) == "09")
				{ 					
					sheet.Cells[22,2].Formula = "=IF(B21=\"\",\"\",B21/12)";
					sheet.Cells[22,3].Formula = "=IF(C21=\"\",\"\",C21/12)";
					sheet.Cells[22,4].Formula = "=IF(D21=\"\",\"\",D21/12)";
					sheet.Cells[22,5].Formula = "=IF(E21=\"\",\"\",E21/12)";
					sheet.Cells[22,6].Formula = "=IF(F21=\"\",\"\",F21/12)";
					sheet.Cells[22,7].Formula = "=IF(G21=\"\",\"\",G21/12)";
					sheet.Cells[22,8].Formula = "=IF(H21=\"\",\"\",H21/12)";
					sheet.Cells[22,9].Formula = "=IF(I21=\"\",\"\",I21/12)";
					sheet.Cells[22,10].Formula = "=IF(J21=\"\",\"\",J21/12)";
					sheet.Cells[22,11].Formula = "=IF(K21=\"\",\"\",K21/12)";
					sheet.Cells[22,12].Formula = "=IF(L21=\"\",\"\",L21/12)";
				
//					sheet.Cells[69,2].Formula = "=IF(B68=\"\",\"\",B68/12)";
//					sheet.Cells[69,3].Formula = "=IF(C68=\"\",\"\",C68/12)";
//					sheet.Cells[69,4].Formula = "=IF(D68=\"\",\"\",D68/12)";
				}
									
			}
			else //when complete fiscal year is selected
			{
				if ( timeStr.Length == 4)
				{ 	
					string cutoff = lookup.GetNdbCutOffTime(NdbConstant.DB_PRELOAD).ToString();

					int cutoffYear = Convert.ToInt32(cutoff.Substring(0,4));
					cutoffMonth = Convert.ToInt32(cutoff.Substring(4));
					cutoffFY = cutoffYear;
					if(cutoffMonth >= 10) cutoffFY++;
						
					// Code added on 20 April to check latest month in current year
					/*
						 *  If the report year is the current fiscal year,
						 * then calculate mean up to the current cutoff month.
						 */

					if (reportYear == cutoffFY)
					{
						if ( cutoffMonth.ToString().Trim() == "10")
						{ 				
							sheet.Cells[22,2].Formula = "=B21/1";
							sheet.Cells[22,3].Formula = "=C21/1";
							sheet.Cells[22,4].Formula = "=D21/1";
							sheet.Cells[22,5].Formula = "=E21/1";
							sheet.Cells[22,6].Formula = "=F21/1";
							sheet.Cells[22,7].Formula = "=G21/1";
							sheet.Cells[22,8].Formula = "=H21/1";
							sheet.Cells[22,9].Formula = "=I21/1";
							sheet.Cells[22,10].Formula = "=J21/1";
							sheet.Cells[22,11].Formula = "=K21/1";
							sheet.Cells[22,12].Formula = "=L21/1";
					
//							sheet.Cells[69,2].Formula = "=B68/1";
//							sheet.Cells[69,3].Formula = "=C68/1";
//							sheet.Cells[69,4].Formula = "=D68/1";
						}
						if ( cutoffMonth.ToString().Trim() == "11")
						{ 
							sheet.Cells[22,2].Formula = "=B21/2";
							sheet.Cells[22,3].Formula = "=C21/2";
							sheet.Cells[22,4].Formula = "=D21/2";
							sheet.Cells[22,5].Formula = "=E21/2";
							sheet.Cells[22,6].Formula = "=F21/2";
							sheet.Cells[22,7].Formula = "=G21/2";
							sheet.Cells[22,8].Formula = "=H21/2";
							sheet.Cells[22,9].Formula = "=I21/2";
							sheet.Cells[22,10].Formula = "=J21/2";
							sheet.Cells[22,11].Formula = "=K21/2";
							sheet.Cells[22,12].Formula = "=L21/2";
			
//							sheet.Cells[69,2].Formula = "=B68/2";
//							sheet.Cells[69,3].Formula = "=C68/2";
//							sheet.Cells[69,4].Formula = "=D68/2";
					
						}
						if ( cutoffMonth.ToString().Trim() == "12")
						{ 
							sheet.Cells[22,2].Formula = "=B21/3";
							sheet.Cells[22,3].Formula = "=C21/3";
							sheet.Cells[22,4].Formula = "=D21/3";
							sheet.Cells[22,5].Formula = "=E21/3";
							sheet.Cells[22,6].Formula = "=F21/3";
							sheet.Cells[22,7].Formula = "=G21/3";
							sheet.Cells[22,8].Formula = "=H21/3";
							sheet.Cells[22,9].Formula = "=I21/3";
							sheet.Cells[22,10].Formula = "=J21/3";
							sheet.Cells[22,11].Formula = "=K21/3";
							sheet.Cells[22,12].Formula = "=L21/3";
		
//							sheet.Cells[69,2].Formula = "=B68/3";
//							sheet.Cells[69,3].Formula = "=C68/3";
//							sheet.Cells[69,4].Formula = "=D68/3";
					
						}
						if ( cutoffMonth.ToString().Trim() == "1")
						{ 
							sheet.Cells[22,2].Formula = "=B21/4";
							sheet.Cells[22,3].Formula = "=C21/4";
							sheet.Cells[22,4].Formula = "=D21/4";
							sheet.Cells[22,5].Formula = "=E21/4";
							sheet.Cells[22,6].Formula = "=F21/4";
							sheet.Cells[22,7].Formula = "=G21/4";
							sheet.Cells[22,8].Formula = "=H21/4";
							sheet.Cells[22,9].Formula = "=I21/4";
							sheet.Cells[22,10].Formula = "=J21/4";
							sheet.Cells[22,11].Formula = "=K21/4";
							sheet.Cells[22,12].Formula = "=L21/4";

//							sheet.Cells[69,2].Formula = "=B68/4";
//							sheet.Cells[69,3].Formula = "=C68/4";
//							sheet.Cells[69,4].Formula = "=D68/4";
					
					
						}
						if ( cutoffMonth.ToString().Trim() == "2")
						{ 
							sheet.Cells[22,2].Formula = "=B21/5";
							sheet.Cells[22,3].Formula = "=C21/5";
							sheet.Cells[22,4].Formula = "=D21/5";
							sheet.Cells[22,5].Formula = "=E21/5";
							sheet.Cells[22,6].Formula = "=F21/5";
							sheet.Cells[22,7].Formula = "=G21/5";
							sheet.Cells[22,8].Formula = "=H21/5";
							sheet.Cells[22,9].Formula = "=I21/5";
							sheet.Cells[22,10].Formula = "=J21/5";
							sheet.Cells[22,11].Formula = "=K21/5";
							sheet.Cells[22,12].Formula = "=L21/5";
					
//							sheet.Cells[69,2].Formula = "=B68/5";
//							sheet.Cells[69,3].Formula = "=C68/5";
//							sheet.Cells[69,4].Formula = "=D68/5";
					
						}
						if ( cutoffMonth.ToString().Trim() == "3")
						{ 
							sheet.Cells[22,2].Formula = "=B21/6";
							sheet.Cells[22,3].Formula = "=C21/6";
							sheet.Cells[22,4].Formula = "=D21/6";
							sheet.Cells[22,5].Formula = "=E21/6";
							sheet.Cells[22,6].Formula = "=F21/6";
							sheet.Cells[22,7].Formula = "=G21/6";
							sheet.Cells[22,8].Formula = "=H21/6";
							sheet.Cells[22,9].Formula = "=I21/6";
							sheet.Cells[22,10].Formula = "=J21/6";
							sheet.Cells[22,11].Formula = "=K21/6";
							sheet.Cells[22,12].Formula = "=L21/6";
					
//							sheet.Cells[69,2].Formula = "=B68/6";
//							sheet.Cells[69,3].Formula = "=C68/6";
//							sheet.Cells[69,4].Formula = "=D68/6";
						}
						if ( cutoffMonth.ToString().Trim() == "4")
						{ 
							sheet.Cells[22,2].Formula = "=B21/7";
							sheet.Cells[22,3].Formula = "=C21/7";
							sheet.Cells[22,4].Formula = "=D21/7";
							sheet.Cells[22,5].Formula = "=E21/7";
							sheet.Cells[22,6].Formula = "=F21/7";
							sheet.Cells[22,7].Formula = "=G21/7";
							sheet.Cells[22,8].Formula = "=H21/7";	
							sheet.Cells[22,9].Formula = "=I21/7";
							sheet.Cells[22,10].Formula = "=J21/7";
							sheet.Cells[22,11].Formula = "=K21/7";
							sheet.Cells[22,12].Formula = "=L21/7";
				
//							sheet.Cells[69,2].Formula = "=B68/7";
//							sheet.Cells[69,3].Formula = "=C68/7";
//							sheet.Cells[69,4].Formula = "=D68/7";
					
						}
						if ( cutoffMonth.ToString().Trim() == "5")
						{ 
							sheet.Cells[22,2].Formula = "=B21/8";
							sheet.Cells[22,3].Formula = "=C21/8";
							sheet.Cells[22,4].Formula = "=D21/8";
							sheet.Cells[22,5].Formula = "=E21/8";
							sheet.Cells[22,6].Formula = "=F21/8";
							sheet.Cells[22,7].Formula = "=G21/8";
							sheet.Cells[22,8].Formula = "=H21/8";	
							sheet.Cells[22,9].Formula = "=I21/8";
							sheet.Cells[22,10].Formula = "=J21/8";
							sheet.Cells[22,11].Formula = "=K21/8";
							sheet.Cells[22,12].Formula = "=L21/8";
		
//							sheet.Cells[69,2].Formula = "=B68/8";
//							sheet.Cells[69,3].Formula = "=C68/8";
//							sheet.Cells[69,4].Formula = "=D68/8";
					
						}
						if ( cutoffMonth.ToString().Trim() == "6")
						{ 
							sheet.Cells[22,2].Formula = "=B21/9";
							sheet.Cells[22,3].Formula = "=C21/9";
							sheet.Cells[22,4].Formula = "=D21/9";
							sheet.Cells[22,5].Formula = "=E21/9";
							sheet.Cells[22,6].Formula = "=F21/9";
							sheet.Cells[22,7].Formula = "=G21/9";
							sheet.Cells[22,8].Formula = "=H21/9";	
							sheet.Cells[22,9].Formula = "=I21/9";
							sheet.Cells[22,10].Formula = "=J21/9";
							sheet.Cells[22,11].Formula = "=K21/9";
							sheet.Cells[22,12].Formula = "=L21/9";
					
//							sheet.Cells[69,2].Formula = "=B68/9";
//							sheet.Cells[69,3].Formula = "=C68/9";
//							sheet.Cells[69,4].Formula = "=D68/9";
					
						}
						if ( cutoffMonth.ToString().Trim() == "7")
						{ 
							sheet.Cells[22,2].Formula = "=B21/10";
							sheet.Cells[22,3].Formula = "=C21/10";
							sheet.Cells[22,4].Formula = "=D21/10";
							sheet.Cells[22,5].Formula = "=E21/10";
							sheet.Cells[22,6].Formula = "=F21/10";
							sheet.Cells[22,7].Formula = "=G21/10";
							sheet.Cells[22,8].Formula = "=H21/10";
							sheet.Cells[22,9].Formula = "=I21/10";
							sheet.Cells[22,10].Formula = "=J21/10";
							sheet.Cells[22,11].Formula = "=K21/10";
							sheet.Cells[22,12].Formula = "=L21/10";
					
//							sheet.Cells[69,2].Formula = "=B68/10";
//							sheet.Cells[69,3].Formula = "=C68/10";
//							sheet.Cells[69,4].Formula = "=D68/10";
					
						}
						if ( cutoffMonth.ToString().Trim() == "8")
						{ 					
							sheet.Cells[22,2].Formula = "=B21/11";
							sheet.Cells[22,3].Formula = "=C21/11";
							sheet.Cells[22,4].Formula = "=D21/11";
							sheet.Cells[22,5].Formula = "=E21/11";
							sheet.Cells[22,6].Formula = "=F21/11";
							sheet.Cells[22,7].Formula = "=G21/11";
							sheet.Cells[22,8].Formula = "=H21/11";	
							sheet.Cells[22,9].Formula = "=I21/11";
							sheet.Cells[22,10].Formula = "=J21/11";
							sheet.Cells[22,11].Formula = "=K21/11";
							sheet.Cells[22,12].Formula = "=L21/11";
					
//							sheet.Cells[69,2].Formula = "=B68/11";
//							sheet.Cells[69,3].Formula = "=C68/11";
//							sheet.Cells[69,4].Formula = "=D68/11";
						}
						if ( cutoffMonth.ToString().Trim() == "9")
						{ 					
							sheet.Cells[22,2].Formula = "=B21/12";
							sheet.Cells[22,3].Formula = "=C21/12";
							sheet.Cells[22,4].Formula = "=D21/12";
							sheet.Cells[22,5].Formula = "=E21/12";
							sheet.Cells[22,6].Formula = "=F21/12";
							sheet.Cells[22,7].Formula = "=G21/12";
							sheet.Cells[22,8].Formula = "=H21/12";
							sheet.Cells[22,9].Formula = "=I21/12";
							sheet.Cells[22,10].Formula = "=J21/12";
							sheet.Cells[22,11].Formula = "=K21/12";
							sheet.Cells[22,12].Formula = "=L21/12";
	
//							sheet.Cells[69,2].Formula = "=B68/12";
//							sheet.Cells[69,3].Formula = "=C68/12";
//							sheet.Cells[69,4].Formula = "=D68/12";
						}
								
					}
					else
					{


						sheet.Cells[22,2].Formula = "=B21/12";
						sheet.Cells[22,3].Formula = "=C21/12";
						sheet.Cells[22,4].Formula = "=D21/12";
						sheet.Cells[22,5].Formula = "=E21/12";
						sheet.Cells[22,6].Formula = "=F21/12";
						sheet.Cells[22,7].Formula = "=G21/12";
						sheet.Cells[22,8].Formula = "=H21/12";
						sheet.Cells[22,9].Formula = "=I21/12";
						sheet.Cells[22,10].Formula = "=J21/12";
						sheet.Cells[22,11].Formula = "=K21/12";
						sheet.Cells[22,12].Formula = "=L21/12";
			
//						sheet.Cells[69,2].Formula = "=B68/12";
//						sheet.Cells[69,3].Formula = "=C68/12";
//						sheet.Cells[69,4].Formula = "=D68/12";
					}
				}
			}

			int k=0;
			for(int i=56;i<68;i++)
			{
				if (sheet.Cells[i,2]!=null)
				{
					if(sheet.Cells[i,2].Value.ToString().Length>0)
					{
						k=k+1;
					}
				}
			}
			if(k>0)
			{
				sheet.Cells[68,2].Formula = "=sum(B56:B67)";				
				if(k==1)
				{
					sheet.Cells[69,2].Formula = "=B68/1";
				}
				else if(k==2)
				{
					sheet.Cells[69,2].Formula = "=B68/2";
				}
				else if(k==3)
				{
					sheet.Cells[69,2].Formula = "=B68/3";
				}
				else if(k==4)
				{
					sheet.Cells[69,2].Formula = "=B68/4";
				}
				else if(k==5)
				{
					sheet.Cells[69,2].Formula = "=B68/5";
				}
				else if(k==6)
				{
					sheet.Cells[69,2].Formula = "=B68/6";
				}
				else if(k==7)
				{
					sheet.Cells[69,2].Formula = "=B68/7";
				}
				else if(k==8)
				{
					sheet.Cells[69,2].Formula = "=B68/8";
				}
				else if(k==9)
				{
					sheet.Cells[69,2].Formula = "=B68/9";
				}
				else if(k==10)
				{
					sheet.Cells[69,2].Formula = "=B68/10";
				}
				else if(k==11)
				{
					sheet.Cells[69,2].Formula = "=B68/11";
				}
				else if(k==12)
				{
					sheet.Cells[69,2].Formula = "=B68/12";
				}
			}

			k=0;
			for(int i=56;i<68;i++)
			{
				if (sheet.Cells[i,3]!=null)
				{
					if(sheet.Cells[i,3].Value.ToString().Length>0)
					{
						k=k+1;
					}
				}
			}
			if(k>0)
			{
				sheet.Cells[68,3].Formula = "=sum(C56:C67)";				
				if(k==1)
				{
					sheet.Cells[69,3].Formula = "=C68/1";
				}
				else if(k==2)
				{
					sheet.Cells[69,3].Formula = "=C68/2";
				}
				else if(k==3)
				{
					sheet.Cells[69,3].Formula = "=C68/3";
				}
				else if(k==4)
				{
					sheet.Cells[69,3].Formula = "=C68/4";
				}
				else if(k==5)
				{
					sheet.Cells[69,3].Formula = "=C68/5";
				}
				else if(k==6)
				{
					sheet.Cells[69,3].Formula = "=C68/6";
				}
				else if(k==7)
				{
					sheet.Cells[69,3].Formula = "=C68/7";
				}
				else if(k==8)
				{
					sheet.Cells[69,3].Formula = "=C68/8";
				}
				else if(k==9)
				{
					sheet.Cells[69,3].Formula = "=C68/9";
				}
				else if(k==10)
				{
					sheet.Cells[69,3].Formula = "=C68/10";
				}
				else if(k==11)
				{
					sheet.Cells[69,3].Formula = "=C68/11";
				}
				else if(k==12)
				{
					sheet.Cells[69,3].Formula = "=C68/12";
				}
			}			

			k=0;
			for(int i=56;i<68;i++)
			{
				if (sheet.Cells[i,4]!=null)
				{
					if(sheet.Cells[i,4].Value.ToString().Length>0)
					{
						k=k+1;
					}
				}
			}
			if(k>0)
			{
				sheet.Cells[68,4].Formula = "=sum(D56:D67)";				
				if(k==1)
				{
					sheet.Cells[69,4].Formula = "=D68/1";
				}
				else if(k==2)
				{
					sheet.Cells[69,4].Formula = "=D68/2";
				}
				else if(k==3)
				{
					sheet.Cells[69,4].Formula = "=D68/3";
				}
				else if(k==4)
				{
					sheet.Cells[69,4].Formula = "=D68/4";
				}
				else if(k==5)
				{
					sheet.Cells[69,4].Formula = "=D68/5";
				}
				else if(k==6)
				{
					sheet.Cells[69,4].Formula = "=D68/6";
				}
				else if(k==7)
				{
					sheet.Cells[69,4].Formula = "=D68/7";
				}
				else if(k==8)
				{
					sheet.Cells[69,4].Formula = "=D68/8";
				}
				else if(k==9)
				{
					sheet.Cells[69,4].Formula = "=D68/9";
				}
				else if(k==10)
				{
					sheet.Cells[69,4].Formula = "=D68/10";
				}
				else if(k==11)
				{
					sheet.Cells[69,4].Formula = "=D68/11";
				}
				else if(k==12)
				{
					sheet.Cells[69,4].Formula = "=D68/12";
				}
			}			
















			//commented on 23rd March after talking to Celia that first page and second page should come from s2 Preload
			/*
			//Calculating mean for col15,col16,col17
			if(notnullcol15!=0){sheet.Cells[69,2].Value = col15Total/notnullcol15;}
			if(notnullcol16!=0){sheet.Cells[69,3].Value = col16Total/notnullcol16;}
			if(notnullcol17!=0){sheet.Cells[69,4].Value = col17Total/notnullcol17;}
			col15Total=0;
			notnullcol15=0;
			notnullcol17=0;
			*/

			//Loop to clean values from col "Month C/O" depending upon month selected
			if(CYMonthEnd.Substring(4) == "10")
			{
				for(int p=57; p<69; p++)
				{sheet.Cells[p,8].Value = "";}
			}
			if(CYMonthEnd.Substring(4) == "11")
			{
				for(int p=58; p<69; p++)
				{sheet.Cells[p,8].Value = "";}
			}
			if(CYMonthEnd.Substring(4) == "12")
			{
				for(int p=59; p<69; p++)
				{sheet.Cells[p,8].Value = "";}
			}
			if(CYMonthEnd.Substring(4) == "01")
			{
				for(int p=60; p<69; p++)
				{sheet.Cells[p,8].Value = "";}
			}
			if(CYMonthEnd.Substring(4) == "02")
			{
				for(int p=61; p<69; p++)
				{sheet.Cells[p,8].Value = "";}
			}
			if(CYMonthEnd.Substring(4) == "03")
			{
				for(int p=62; p<69; p++)
				{sheet.Cells[p,8].Value = "";}
			}
			if(CYMonthEnd.Substring(4) == "04")
			{
				for(int p=63; p<69; p++)
				{sheet.Cells[p,8].Value = "";}
			}
			if(CYMonthEnd.Substring(4) == "05")
			{
				for(int p=64; p<69; p++)
				{sheet.Cells[p,8].Value = "";}
			}
			if(CYMonthEnd.Substring(4) == "06")
			{
				for(int p=65; p<69; p++)
				{sheet.Cells[p,8].Value = "";}
			}
			if(CYMonthEnd.Substring(4) == "07")
			{
				for(int p=66; p<69; p++)
				{sheet.Cells[p,8].Value = "";}
			}
			if(CYMonthEnd.Substring(4) == "08")
			{
				for(int p=67; p<69; p++)
				{sheet.Cells[p,8].Value = "";}
			}

			


			/*if(CYMonthEnd.Substring(4) == "09")
							{
								for(int p=68; p<69; p++)
								{sheet.Cells[p,8].Value = "";}
							}*/
							
			
			//for col18: FOOD EXP (BLEND)
			BindDataforCol18(sheet,Agency_Passed);
			
			//for col19: ADMIN EXP (BLEND)
			BindDataforCol19(sheet,Agency_Passed);
			
			
			//for third Page
			actualrebatesBilled_Prod(sheet,Agency_Passed,dsstateData);
			//for third Page
			actualfederalfood_Prod(sheet,Agency_Passed,dsstateData);
			

			//for third Page
			//	actualrebatesBilled(sheet,Agency_Passed);
			//for third Page
			//	
		
			//for col32 and col33: 30DAYS/60DAYS
			//BindDataforCol32(sheet,Agency_Passed);
			//for col33: 60DAYS
			//BindDataforCol33(sheet,Agency_Passed);
				

		}

		private void BindDataforCol19(SAWorksheet sheet, string A_ID)
		{
			//col 19
			string state_col19;
                 
             /*
			  * NSA Expenditures (Blend)( Line 26 Net Federal Outlays & Uniq during and after FY2010) elementID:48549
			  * NSA Expenditures (Blend)( Line 26 Net Federal Outlays & Uniq before FY2010) elementID:48549 (DeAcc elementID) 			  
			  */
            /*
			if (Convert.ToInt32(CYMonthEnd)<200910)
			{
				state_col19= "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48549') " +
					" and agencyid='"+A_ID+"' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth";
			}
			else 
			{
				state_col19= "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48149') " +
					" and agencyid='"+A_ID+"' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
					" group by cymonth order by cymonth";

			}
            */
            state_col19 = "Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48549') " +
                    " and agencyid='" + A_ID + "' and cymonth  between  " + CYMonthStart + " and  " + CYMonthEnd +
                    " group by cymonth order by cymonth";
			DataSet ds_state_col19 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,state_col19);

			DataView dv_state_col19 = ds_state_col19.Tables[0].DefaultView;
			foreach (DataRowView  row in dv_state_col19)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
						// col19: US Total
					case "10": sheet.Cells[56,6].Value = Convert.ToDecimal(row[0].ToString());break;
					case "11": sheet.Cells[57,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "12": sheet.Cells[58,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "01": sheet.Cells[59,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "02": sheet.Cells[60,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "03": sheet.Cells[61,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "04": sheet.Cells[62,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "05": sheet.Cells[63,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "06": sheet.Cells[64,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "07": sheet.Cells[65,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "08": sheet.Cells[66,6].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "09": sheet.Cells[67,6].Value = Convert.ToDecimal(row[0].ToString()); break;
				}
			}

			int k=0;
			for(int i=56;i<68;i++)
			{
				if (sheet.Cells[i,6]!=null)
				{
					if(sheet.Cells[i,6].Value.ToString().Length>0)
					{
						k=k+1;
					}
				}
			}
			if(k>0)
			{
				sheet.Cells[68,6].Formula = "=sum(F56:F67)";				
				if(k==1)
				{
					sheet.Cells[69,6].Formula = "=F68/1";
				}
				else if(k==2)
				{
					sheet.Cells[69,6].Formula = "=F68/2";
				}
				else if(k==3)
				{
					sheet.Cells[69,6].Formula = "=F68/3";
				}
				else if(k==4)
				{
					sheet.Cells[69,6].Formula = "=F68/4";
				}
				else if(k==5)
				{
					sheet.Cells[69,6].Formula = "=F68/5";
				}
				else if(k==6)
				{
					sheet.Cells[69,6].Formula = "=F68/6";
				}
				else if(k==7)
				{
					sheet.Cells[69,6].Formula = "=F68/7";
				}
				else if(k==8)
				{
					sheet.Cells[69,6].Formula = "=F68/8";
				}
				else if(k==9)
				{
					sheet.Cells[69,6].Formula = "=F68/9";
				}
				else if(k==10)
				{
					sheet.Cells[69,6].Formula = "=F68/10";
				}
				else if(k==11)
				{
					sheet.Cells[69,6].Formula = "=F68/11";
				}
				else if(k==12)
				{
					sheet.Cells[69,6].Formula = "=F68/12";
				}
			}	


		}


		//Function doing DeAcc for col19
		/*
		private void BindDataforCol19(SAWorksheet sheet, string A_ID)
		{
			string active_agency = A_ID;
			month_Count=0;
			
			//EndMonth added on 21 March
			if (timeStr.Length == 6)
			{
				EndMonth = timeStr;
			}
			else {EndMonth = CYMonthEnd;}
			
			//commented on March 22 after talking to Celia to show estimate
			
			string find_maxcymonth= " select max(forcymonth) maxforcymonth from Tsubmission798 where  agencyid = '" + A_ID +"'" + 
									" and statusid = 'p' and forcymonth  between " + CYMonthStart + " and " + EndMonth;
			

			//added on 22nd March
//			string find_maxcymonth="	select max(forcymonth) maxforcymonth from Tsubmissionestimate where  " +
//				" formid='798' and forcymonth  between '" + CYMonthStart + "' and '" +CYMonthEnd +"'";

			DataSet ds_find_maxcymonth = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,find_maxcymonth);
			GetMonthList(ds_find_maxcymonth.Tables[0].Rows[0][0].ToString());
	
			DataSet ds_ds1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,DeAccRowData(active_agency));// ,tmpStr[i],21));
			for ( int i =0; i<ds_ds1.Tables[0].Rows.Count; i++)
			{
				decimal no1;				
				if( (decimal)ds_ds1.Tables[0].Rows[i][0]!=0)
					no1 = (decimal)ds_ds1.Tables[0].Rows[i][0];
				else
					no1 = 0;
				if(i!=month_Count-1)
				{
					decimal no2;
					
						//tempp2=tmpStr[i+1];
						//DataSet ds_ds2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,DeAccRowData(active_agency ,tmpStr[i+1],21));
						if( (decimal)ds_ds1.Tables[0].Rows[i+1][0]!=0)
							no2 = (decimal)ds_ds1.Tables[0].Rows[i+1][0];
						else
							no2 = 0;
						if(no1-no2!=0)
						{
										
						
							sheet.Cells[55+month_Count-i,6].Value = no1-no2;
							sumforcol19 = sumforcol19 + Convert.ToDouble(sheet.Cells[55+month_Count-i,6].Value);
						
						}
					
					
				}
				else
					if(no1!=0)
				{

					sheet.Cells[55+month_Count-i,6].Value = no1;
					sumforcol19 = sumforcol19 + Convert.ToDouble(sheet.Cells[55+month_Count-i,6].Value);					
				}
			}
	
			sheet.Cells[68,6].Value = sumforcol19;
			sheet.Cells[69,6].Value = sumforcol19/month_Count;
			sumforcol19=0.0;
			
		}
		*/



		private void BindDataforCol18( SAWorksheet sheet, string A_ID)
		{
			notnull=0;
			

			//Added code on 24March to change code for col18 from S2 Preload
			//col 18
			//Query added on 23 March after talking to Celia  col18 should be from preload

			/* 
			 * Food Expenditures(Blend)(Line 14 Annual Net Fedearl Cost) elementID: 48026
			 * 
			 */
			string state_col18= " Select sum(cellvalue),cymonth from S1..TMeasure048 where ElementId in ('48026') " +
				" and  agencyid='"+A_ID+"' and cymonth  between  " + CYMonthStart + " and " + FYCYMonthEnd +
				" group by cymonth order by cymonth ";

			DataSet ds_state_col18 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, state_col18);

			DataView dv_state_col18 = ds_state_col18.Tables[0].DefaultView;
			foreach (DataRowView  row in dv_state_col18)
			{
				month_cy = row[1].ToString();
				switch(month_cy.Substring(4).Trim())
				{
						// col18: US Total
					case "10": sheet.Cells[56,5].Value = Convert.ToDecimal(row[0].ToString());break;
					case "11": sheet.Cells[57,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "12": sheet.Cells[58,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "01": sheet.Cells[59,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "02": sheet.Cells[60,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "03": sheet.Cells[61,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "04": sheet.Cells[62,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "05": sheet.Cells[63,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "06": sheet.Cells[64,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "07": sheet.Cells[65,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "08": sheet.Cells[66,5].Value = Convert.ToDecimal(row[0].ToString()); break;
					case "09": sheet.Cells[67,5].Value = Convert.ToDecimal(row[0].ToString()); break;
				}
			}
            int k=0;
			for(int i=56;i<68;i++)
			{
				if (sheet.Cells[i,5]!=null)
				{
					if(sheet.Cells[i,5].Value.ToString().Length>0)
					 {
						k=k+1;
					 }
				}
			}
			if(k>0)
			{
				sheet.Cells[68,5].Formula = "=sum(E56:E67)";
				if(k==1)
				{
					sheet.Cells[69,5].Formula = "=E68/1";
				}
				else if(k==2)
				{
                  sheet.Cells[69,5].Formula = "=E68/2";
				}
				else if(k==3)
				{
					sheet.Cells[69,5].Formula = "=E68/3";
				}
				else if(k==4)
				{
					sheet.Cells[69,5].Formula = "=E68/4";
				}
				else if(k==5)
				{
					sheet.Cells[69,5].Formula = "=E68/5";
				}
				else if(k==6)
				{
					sheet.Cells[69,5].Formula = "=E68/6";
				}
				else if(k==7)
				{
					sheet.Cells[69,5].Formula = "=E68/7";
				}
				else if(k==8)
				{
					sheet.Cells[69,5].Formula = "=E68/8";
				}
				else if(k==9)
				{
					sheet.Cells[69,5].Formula = "=E68/9";
				}
				else if(k==10)
				{
					sheet.Cells[69,5].Formula = "=E68/10";
				}
				else if(k==11)
				{
					sheet.Cells[69,5].Formula = "=E68/11";
				}
				else if(k==12)
				{
					sheet.Cells[69,5].Formula = "=E68/12";
				}
			}


			//closing for col 18 routine
	


		}

		
		//private void BindDataforCol33(SAWorksheet sheet, string A_ID)
		//{
		
		//}
	
		private int getcolno(int month_passed)
		{
			int monthcheck = month_passed;
			if ( monthcheck ==12) return 2;
			if ( monthcheck ==11) return 1;
			if ( monthcheck ==10) return 1;
			if ( monthcheck ==9) return 11;
			if ( monthcheck ==8) return 10;
			if ( monthcheck ==7) return 9;
			if ( monthcheck ==6) return 8;
			if ( monthcheck ==5) return 7;
			if ( monthcheck ==4) return 6;
			if ( monthcheck ==3) return 5;
			if ( monthcheck ==2) return 4;
			if ( monthcheck ==1) return 3;
			else return 0;
		}
		

		protected void GetMonthList(String onMonth) 
		{
			tmpStr = new string[12];
			int cyMonth = Convert.ToInt32(onMonth.Substring(4));
			int cm = Convert.ToInt32(onMonth);
			if (cyMonth>9)
				month_Count = cyMonth-9;
			else 
				month_Count = cyMonth+3;
			this.TimeList = onMonth + "," ;
			for(int i=1; i<month_Count; i++)
			{
				int pm = lookup.GetCYMonth(cm, -i);
				this.TimeList = this.TimeList + pm.ToString() + "," ;
			}
			tmpStr = this.TimeList.Split(new Char[] {','});
			return;
		}


		
		private DataSet GetSubmission798Data( string location_Str)
		{
			location_Id = location_Str;
			if (location_Id.Length == 1 )
			{
				location_Id = "0" + location_Str;
			}
			
			

			string dscomplete = "DECLARE @MaxRevision TABLE 	(AgencyId varchar(10), ForCYMonth int, OnCYMonth int, " +
				"SubmissionTypeId varchar(10), Revision int) " +
				"INSERT INTO @MaxRevision " +
				"SELECT S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId, MAX(S2.Revision) AS Revision " +
				"FROM TSubmission798 S2 " +
				"INNER JOIN " +
				"( " +
				"select S3.agencyId, S4.ForCYMonth, MAX(OnCYMonth) AS OnCYMonth FROM TSubmission798 S3 " +
				"INNER JOIN " +
				"( " +
				"select agencyId, Max(ForCYMonth) AS ForCYMonth FROM TSubmission798 " +
				"WHERE AgencyId IN " +
				"( " +
				"select APFW.agencyid from tagency_program_formwhen APFW  " +
				"INNER JOIN TAgency A ON APFW.AgencyId = A.AgencyId " +
				"AND APFW.FormId = '798' " +
				"AND APFW.ProgramId = 'WIC' " +
				"and APFW.cymonthstart <=" + CYMonthEnd + " and APFW.cymonthend >=" +CYMonthStart +
				" INNER JOIN TState S ON A.StateId = S.StateId " +
				"AND S.StateId =" +location_Str +															
				" ) AND ForCYMonth BETWEEN " + CYMonthStart + " AND " + CYMonthEnd + 
				" AND STATUSID='P' GROUP BY AgencyId " +
				") S4 ON S3.agencyId = S4.agencyId " +
				"AND S3.ForCYMonth = S4.ForCYMonth  AND S3.STATUSID='P' " +
				"group by S3.AgencyId, S4.ForCYMonth " +
				") S5 " +
				"on S2.AgencyId = S5.AgencyId " +
				"and S2.ForCYMonth = S5.ForCYMonth " +
				"and S2.OnCYMonth = S5.OnCYMonth AND S2.STATUSID='P'  " +
				"group by S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId " +
				"ORDER BY S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId " +
				"declare @AgencyId varchar(10), @NextAgencyId varchar(10) " +
				"SET @AgencyId = ''; " +
				"declare maxrevision_cursor CURSOR FOR " +
				" SELECT AgencyId FROM @MaxRevision " +
				" OPEN maxrevision_cursor " +
				" FETCH NEXT FROM maxrevision_cursor " +
				" INTO @NextAgencyId " +
				" WHILE @@FETCH_STATUS = 0 " +
				" BEGIN " +
				" IF @AgencyId = @NextAgencyId " +
				" BEGIN " +
				" DELETE @MaxRevision " +
				" WHERE CURRENT of maxrevision_cursor " +
				" END " +
				" SET @AgencyId = @NextAgencyId " +
				" FETCH NEXT FROM maxrevision_cursor " +
				" INTO @NextAgencyId " +
				" END " +
				"CLOSE maxrevision_cursor " +
				" DEALLOCATE maxrevision_cursor " +
				"SELECT SD.CellValue, S1.AgencyId,S.Name AS StateName,  A.Name AS AgencyName, SD.FormCellId, LOC.LetterOfCreditNumber " +
				" FROM TSubmission798 S1 " +
				" INNER JOIN @MaxRevision S6 " +
				" ON S1.AgencyId = S6.AgencyId " +
				" AND S1.ForCYMonth = S6.ForCYMonth " +
				" AND S1.OnCYMonth = S6.OnCYMonth " +
				" AND S1.SubmissionTypeId = S6.SubmissionTypeId " +
				" AND S1.Revision = S6.Revision AND S1.STATUSID='P' " +
				" INNER JOIN TSubmissionData798 SD " +
				" ON S1.SubmissionId = SD.SubmissionId " +     
				" INNER JOIN TAgency A ON S1.AgencyId = A.AgencyId " +
				" LEFT JOIN TLetterOfCredit LOC ON A.AgencyId = LOC.AgencyId " +
				" AND LOC.ProgramId = 'WIC' " +
				" AND S6.ForCYMonth BETWEEN LOC.CYMonthStart AND LOC.CYMonthEnd " +
				" INNER JOIN TState S ON A.StateId = S.StateId " +
				"ORDER BY S1.AgencyId, SD.FormCellId"; 

			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, dscomplete);
		}

		//complete dataset for col 25/26/27/28/29
		private void actualfederalfood(SAWorksheet sheet, string A_ID)
		{
			//original Query
			

			string sql_actualfederalfood="DECLARE @TRESULTSET TABLE ( " +
				" AGENCYID VARCHAR(10), " +
				" ONCYMONTH INT, " +
				" POINTOFTIMEID INT, " + 
				" CELLVALUE DECIMAL(19,6), " +
				" FORMCELLID VARCHAR(30), " + 
				" DEACCVALUE DECIMAL(19,6) " +
				" ) " +
				" DECLARE @TMAXREVISION TABLE  (  SUBMISSIONID DECIMAL,  " + 
				" AGENCYID VARCHAR(10),  FORCYMONTH INT, " +  
				" ONCYMONTH  INT,  SUBMISSIONTYPEID VARCHAR(10),  " +
				" SUBMISSIONTYPEWEIGHT INT,   REVISION INT,  VERSION INT  )  " + 
				" DECLARE @TMAXREVISIONFinal TABLE  " +  
				" (   CellValue DECIMAL(19,6),  " + 
				" AGENCYID VARCHAR(10), " +   
				" Formcellid varchar(30),   " + 
				" OnCymonth int,  " + 
				" PointoftimeId  INT , " +
				" DeAccvalue DECIMAL(19,6)  )  " +
				" INSERT INTO @TMAXREVISION (AGENCYID, FORCYMONTH,ONCYMONTH,SUBMISSIONTYPEID,SUBMISSIONTYPEWEIGHT,REVISION) " +  
				" SELECT T1.AGENCYID, T1.FORCYMONTH,T1.ONCYMONTH, T1.SUBMISSIONTYPEID ,T2.SUBMISSIONTYPEWEIGHT, " + 
				" MAX(REVISION) MaxRevision  " + 
				" FROM TSUBMISSION T1  " + 
				" INNER JOIN TSUBMISSIONTYPE T2 ON T1.SUBMISSIONTYPEID = T2.SUBMISSIONTYPEID  AND T2.SUBMISSIONTYPEID<> 'CLOSESAE'  " + 
				" INNER JOIN (  SELECT T1.AGENCYID,T1.FORCYMONTH,T1.ONCYMONTH, " + 
				"	MAX(T2.SUBMISSIONTYPEWEIGHT) MaxSubmissionTypeWeight  " + 
				"	FROM   TSUBMISSION T1  " + 
				"	INNER JOIN TSUBMISSIONTYPE T2 ON T1.SUBMISSIONTYPEID =T2.SUBMISSIONTYPEID " +  
				"	INNER JOIN   ( SELECT AGENCYID, FORCYMONTH, ONCYMONTH MaxOnCymonth  " + 
				"		FROM TSUBMISSION T1 " +  
				"		WHERE   "+
				"		FORCYMONTH BETWEEN   " + CYMonthStart + " AND " + CYMonthEnd + 
				"		AND FORMID ='798'  AND STATUSID='P'  " +
				" 		GROUP BY AGENCYID, FORCYMONTH,ONCYMONTH  ) AS T3  " + 
				" ON T1.AGENCYID =T3.AGENCYID AND T1.FORCYMONTH =T3.FORCYMONTH " + 
				" AND T1.ONCYMONTH=T3.MAXONCYMONTH " +  
				" WHERE  T1.FORMID ='798' AND T1.STATUSID='P'  " + 
				" GROUP BY T1.AGENCYID,T1.FORCYMONTH,T1.ONCYMONTH  ) AS  T3  ON  " +
				" T1.AGENCYID =T3.AGENCYID AND T1.FORCYMONTH =T3.FORCYMONTH AND T1.ONCYMONTH=T3.ONCYMONTH   AND T2.SUBMISSIONTYPEWEIGHT = T3.MAXSUBMISSIONTYPEWEIGHT " +  
				" WHERE   T1.FORMID ='798'  AND T1.STATUSID='P'  AND T2.SUBMISSIONTYPEWEIGHT= T3.MaxSubmissionTypeWeight " +  
				" GROUP BY  T1.AGENCYID, T1.FORCYMONTH,T1.ONCYMONTH, T1.SUBMISSIONTYPEID,T2.SUBMISSIONTYPEWEIGHT " +  
				" ORDER BY T1.AGENCYID,T1.FORCYMONTH,T1.ONCYMONTH " +  
				" UPDATE @TMAXREVISION  " + 
				" SET SUBMISSIONID = T1.SUBMISSIONID  ,VERSION=T1.VERSION  " + 
				" FROM @TMAXREVISION TM   " +
				" INNER JOIN TSUBMISSION T1 ON   T1.AGENCYID =TM.AGENCYID  " + 
				" AND T1.FORCYMONTH=TM.FORCYMONTH  AND T1.ONCYMONTH=TM.ONCYMONTH " +  
				" AND T1.SUBMISSIONTYPEID=TM.SUBMISSIONTYPEID  AND T1.REVISION=TM.REVISION " +  
				" AND T1.FORMID ='798'  AND T1.STATUSID ='P'  " +
				" Insert into @TResultSet (AgencyId, Oncymonth,PointofTimeId, CellValue,Formcellid, DeAccValue) " +
				" Select Tf.AgencyId, tf.OnCymonth,tf.fakePointoftime , CELLVALUE ,tf.FORMCELLID, 0 " +
				" from " +
				" (  SELECT AGENCYID,T3.CELLVALUE, T2.FORMCELLID, T1.ONCymonth , dbo.FGetCYMonth(T1.forcymonth,T2.pointoftimeid) fakePointoftime " +  
				" FROM @TMAXREVISION T1  " +
				" INNER JOIN TFORMCELL T2 ON T2.FORMID = '798' AND T1.VERSION=T2.VERSION AND T2.ROWNUMBER IN ('7','12') " +
				" AND T2.COLUMNNUMBER <>'13'  " + 
				" INNER JOIN TSUBMISSIONDATA798 T3 ON T3.SUBMISSIONID =T1.SUBMISSIONID AND " +
				" T3.FORMCELLID = T2.FORMCELLID  ) tf " + 
				" ORDER BY tf.AgencyId, tf.formcellid, tf.onCYMONTH  " +
				" Insert Into @TMAXREVISIONFinal ( AGENCYID, ONCYMONTH,  PointoftimeId, CellValue ,Formcellid ,  DeAccValue) " +  
				" Select distinct T1.AgencyId, T1.OnCymonth , T1.pointoftimeid, t1.cellvalue, t1.formcellid , " +
				" ISNULL( t1.cellvalue - (Select CellValue from @TResultSet " + 
				" Where AgencyId = T1.AgencyId and Formcellid =T1.Formcellid  " +
				" and Oncymonth=dbo.Fgetnextcymonth(t1.oncymonth,-1) ) , t1.cellvalue) DeAccValue " +
				" from @TResultSet T1 " +
				" $AGENCYLIST$ " +
				" order by t1.Agencyid,t1.formcellid,  t1.oncymonth " +
				" $SUBQUERY$ ";



			// for Regional non IT							
			if (Regional_nonITO > 0)
			{
				//sql_actualfederalfood = sql_actualfederalfood.Replace("$AGENCYLIST$", " AGENCYID IN" + agency_list + " AND" );
				/*sql_actualfederalfood = sql_actualfederalfood.Replace("$SUBQUERY$", " Select sum(CELLVALUE),FORCYMONTH,FORCYMONTH,FORCYMONTH,fakePointoftime " +
					" FROM " +
					" ( " +
					" SELECT T3.CELLVALUE,AGENCYID , T2.FORMCELLID,FORCYMONTH, dbo.FGetCYMonth(T1.forcymonth,T2.pointoftimeid) fakePointoftime " +
					" FROM @TMAXREVISION T1 " +
					" INNER JOIN TFORMCELL T2 ON T2.FORMID = '798' AND T1.VERSION=T2.VERSION AND T2.ROWNUMBER in ('7','12') AND T2.COLUMNNUMBER <>'13' " +
					" INNER JOIN TSUBMISSIONDATA798 T3 ON T3.SUBMISSIONID =T1.SUBMISSIONID AND T3.FORMCELLID = T2.FORMCELLID " +
					" ) tf " +
					" group by tf.FORCYMONTH,tf.fakePointoftime " +
					" order by tf.FORCYMONTH"); */
				/*sql_actualfederalfood = sql_actualfederalfood.Replace("$SUBQUERY$", " Insert into @TMAXREVISIONFinal " +
					" Select sum(CELLVALUE),'AGENCYONLY',tf.COLUMNNUMBER,FORCYMONTH,fakePointoftime " +
					" FROM " +
					" ( " +
					" SELECT T3.CELLVALUE,AGENCYID , t2.COLUMNNUMBER,T1.ONCymonth FORCYMONTH, dbo.FGetCYMonth(T1.forcymonth,T2.pointoftimeid) fakePointoftime " +
					" FROM @TMAXREVISION T1 " +
					" INNER JOIN TFORMCELL T2 ON T2.FORMID = '798' AND T1.VERSION=T2.VERSION AND T2.ROWNUMBER in ('7','12') AND T2.COLUMNNUMBER <>'13' " +
					" INNER JOIN TSUBMISSIONDATA798 T3 ON T3.SUBMISSIONID =T1.SUBMISSIONID AND T3.FORMCELLID = T2.FORMCELLID " +
					" ) tf " +
					" group by tf.COLUMNNUMBER, tf.FORCYMONTH,tf.fakePointoftime " +
					" order by tf.FORCYMONTH " +
					" Select * from @TMAXREVISIONFinal order by FORMCELLID, fakepointoftime,forcymonth ");*/ 

				//new sqlstatements added as per new query
				sql_actualfederalfood = sql_actualfederalfood.Replace("$AGENCYLIST$", " WHERE T1.AGENCYID IN " + agency_list );
				sql_actualfederalfood = sql_actualfederalfood.Replace("$SUBQUERY$"," Select  'USLEVEL' AGENCYID, ONCYMONTH,  T1.PointoftimeId,T2.COLUMNNUMBER ,  Sum(DeAccValue) DeAccValue " + 
					" From @TMAXREVISIONFinal T1 " +
					" INNER JOIN TFORMCELL T2 ON T2.FORMID = '798' " +
					" AND T1.FormCellId = T2.FormCellId " +
					" Group by ONCYMONTH,T1.PointoftimeId,T2.COLUMNNUMBER " +
					" Order by T1.PointoftimeId,T2.COLUMNNUMBER,ONCYMONTH " );

				Regional_nonITO = 0;

			}
			else if(Regional_ITO > 0)   // for Regional IT
			{
				//sql_actualfederalfood = sql_actualfederalfood.Replace("$AGENCYLIST$", " AGENCYID IN" + IT_agency_list + " AND" );
				//original query
				
				
				//new sqlstatements added as per new query
				sql_actualfederalfood = sql_actualfederalfood.Replace("$AGENCYLIST$", " WHERE T1.AGENCYID IN " + IT_agency_list );
				sql_actualfederalfood = sql_actualfederalfood.Replace("$SUBQUERY$"," Select  'USLEVEL' AGENCYID, ONCYMONTH,  T1.PointoftimeId,T2.COLUMNNUMBER ,  Sum(DeAccValue) DeAccValue " + 
					" From @TMAXREVISIONFinal T1 " +
					" INNER JOIN TFORMCELL T2 ON T2.FORMID = '798' " +
					" AND T1.FormCellId = T2.FormCellId " +
					" Group by ONCYMONTH,T1.PointoftimeId,T2.COLUMNNUMBER " +
					" Order by T1.PointoftimeId,T2.COLUMNNUMBER,ONCYMONTH " );

				Regional_ITO = 0;

			}
			else if(Regional_SA_IT >0) //Regional SA and IT
			{
				
				//new sqlstatements added as per new query
				sql_actualfederalfood = sql_actualfederalfood.Replace("$AGENCYLIST$", " WHERE T1.AGENCYID IN " + total_agenices );
				sql_actualfederalfood = sql_actualfederalfood.Replace("$SUBQUERY$"," Select  'USLEVEL' AGENCYID, ONCYMONTH,  T1.PointoftimeId,T2.COLUMNNUMBER ,  Sum(DeAccValue) DeAccValue " + 
					" From @TMAXREVISIONFinal T1 " +
					" INNER JOIN TFORMCELL T2 ON T2.FORMID = '798' " +
					" AND T1.FormCellId = T2.FormCellId " +
					" Group by ONCYMONTH,T1.PointoftimeId,T2.COLUMNNUMBER " +
					" Order by T1.PointoftimeId,T2.COLUMNNUMBER,ONCYMONTH " );

				Regional_SA_IT = 0;

			}
			else if(USnonITO > 0 ) //US NONITO
			{
				
				//new sql statements added due to new query
				sql_actualfederalfood = sql_actualfederalfood.Replace("$AGENCYLIST$", " WHERE T1.AGENCYID NOT LIKE '__990%'");
				sql_actualfederalfood = sql_actualfederalfood.Replace("$SUBQUERY$"," Select  'USLEVEL' AGENCYID, ONCYMONTH,  T1.PointoftimeId,T2.COLUMNNUMBER ,  Sum(DeAccValue) DeAccValue " + 
					" From @TMAXREVISIONFinal T1 " +
					" INNER JOIN TFORMCELL T2 ON T2.FORMID = '798' " +
					" AND T1.FormCellId = T2.FormCellId " +
					" Group by ONCYMONTH,T1.PointoftimeId,T2.COLUMNNUMBER " +
					" Order by T1.PointoftimeId,T2.COLUMNNUMBER,ONCYMONTH " );


				USnonITO = 0;

			}
			else if(USITO > 0) //US ITO
			{
				
				//new sql statements added due to new query
				sql_actualfederalfood = sql_actualfederalfood.Replace("$AGENCYLIST$", " WHERE T1.AGENCYID LIKE '__990%'");
				sql_actualfederalfood = sql_actualfederalfood.Replace("$SUBQUERY$"," Select  'USLEVEL' AGENCYID, ONCYMONTH,  T1.PointoftimeId,T2.COLUMNNUMBER ,  Sum(DeAccValue) DeAccValue " + 
					" From @TMAXREVISIONFinal T1" +
					" INNER JOIN TFORMCELL T2 ON T2.FORMID = '798' " +
					" AND T1.FormCellId = T2.FormCellId " +
					" Group by ONCYMONTH,T1.PointoftimeId,T2.COLUMNNUMBER " +
					" Order by T1.PointoftimeId,T2.COLUMNNUMBER,ONCYMONTH " );

				USITO = 0;
			}
			else if (US_nonITO_ITO > 0)
			{
				
				//sql statements added due to new query
				sql_actualfederalfood = sql_actualfederalfood.Replace("$AGENCYLIST$", "" );
				sql_actualfederalfood = sql_actualfederalfood.Replace("$SUBQUERY$"," Select  'USLEVEL' AGENCYID, ONCYMONTH,  T1.PointoftimeId,T2.COLUMNNUMBER ,  Sum(DeAccValue) DeAccValue " + 
					" From @TMAXREVISIONFinal T1 " +
					" INNER JOIN TFORMCELL T2 ON T2.FORMID = '798' " +
					" AND T1.FormCellId = T2.FormCellId " +
					" Group by ONCYMONTH,T1.PointoftimeId,T2.COLUMNNUMBER " +
					" Order by T1.PointoftimeId,T2.COLUMNNUMBER,ONCYMONTH " );


				US_nonITO_ITO = 0;

			}
			else
			{
				
				//new sqlstatements added as per new query
				sql_actualfederalfood = sql_actualfederalfood.Replace("$AGENCYLIST$", " WHERE T1.AGENCYID IN (" + A_ID+")");
				sql_actualfederalfood = sql_actualfederalfood.Replace("$SUBQUERY$", " Select  'USLEVEL' AGENCYID, ONCYMONTH,  T1.PointoftimeId,T2.COLUMNNUMBER ,SUM(DeAccValue) DeAccValue " +
					" From @TMAXREVISIONFinal T1 " +
					" INNER JOIN TFORMCELL T2 ON T2.FORMID = '798' " +
					" AND T1.FormCellId = T2.FormCellId " +
					" GROUP by T1.PointoftimeId,t2.COLUMNNUMBER,ONCYMONTH  " + 
					" Order by T1.PointoftimeId,t2.COLUMNNUMBER,ONCYMONTH ");

				string find_max_cymonth= " select max(forcymonth) maxforcymonth from Tsubmission798 where  agencyid = '" + A_ID +"'" + 
					" and statusid = 'p' and forcymonth  between " + CYMonthStart + " and " + CYMonthEnd;
				DataSet ds_find_max_cymonth = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,find_max_cymonth);
				GetMonthList(ds_find_max_cymonth.Tables[0].Rows[0][0].ToString());
			}
		

			DataSet dssql_actualfederalfood = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_actualfederalfood);

			
			decimal [,] oriValue = new decimal[12,17];
			decimal [,] calValue = new decimal[12,17];
			decimal [,] finalValue = new decimal[12,5];
			DataTable dt = dssql_actualfederalfood.Tables[0];
			int row=0;
			int col=0;
			//			int startRow = 120;
			//			int startCol = 2;
			int OncyMonth=0;
			int PointofTime =0;
			int [] monthArray= new int[17];
			
			for (int i=0;i<dt.Rows.Count;i++)
			{
				string COLUMNNUMBER = dt.Rows[i]["COLUMNNUMBER"].ToString();
				OncyMonth=Convert.ToInt32(dt.Rows[i]["ONCYMONTH"]);
				PointofTime =Convert.ToInt32(dt.Rows[i]["Pointoftimeid"]);
				monthArray[0]=Convert.ToInt32(PointofTime);
				for (int m=1;m<=16;m++)
				{
					if (monthArray[m-1]%100==12)
						monthArray[m]=monthArray[m-1]+89;
					else
						monthArray[m]=monthArray[m-1]+1;
				}
									
				switch (COLUMNNUMBER)
				{
					case "1": row=0; break;
					case "2": row=1; break;
					case "3": row=2; break;
					case "4": row=3; break;
					case "5": row=4; break;
					case "6": row=5; break;
					case "7": row=6; break;
					case "8": row=7; break;
					case "9": row=8; break;
					case "10": row=9; break;
					case "11": row=10; break;
					default: row=11; break;						
				
				}
				
				
						
					
				
				if (OncyMonth==monthArray[0]) col=0;
				else if (OncyMonth==monthArray[1]) col=1;
				else if (OncyMonth==monthArray[2]) col=2;
				else if (OncyMonth==monthArray[3]) col=3;
				else if (OncyMonth==monthArray[4]) col=4;
				else if (OncyMonth==monthArray[5]) col=5;
				else if (OncyMonth==monthArray[6]) col=6;
				else if (OncyMonth==monthArray[7]) col=7;
				else if (OncyMonth==monthArray[8]) col=8;
				else if (OncyMonth==monthArray[9]) col=9;
				else if (OncyMonth==monthArray[10]) col=10;
				else if (OncyMonth==monthArray[11]) col=11;
				else if (OncyMonth==monthArray[12]) col=12;
				else if (OncyMonth==monthArray[13]) col=13;
				else if (OncyMonth==monthArray[14]) col=14;
				else if (OncyMonth==monthArray[15]) col=15;
				else if (OncyMonth==monthArray[16]) col=16;
				
				oriValue[row,col]=Convert.ToDecimal(dt.Rows[i]["DeAccValue"]);
				if (col<4)
					finalValue[row,col]=oriValue[row,col];
				else
					finalValue[row,4]=finalValue[row,4]+oriValue[row,col];
			}

			for (int r=102;r<114;r++)
			{
				sheet.Cells[r,2].Value = finalValue[r-102,0];
				for (int c=3;c<7;c++)
				{
					if (finalValue[r-102,c-2]!=0)
						sheet.Cells[r,c].Value = finalValue[r-102,c-2];
				}
			}
				
			

		}

		private void actualfederalfood_Prod(SAWorksheet sheet, string A_ID, DataSet dsfed)
		{
			decimal [,] oriValue = new decimal[12,17];
			decimal [,] calValue = new decimal[12,17];
			decimal [,] finalValue = new decimal[12,5];
			//DataTable dt = dsfed.Tables[0];
			
			if ( A_ID == "Agency")
			{
				dt = dsfed.Tables[1];
			}
			else if ( A_ID =="RegionITO")
			{
				dt = dsfed.Tables[2];
			}
			else if (A_ID == "RegionSAITO")//SUM OF (SA,ITO) Region level
			{
				dt = dsfed.Tables[3];
			}
			else if (A_ID=="USSA")//US SA TOTAL
			{
				dt = dsfed.Tables[1];
			}
			else if (A_ID=="USITO")//US ITO TOTAL
			{
				dt = dsfed.Tables[2];				
			}
			else if(A_ID =="USSAITO")//US SUM(SA,ITO)
			{
				dt = dsfed.Tables[3];
			}
			else
			{
				dt = dsfed.Tables[0];

			}
			//DateTable dt = dtfed;
			int row=0;
			int col=0;
			//			int startRow = 120;
			//			int startCol = 2;
			int OncyMonth=0;
			int PointofTime =0;
			int [] monthArray= new int[17];

			for (int i=0;i<dt.Rows.Count;i++)
			{
				if ( dt.Rows[i]["ColumnNumber"].ToString().Length < 3 )
				{
					if ( A_ID != "Agency" && A_ID != "RegionITO" && A_ID !="RegionSAITO" && A_ID !="USSA" && A_ID!="USITO" && A_ID!="USSAITO")
					{
						if ( dt.Rows[i]["AgencyId"].ToString().Trim() == A_ID.Trim() ) 
						{
							string COLUMNNUMBER = dt.Rows[i]["ColumnNumber"].ToString();
							OncyMonth=Convert.ToInt32(dt.Rows[i]["ONCYMONTH"]);
							PointofTime =Convert.ToInt32(dt.Rows[i]["Pointoftimeid"]);
							monthArray[0]=Convert.ToInt32(PointofTime);
							for (int m=1;m<=16;m++)
							{
								if (monthArray[m-1]%100==12)
									monthArray[m]=monthArray[m-1]+89;
								else
									monthArray[m]=monthArray[m-1]+1;
							}
									
							switch (COLUMNNUMBER)
							{
								case "1": row=0; break;
								case "2": row=1; break;
								case "3": row=2; break;
								case "4": row=3; break;
								case "5": row=4; break;
								case "6": row=5; break;
								case "7": row=6; break;
								case "8": row=7; break;
								case "9": row=8; break;
								case "10": row=9; break;
								case "11": row=10; break;
								default: row=11; break;						
				
							}
				
				
						
					
				
							if (OncyMonth==monthArray[0]) col=0;
							else if (OncyMonth==monthArray[1]) col=1;
							else if (OncyMonth==monthArray[2]) col=2;
							else if (OncyMonth==monthArray[3]) col=3;
							else if (OncyMonth==monthArray[4]) col=4;
							else if (OncyMonth==monthArray[5]) col=5;
							else if (OncyMonth==monthArray[6]) col=6;
							else if (OncyMonth==monthArray[7]) col=7;
							else if (OncyMonth==monthArray[8]) col=8;
							else if (OncyMonth==monthArray[9]) col=9;
							else if (OncyMonth==monthArray[10]) col=10;
							else if (OncyMonth==monthArray[11]) col=11;
							else if (OncyMonth==monthArray[12]) col=12;
							else if (OncyMonth==monthArray[13]) col=13;
							else if (OncyMonth==monthArray[14]) col=14;
							else if (OncyMonth==monthArray[15]) col=15;
							else if (OncyMonth==monthArray[16]) col=16;
				
							oriValue[row,col]=Convert.ToDecimal(dt.Rows[i]["DeAccValue"]);
							if (col<4)
								finalValue[row,col]=oriValue[row,col];
							else
								finalValue[row,4]=finalValue[row,4]+oriValue[row,col];
						}
					}//closing agency!="AID"
					else if (A_ID=="USSAITO")
					{
						string COLUMNNUMBER = dt.Rows[i]["ColumnNumber"].ToString();
						OncyMonth=Convert.ToInt32(dt.Rows[i]["ONCYMONTH"]);
						PointofTime =Convert.ToInt32(dt.Rows[i]["Pointoftimeid"]);
						monthArray[0]=Convert.ToInt32(PointofTime);
						for (int m=1;m<=16;m++)
						{
							if (monthArray[m-1]%100==12)
								monthArray[m]=monthArray[m-1]+89;
							else
								monthArray[m]=monthArray[m-1]+1;
						}
									
						switch (COLUMNNUMBER)
						{
							case "1": row=0; break;
							case "2": row=1; break;
							case "3": row=2; break;
							case "4": row=3; break;
							case "5": row=4; break;
							case "6": row=5; break;
							case "7": row=6; break;
							case "8": row=7; break;
							case "9": row=8; break;
							case "10": row=9; break;
							case "11": row=10; break;
							default: row=11; break;						
				
						}
				
				
						
					
				
						if (OncyMonth==monthArray[0]) col=0;
						else if (OncyMonth==monthArray[1]) col=1;
						else if (OncyMonth==monthArray[2]) col=2;
						else if (OncyMonth==monthArray[3]) col=3;
						else if (OncyMonth==monthArray[4]) col=4;
						else if (OncyMonth==monthArray[5]) col=5;
						else if (OncyMonth==monthArray[6]) col=6;
						else if (OncyMonth==monthArray[7]) col=7;
						else if (OncyMonth==monthArray[8]) col=8;
						else if (OncyMonth==monthArray[9]) col=9;
						else if (OncyMonth==monthArray[10]) col=10;
						else if (OncyMonth==monthArray[11]) col=11;
						else if (OncyMonth==monthArray[12]) col=12;
						else if (OncyMonth==monthArray[13]) col=13;
						else if (OncyMonth==monthArray[14]) col=14;
						else if (OncyMonth==monthArray[15]) col=15;
						else if (OncyMonth==monthArray[16]) col=16;
				
						oriValue[row,col]=Convert.ToDecimal(dt.Rows[i]["DeAccValue"]);
						if (col<4)
							finalValue[row,col]=oriValue[row,col];
						else
							finalValue[row,4]=finalValue[row,4]+oriValue[row,col];
					}//Closing A_ID=="USSAITO"
					else if (A_ID=="USITO")
					{
						string COLUMNNUMBER = dt.Rows[i]["ColumnNumber"].ToString();
						OncyMonth=Convert.ToInt32(dt.Rows[i]["ONCYMONTH"]);
						PointofTime =Convert.ToInt32(dt.Rows[i]["Pointoftimeid"]);
						monthArray[0]=Convert.ToInt32(PointofTime);
						for (int m=1;m<=16;m++)
						{
							if (monthArray[m-1]%100==12)
								monthArray[m]=monthArray[m-1]+89;
							else
								monthArray[m]=monthArray[m-1]+1;
						}
									
						switch (COLUMNNUMBER)
						{
							case "1": row=0; break;
							case "2": row=1; break;
							case "3": row=2; break;
							case "4": row=3; break;
							case "5": row=4; break;
							case "6": row=5; break;
							case "7": row=6; break;
							case "8": row=7; break;
							case "9": row=8; break;
							case "10": row=9; break;
							case "11": row=10; break;
							default: row=11; break;						
				
						}
				
				
						
					
				
						if (OncyMonth==monthArray[0]) col=0;
						else if (OncyMonth==monthArray[1]) col=1;
						else if (OncyMonth==monthArray[2]) col=2;
						else if (OncyMonth==monthArray[3]) col=3;
						else if (OncyMonth==monthArray[4]) col=4;
						else if (OncyMonth==monthArray[5]) col=5;
						else if (OncyMonth==monthArray[6]) col=6;
						else if (OncyMonth==monthArray[7]) col=7;
						else if (OncyMonth==monthArray[8]) col=8;
						else if (OncyMonth==monthArray[9]) col=9;
						else if (OncyMonth==monthArray[10]) col=10;
						else if (OncyMonth==monthArray[11]) col=11;
						else if (OncyMonth==monthArray[12]) col=12;
						else if (OncyMonth==monthArray[13]) col=13;
						else if (OncyMonth==monthArray[14]) col=14;
						else if (OncyMonth==monthArray[15]) col=15;
						else if (OncyMonth==monthArray[16]) col=16;
				
						oriValue[row,col]=Convert.ToDecimal(dt.Rows[i]["DeAccValue"]);
						if (col<4)
							finalValue[row,col]=oriValue[row,col];
						else
							finalValue[row,4]=finalValue[row,4]+oriValue[row,col];
					}// Closing A_ID=="USITO"
					else if (A_ID=="USSA")
					{
						string COLUMNNUMBER = dt.Rows[i]["ColumnNumber"].ToString();
						OncyMonth=Convert.ToInt32(dt.Rows[i]["ONCYMONTH"]);
						PointofTime =Convert.ToInt32(dt.Rows[i]["Pointoftimeid"]);
						monthArray[0]=Convert.ToInt32(PointofTime);
						for (int m=1;m<=16;m++)
						{
							if (monthArray[m-1]%100==12)
								monthArray[m]=monthArray[m-1]+89;
							else
								monthArray[m]=monthArray[m-1]+1;
						}
									
						switch (COLUMNNUMBER)
						{
							case "1": row=0; break;
							case "2": row=1; break;
							case "3": row=2; break;
							case "4": row=3; break;
							case "5": row=4; break;
							case "6": row=5; break;
							case "7": row=6; break;
							case "8": row=7; break;
							case "9": row=8; break;
							case "10": row=9; break;
							case "11": row=10; break;
							default: row=11; break;						
				
						}				
						if (OncyMonth==monthArray[0]) col=0;
						else if (OncyMonth==monthArray[1]) col=1;
						else if (OncyMonth==monthArray[2]) col=2;
						else if (OncyMonth==monthArray[3]) col=3;
						else if (OncyMonth==monthArray[4]) col=4;
						else if (OncyMonth==monthArray[5]) col=5;
						else if (OncyMonth==monthArray[6]) col=6;
						else if (OncyMonth==monthArray[7]) col=7;
						else if (OncyMonth==monthArray[8]) col=8;
						else if (OncyMonth==monthArray[9]) col=9;
						else if (OncyMonth==monthArray[10]) col=10;
						else if (OncyMonth==monthArray[11]) col=11;
						else if (OncyMonth==monthArray[12]) col=12;
						else if (OncyMonth==monthArray[13]) col=13;
						else if (OncyMonth==monthArray[14]) col=14;
						else if (OncyMonth==monthArray[15]) col=15;
						else if (OncyMonth==monthArray[16]) col=16;
				
						oriValue[row,col]=Convert.ToDecimal(dt.Rows[i]["DeAccValue"]);
						if (col<4)
							finalValue[row,col]=oriValue[row,col];
						else
							finalValue[row,4]=finalValue[row,4]+oriValue[row,col];

					} //closing (A_ID=="USSA")
					else if (A_ID =="RegionSAITO") 
					{
						string COLUMNNUMBER = dt.Rows[i]["ColumnNumber"].ToString();
						OncyMonth=Convert.ToInt32(dt.Rows[i]["ONCYMONTH"]);
						PointofTime =Convert.ToInt32(dt.Rows[i]["Pointoftimeid"]);
						monthArray[0]=Convert.ToInt32(PointofTime);
						for (int m=1;m<=16;m++)
						{
							if (monthArray[m-1]%100==12)
								monthArray[m]=monthArray[m-1]+89;
							else
								monthArray[m]=monthArray[m-1]+1;
						}
									
						switch (COLUMNNUMBER)
						{
							case "1": row=0; break;
							case "2": row=1; break;
							case "3": row=2; break;
							case "4": row=3; break;
							case "5": row=4; break;
							case "6": row=5; break;
							case "7": row=6; break;
							case "8": row=7; break;
							case "9": row=8; break;
							case "10": row=9; break;
							case "11": row=10; break;
							default: row=11; break;						
				
						}				
						if (OncyMonth==monthArray[0]) col=0;
						else if (OncyMonth==monthArray[1]) col=1;
						else if (OncyMonth==monthArray[2]) col=2;
						else if (OncyMonth==monthArray[3]) col=3;
						else if (OncyMonth==monthArray[4]) col=4;
						else if (OncyMonth==monthArray[5]) col=5;
						else if (OncyMonth==monthArray[6]) col=6;
						else if (OncyMonth==monthArray[7]) col=7;
						else if (OncyMonth==monthArray[8]) col=8;
						else if (OncyMonth==monthArray[9]) col=9;
						else if (OncyMonth==monthArray[10]) col=10;
						else if (OncyMonth==monthArray[11]) col=11;
						else if (OncyMonth==monthArray[12]) col=12;
						else if (OncyMonth==monthArray[13]) col=13;
						else if (OncyMonth==monthArray[14]) col=14;
						else if (OncyMonth==monthArray[15]) col=15;
						else if (OncyMonth==monthArray[16]) col=16;
				
						oriValue[row,col]=Convert.ToDecimal(dt.Rows[i]["DeAccValue"]);
						if (col<4)
							finalValue[row,col]=oriValue[row,col];
						else
							finalValue[row,4]=finalValue[row,4]+oriValue[row,col];

					}// closing  ( A_ID =="RegionSAITO")
					else if ( A_ID =="RegionITO")
					{
						string COLUMNNUMBER = dt.Rows[i]["ColumnNumber"].ToString();
						OncyMonth=Convert.ToInt32(dt.Rows[i]["ONCYMONTH"]);
						PointofTime =Convert.ToInt32(dt.Rows[i]["Pointoftimeid"]);
						monthArray[0]=Convert.ToInt32(PointofTime);
						for (int m=1;m<=16;m++)
						{
							if (monthArray[m-1]%100==12)
								monthArray[m]=monthArray[m-1]+89;
							else
								monthArray[m]=monthArray[m-1]+1;
						}
									
						switch (COLUMNNUMBER)
						{
							case "1": row=0; break;
							case "2": row=1; break;
							case "3": row=2; break;
							case "4": row=3; break;
							case "5": row=4; break;
							case "6": row=5; break;
							case "7": row=6; break;
							case "8": row=7; break;
							case "9": row=8; break;
							case "10": row=9; break;
							case "11": row=10; break;
							default: row=11; break;						
				
						}					
					
				
						if (OncyMonth==monthArray[0]) col=0;
						else if (OncyMonth==monthArray[1]) col=1;
						else if (OncyMonth==monthArray[2]) col=2;
						else if (OncyMonth==monthArray[3]) col=3;
						else if (OncyMonth==monthArray[4]) col=4;
						else if (OncyMonth==monthArray[5]) col=5;
						else if (OncyMonth==monthArray[6]) col=6;
						else if (OncyMonth==monthArray[7]) col=7;
						else if (OncyMonth==monthArray[8]) col=8;
						else if (OncyMonth==monthArray[9]) col=9;
						else if (OncyMonth==monthArray[10]) col=10;
						else if (OncyMonth==monthArray[11]) col=11;
						else if (OncyMonth==monthArray[12]) col=12;
						else if (OncyMonth==monthArray[13]) col=13;
						else if (OncyMonth==monthArray[14]) col=14;
						else if (OncyMonth==monthArray[15]) col=15;
						else if (OncyMonth==monthArray[16]) col=16;
				
						oriValue[row,col]=Convert.ToDecimal(dt.Rows[i]["DeAccValue"]);
						if (col<4)
							finalValue[row,col]=oriValue[row,col];
						else
							finalValue[row,4]=finalValue[row,4]+oriValue[row,col];

					} // closing  ( A_ID =="RegionITO")
					else
					{
						string COLUMNNUMBER = dt.Rows[i]["ColumnNumber"].ToString();
						OncyMonth=Convert.ToInt32(dt.Rows[i]["ONCYMONTH"]);
						PointofTime =Convert.ToInt32(dt.Rows[i]["Pointoftimeid"]);
						monthArray[0]=Convert.ToInt32(PointofTime);
						for (int m=1;m<=16;m++)
						{
							if (monthArray[m-1]%100==12)
								monthArray[m]=monthArray[m-1]+89;
							else
								monthArray[m]=monthArray[m-1]+1;
						}
									
						switch (COLUMNNUMBER)
						{
							case "1": row=0; break;
							case "2": row=1; break;
							case "3": row=2; break;
							case "4": row=3; break;
							case "5": row=4; break;
							case "6": row=5; break;
							case "7": row=6; break;
							case "8": row=7; break;
							case "9": row=8; break;
							case "10": row=9; break;
							case "11": row=10; break;
							default: row=11; break;						
				
						}			
				
						if (OncyMonth==monthArray[0]) col=0;
						else if (OncyMonth==monthArray[1]) col=1;
						else if (OncyMonth==monthArray[2]) col=2;
						else if (OncyMonth==monthArray[3]) col=3;
						else if (OncyMonth==monthArray[4]) col=4;
						else if (OncyMonth==monthArray[5]) col=5;
						else if (OncyMonth==monthArray[6]) col=6;
						else if (OncyMonth==monthArray[7]) col=7;
						else if (OncyMonth==monthArray[8]) col=8;
						else if (OncyMonth==monthArray[9]) col=9;
						else if (OncyMonth==monthArray[10]) col=10;
						else if (OncyMonth==monthArray[11]) col=11;
						else if (OncyMonth==monthArray[12]) col=12;
						else if (OncyMonth==monthArray[13]) col=13;
						else if (OncyMonth==monthArray[14]) col=14;
						else if (OncyMonth==monthArray[15]) col=15;
						else if (OncyMonth==monthArray[16]) col=16;
				
						oriValue[row,col]=Convert.ToDecimal(dt.Rows[i]["DeAccValue"]);
						if (col<4)
							finalValue[row,col]=oriValue[row,col];
						else
							finalValue[row,4]=finalValue[row,4]+oriValue[row,col];

					}
				}//closing length loop
				
				
			}//closing for loop

			for (int r=102;r<114;r++)
			{
				sheet.Cells[r,2].Value = finalValue[r-102,0];
				for (int c=3;c<7;c++)
				{
					if (finalValue[r-102,c-2]!=0)
						sheet.Cells[r,c].Value = finalValue[r-102,c-2];
				}
			}
			
			//Added on 7Th April 06
			//replacing zero's by blank in first column (actual federal food outlays)
			if( Convert.ToInt32(sheet.Cells[102,2].Value) == 0 )
			{sheet.Cells[102,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[103,2].Value) == 0 )
			{sheet.Cells[103,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[104,2].Value) == 0 )
			{sheet.Cells[104,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[105,2].Value) == 0 )
			{sheet.Cells[105,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[106,2].Value) == 0 )
			{sheet.Cells[106,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[107,2].Value) == 0 )
			{sheet.Cells[107,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[108,2].Value) == 0 )
			{sheet.Cells[108,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[109,2].Value) == 0 )
			{sheet.Cells[109,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[110,2].Value) == 0 )
			{sheet.Cells[110,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[111,2].Value) == 0 )
			{sheet.Cells[111,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[112,2].Value) == 0 )
			{sheet.Cells[112,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[113,2].Value) == 0 )
			{sheet.Cells[113,2].Value ="";}
		}

		private void actualrebatesBilled_Prod(SAWorksheet sheet, string A_ID, DataSet rebateds)
		{
			decimal [,] oriValue = new decimal[12,17];
			decimal [,] calValue = new decimal[12,17];
			decimal [,] finalValue = new decimal[12,5];
			decimal [,] Total1 = new decimal[12,5];
			decimal [,] Total2 = new decimal[12,5];
			if ( A_ID == "Agency")//SA Region
			{
				dt = rebateds.Tables[1];
			}
			else if ( A_ID =="RegionITO")//ITO Region
			{
				dt = rebateds.Tables[2];
			}
			else if (A_ID == "RegionSAITO")//SUM OF (SA,ITO) Region level
			{
				dt = rebateds.Tables[3];
			}
			else if (A_ID=="USSA")//US SA TOTAL
			{
				dt = rebateds.Tables[1];
			}
			else if (A_ID=="USITO")//US ITO TOTAL
			{
				dt = rebateds.Tables[2];				
			}	
			else if(A_ID =="USSAITO")//US SUM(SA,ITO)
			{
				dt = rebateds.Tables[3];
			}
			else // Individual State
			{
				dt = rebateds.Tables[0];

			}
			int row=0;
			int col=0;
			//			int startRow = 120;
			//			int startCol = 2;
			int OncyMonth=0;
			int PointofTime =0;
			int [] monthArray= new int[17];

			for (int i=0;i<dt.Rows.Count;i++)
			{
				if ( dt.Rows[i]["ColumnNumber"].ToString().Length > 2 )
				{
					if ( A_ID != "Agency" &&  A_ID != "RegionITO" && A_ID!="RegionSAITO" && A_ID != "USSA" && A_ID!="USITO" && A_ID!= "USSAITO" )
					{
						if ( dt.Rows[i]["AgencyId"].ToString().Trim() == A_ID.Trim()) //|| A_ID.Trim() == "Agency" )
						{

							string formcellid = dt.Rows[i]["ColumnNumber"].ToString();
							OncyMonth=Convert.ToInt32(dt.Rows[i]["ONCYMONTH"]);
							PointofTime =Convert.ToInt32(dt.Rows[i]["Pointoftimeid"]);
							monthArray[0]=Convert.ToInt32(PointofTime);
							for (int m=1;m<=16;m++)
							{
								if (monthArray[m-1]%100==12)
									monthArray[m]=monthArray[m-1]+89;
								else
									monthArray[m]=monthArray[m-1]+1;
							}
							if (formcellid.Length==14)
							{					
								switch (formcellid.Substring(13,1))
								{
									case "1": row=0; break;
									case "2": row=1; break;
									case "3": row=2; break;
									case "4": row=3; break;
									case "5": row=4; break;
									case "6": row=5; break;
									case "7": row=6; break;
									case "8": row=7; break;
									default: row=8; break;
				
								}
							}
							if (formcellid.Length==15)
							{					
								switch (formcellid.Substring(13,2))
								{
									case "10": row=9; break;
									case "11": row=10; break;
									default: row=11; break;
								}
							}
				
							if (OncyMonth==monthArray[0]) col=0;
							else if (OncyMonth==monthArray[1]) col=1;
							else if (OncyMonth==monthArray[2]) col=2;
							else if (OncyMonth==monthArray[3]) col=3;
							else if (OncyMonth==monthArray[4]) col=4;
							else if (OncyMonth==monthArray[5]) col=5;
							else if (OncyMonth==monthArray[6]) col=6;
							else if (OncyMonth==monthArray[7]) col=7;
							else if (OncyMonth==monthArray[8]) col=8;
							else if (OncyMonth==monthArray[9]) col=9;
							else if (OncyMonth==monthArray[10]) col=10;
							else if (OncyMonth==monthArray[11]) col=11;
							else if (OncyMonth==monthArray[12]) col=12;
							else if (OncyMonth==monthArray[13]) col=13;
							else if (OncyMonth==monthArray[14]) col=14;
							else if (OncyMonth==monthArray[15]) col=15;
							else if (OncyMonth==monthArray[16]) col=16;
				
							oriValue[row,col]=Convert.ToDecimal(dt.Rows[i]["DeAccValue"]);
							if (col<4)
								finalValue[row,col]=oriValue[row,col];
							else
								finalValue[row,4]=finalValue[row,4]+oriValue[row,col];
						}
					
					}//if ( A_ID != "Agency")
					else if (A_ID == "USSAITO")
					{
						string formcellid = dt.Rows[i]["ColumnNumber"].ToString();
						OncyMonth=Convert.ToInt32(dt.Rows[i]["ONCYMONTH"]);
						PointofTime =Convert.ToInt32(dt.Rows[i]["Pointoftimeid"]);
						monthArray[0]=Convert.ToInt32(PointofTime);
						for (int m=1;m<=16;m++)
						{
							if (monthArray[m-1]%100==12)
								monthArray[m]=monthArray[m-1]+89;
							else
								monthArray[m]=monthArray[m-1]+1;
						}
						if (formcellid.Length==14)
						{					
							switch (formcellid.Substring(13,1))
							{
								case "1": row=0; break;
								case "2": row=1; break;
								case "3": row=2; break;
								case "4": row=3; break;
								case "5": row=4; break;
								case "6": row=5; break;
								case "7": row=6; break;
								case "8": row=7; break;
								default: row=8; break;
				
							}
						}
						if (formcellid.Length==15)
						{					
							switch (formcellid.Substring(13,2))
							{
								case "10": row=9; break;
								case "11": row=10; break;
								default: row=11; break;
							}
						}
				
						if (OncyMonth==monthArray[0]) col=0;
						else if (OncyMonth==monthArray[1]) col=1;
						else if (OncyMonth==monthArray[2]) col=2;
						else if (OncyMonth==monthArray[3]) col=3;
						else if (OncyMonth==monthArray[4]) col=4;
						else if (OncyMonth==monthArray[5]) col=5;
						else if (OncyMonth==monthArray[6]) col=6;
						else if (OncyMonth==monthArray[7]) col=7;
						else if (OncyMonth==monthArray[8]) col=8;
						else if (OncyMonth==monthArray[9]) col=9;
						else if (OncyMonth==monthArray[10]) col=10;
						else if (OncyMonth==monthArray[11]) col=11;
						else if (OncyMonth==monthArray[12]) col=12;
						else if (OncyMonth==monthArray[13]) col=13;
						else if (OncyMonth==monthArray[14]) col=14;
						else if (OncyMonth==monthArray[15]) col=15;
						else if (OncyMonth==monthArray[16]) col=16;
				
						oriValue[row,col]=Convert.ToDecimal(dt.Rows[i]["DeAccValue"]);
						if (col<4)
							finalValue[row,col]=oriValue[row,col];
						else
							finalValue[row,4]=finalValue[row,4]+oriValue[row,col];
					}//Closing A_ID=="USSAITO"
					else if (A_ID == "USSA")
					{
						string formcellid = dt.Rows[i]["ColumnNumber"].ToString();
						OncyMonth=Convert.ToInt32(dt.Rows[i]["ONCYMONTH"]);
						PointofTime =Convert.ToInt32(dt.Rows[i]["Pointoftimeid"]);
						monthArray[0]=Convert.ToInt32(PointofTime);
						for (int m=1;m<=16;m++)
						{
							if (monthArray[m-1]%100==12)
								monthArray[m]=monthArray[m-1]+89;
							else
								monthArray[m]=monthArray[m-1]+1;
						}
						if (formcellid.Length==14)
						{					
							switch (formcellid.Substring(13,1))
							{
								case "1": row=0; break;
								case "2": row=1; break;
								case "3": row=2; break;
								case "4": row=3; break;
								case "5": row=4; break;
								case "6": row=5; break;
								case "7": row=6; break;
								case "8": row=7; break;
								default: row=8; break;
				
							}
						}
						if (formcellid.Length==15)
						{					
							switch (formcellid.Substring(13,2))
							{
								case "10": row=9; break;
								case "11": row=10; break;
								default: row=11; break;
							}
						}
				
						if (OncyMonth==monthArray[0]) col=0;
						else if (OncyMonth==monthArray[1]) col=1;
						else if (OncyMonth==monthArray[2]) col=2;
						else if (OncyMonth==monthArray[3]) col=3;
						else if (OncyMonth==monthArray[4]) col=4;
						else if (OncyMonth==monthArray[5]) col=5;
						else if (OncyMonth==monthArray[6]) col=6;
						else if (OncyMonth==monthArray[7]) col=7;
						else if (OncyMonth==monthArray[8]) col=8;
						else if (OncyMonth==monthArray[9]) col=9;
						else if (OncyMonth==monthArray[10]) col=10;
						else if (OncyMonth==monthArray[11]) col=11;
						else if (OncyMonth==monthArray[12]) col=12;
						else if (OncyMonth==monthArray[13]) col=13;
						else if (OncyMonth==monthArray[14]) col=14;
						else if (OncyMonth==monthArray[15]) col=15;
						else if (OncyMonth==monthArray[16]) col=16;
				
						oriValue[row,col]=Convert.ToDecimal(dt.Rows[i]["DeAccValue"]);
						if (col<4)
							finalValue[row,col]=oriValue[row,col];
						else
							finalValue[row,4]=finalValue[row,4]+oriValue[row,col];

					}//closing (A_ID == "USSA")
					else if(A_ID=="USITO")
					{
						string formcellid = dt.Rows[i]["ColumnNumber"].ToString();
						OncyMonth=Convert.ToInt32(dt.Rows[i]["ONCYMONTH"]);
						PointofTime =Convert.ToInt32(dt.Rows[i]["Pointoftimeid"]);
						monthArray[0]=Convert.ToInt32(PointofTime);
						for (int m=1;m<=16;m++)
						{
							if (monthArray[m-1]%100==12)
								monthArray[m]=monthArray[m-1]+89;
							else
								monthArray[m]=monthArray[m-1]+1;
						}
						if (formcellid.Length==14)
						{					
							switch (formcellid.Substring(13,1))
							{
								case "1": row=0; break;
								case "2": row=1; break;
								case "3": row=2; break;
								case "4": row=3; break;
								case "5": row=4; break;
								case "6": row=5; break;
								case "7": row=6; break;
								case "8": row=7; break;
								default: row=8; break;
				
							}
						}
						if (formcellid.Length==15)
						{					
							switch (formcellid.Substring(13,2))
							{
								case "10": row=9; break;
								case "11": row=10; break;
								default: row=11; break;
							}
						}
				
						if (OncyMonth==monthArray[0]) col=0;
						else if (OncyMonth==monthArray[1]) col=1;
						else if (OncyMonth==monthArray[2]) col=2;
						else if (OncyMonth==monthArray[3]) col=3;
						else if (OncyMonth==monthArray[4]) col=4;
						else if (OncyMonth==monthArray[5]) col=5;
						else if (OncyMonth==monthArray[6]) col=6;
						else if (OncyMonth==monthArray[7]) col=7;
						else if (OncyMonth==monthArray[8]) col=8;
						else if (OncyMonth==monthArray[9]) col=9;
						else if (OncyMonth==monthArray[10]) col=10;
						else if (OncyMonth==monthArray[11]) col=11;
						else if (OncyMonth==monthArray[12]) col=12;
						else if (OncyMonth==monthArray[13]) col=13;
						else if (OncyMonth==monthArray[14]) col=14;
						else if (OncyMonth==monthArray[15]) col=15;
						else if (OncyMonth==monthArray[16]) col=16;
				
						oriValue[row,col]=Convert.ToDecimal(dt.Rows[i]["DeAccValue"]);
						if (col<4)
							finalValue[row,col]=oriValue[row,col];
						else
							finalValue[row,4]=finalValue[row,4]+oriValue[row,col];

					}// Closing A_ID=="USITO"
					else if (A_ID =="RegionSAITO") //Sum of (SA+ITO) Region Level
					{
						string formcellid = dt.Rows[i]["ColumnNumber"].ToString();
						OncyMonth=Convert.ToInt32(dt.Rows[i]["ONCYMONTH"]);
						PointofTime =Convert.ToInt32(dt.Rows[i]["Pointoftimeid"]);
						monthArray[0]=Convert.ToInt32(PointofTime);
						for (int m=1;m<=16;m++)
						{
							if (monthArray[m-1]%100==12)
								monthArray[m]=monthArray[m-1]+89;
							else
								monthArray[m]=monthArray[m-1]+1;
						}
						if (formcellid.Length==14)
						{					
							switch (formcellid.Substring(13,1))
							{
								case "1": row=0; break;
								case "2": row=1; break;
								case "3": row=2; break;
								case "4": row=3; break;
								case "5": row=4; break;
								case "6": row=5; break;
								case "7": row=6; break;
								case "8": row=7; break;
								default: row=8; break;
				
							}
						}
						if (formcellid.Length==15)
						{					
							switch (formcellid.Substring(13,2))
							{
								case "10": row=9; break;
								case "11": row=10; break;
								default: row=11; break;
							}
						}
				
						if (OncyMonth==monthArray[0]) col=0;
						else if (OncyMonth==monthArray[1]) col=1;
						else if (OncyMonth==monthArray[2]) col=2;
						else if (OncyMonth==monthArray[3]) col=3;
						else if (OncyMonth==monthArray[4]) col=4;
						else if (OncyMonth==monthArray[5]) col=5;
						else if (OncyMonth==monthArray[6]) col=6;
						else if (OncyMonth==monthArray[7]) col=7;
						else if (OncyMonth==monthArray[8]) col=8;
						else if (OncyMonth==monthArray[9]) col=9;
						else if (OncyMonth==monthArray[10]) col=10;
						else if (OncyMonth==monthArray[11]) col=11;
						else if (OncyMonth==monthArray[12]) col=12;
						else if (OncyMonth==monthArray[13]) col=13;
						else if (OncyMonth==monthArray[14]) col=14;
						else if (OncyMonth==monthArray[15]) col=15;
						else if (OncyMonth==monthArray[16]) col=16;
				
						oriValue[row,col]=Convert.ToDecimal(dt.Rows[i]["DeAccValue"]);
						if (col<4)
							finalValue[row,col]=oriValue[row,col];
						else
							finalValue[row,4]=finalValue[row,4]+oriValue[row,col];
					}// closing ( A_ID =="RegionSAITO")
					else if ( A_ID =="RegionITO")
					{
						string formcellid = dt.Rows[i]["ColumnNumber"].ToString();
						OncyMonth=Convert.ToInt32(dt.Rows[i]["ONCYMONTH"]);
						PointofTime =Convert.ToInt32(dt.Rows[i]["Pointoftimeid"]);
						monthArray[0]=Convert.ToInt32(PointofTime);
						for (int m=1;m<=16;m++)
						{
							if (monthArray[m-1]%100==12)
								monthArray[m]=monthArray[m-1]+89;
							else
								monthArray[m]=monthArray[m-1]+1;
						}
						if (formcellid.Length==14)
						{					
							switch (formcellid.Substring(13,1))
							{
								case "1": row=0; break;
								case "2": row=1; break;
								case "3": row=2; break;
								case "4": row=3; break;
								case "5": row=4; break;
								case "6": row=5; break;
								case "7": row=6; break;
								case "8": row=7; break;
								default: row=8; break;
				
							}
						}
						if (formcellid.Length==15)
						{					
							switch (formcellid.Substring(13,2))
							{
								case "10": row=9; break;
								case "11": row=10; break;
								default: row=11; break;
							}
						}
				
						if (OncyMonth==monthArray[0]) col=0;
						else if (OncyMonth==monthArray[1]) col=1;
						else if (OncyMonth==monthArray[2]) col=2;
						else if (OncyMonth==monthArray[3]) col=3;
						else if (OncyMonth==monthArray[4]) col=4;
						else if (OncyMonth==monthArray[5]) col=5;
						else if (OncyMonth==monthArray[6]) col=6;
						else if (OncyMonth==monthArray[7]) col=7;
						else if (OncyMonth==monthArray[8]) col=8;
						else if (OncyMonth==monthArray[9]) col=9;
						else if (OncyMonth==monthArray[10]) col=10;
						else if (OncyMonth==monthArray[11]) col=11;
						else if (OncyMonth==monthArray[12]) col=12;
						else if (OncyMonth==monthArray[13]) col=13;
						else if (OncyMonth==monthArray[14]) col=14;
						else if (OncyMonth==monthArray[15]) col=15;
						else if (OncyMonth==monthArray[16]) col=16;
				
						oriValue[row,col]=Convert.ToDecimal(dt.Rows[i]["DeAccValue"]);
						if (col<4)
							finalValue[row,col]=oriValue[row,col];
						else
							finalValue[row,4]=finalValue[row,4]+oriValue[row,col];

					} // closing else if (A_ID == "RegionITO)
					else
					{
						string formcellid = dt.Rows[i]["ColumnNumber"].ToString();
						OncyMonth=Convert.ToInt32(dt.Rows[i]["ONCYMONTH"]);
						PointofTime =Convert.ToInt32(dt.Rows[i]["Pointoftimeid"]);
						monthArray[0]=Convert.ToInt32(PointofTime);
						for (int m=1;m<=16;m++)
						{
							if (monthArray[m-1]%100==12)
								monthArray[m]=monthArray[m-1]+89;
							else
								monthArray[m]=monthArray[m-1]+1;
						}
						if (formcellid.Length==14)
						{					
							switch (formcellid.Substring(13,1))
							{
								case "1": row=0; break;
								case "2": row=1; break;
								case "3": row=2; break;
								case "4": row=3; break;
								case "5": row=4; break;
								case "6": row=5; break;
								case "7": row=6; break;
								case "8": row=7; break;
								default: row=8; break;
				
							}
						}
						if (formcellid.Length==15)
						{					
							switch (formcellid.Substring(13,2))
							{
								case "10": row=9; break;
								case "11": row=10; break;
								default: row=11; break;
							}
						}
				
						if (OncyMonth==monthArray[0]) col=0;
						else if (OncyMonth==monthArray[1]) col=1;
						else if (OncyMonth==monthArray[2]) col=2;
						else if (OncyMonth==monthArray[3]) col=3;
						else if (OncyMonth==monthArray[4]) col=4;
						else if (OncyMonth==monthArray[5]) col=5;
						else if (OncyMonth==monthArray[6]) col=6;
						else if (OncyMonth==monthArray[7]) col=7;
						else if (OncyMonth==monthArray[8]) col=8;
						else if (OncyMonth==monthArray[9]) col=9;
						else if (OncyMonth==monthArray[10]) col=10;
						else if (OncyMonth==monthArray[11]) col=11;
						else if (OncyMonth==monthArray[12]) col=12;
						else if (OncyMonth==monthArray[13]) col=13;
						else if (OncyMonth==monthArray[14]) col=14;
						else if (OncyMonth==monthArray[15]) col=15;
						else if (OncyMonth==monthArray[16]) col=16;
				
						oriValue[row,col]=Convert.ToDecimal(dt.Rows[i]["DeAccValue"]);
						if (col<4)
							finalValue[row,col]=oriValue[row,col];
						else
							finalValue[row,4]=finalValue[row,4]+oriValue[row,col];
					}//closing outer else
				}
			} //closing if ( dt.Rows[i]["AGENCYID"].ToString() == agencyPassed)
					

			for (int r=120;r<132;r++)
			{
				sheet.Cells[r,2].Value = finalValue[r-120,0];
				for (int c=3;c<7;c++)
				{
					if (finalValue[r-120,c-2]!=0)
						sheet.Cells[r,c].Value = finalValue[r-120,c-2];
				}
			}

			//replacing zero's by blank in first column (actual rebates billed)
			if( Convert.ToInt32(sheet.Cells[120,2].Value) == 0 )
			{sheet.Cells[120,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[121,2].Value) == 0 )
			{sheet.Cells[121,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[122,2].Value) == 0 )
			{sheet.Cells[122,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[123,2].Value) == 0 )
			{sheet.Cells[123,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[124,2].Value) == 0 )
			{sheet.Cells[124,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[125,2].Value) == 0 )
			{sheet.Cells[125,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[126,2].Value) == 0 )
			{sheet.Cells[126,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[127,2].Value) == 0 )
			{sheet.Cells[127,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[128,2].Value) == 0 )
			{sheet.Cells[128,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[129,2].Value) == 0 )
			{sheet.Cells[129,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[130,2].Value) == 0 )
			{sheet.Cells[130,2].Value ="";}
			if( Convert.ToInt32(sheet.Cells[131,2].Value) == 0 )
			{sheet.Cells[131,2].Value ="";}
			
		}

		//complete dataset for col 32/33/34/35/36
		private void actualrebatesBilled(SAWorksheet sheet, string A_ID)
		{
			
			

		}
							

							
		private void checkAgenciesforsubmission (string AgencyPassed, DataSet DatasetPassed)
		{
			string AgenciesSubmittedData= " Select sd.CellValue,ts.forcymonth, ts.oncymonth, sd.formcellId  " +
				"from dbo.TSubmission798 ts inner join " +
				"dbo.TSubmissionData798 sd on ts.SubmissionId = sd.SubmissionId " +
				"where ts.agencyid='" + AgencyPassed +"' and " +
				"ts.forcymonth =" + CYMonthEnd + 
				" and " +
				"ts.oncymonth = (select max(oncymonth) maxmonth from TSubmission798 "+
				"where agencyid =" + AgencyPassed + " and forcymonth=" + CYMonthEnd  +")"; 

			DataSet dsAgenciesSubmittedData = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, AgenciesSubmittedData);

			if (dsAgenciesSubmittedData.Tables[0].Rows.Count != 0)
			{
				//Calling function to query agency in that particular state
				//State_Agency_Data(AgencyPassed);
			}
			
		}
		
		//FUNCTION USED BY BOTH SA AND ITO AND TOTAL(SA/ITO)
		private string DeAccRowDataUS(string max_cm)//(string validmonth, int rowno)
		{
			

			//code added on 20th March
			if(timeStr.Length ==4 )
			{
				CYMonthEnd = reportYear.ToString() + "09";
			}
			else if (timeStr.Length == 6 )
			{
				CYMonthEnd = timeStr;
			}

			string US_SA_ITO = "DECLARE @MaxRevision TABLE   (AgencyId varchar(10), ForCYMonth int, OnCYMonth int, " +
				" SubmissionTypeId varchar(10), Revision int) " +
				" Declare @t Table( AgencyId Varchar(30),TCY varchar(6),OnCyMonth varchar(6)) " +
				" INSERT INTO @T(AgencyId, TCY,OnCymonth) " +
				" select S3.AgencyId, S4.TCY, MAX(OnCYMonth) AS OnCYMonth " +
				" FROM TSubmission798 S3 INNER JOIN " +
				" (select tc.cymonth TCY " +
				" from TCYMonth tc " +
				" where CYMonth between " + CYMonthStart + " AND " + 
				"$YEAREND$" +
				" ) S4 " +
				" ON S3.ForCYMonth = S4.TCY AND " +
				"$AGENCYCONDITION$ " + //S3.AgencyId LIKE '__990%' AND
				" S3.STATUSID='P' " +
				" group by S3.AgencyId, S4.TCY " +
				" INSERT INTO @MaxRevision " +
				" SELECT S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId  " +
				" , MAX(S2.Revision) AS Revision FROM TSubmission798 S2 " +
				" INNER JOIN " +
				" ( " +
				" SELECT AgencyId, TCY,ONCyMonth From @T " +
				" ) S5 " +
				" on S2.AgencyId = S5.AgencyId " +
				" and S2.ForCYMonth = S5.TCY  " +
				" and S2.OnCYMonth = S5.OnCYMonth  " +
				" AND S2.STATUSID='P' " +
				" group by S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId " +
				" ORDER BY S2.AgencyId, S2.ForCYMonth, S2.OnCYMonth, S2.SubmissionTypeId " +
				" declare @AgencyId varchar(10), @NextAgencyId varchar(10) "+
				" declare @ForCYMonth int, @NextForCYMonth int " +
				" SET @AgencyId = '' " +
				" SET @ForCYMonth = 0 " +
				" declare maxrevision_cursor CURSOR FOR  " +
				" SELECT AgencyId, ForCYMonth FROM @MaxRevision "+
				" OPEN maxrevision_cursor  FETCH NEXT FROM maxrevision_cursor INTO @NextAgencyId, @NextForCYMonth " +
				" WHILE @@FETCH_STATUS = 0  " +
				" BEGIN  "+
				" IF @AgencyId = @NextAgencyId AND @ForCYMonth = @NextForCYMonth " +
				" BEGIN   " +
				" DELETE @MaxRevision  WHERE CURRENT of maxrevision_cursor " +
				" END  " +
				" SET @AgencyId = @NextAgencyId  " +
				" SET @ForCYMonth = @NextForCYMonth " +
				" FETCH NEXT FROM maxrevision_cursor INTO @NextAgencyId, @NextForCYMonth " +
				" END CLOSE maxrevision_cursor  " +
				" DEALLOCATE maxrevision_cursor  " +
				" select sum(CellValue),t3.FormCellId,t3.ForCYMonth  " +
				" from ( " +
				" SELECT SD.CellValue, S6.ForCYMonth,S.Name AS StateName,  A.Name AS AgencyName, " +
				" SD.FormCellId  FROM TSubmission798 S1  INNER JOIN @MaxRevision S6 " +
				" ON S1.AgencyId = S6.AgencyId  AND	S1.ForCYMonth = S6.ForCYMonth " +
				" AND S1.OnCYMonth = S6.OnCYMonth  AND S1.SubmissionTypeId = S6.SubmissionTypeId " +
				" AND S1.Revision = S6.Revision  AND S1.STATUSID='P' INNER JOIN TSubmissionData798 SD " +
				" ON S1.SubmissionId = SD.SubmissionId AND SD.formcellId like '798.%.26.13'  " +
				" INNER JOIN TAgency A ON S1.AgencyId = A.AgencyId  " +
				" INNER JOIN TState S ON A.StateId = S.StateId " +
				" ) t3 group by t3.FormCellId,t3.ForCYMonth order by  t3.ForCYMonth desc";
			//Changed position
			

			if(US>0) // When US Total
			{
				US_SA_ITO= US_SA_ITO.Replace("$AGENCYLIST$","");
				US_SA_ITO= US_SA_ITO.Replace("$AGENCYCONDITION$","");
				string sub_query=" select distinct Max(ForCYMonth) AS ForCYMonth " + 
					" FROM TSubmission798 " +
					"  Where ForCYMonth BETWEEN " + CYMonthStart+" AND " + CYMonthEnd +
					" AND STATUSID='P' GROUP BY AgencyId ORDER BY ForCYMonth desc";

				DataSet dssub_query = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sub_query);
				string year_end = dssub_query.Tables[0].Rows[0][0].ToString();
				if(dssub_query.Tables[0].Rows.Count > 1)
				{
					US_SA_ITO= US_SA_ITO.Replace("$YEAREND$",year_end);

				}
				else{US_SA_ITO= US_SA_ITO.Replace("$YEAREND$",year_end);}

			}
			else if(US_nonITO>0) // When US SA
			{
				US_SA_ITO= US_SA_ITO.Replace("$AGENCYLIST$","AgencyId  NOT LIKE '__990%' AND");	
				US_SA_ITO= US_SA_ITO.Replace("$AGENCYCONDITION$","S3.AgencyId NOT LIKE '__990%' AND");
				string sub_query=" select distinct Max(ForCYMonth) AS ForCYMonth " + 
					" FROM TSubmission798 " +
					" Where AgencyId  NOT LIKE '__990%' AND ForCYMonth BETWEEN " + CYMonthStart+" AND " + CYMonthEnd +
					" AND STATUSID='P' GROUP BY AgencyId ORDER BY ForCYMonth desc ";

				DataSet dssub_query = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sub_query);
				string year_end = dssub_query.Tables[0].Rows[0][0].ToString();
				if(dssub_query.Tables[0].Rows.Count > 1)
				{
					US_SA_ITO= US_SA_ITO.Replace("$YEAREND$",year_end);

				}
				else{US_SA_ITO= US_SA_ITO.Replace("$YEAREND$",year_end);}
				
			}
			else if(US_ITO>0) //When US ITO
			{
				US_SA_ITO= US_SA_ITO.Replace("$AGENCYLIST$","AgencyId LIKE '__990%' AND");
				US_SA_ITO= US_SA_ITO.Replace("$AGENCYCONDITION$","S3.AgencyId LIKE '__990%' AND");
				string sub_query=" select distinct Max(ForCYMonth) AS ForCYMonth " + 
					" FROM TSubmission798 " +
					" Where AgencyId LIKE '__990%' AND ForCYMonth BETWEEN " + CYMonthStart+" AND " + CYMonthEnd +
					" AND STATUSID='P' GROUP BY AgencyId ORDER BY ForCYMonth desc";
				//DataSet dssub_query
				dssub_query = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sub_query);
				if(dssub_query.Tables[0].Rows.Count > 1)
				{
					US_SA_ITO= US_SA_ITO.Replace("$YEAREND$",dssub_query.Tables[0].Rows[0][0].ToString());

				}
				else{US_SA_ITO= US_SA_ITO.Replace("$YEAREND$",dssub_query.Tables[0].Rows[0][0].ToString());}

			}		
			return US_SA_ITO;
		}

		private string DeAccRowData( string State_Agency) //,string validmonth, int rowno)
		{
			
			

			//commented on 22nd March 2006 after talking to Celia
			
			string Data_col1 = " select max(cellvalue) cellvalue, rownumber, forcymonth from (select fc1.formcellid, " +
				" fc1.cellvalue, fc2.rownumber, fc2.columnnumber, fc1.forcymonth " +
				" from (select Formcellid, cellvalue, ts2.forcymonth from ( " +
				" select qq1.submissionid,qq1.forcymonth from tsubmission798 qq1,( " +
				" select as1.agencyid, max(as1.revision) maxrevision, as2.forcymonth from tsubmission798 as1 "+
				" inner join ( " +
				" select al1.agencyid,al2.maxoncymonth, al2.forcymonth, max(case al1.submissiontypeid "+
				" when 'initial' then 1 else 2 end) clo from tsubmission798 al1 inner join  " +
				" ( " +
				" select max(fc2.oncymonth) maxoncymonth, fc2.agencyid, fc1.forcymonth from Tsubmission798 fc2, "+
				" (select cymonth forcymonth from tcymonth where cymonth between " + CYMonthStart + " and " +
				" (select max(forcymonth) maxforcymonth from Tsubmission798 where " +
				" agencyid = '" + State_Agency + "' and statusid = 'p' and forcymonth " + 
				" between " + CYMonthStart + "  and " + EndMonth + ") " +
				" ) fc1 where agencyid = '" + State_Agency+ "' and fc2.forcymonth =fc1.forcymonth " +
				" group by agencyid, fc1.forcymonth " +
				" )as al2 on " +
				" al1.agencyid=al2.agencyid and " +
				"al1.forcymonth= al2.forcymonth and " +
				" al1.oncymonth = al2.maxoncymonth group by al1.agencyid, al2.maxoncymonth, al2.forcymonth) as as2 " +
				" on " +
				" as1.agencyid = as2.agencyid and " +
				" as1.forcymonth =as2.forcymonth and " +
				" as1.oncymonth =as2.maxoncymonth and " +
				" as1.submissiontypeid = (case as2.clo when 1 then 'initial' else 'close' end) " +
				" group by as1.agencyid , as2.forcymonth) qq2 where qq1.agencyid = qq2.agencyid and "+
				" qq1.revision = qq2.maxrevision and qq1.forcymonth = qq2.forcymonth ) ts2, "+
				" tsubmissiondata798 ts1 where ts2.submissionid=ts1.submissionid "+
				" ) fc1, TFormcell fc2 where fc1.formcellid = fc2.formcellid " +
				" ) ds where rownumber = '26' group by rownumber, forcymonth " +
				" order by rownumber, forcymonth desc";

			return Data_col1;
			

			//added on 22nd March after talking to Celia for adding esitmate
		
		}



		
		// State Total for Coupon
		
		// Region Total for NonCoupon Demo
		

		





		private DataSet GetAgencyIdforStateOnly ( string State_ID_Passed)
		{
			
			string sql_AgenicesforStateOnly = "select distinct APFW.ProgramId,APFW.AgencyId,P.Description FROM " +
				"TAgency_Program_FormWhen APFW,TAgency A, TProgram P,TState S, TCYMonth CYM "+
				"WHERE APFW.AgencyId=A.AgencyId AND APFW.ProgramId=P.ProgramId "+
				"AND A.StateId='" + State_ID_Passed + "' AND APFW.FormId in( '798') AND " +
				"APFW.ProgramId = 'WIC' AND (APFW.cymonthstart <='" + CYMonthEnd + "' and APFW.cymonthend >= '" + CYMonthStart + "')" ;
			
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_AgenicesforStateOnly);

		}
		



		// To clear the rows Outline which is not used
		private void clearUsedRows ( int colCount,  SAWorksheet ActionSheet)
		{
			SAWorksheet CleanSheet;

			CleanSheet = ActionSheet;
			clearRow = colCount;
		
			for ( colCount=clearRow; colCount<14; colCount++)
			{
				CleanSheet.Cells[7,colCount+1].Format.set_BorderLineStyle(SACellBorderIndex.sabpOutline, SABorderLineStyle.sadgNone);
			}
		}

        //private void secondSheetfooter()
        //{
        //    xlApp.Worksheets[2].PageSetup.LeftFooter = FOOTER_LEFT;
        //    xlApp.Worksheets[2].PageSetup.CenterFooter = FOOTER_CENTER;
        //    xlApp.Worksheets[2].PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");				
        //}

		private string GetMonthAbbreviation (object Month)
		{
			switch (Convert.ToInt32(Month))
			{
				case 1: return "JANUARY"; 
				case 2: return "FEBRUARY"; 
				case 3: return "MARCH"; 
				case 4: return "APRIL"; 
				case 5: return "MAY"; 
				case 6: return "JUNE"; 
				case 7: return "JULY"; 
				case 8: return "AUGUST"; 
				case 9: return "SEPTEMBER"; 
				case 10: return "OCTOBER"; 
				case 11: return "NOVEMBER"; 
				case 12: return "DECEMBER"; 
				default: return ""; 
			}
		}

		private int GetMonthCount (object Month)
		{
			switch (Convert.ToInt32(Month))
			{
				case 1: return 4; 
				case 2: return 5; 
				case 3: return 6; 
				case 4: return 7; 
				case 5: return 8; 
				case 6: return 9; 
				case 7: return 10; 
				case 8: return 11; 
				case 9: return 12; 
				case 10: return 1; 
				case 11: return 2; 
				case 12: return 3; 
				default: return 0 ; 
			}
		}

		private SAWorksheet createOneSheet()
		{
            //if (worksheetCount > 0)
            //    xlApp.Worksheets[worksheetCount].Copy();
            //worksheetCount++;
            ////SAWorksheet sheet = xlApp.Worksheets[worksheetCount];
            ////sheet.ShowGridlines = 0;
            if (worksheetCount > 1)
                //xlApp.Worksheets[worksheetCount-1].Copy();
                xlApp.Worksheets[1].Copy();

			SAWorksheet sheet = xlApp.Worksheets[worksheetCount];
            sheet.ShowGridlines = 0;
            if (Convert.ToInt32(CYMonthStart) >= 200910)
            for (int rowClear = 9; rowClear < 21; rowClear++)
            {
                for (int colClear = 2; colClear < 12; colClear++)
                {
                    sheet.Cells[rowClear, colClear].ClearContents();
                }
            }
            else
                for (int rowClear = 9; rowClear < 21; rowClear++)
                {
                    for (int colClear = 2; colClear < 8; colClear++)
                    {
                        sheet.Cells[rowClear, colClear].ClearContents();
                    }
                }

            //for (int rowClear = 28; rowClear < 42; rowClear++)
            //{
            //    for (int colClear = 2; colClear < 15; colClear++)
            //    {
            //        sheet.Cells[rowClear, colClear].Value = "";
            //    }
            //}
            for (int rowClear = 56; rowClear < 68; rowClear++)
            {
                for (int colClear = 2; colClear < 7; colClear++)
                {
                    sheet.Cells[rowClear, colClear].ClearContents();
                }
            }
            for (int rowClear = 56; rowClear < 68; rowClear++)
            {

                sheet.Cells[rowClear, 8].ClearContents();

            }
            ////for (int rowClear = 74; rowClear < 88; rowClear++)
            ////{
            ////    for (int colClear = 2; colClear < 10; colClear++)
            ////    {
            ////        sheet.Cells[rowClear, colClear].Value = "";
            ////    }
            ////}
            for (int rowClear = 102; rowClear < 114; rowClear++)
            {
                for (int colClear = 2; colClear < 7; colClear++)
                {
                    sheet.Cells[rowClear, colClear].ClearContents();
                }
            }



            for (int rowClear = 120; rowClear < 132; rowClear++)
            {
                for (int colClear = 2; colClear < 7; colClear++)
                {
                    sheet.Cells[rowClear, colClear].ClearContents();
                }
            }

            for (int rowClear = 120; rowClear < 132; rowClear++)
            {

                sheet.Cells[rowClear, 9].ClearContents();

            }

		
		

            //sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only. Not Authorized For Relese.";
            //sheet.PageSetup.LeftFooter = FOOTER_LEFT;
            //sheet.PageSetup.CenterFooter= FOOTER_CENTER;
			return sheet;
		
		}



		protected override void GetTimeList() 
		{
			
	 
		}


		protected override void GetLocationList() 
		{
			//this.LocationList = "0";
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}
	}
}