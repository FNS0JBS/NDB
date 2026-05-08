using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbFSPA018R1 : NdbReport 
	{


		int DataColumnNumber = 6;
		string timeList;
		protected string[] timeArray;
		private string sqlTime, sqlLocation;
		//static int counter=0;
		string regionQuery;

		string sqlMain;
		
		string  cymonthJuly;
		string CYMonthStart,CYMonthEnd;

		string SheetName;
		string year;

		
		//SAWorksheet RegionSheetDisplay;
		//SAWorksheet NewSheet;
		//SAWorksheet RegionSheet;
		SAWorksheet sheet;

		



		
		int locationId;
	//	int counter=1;
		int clearRow;
	//	int col=1;
		int col388a = 3;
		int col101 = 5; 
	//	int wSheetCount=1;
	//	int trackingLoop=0;
	//	int parsedCount=0;
		int worksheetCount;
		int passingthis_loop;
		int projectchange_fourthTimes;
//		int pos;

		


		public NdbFSPA018R1() 
		{
			this.ReportName = "FSPA018R1";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			string sqlHeaderLoc, Region, State;
			string sqlTest;
			int MonthCount = 12;
			
			
		
			string FYHeader = "";
			
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			string projectStr = this.ProjectIn;

			
			
			int reportYear = Convert.ToInt32(timeStr.Substring(0,4));

			cymonthJuly = (reportYear) + "07";

			year = Convert.ToString(reportYear);

			CYMonthStart = (reportYear-1) + "10";	
			
			CYMonthEnd = timeStr;
			if(timeStr.Length ==4 )
			{
				CYMonthEnd = reportYear.ToString() + "09";
				MonthCount = 12;
				FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU (SEP) " + reportYear.ToString();
			}
			else if (timeStr.Length == 6 )
			{
				if (Convert.ToInt32(timeStr.Substring(4,2)) > 9)
				{
					reportYear = Convert.ToInt32(timeStr.Substring(0,4));
					CYMonthStart = reportYear.ToString() + "10";
				}
				else
				{
					reportYear = Convert.ToInt32(timeStr.Substring(0,4));
					CYMonthStart = Convert.ToString(reportYear-1) + "10";
				}				


				CYMonthEnd = timeStr;
				MonthCount = 3 + Convert.ToInt32(timeStr.Substring(4,2));
				string MonthAbbr = GetMonthAbbreviation(timeStr.Substring(4,2)).ToUpper();
				FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU (" + MonthAbbr + " ) " + reportYear.ToString();
			}				
			

			sqlTime = "CYMONTH BETWEEN '" + CYMonthStart + "' AND '" +
				CYMonthEnd + "'";

			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA018R1.xlsx",false);
		

	
			
			string locationStr = this.LocationIn.Split(new Char[]{','})[0];

			if ( locationStr == "X")
			{	
				//locationStr =Convert.ToString(-10);	

				string sqlNERO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-8'";

				regionData ( -8,sqlNERO );
			
				string sqlMARO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-7'";

				regionData ( -7,sqlMARO );

				string sqlSERO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-6'";

				regionData ( -6,sqlSERO );

				string sqlMWRO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-5'";

				regionData ( -5,sqlMWRO );
				
				string sqlSWRO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-4'";

				regionData ( -4,sqlSWRO );
				
				string sqlMPRO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-3'";

				regionData ( -3,sqlMPRO );

				string sqlWRO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-2'";

				regionData ( -2,sqlWRO );




				USOnly( );

			}
			else if (Convert.ToInt32(locationStr) > 0) 
			{
				sqlLocation = "StateId = " + locationStr;
				sqlHeaderLoc = "SELECT R.Name, S.Name FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND S.StateId = " + locationStr;
				DataSet dataHL = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlHeaderLoc);
				Region = dataHL.Tables[0].Rows[0][0].ToString();
				Region = "Region:" + Region.Replace(" Region", "");
				State = "State:" + dataHL.Tables[0].Rows[0][1].ToString();
				int Stateloc = Convert.ToInt32(locationStr);	

				StateDisplay ( Stateloc);
			
			
			}
			else if (Convert.ToInt32(locationStr) < 0) 
			{

				sqlLocation = "RegionId = " + locationStr;
			
				sqlHeaderLoc = "SELECT Name FROM TRegion WHERE RegionId = " + locationStr;
				DataSet dataHL = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlHeaderLoc);
				Region = dataHL.Tables[0].Rows[0][0].ToString();
				Region = "Region:" + Region.Replace(" Region", "");
				State ="";
				
				if ( Convert.ToInt32(locationStr)==-1 )
				{
					locationId = Convert.ToInt32(locationStr);	
					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);
					regionData ( locationId,sqlTest );										
				}
				// Western Region
				if(Convert.ToInt32(locationStr)==-2)
				{
					locationId = Convert.ToInt32(locationStr);						
					
					//sql for getting all states in a region
					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest );

					RegionNationalDisplay( locationId );								
				
				}

			
				//Mountain Plains

				if(Convert.ToInt32(locationStr)==-3)
				{	
					locationId = Convert.ToInt32(locationStr);	


					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest );

					RegionNationalDisplay( locationId );

											

				}

				
	
				// Southwest Region
				if(Convert.ToInt32(locationStr)==-4)
				{
					locationId = Convert.ToInt32(locationStr);	

					

					

					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest );

					RegionNationalDisplay( locationId );

									
					
					
				}

				
				// Midwest Region
				if(Convert.ToInt32(locationStr)==-5)
				{
					locationId = Convert.ToInt32(locationStr);	
					
					

					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest );

					RegionNationalDisplay( locationId );
					
					
				}


				// Southeast Region
				if(Convert.ToInt32(locationStr)==-6)
				{
	
					locationId = Convert.ToInt32(locationStr);					


					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest);

					RegionNationalDisplay( locationId );


				}



				// Mid Atlantic Region
				if(Convert.ToInt32(locationStr)==-7)
				{
					locationId = Convert.ToInt32(locationStr);	
					
					
			
					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest);

					RegionNationalDisplay( locationId );					
				}

				//Northeast Region
				if(Convert.ToInt32(locationStr)==-8)
				{
					locationId = Convert.ToInt32(locationStr);						
					

					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr) + " order by stateId";

					regionData ( locationId,sqlTest );

					RegionNationalDisplay( locationId );


				}
			}
				// US
			else
			{
				USOnly ( );
			}
				
		//SetFooter();
			sheet.PageSetup.HeaderMargin = 0.25;
			sheet.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Relese.";
			sheet.PageSetup.LeftFooter = FOOTER_LEFT;
			sheet.PageSetup.CenterFooter= FOOTER_CENTER;
		//SoftArtisans.ExcelWriter.SACells cells = xlApp.Worksheets[tabIndex].Cells;
		//cells[3,1].Value = getElementDescription(this.ElementList.ToUpper());
		//formatDecimalElements();
		return xlApp;
	}

		//Getting data for States in Region

		private void regionData ( int locId,string QueryString )
		{
			
			regionQuery = QueryString;

			
			DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,regionQuery);			

			string sqlRegion = "Select name,shortname from tregion where regionId = " + locId;

			DataSet datasqlRegion= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlRegion);

			int rowcount = datasqlRegion.Tables[0].Rows.Count;

			

			//while (drState.Read())
			//Going through each state one by one in one region
			for (int xyz=0; xyz<dsState.Tables[0].Rows.Count; xyz++)
			{
				string StateId = dsState.Tables[0].Rows[xyz][0].ToString();
				string StateName = dsState.Tables[0].Rows[xyz][1].ToString();
				string StateShortName = dsState.Tables[0].Rows[xyz][2].ToString();
			

				sqlMain = "Select *, case forCal1 when 0 then 0 else ((diff / forCal1)*100) end percentage from (Select  tp.description,TAP.programid, ta.name, TAP.agencyid, ISNULL(m31.cellvalue,0) forCal1, ISNULL(m23.cellvalue,0) forCal2, " +
					"(ISNULL(m31.cellvalue,0) - ISNULL(m23.cellvalue,0)) diff, " +
					" m31.cellvalue DISPLAYCal1, m23.cellvalue DISPLAYCal2 " + 
					" " +
					"from (select distinct agencyid, programid from tagency_program_formwhen " + 
					"where formid in ('388a','101') and " + cymonthJuly + " between cymonthstart and cymonthend " +
					"and programid like 'FSP.%') TAP " +
					"left join (Select ElementId,ProgramId,AgencyId, CellValue from $DB$.dbo.TMeasure031 " +
					"Where Cymonth = " + cymonthJuly + " and  ElementId =31702 AND IsSystemEstimate ='0' AND IsUserEstimate = '0') m31 " +
					"on TAP.agencyid = m31.agencyid and  TAP.programid = m31.programid "+ 
					"left join (Select ElementId,ProgramId,AgencyId, CellValue from $DB$.dbo.TMeasure023 "+
					"Where Cymonth =" + cymonthJuly + " and  ElementId =23006 AND IsSystemEstimate ='0' AND IsUserEstimate = '0') m23 "+
					"on TAP.agencyid = m23.agencyid and  TAP.programid = m23.programid "+ 
					"inner join tprogram tp on tp.programid = tap.programid "+
					"inner join tagency ta on ta.agencyid = tap.agencyid "+
					"where  TA.stateid = " + StateId + " ) TR WHERE forCal1 <>forCal2 order by programid,agencyid";
				

					sqlMain = sqlMain.Replace("$DB$", SqlAccess.SqlDB_Analysis);
				
				//SAWorksheet sheet;

				double sum388a=0.00;
				double sum101=0.00;
				double sumdiff=0.00;
				double Percentage=0.00;
		

				DataSet dataSRMain= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlMain);

				if ( dataSRMain.Tables[0].Rows.Count!= 0 )
				{

				
				
					for ( int i=0; i<dataSRMain.Tables[0].Rows.Count; i++)
					{
						if ( i==0 )
						{
							worksheetCount++;
							//WorksheetNames[worksheetCount] = WorksheetName;
							sheet = createOneSheet();
                            sheet.Cells[7, 3].Value = "JULY " + year.ToString() + "    FNS-388A ";
                            sheet.Cells[7, 5].Value = "JULY " + year.ToString() + "    FNS-101 ";
							sheet.Cells[8+i,1].Format.Font.Bold = 1;					
							
							// Displaying the ProgramId
							sheet.Cells[8+i,1].Value = dataSRMain.Tables[0].Rows[i][0];

							sheet.Cells[9+i,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
							sheet.Cells[9+i,col101].Value = dataSRMain.Tables[0].Rows[i][8];						
							//checking for zero's and adding current value with previous in each col(for 388a and 101)
							if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
							{
								sheet.Cells[9+i+1,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
								sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
								sheet.Cells[9+i+1,col388a].Value = sum388a;
							}
							else
							{
								sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
								sheet.Cells[9+i+1,col388a].Value = sum388a;
							}
							if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
							{
								sheet.Cells[9+i+1,col101].Value = dataSRMain.Tables[0].Rows[i][8];
								sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
								sheet.Cells[9+i+1,col101].Value = sum101;
							}
							else
							{
								sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
								sheet.Cells[9+i+1,col101].Value = sum101;
							}
							if ( sum388a == 0)
							{
								sheet.Cells[9+i+1,col388a].Value ="";
							}
							if ( sum101 == 0 )
							{
								sheet.Cells[9+i+1,col101].Value ="";
							}
							sheet.Cells[9+i+1,1].Value = "STATE TOTAL";
												
						

							//FNS-388a minus FNS-101
							sheet.Cells[9+i,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
							sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
							sheet.Cells[9+i+1,col101+2].Value = sumdiff;
							//sheet.Cells[8+i,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
						
							//FNS-388a to FNS-101 PERCENT
							int r = dataSRMain.Tables[0].Columns.Count;

							sheet.Cells[9+i,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];
							//sumPercentage = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][7]) + sumPercentage;
							//sheet.Cells[8+i+1,col101+4].Value = sumPercentage;

							if ( sum388a == 0)
							{
								sheet.Cells[9+i+1,col101+4].Value = 0;
							}
							else
							{
								Percentage = ((sumdiff/sum388a)*100);
								
								sheet.Cells[9+i+1,col101+4].Value = Percentage;
							}

						
					
							// Name of the Project
							sheet.Cells[9+i,1].Value = dataSRMain.Tables[0].Rows[i][2];

							// TIME AND DATE IN SHEET GENERATED
							sheet.Cells[1,9].Value = "DATE:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
							sheet.Cells[2,9].Value = "TIME:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");
										
						
							//Naming header area of sheet
							
//								SheetName = dataSRMain.Tables[0].Rows[i][1].ToString();
//								SheetName = SheetName.Substring(4,8);
//								sheet.Name=  StateShortName + " (" + SheetName +")";
								sheet.Name=  StateShortName;
						
						
							sheet.Cells[2,1].Value = "Region: "+ datasqlRegion.Tables[0].Rows[0][0];
							sheet.Cells[3,1].Value = "State: "+ StateName;
							//sheet.Cells[4,1].Value = dataSRMain.Tables[0].Rows[i][0];
							sheet.Cells[5,3].Value = "FISCAL YEAR " + year;					
						}


						
						//New Addition Starts here
						

						  if ((i>0) &&(dataSRMain.Tables[0].Rows[i][1].ToString() == dataSRMain.Tables[0].Rows[i-1][1].ToString()))
						  {
							  //program will enter here after going through loop below once....
							  //(i>0) &&(dataSRMain.Tables[0].Rows[i][1].ToString() != dataSRMain.Tables[0].Rows[i-1][1].ToString())

							  //New Changes starts here 8th March 2005
							  if ( passingthis_loop > 0 )
							  {
								  if( passingthis_loop == 2 )
								  {
									  sheet.Cells[8+i+5+passingthis_loop,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
									  sheet.Cells[8+i+5+passingthis_loop,col101].Value = dataSRMain.Tables[0].Rows[i][8];
								
									  //sheet.Cells[8+i+5+passingthis_loop,1].Format.Font.Bold = 1;

									  //Name of the ProgramId
									  //sheet.Cells[8+i+4+passingthis_loop,1].Value = dataSRMain.Tables[0].Rows[i][0];

									  // Name of the Project
									  sheet.Cells[8+i+5+passingthis_loop,1].Value = dataSRMain.Tables[0].Rows[i][2];

							
									  //checking for zero's and adding current value with previous in each col(for 388a and 101)
									  if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
									  {
										  sheet.Cells[8+i+5+1+passingthis_loop,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
										  sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
										  sheet.Cells[8+i+5+1+passingthis_loop,col388a].Value = sum388a;
									  }
									  else
									  {
										  sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
										  sheet.Cells[8+i+5+1+passingthis_loop,col388a].Value = sum388a;
									  }
									  if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
									  {
										  sheet.Cells[8+i+5+1+passingthis_loop,col101].Value = dataSRMain.Tables[0].Rows[i][8];
										  sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
										  sheet.Cells[8+i+5+1+passingthis_loop,col101].Value = sum101;
									  }
									  else
									  {
										  sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
										  sheet.Cells[8+i+5+1+passingthis_loop,col101].Value = sum101;
									  }
									  if ( sum388a == 0)
									  {
										  sheet.Cells[8+i+5+1+passingthis_loop,col388a].Value ="";
									  }
									  if ( sum101 == 0 )
									  {
										  sheet.Cells[8+i+5+1+passingthis_loop,col101].Value ="";
									  }
									  sheet.Cells[8+i+5+1+passingthis_loop,1].Value = "STATE TOTAL";
									  //FNS-388a minus FNS-101
									  sheet.Cells[8+i+5+passingthis_loop,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
									  sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
									  sheet.Cells[8+i+5+1+passingthis_loop,col101+2].Value = sumdiff;

									  sheet.Cells[8+i+5+passingthis_loop,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];

									  if ( sum388a == 0)
									  {
										  sheet.Cells[8+i+5+1+passingthis_loop,col101+4].Value = 0;
									  }
									  else
									  {
										  Percentage = ((sumdiff/sum388a)*100);
								
										  sheet.Cells[8+i+5+1+passingthis_loop,col101+4].Value = Percentage;
									  }

								  } // closing passingthis_loop==2
								  else
								  {

								  
									  if ( passingthis_loop >2 )
									  {
										  //projectchange_fourthTimes++;
										  //projectchange_fourthTimes = projectchange_fourthTimes+2;
										  sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
										  sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,col101].Value = dataSRMain.Tables[0].Rows[i][8];
								
										  //sheet.Cells[8+i+4+passingthis_loop+projectchange_fourthTimes,1].Format.Font.Bold = 1;

										  //Name of the ProgramId
										  //sheet.Cells[8+i+4+passingthis_loop+projectchange_fourthTimes,1].Value = dataSRMain.Tables[0].Rows[i][0];

										  // Name of the Project
										  sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,1].Value = dataSRMain.Tables[0].Rows[i][2];

							
										  //checking for zero's and adding current value with previous in each col(for 388a and 101)
										  if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
										  {
											  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
											  sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
											  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col388a].Value = sum388a;
										  }
										  else
										  {
											  sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
											  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col388a].Value = sum388a;
										  }
										  if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
										  {
											  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101].Value = dataSRMain.Tables[0].Rows[i][8];
											  sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
											  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101].Value = sum101;
										  }
										  else
										  {
											  sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
											  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101].Value = sum101;
										  }
										  if ( sum388a == 0)
										  {
											  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col388a].Value ="";
										  }
										  if ( sum101 == 0 )
										  {
											  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101].Value ="";
										  }
										  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,1].Value = "STATE TOTAL";
										  //FNS-388a minus FNS-101
										  sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
										  sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
										  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101+2].Value = sumdiff;

										  sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];

										  if ( sum388a == 0)
										  {
											  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101+4].Value = 0;
										  }
										  else
										  {
											  Percentage = ((sumdiff/sum388a)*100);
								
											  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101+4].Value = Percentage;
										  }
										  // projectchange_fourthTimes = 0;
									  }//closing passingthis_loop >2
									  else
									  {
										  // New Changes ends here 08 March 2005
										  //----- was 3 previously
										  sheet.Cells[8+i+3+passingthis_loop,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
										  sheet.Cells[8+i+3+passingthis_loop ,col101].Value = dataSRMain.Tables[0].Rows[i][8];

										  // Name of the Project
										  sheet.Cells[8+i+3+passingthis_loop,1].Value = dataSRMain.Tables[0].Rows[i][2];

							
										  //checking for zero's and adding current value with previous in each col(for 388a and 101)
										  if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
										  {
											  sheet.Cells[8+i+3+1+passingthis_loop,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
											  sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
											  sheet.Cells[8+i+3+1+passingthis_loop,col388a].Value = sum388a;
										  }
										  else
										  {
											  sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
											  sheet.Cells[8+i+3+1+passingthis_loop,col388a].Value = sum388a;
										  }
										  if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
										  {
											  sheet.Cells[8+i+3+1+passingthis_loop,col101].Value = dataSRMain.Tables[0].Rows[i][8];
											  sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
											  sheet.Cells[8+i+3+1+passingthis_loop,col101].Value = sum101;
										  }
										  else
										  {
											  sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
											  sheet.Cells[8+i+3+1+passingthis_loop,col101].Value = sum101;
										  }

										  if ( sum388a == 0)
										  {
											  sheet.Cells[8+i+3+1+passingthis_loop,col388a].Value ="";
										  }
										  if ( sum101 == 0 )
										  {
											  sheet.Cells[8+i+3+1+passingthis_loop,col101].Value ="";
										  }
										  sheet.Cells[8+i+3+1+passingthis_loop,1].Value = "STATE TOTAL";

										  //FNS-388a minus FNS-101
										  sheet.Cells[8+i+3+passingthis_loop,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
										  sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
										  sheet.Cells[8+i+3+1+passingthis_loop,col101+2].Value = sumdiff;
										  //sheet.Cells[8+i,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
						
										  //FNS-388a to FNS-101 PERCENT
										  int r = dataSRMain.Tables[0].Columns.Count;
								  
										  sheet.Cells[8+i+4+passingthis_loop,1].Value = "STATE TOTAL";

										  sheet.Cells[8+i+3+passingthis_loop,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];

										  if ( sum388a == 0)
										  {
											  sheet.Cells[8+i+3+1+passingthis_loop,col101+4].Value = 0;
										  }
										  else
										  {
											  Percentage = ((sumdiff/sum388a)*100);
								
											  sheet.Cells[8+i+3+1+passingthis_loop,col101+4].Value = Percentage;
										  }

									  }
								  }// Comment---passingthis_loop > 0
							  }//---- closeing else
								  
							  else
							  {
								  sheet.Cells[9+i,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
								  sheet.Cells[9+i,col101].Value = dataSRMain.Tables[0].Rows[i][8];
								  // Name of the Project
								  sheet.Cells[9+i,1].Value = dataSRMain.Tables[0].Rows[i][2];

								  //checking for zero's and adding current value with previous in each col(for 388a and 101)
								  if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
								  {
									  sheet.Cells[9+i+1,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
									  sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
									  sheet.Cells[9+i+1,col388a].Value = sum388a;
								  }
								  else
								  {
									  sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
									  sheet.Cells[9+i+1,col388a].Value = sum388a;
								  }
								  if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
								  {
									  sheet.Cells[9+i+1,col101].Value = dataSRMain.Tables[0].Rows[i][8];
									  sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
									  sheet.Cells[9+i+1,col101].Value = sum101;
								  }
								  else
								  {
									  sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
									  sheet.Cells[9+i+1,col101].Value = sum101;
								  }

								  if ( sum388a == 0)
								  {
									  sheet.Cells[9+i+1,col388a].Value ="";
								  }
								  if ( sum101 == 0 )
								  {
									  sheet.Cells[9+i+1,col101].Value ="";
								  }
								  sheet.Cells[9+i+1,1].Value = "STATE TOTAL";

								  //FNS-388a minus FNS-101
								  sheet.Cells[9+i,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
								  sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
								  sheet.Cells[9+i+1,col101+2].Value = sumdiff;
								  //sheet.Cells[8+i,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
						
								  //FNS-388a to FNS-101 PERCENT
								  int r = dataSRMain.Tables[0].Columns.Count;

								  sheet.Cells[9+i,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];
								  //sumPercentage = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][7]) + sumPercentage;
								  //sheet.Cells[8+i+1,col101+4].Value = sumPercentage;

								  if ( sum388a == 0)
								  {
									  sheet.Cells[9+i+1,col101+4].Value = 0;
								  }
								  else
								  {
									  Percentage = ((sumdiff/sum388a)*100);
								
									  sheet.Cells[9+i+1,col101+4].Value = Percentage;
								  }
							  }

						


						  }
						  if ((i>0) &&(dataSRMain.Tables[0].Rows[i][1].ToString() != dataSRMain.Tables[0].Rows[i-1][1].ToString()))
						  {
							  passingthis_loop++;
                              sum388a=0.00;
							  sum101=0;
							  sumdiff=0.00;
							  if( passingthis_loop >1 )
							  {
								  //changes added on March 7th 2005 starts here
								  if ( passingthis_loop >2 )
								  {
									  projectchange_fourthTimes = projectchange_fourthTimes+2;
									  sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
									  sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,col101].Value = dataSRMain.Tables[0].Rows[i][8];
								
									  sheet.Cells[8+i+4+passingthis_loop+projectchange_fourthTimes,1].Format.Font.Bold = 1;

									  //Name of the ProgramId
									  sheet.Cells[8+i+4+passingthis_loop+projectchange_fourthTimes,1].Value = dataSRMain.Tables[0].Rows[i][0];

									  // Name of the Project
									  sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,1].Value = dataSRMain.Tables[0].Rows[i][2];

							
									  //checking for zero's and adding current value with previous in each col(for 388a and 101)
									  if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
									  {
										  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
										  sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
										  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col388a].Value = sum388a;
									  }
									  else
									  {
										  sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
										  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col388a].Value = sum388a;
									  }
									  if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
									  {
										  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101].Value = dataSRMain.Tables[0].Rows[i][8];
										  sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
										  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101].Value = sum101;
									  }
									  else
									  {
										  sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
										  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101].Value = sum101;
									  }
									  if ( sum388a == 0)
									  {
										  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col388a].Value ="";
									  }
									  if ( sum101 == 0 )
									  {
										  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101].Value ="";
									  }
									  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,1].Value = "STATE TOTAL";
									  //FNS-388a minus FNS-101
									  sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
									  sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
									  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101+2].Value = sumdiff;

									  sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];

									  if ( sum388a == 0)
									  {
										  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101+4].Value = 0;
									  }
									  else
									  {
										  Percentage = ((sumdiff/sum388a)*100);
								
										  sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101+4].Value = Percentage;
									  }
									 // projectchange_fourthTimes = 0;
								  }//closing passingthis_loop >2
								  else
								  {	
									  //  changes added on March 7th 2005 ends here
									  sheet.Cells[8+i+5+passingthis_loop,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
									  sheet.Cells[8+i+5+passingthis_loop,col101].Value = dataSRMain.Tables[0].Rows[i][8];
								
									  sheet.Cells[8+i+4+passingthis_loop,1].Format.Font.Bold = 1;

									  //Name of the ProgramId
									  sheet.Cells[8+i+4+passingthis_loop,1].Value = dataSRMain.Tables[0].Rows[i][0];

									  // Name of the Project
									  sheet.Cells[8+i+5+passingthis_loop,1].Value = dataSRMain.Tables[0].Rows[i][2];

							
									  //checking for zero's and adding current value with previous in each col(for 388a and 101)
									  if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
									  {
										  sheet.Cells[8+i+5+1+passingthis_loop,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
										  sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
										  sheet.Cells[8+i+5+1+passingthis_loop,col388a].Value = sum388a;
									  }
									  else
									  {
										  sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
										  sheet.Cells[8+i+5+1+passingthis_loop,col388a].Value = sum388a;
									  }
									  if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
									  {
										  sheet.Cells[8+i+5+1+passingthis_loop,col101].Value = dataSRMain.Tables[0].Rows[i][8];
										  sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
										  sheet.Cells[8+i+5+1+passingthis_loop,col101].Value = sum101;
									  }
									  else
									  {
										  sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
										  sheet.Cells[8+i+5+1+passingthis_loop,col101].Value = sum101;
									  }
									  if ( sum388a == 0)
									  {
										  sheet.Cells[8+i+5+1+passingthis_loop,col388a].Value ="";
									  }
									  if ( sum101 == 0 )
									  {
										  sheet.Cells[8+i+5+1+passingthis_loop,col101].Value ="";
									  }
									  sheet.Cells[8+i+5+1+passingthis_loop,1].Value = "STATE TOTAL";
									  //FNS-388a minus FNS-101
									  sheet.Cells[8+i+5+passingthis_loop,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
									  sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
									  sheet.Cells[8+i+5+1+passingthis_loop,col101+2].Value = sumdiff;

									  sheet.Cells[8+i+5+passingthis_loop,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];

									  if ( sum388a == 0)
									  {
										  sheet.Cells[8+i+5+1+passingthis_loop,col101+4].Value = 0;
									  }
									  else
									  {
										  Percentage = ((sumdiff/sum388a)*100);
								
										  sheet.Cells[8+i+5+1+passingthis_loop,col101+4].Value = Percentage;
									  }
								  }// closing else
							  }// closing if passingthis_loop >1
							  else
							  {

								  //Displaying ProgramId
								  sheet.Cells[8+i+3,1].Format.Font.Bold = 1;

								  sheet.Cells[8+i+3,1].Value = dataSRMain.Tables[0].Rows[i][0];

								  sheet.Cells[8+i+4,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
								  sheet.Cells[8+i+4,col101].Value = dataSRMain.Tables[0].Rows[i][8];

								  // Name of the Project
								  sheet.Cells[8+i+4,1].Value = dataSRMain.Tables[0].Rows[i][2];

							
								  //checking for zero's and adding current value with previous in each col(for 388a and 101)
								  if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
								  {
									  sheet.Cells[8+i+4+1,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
									  sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
									  sheet.Cells[8+i+4+1,col388a].Value = sum388a;
								  }
								  else
								  {
									  sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
									  sheet.Cells[8+i+4+1,col388a].Value = sum388a;
								  }
								  if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
								  {
									  sheet.Cells[8+i+4+1,col101].Value = dataSRMain.Tables[0].Rows[i][8];
									  sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
									  sheet.Cells[8+i+4+1,col101].Value = sum101;
								  }
								  else
								  {
									  sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
									  sheet.Cells[8+i+4+1,col101].Value = sum101;
								  }

								  if ( sum388a == 0)
								  {
									  sheet.Cells[8+i+4+1,col388a].Value ="";
								  }
								  if ( sum101 == 0 )
								  {
									  sheet.Cells[8+i+4+1,col101].Value ="";
								  }
								  sheet.Cells[8+i+4+1,1].Value = "STATE TOTAL";

								  //FNS-388a minus FNS-101
								  sheet.Cells[8+i+4,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
								  sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
								  sheet.Cells[8+i+4+1,col101+2].Value = sumdiff;
								  //sheet.Cells[8+i,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
						
								  //FNS-388a to FNS-101 PERCENT
								  int r = dataSRMain.Tables[0].Columns.Count;

								  sheet.Cells[8+i+4,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];

								  if ( sum388a == 0)
								  {
									  sheet.Cells[8+i+4+1,col101+4].Value = 0;
								  }
								  else
								  {
									  Percentage = ((sumdiff/sum388a)*100);
								
									  sheet.Cells[8+i+4+1,col101+4].Value = Percentage;
								  }
							  }
						  }


					

							
							
						  }
					  // Making this variable equal to zero after one state is done.
					projectchange_fourthTimes = 0;
					  passingthis_loop = 0;

							
						  //New Addition ends here




						/*//Starting Commenting OLD CODE

						// If programId is same with the previous one in a dataset
						if ( (i >0) && (dataSRMain.Tables[0].Rows[i][1].ToString() == dataSRMain.Tables[0].Rows[i-1][1].ToString()))
						{
							if ( pos > 0)
							{
						
								sheet.Cells[8+pos,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
								sheet.Cells[8+pos,col101].Value = dataSRMain.Tables[0].Rows[i][8];

							
								//summation of cols for 388a and 101
							
						
								if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
								{
									sheet.Cells[8+pos+1,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
									sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
									sheet.Cells[8+pos+1,col388a].Value = sum388a;
								}
								else
								{
									sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
									sheet.Cells[8+pos+1,col388a].Value = sum388a;
								}
								if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
								{
									sheet.Cells[8+pos+1,col101].Value = dataSRMain.Tables[0].Rows[i][8];
									sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
									sheet.Cells[8+pos+1,col101].Value = sum101;
								}
								else
								{
									sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
									sheet.Cells[8+pos+1,col101].Value = sum101;
								}
								if ( sum388a == 0)
								{
									sheet.Cells[8+pos+1,col388a].Value ="";
								}
								if ( sum101 == 0)
								{
									sheet.Cells[8+pos+1,col101].Value ="";
								}
								sheet.Cells[8+pos+1,1].Value = "STATE TOTAL";
								
								//FNS-388a minus FNS-101
								sheet.Cells[8+pos,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
								sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
								sheet.Cells[8+pos+1,col101+2].Value = sumdiff;
								//sheet.Cells[8+pos,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
							
								//FNS-388a to FNS-101 PERCENT
								sheet.Cells[8+pos,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];
								
								if ( sum388a == 0 )
								{
									sheet.Cells[8+pos+1,col101+4].Value = 0;
								}
								else
								{
									Percentage = ((sumdiff/sum388a)*100);
									sheet.Cells[8+pos+1,col101+4].Value = Percentage;
								}
								
							
								// Name of the Project
								sheet.Cells[8+pos,1].Value = dataSRMain.Tables[0].Rows[i][2];

								pos++;
							}

								//program will go inside this else when programid is same to the previous programid for first time.
								// why using "pos" variable --basically to keep track of position where to display number
								//pos will increase whenever there is change in programid
							else
							{
								sheet.Cells[8+i,col388a].Value = dataSRMain.Tables[0].Rows[i][7];//4
								sheet.Cells[8+i,col101].Value = dataSRMain.Tables[0].Rows[i][8];//5
							
								//summation of cols for 388a and 101
							
						
								if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
								{
									sheet.Cells[8+i+1,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
									sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
									sheet.Cells[8+i+1,col388a].Value = sum388a;
								}
								else
								{
									sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
									sheet.Cells[8+i+1,col388a].Value = sum388a;
								}
								if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
								{
									sheet.Cells[8+i+1,col101].Value = dataSRMain.Tables[0].Rows[i][8];
									sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
									sheet.Cells[8+i+1,col101].Value = sum101;
								}
								else
								{
									sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
									sheet.Cells[8+i+1,col101].Value = sum101;
								}
								if ( sum388a == 0)
								{
									sheet.Cells[8+i+1,col388a].Value ="";
								}
								if ( sum101 == 0 )
								{
									sheet.Cells[8+i+1,col101].Value ="";
								}
								sheet.Cells[8+i+1,1].Value = "STATE TOTAL";
								//FNS-388a minus FNS-101
								sheet.Cells[8+i,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
								sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
								sheet.Cells[8+i+1,col101+2].Value = sumdiff;
								//sheet.Cells[8+i,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
							
								//FNS-388a to FNS-101 PERCENT
								sheet.Cells[8+i,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];
								//sumPercentage = Convert.ToInt32(dataSRMain.Tables[0].Rows[i][7]) + sumPercentage;
								//sheet.Cells[8+i+1,col101+4].Value = sumPercentage;

								if ( sum388a == 0 )
								{
									sheet.Cells[8+i+1,col101+4].Value = 0;
								}
								else
								{
									Percentage = ((sumdiff/sum388a)*100);
									sheet.Cells[8+i+1,col101+4].Value = Percentage;
								}


							
								// Name of the Project
								sheet.Cells[8+i,1].Value = dataSRMain.Tables[0].Rows[i][2];
								//new additions
								sheet.Cells[2,1].Value = "Region: "+ datasqlRegion.Tables[0].Rows[0][0];
								sheet.Cells[3,1].Value = "State: "+ StateName;
								sheet.Cells[4,1].Value = dataSRMain.Tables[0].Rows[i][0];
							}
						

						}

					
						if ( ( i >0 ) && (dataSRMain.Tables[0].Rows[i][1].ToString() != dataSRMain.Tables[0].Rows[i-1][1].ToString()))
						{
							worksheetCount++;
							sheet = createOneSheet();
							
							sheet.Cells[8,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
							sheet.Cells[8,col101].Value = dataSRMain.Tables[0].Rows[i][8];

							
							sum388a = 0;
							sum101 = 0;
							sumdiff = 0;
							Percentage = 0.00;

							// summation of cols for 388a and 101
						
						
							if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
							{
								sheet.Cells[8+1,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
								sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
								sheet.Cells[8+1,col388a].Value = sum388a;
							}
							else
							{
								sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
								sheet.Cells[8+1,col388a].Value = sum388a;
							}
							if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
							{
								sheet.Cells[8+1,col101].Value = dataSRMain.Tables[0].Rows[i][8];
								sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
								sheet.Cells[8+1,col101].Value = sum101;
							}
							else
							{
								sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
								sheet.Cells[8+1,col101].Value = sum101;
							}
							if ( sum388a == 0)
							{
								sheet.Cells[8+1,col388a].Value ="";
							}
							if ( sum101 == 0 )
							{
								sheet.Cells[8+1,col101].Value ="";
							}
							sheet.Cells[8+1,1].Value = "STATE TOTAL";
							
							//FNS-388a minus FNS-101
							sheet.Cells[8,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
							sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
							sheet.Cells[8+1,col101+2].Value = sumdiff;
							//sheet.Cells[8,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
							
							//FNS-388a to FNS-101 PERCENT
							sheet.Cells[8,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];
							//sumPercentage = Convert.ToInt32(dataSRMain.Tables[0].Rows[i][7]) + sumPercentage;
							//sheet.Cells[8+1,col101+4].Value = sumPercentage;
							if( sum388a == 0 )
							{
								sheet.Cells[8+1,col101+4].Value = 0;
							}
							else
							{
								Percentage = ((sumdiff/sum388a)*100);
								sheet.Cells[8+1,col101+4].Value = Percentage;
							}

							//Name of the Project
							sheet.Cells[8,1].Value = dataSRMain.Tables[0].Rows[i][2];

							// TIME AND DATE IN SHEET GENERATED
							sheet.Cells[1,9].Value = "DATE:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
							sheet.Cells[2,9].Value = "TIME:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");
					
							
							// Naming header area of sheet
							SheetName = dataSRMain.Tables[0].Rows[i][1].ToString();
							SheetName = SheetName.Substring(4,8);
							sheet.Name=  StateShortName + " (" + SheetName +")";
						
							//new addition(first two lines only)
							sheet.Cells[3,1].Value = "State: "+ StateName;
							sheet.Cells[2,1].Value = "Region: "+ datasqlRegion.Tables[0].Rows[0][0];
							sheet.Cells[4,1].Value = dataSRMain.Tables[0].Rows[i][0];

							
							//sheet.Cells[8+pos,col388a].Value = dataSRMain.Tables[0].Rows[i][4];
							//sheet.Cells[8+pos,col101].Value = dataSRMain.Tables[0].Rows[i][5];
							pos++;				

						}
					} //closing for ( int i=0; i<dataSRMain.Tables[0].Rows.Count; i++)
					// Make pos zero after completing each State	
					pos =0;

					*///closing the OLD CODE

				}//Closing if(dataSRMain.Tables[0].Rows.Count!= 0) 		
			}// closing While-loop
			
			//Loop checks if no state in region has data,then displays"NO DATA...."
			//Valid for DOD
			if (worksheetCount==0)
			{
				worksheetCount++;
				sheet = createOneSheet();
                sheet.Cells[7, 3].Value = "JULY " + year.ToString() + "    FNS-388A ";
                sheet.Cells[7, 5].Value = "JULY " + year.ToString() + "    FNS-101 ";
				sheet.Cells[10,6].Format.Font.Bold = 1;
				sheet.Cells[10,6].Value = "NO EXCEPTIONS FOUND BETWEEN FNS-388A AND FNS-101 REPORTS FOR THE REQUESTED REPORT PERIOD";
				sheet.Cells[9,2].Format.Font.Bold = 1;
				sheet.Cells[2,1].Value = "Region: "+ datasqlRegion.Tables[0].Rows[0][0];
				sheet.Name = Convert.ToString(datasqlRegion.Tables[0].Rows[0][1]);
				


			}
			

			//Region Total 
string sqlRegionTotal = "SELECT description,programid, sum(forCal1), sum(forCal2), "+
						"(sum(forCal1) - sum(forCal2)) diff, case sum(forCal1) when 0 then 0 else (((sum(forCal1) - sum(forCal2))/sum(forCal1))*100) end percentage "+
						"from ( Select  tp.description,TAP.programid, TAP.agencyid, "+
						"ISNULL(m31.cellvalue,0) forCal1, ISNULL(m23.cellvalue,0) forCal2 "+
						"from (select distinct agencyid, programid from tagency_program_formwhen "+ 
						"where formid in ('388a','101') and  " + cymonthJuly + " between cymonthstart and cymonthend "+
						"and programid like 'FSP.%') TAP "+
						"left join (Select ElementId,ProgramId,AgencyId, CellValue from $DB$.dbo.TMeasure031 "+
						"Where Cymonth = " + cymonthJuly + " and  ElementId =31702 AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and regionid = " + locId + ") m31 "+
						"on TAP.agencyid = m31.agencyid and  TAP.programid = m31.programid "+ 
						"left join (Select ElementId,ProgramId,AgencyId, CellValue from $DB$.dbo.TMeasure023 "+
						"Where Cymonth = " + cymonthJuly + " and  ElementId =23006 AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and regionid = " + locId + ") m23 "+
						"on TAP.agencyid = m23.agencyid and  TAP.programid = m23.programid "+ 
						"inner join tprogram tp on tp.programid = tap.programid "+
						"inner join tagency ta on ta.agencyid = tap.agencyid "+
						") TR WHERE forCal1 <>forCal2 group by description,programid "+
						"order by description,programid ";

			sqlRegionTotal = sqlRegionTotal.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			DataSet DatasqlRegionTotal= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlRegionTotal);

			if ( DatasqlRegionTotal.Tables[0].Rows.Count!= 0 )
			{

			worksheetCount++;
			sheet = createOneSheet();
            sheet.Name = Convert.ToString(datasqlRegion.Tables[0].Rows[0][1]);
			sheet.Cells [2,1].Value = datasqlRegion.Tables[0].Rows[0][0];
			sheet.Cells[3,1].Value = "";
			sheet.Cells[4,1].Value = "";
			sheet.Cells[1,9].Value = "DATE:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			sheet.Cells[2,9].Value = "TIME:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

			int k=0;

			
                		

				for ( int i=0;  i<DatasqlRegionTotal.Tables[0].Rows.Count; i++)
				{
				
					sheet.Cells [7+k,1].Format.Font.Name.Equals("Arial");
					sheet.Cells [7+k,1].Format.Font.Bold = 1;


					sheet.Cells[7+k,1].Value = DatasqlRegionTotal.Tables[0].Rows[i][0];
					sheet.Cells[8+k,1].Value = "REGION TOTAL";
				
					for ( int z=1; z<10; z++)
					{
						sheet.Cells[8+k,z].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgMedium);
					}
					if ( Convert.ToInt32(DatasqlRegionTotal.Tables[0].Rows[i][2]) == 0 )
					{
						sheet.Cells[8+k,col388a].Value = "";
					}
					else
					{
						sheet.Cells[8+k,col388a].Value = DatasqlRegionTotal.Tables[0].Rows[i][2];
					}
					if ( Convert.ToInt32(DatasqlRegionTotal.Tables[0].Rows[i][3]) == 0 )
					{
						sheet.Cells[8+k,col101].Value = "";
					}
					else
					{
						sheet.Cells[8+k,col101].Value = DatasqlRegionTotal.Tables[0].Rows[i][3];
					}
					sheet.Cells[8+k,col101+2].Value = DatasqlRegionTotal.Tables[0].Rows[i][4];
					sheet.Cells[8+k,col101+4].Value = DatasqlRegionTotal.Tables[0].Rows[i][5];

					k = k + 3;
				
				

				}
			}// closing if( DatasqlRegionTotal.Tables[0].Rows.Count!= 0 )		 	
		
			}// closing regionData Function		
		

		private void USOnly ()
		{

			string USOnly = "SELECT description,programid, sum(forCal1), sum(forCal2), "+
				"(sum(forCal1) - sum(forCal2)) diff, case sum(forCal1) when 0 then NULL else (((sum(forCal1) - sum(forCal2))/sum(forCal1))*100) end percentage from  "+
				"( Select  tp.description,TAP.programid, TAP.agencyid, "+
				"ISNULL(m31.cellvalue,0) forCal1, ISNULL(m23.cellvalue,0) forCal2 "+
				"from (select distinct agencyid, programid from tagency_program_formwhen "+ 
				"where formid in ('388a','101') and " + cymonthJuly + " between cymonthstart and cymonthend "+
				"and programid like 'FSP.%') TAP "+
				"left join (Select ElementId,ProgramId,AgencyId, CellValue from $DB$.dbo.TMeasure031 "+
				"Where Cymonth = " + cymonthJuly + " and  ElementId =31702 AND IsSystemEstimate ='0' AND IsUserEstimate = '0' AND regionid in ('-1','-2','-3','-4','-5','-6','-7','-8')) m31 "+
				"on TAP.agencyid = m31.agencyid and  TAP.programid = m31.programid "+ 
				"left join (Select ElementId,ProgramId,AgencyId, CellValue from $DB$.dbo.TMeasure023 "+
				"Where Cymonth = " + cymonthJuly + " and  ElementId =23006 AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and regionid in ('-1','-2','-3','-4','-5','-6','-7','-8')) m23 "+
				"on TAP.agencyid = m23.agencyid and  TAP.programid = m23.programid "+ 
				"inner join tprogram tp on tp.programid = tap.programid "+
				"inner join tagency ta on ta.agencyid = tap.agencyid "+
				") TR WHERE forCal1 <>forCal2 group by description,programid "+
				"order by description,programid ";

			USOnly = USOnly.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			DataSet DatasqlUSOnly= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, USOnly);

			if ( DatasqlUSOnly.Tables[0].Rows.Count == 0 )
			{
				worksheetCount++;
				sheet = createOneSheet();
				sheet.Name = "US";
				sheet.Cells [2,1].Value = "NATIONAL TOTAL"; 
				sheet.Cells[10,6].Format.Font.Bold = 1;
				sheet.Cells[10,6].Value = " NO EXCEPTIONS FOUND BETWEEN FNS-388A AND FNS-101 REPORTS FOR THE REQUESTED REPORT PERIOD";
				sheet.Cells[3,1].Value = "";
				sheet.Cells[4,1].Value = "";
				sheet.Cells[1,9].Value = "DATE:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,9].Value = "TIME:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

			}
			//National Total when Region Selected
			else
			{
				worksheetCount++;
				sheet = createOneSheet();
				sheet.Name = "US";
				sheet.Cells [2,1].Value = "NATIONAL TOTAL"; 			
				sheet.Cells[3,1].Value = "";
				sheet.Cells[4,1].Value = "";
				sheet.Cells[1,9].Value = "DATE:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,9].Value = "TIME:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");
			}

			int N=0;

            sheet.Cells[7, 3].Value = "JULY " + year.ToString() + "    FNS-388A ";
            sheet.Cells[7, 5].Value = "JULY " + year.ToString() + "    FNS-101 ";

			for ( int i=0;  i<DatasqlUSOnly.Tables[0].Rows.Count; i++)
			{
				
				sheet.Cells [7+N,1].Format.Font.Name.Equals("Arial");
				sheet.Cells [7+N,1].Format.Font.Bold = 1;


				sheet.Cells[7+N,1].Value = DatasqlUSOnly.Tables[0].Rows[i][0];
				sheet.Cells[8+N,1].Value = "NATIONAL TOTAL";
				
				for ( int z=1; z<10; z++)
				{
					sheet.Cells[8+N,z].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgMedium);
				}
				if ( Convert.ToInt32(DatasqlUSOnly.Tables[0].Rows[i][2]) == 0 )
				{
					sheet.Cells[8+N,col388a].Value ="";
				}
				else
				{
					sheet.Cells[8+N,col388a].Value = DatasqlUSOnly.Tables[0].Rows[i][2];
				}
				if ( Convert.ToInt32(DatasqlUSOnly.Tables[0].Rows[i][3]) == 0 )
				{
					sheet.Cells[8+N,col101].Value = "";
				}
				else
				{			
					sheet.Cells[8+N,col101].Value = DatasqlUSOnly.Tables[0].Rows[i][3];
				}
				sheet.Cells[8+N,col101+2].Value = DatasqlUSOnly.Tables[0].Rows[i][4];
				sheet.Cells[8+N,col101+4].Value = DatasqlUSOnly.Tables[0].Rows[i][5];

				N = N + 3;
				
				

			}

		}
		//Displays National sheet when region is selected.
		private void RegionNationalDisplay( int LocationId )
		{

			string NationalTotal = "SELECT description,programid, sum(forCal1), sum(forCal2), "+
				"(sum(forCal1) - sum(forCal2)) diff, case sum(forCal1) when 0 then 0 else (((sum(forCal1) - sum(forCal2))/sum(forCal1))*100) end percentage "+
				"from ( Select  tp.description,TAP.programid, TAP.agencyid, "+
				"ISNULL(m31.cellvalue,0) forCal1, ISNULL(m23.cellvalue,0) forCal2 "+
				"from (select distinct agencyid, programid from tagency_program_formwhen "+ 
				"where formid in ('388a','101') and " + cymonthJuly + " between cymonthstart and cymonthend "+
				"and programid like 'FSP.%') TAP "+
				"left join (Select ElementId,ProgramId,AgencyId, CellValue from $DB$.dbo.TMeasure031 "+
				"Where Cymonth = " + cymonthJuly + " and  ElementId =31702 and regionid = " + locationId + " AND IsSystemEstimate ='0' AND IsUserEstimate = '0') m31 "+
				"on TAP.agencyid = m31.agencyid and  TAP.programid = m31.programid "+ 
				"left join (Select ElementId,ProgramId,AgencyId, CellValue from $DB$.dbo.TMeasure023 "+
				"Where Cymonth = " + cymonthJuly + " and  ElementId =23006 and regionid = " + locationId + " AND IsSystemEstimate ='0' AND IsUserEstimate = '0') m23 "+
				"on TAP.agencyid = m23.agencyid and  TAP.programid = m23.programid "+ 
				"inner join tprogram tp on tp.programid = tap.programid "+
				"inner join tagency ta on ta.agencyid = tap.agencyid "+
				") TR WHERE forCal1 <>forCal2 group by description,programid "+
				"order by description,programid ";

NationalTotal = NationalTotal.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			DataSet DatasqlNationalTotal= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, NationalTotal);

			if ( DatasqlNationalTotal.Tables[0].Rows.Count!= 0 )
			{		

				//National Total when Region Selected
				worksheetCount++;
				sheet = createOneSheet();
				sheet.Name = "US";
				sheet.Cells [2,1].Value = "NATIONAL TOTAL"; 
				sheet.Cells[3,1].Value = "";
				sheet.Cells[4,1].Value = "";
				sheet.Cells[1,9].Value = "DATE:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,9].Value = "TIME:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

				int N=0;

				

				for ( int i=0;  i<DatasqlNationalTotal.Tables[0].Rows.Count; i++)
				{
				
					sheet.Cells [7+N,1].Format.Font.Name.Equals("Arial");
					sheet.Cells [7+N,1].Format.Font.Bold = 1;


					sheet.Cells[7+N,1].Value = DatasqlNationalTotal.Tables[0].Rows[i][0];
					sheet.Cells[8+N,1].Value = "REGION TOTAL";
				
					for ( int z=1; z<10; z++)
					{
						sheet.Cells[8+N,z].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgMedium);
					}
					if ( Convert.ToInt32(DatasqlNationalTotal.Tables[0].Rows[i][2]) == 0 )
					{
						sheet.Cells[8+N,col388a].Value = "";
					}
					else
					{
						sheet.Cells[8+N,col388a].Value = DatasqlNationalTotal.Tables[0].Rows[i][2];
					}
					if ( Convert.ToInt32(DatasqlNationalTotal.Tables[0].Rows[i][3]) == 0 )
					{
						sheet.Cells[8+N,col101+2].Value = "";
					}
					else
					{
						sheet.Cells[8+N,col101].Value = DatasqlNationalTotal.Tables[0].Rows[i][3];
					}
					sheet.Cells[8+N,col101+2].Value = DatasqlNationalTotal.Tables[0].Rows[i][4];
					sheet.Cells[8+N,col101+4].Value = DatasqlNationalTotal.Tables[0].Rows[i][5];

					N = N + 3;
				
				

				}
			}// if( DatasqlNationalTotal.Tables[0].Rows.Count!= 0 )
			else
			{
							worksheetCount++;
							sheet = createOneSheet();
							sheet.Cells[10,6].Format.Font.Bold = 1;
							sheet.Cells[10,6].Value = " NO EXCEPTIONS FOUND BETWEEN FNS-388A AND FNS-101 REPORTS FOR THE REQUESTED REPORT PERIOD";
							string sql_Region = "Select name,shortname from tregion where regionId = " + locationId;
							DataSet datasql_Region= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_Region);
							//sheet.Cells[2,1].Value = datasql_Region.Tables[0].Rows[0][0];
				sheet.Cells[2,1].Value = "NATIONAL TOTAL";
				
							//sheet.Name = datasql_Region.Tables[0].Rows[0][1].ToString();
				//This sheet is "US" sheet whenever region is called.
				sheet.Name = "US";
			}
		}


		// Called when only state is selected
		private void StateDisplay ( int StateID )
		{
			

			string sqlState = "Select ts.name,ts.shortname,tr.name from "+
				"(Select name,shortname,regionid from tstate where stateid= " + StateID + ") " +
				"ts join (Select name,regionid from tregion) tr on tr.regionid = ts.regionid";

			DataSet datasqlState= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlState);

			sqlMain = "Select *, case forCal1 when 0 then 0 else ((diff / forCal1)*100) end percentage from (Select  tp.description,TAP.programid, ta.name, TAP.agencyid, ISNULL(m31.cellvalue,0) forCal1, ISNULL(m23.cellvalue,0) forCal2, " +
				"(ISNULL(m31.cellvalue,0) - ISNULL(m23.cellvalue,0)) diff,  m31.cellvalue DISPLAYCal1, m23.cellvalue DISPLAYCal2" +
				" " +
				"from (select distinct agencyid, programid from tagency_program_formwhen " + 
				"where formid in ('388a','101') and " + cymonthJuly + " between cymonthstart and cymonthend " +
				"and programid like 'FSP.%') TAP " +
				"left join (Select ElementId,ProgramId,AgencyId, CellValue from $DB$.dbo.TMeasure031  " +
				"Where Cymonth = " + cymonthJuly + " and  ElementId =31702 AND IsSystemEstimate ='0' AND IsUserEstimate = '0' ) m31 " +
				"on TAP.agencyid = m31.agencyid and  TAP.programid = m31.programid "+ 
				"left join (Select ElementId,ProgramId,AgencyId, CellValue from $DB$.dbo.TMeasure023 "+
				"Where Cymonth =" + cymonthJuly + " and  ElementId =23006 AND IsSystemEstimate ='0' AND IsUserEstimate = '0') m23 "+
				"on TAP.agencyid = m23.agencyid and  TAP.programid = m23.programid "+ 
				"inner join tprogram tp on tp.programid = tap.programid "+
				"inner join tagency ta on ta.agencyid = tap.agencyid "+
				"where  TA.stateid = " + StateID + " ) TR WHERE forCal1 <>forCal2 order by programid,agencyid";

			sqlMain = sqlMain.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			double sum388a=0.00;
			double sum101=0.00;
			double sumdiff=0.00;
			double Percentage=0.00;

			DataSet dataSRMain= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlMain);
			
			//LATEST ADDED 10/15/2004
			if ( dataSRMain.Tables[0].Rows.Count == 0 )
			{
				worksheetCount++;
				sheet = createOneSheet();
				sheet.Cells[10,6].Format.Font.Bold = 1;
				sheet.Cells[10,6].Value = "NO EXCEPTIONS FOUND BETWEEN FNS-388A AND FNS-101 REPORTS FOR THE REQUESTED REPORT PERIOD";
				sheet.Cells[9,2].Format.Font.Bold = 1;
				sheet.Cells[2,1].Value = "REGION: " + datasqlState.Tables[0].Rows[0][2].ToString();
				sheet.Cells[3,1].Value = "STATE: " + datasqlState.Tables[0].Rows[0][0].ToString();
				sheet.Cells[5,3].Value = "FISCAL YEAR " + year;
				// TIME AND DATE IN SHEET GENERATED
				sheet.Cells[1,9].Value = "DATE:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				sheet.Cells[2,9].Value = "TIME:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");														
				sheet.Name=  datasqlState.Tables[0].Rows[0][0].ToString().Replace("/", " ");



			}
			else
			{
				/*
				//NEW CODE for StateDisplay function--begins here 11 FEB 2005
				*/
				
				
				
				
				
				for ( int i=0; i<dataSRMain.Tables[0].Rows.Count; i++)
				{
					if ( i==0 )
					{
						worksheetCount++;
						//WorksheetNames[worksheetCount] = WorksheetName;
						sheet = createOneSheet();

						sheet.Cells[8+i,1].Format.Font.Bold = 1;					
							
						// Displaying the ProgramId
						sheet.Cells[8+i,1].Value = dataSRMain.Tables[0].Rows[i][0];

						sheet.Cells[9+i,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
						sheet.Cells[9+i,col101].Value = dataSRMain.Tables[0].Rows[i][8];						
						//checking for zero's and adding current value with previous in each col(for 388a and 101)
						if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
						{
							sheet.Cells[9+i+1,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
							sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
							sheet.Cells[9+i+1,col388a].Value = sum388a;
						}
						else
						{
							sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
							sheet.Cells[9+i+1,col388a].Value = sum388a;
						}
						if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
						{
							sheet.Cells[9+i+1,col101].Value = dataSRMain.Tables[0].Rows[i][8];
							sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
							sheet.Cells[9+i+1,col101].Value = sum101;
						}
						else
						{
							sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
							sheet.Cells[9+i+1,col101].Value = sum101;
						}
						if ( sum388a == 0)
						{
							sheet.Cells[9+i+1,col388a].Value ="";
						}
						if ( sum101 == 0 )
						{
							sheet.Cells[9+i+1,col101].Value ="";
						}
						sheet.Cells[9+i+1,1].Value = "STATE TOTAL";
												
						

						//FNS-388a minus FNS-101
						sheet.Cells[9+i,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
						sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
						sheet.Cells[9+i+1,col101+2].Value = sumdiff;
						//sheet.Cells[8+i,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
						
						//FNS-388a to FNS-101 PERCENT
						int r = dataSRMain.Tables[0].Columns.Count;

						sheet.Cells[9+i,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];
						//sumPercentage = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][7]) + sumPercentage;
						//sheet.Cells[8+i+1,col101+4].Value = sumPercentage;

						if ( sum388a == 0)
						{
							sheet.Cells[9+i+1,col101+4].Value = 0;
						}
						else
						{
							Percentage = ((sumdiff/sum388a)*100);
								
							sheet.Cells[9+i+1,col101+4].Value = Percentage;
						}

						
					
						// Name of the Project
						sheet.Cells[9+i,1].Value = dataSRMain.Tables[0].Rows[i][2];

						// TIME AND DATE IN SHEET GENERATED
						sheet.Cells[1,9].Value = "DATE:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
						sheet.Cells[2,9].Value = "TIME:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");
										
						
						//Naming header area of sheet
						//Naming header area of sheet
						SheetName = dataSRMain.Tables[0].Rows[i][1].ToString();					
						sheet.Cells[2,1].Value = "Region: "+ datasqlState.Tables[0].Rows[0][2];
						sheet.Cells[3,1].Value = "State: "+ datasqlState.Tables[0].Rows[0][0];;
						sheet.Cells[5,3].Value = "FISCAL YEAR " + year;
						sheet.Name=  datasqlState.Tables[0].Rows[i][1].ToString();
							
						//								SheetName = dataSRMain.Tables[0].Rows[i][1].ToString();
						//								SheetName = SheetName.Substring(4,8);
						//								sheet.Name=  StateShortName + " (" + SheetName +")";
									
					}


						
					//New Addition Starts here
						

					if ((i>0) &&(dataSRMain.Tables[0].Rows[i][1].ToString() == dataSRMain.Tables[0].Rows[i-1][1].ToString()))
					{
						//program will enter here after going through loop below once....
						//(i>0) &&(dataSRMain.Tables[0].Rows[i][1].ToString() != dataSRMain.Tables[0].Rows[i-1][1].ToString())
						if (passingthis_loop > 0)
						{
							//New Changes starts here 8th March 2005
							if( passingthis_loop == 2 )
							{
								sheet.Cells[8+i+5+passingthis_loop,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
								sheet.Cells[8+i+5+passingthis_loop,col101].Value = dataSRMain.Tables[0].Rows[i][8];
								
								//sheet.Cells[8+i+5+passingthis_loop,1].Format.Font.Bold = 1;

								//Name of the ProgramId
								//sheet.Cells[8+i+4+passingthis_loop,1].Value = dataSRMain.Tables[0].Rows[i][0];

								// Name of the Project
								sheet.Cells[8+i+5+passingthis_loop,1].Value = dataSRMain.Tables[0].Rows[i][2];

							
								//checking for zero's and adding current value with previous in each col(for 388a and 101)
								if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
								{
									sheet.Cells[8+i+5+1+passingthis_loop,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
									sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
									sheet.Cells[8+i+5+1+passingthis_loop,col388a].Value = sum388a;
								}
								else
								{
									sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
									sheet.Cells[8+i+5+1+passingthis_loop,col388a].Value = sum388a;
								}
								if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
								{
									sheet.Cells[8+i+5+1+passingthis_loop,col101].Value = dataSRMain.Tables[0].Rows[i][8];
									sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
									sheet.Cells[8+i+5+1+passingthis_loop,col101].Value = sum101;
								}
								else
								{
									sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
									sheet.Cells[8+i+5+1+passingthis_loop,col101].Value = sum101;
								}
								if ( sum388a == 0)
								{
									sheet.Cells[8+i+5+1+passingthis_loop,col388a].Value ="";
								}
								if ( sum101 == 0 )
								{
									sheet.Cells[8+i+5+1+passingthis_loop,col101].Value ="";
								}
								sheet.Cells[8+i+5+1+passingthis_loop,1].Value = "STATE TOTAL";
								//FNS-388a minus FNS-101
								sheet.Cells[8+i+5+passingthis_loop,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
								sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
								sheet.Cells[8+i+5+1+passingthis_loop,col101+2].Value = sumdiff;

								sheet.Cells[8+i+5+passingthis_loop,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];

								if ( sum388a == 0)
								{
									sheet.Cells[8+i+5+1+passingthis_loop,col101+4].Value = 0;
								}
								else
								{
									Percentage = ((sumdiff/sum388a)*100);
								
									sheet.Cells[8+i+5+1+passingthis_loop,col101+4].Value = Percentage;
								}

							} // closing passingthis_loop==2
							else
							{

								if ( passingthis_loop >2 )
								{
									//projectchange_fourthTimes++;
									//projectchange_fourthTimes = projectchange_fourthTimes+2;
									sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
									sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,col101].Value = dataSRMain.Tables[0].Rows[i][8];
								
									//sheet.Cells[8+i+4+passingthis_loop+projectchange_fourthTimes,1].Format.Font.Bold = 1;

									//Name of the ProgramId
									//sheet.Cells[8+i+4+passingthis_loop+projectchange_fourthTimes,1].Value = dataSRMain.Tables[0].Rows[i][0];

									// Name of the Project
									sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,1].Value = dataSRMain.Tables[0].Rows[i][2];

							
									//checking for zero's and adding current value with previous in each col(for 388a and 101)
									if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
									{
										sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
										sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
										sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col388a].Value = sum388a;
									}
									else
									{
										sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
										sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col388a].Value = sum388a;
									}
									if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
									{
										sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101].Value = dataSRMain.Tables[0].Rows[i][8];
										sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
										sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101].Value = sum101;
									}
									else
									{
										sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
										sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101].Value = sum101;
									}
									if ( sum388a == 0)
									{
										sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col388a].Value ="";
									}
									if ( sum101 == 0 )
									{
										sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101].Value ="";
									}
									sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,1].Value = "STATE TOTAL";
									//FNS-388a minus FNS-101
									sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
									sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
									sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101+2].Value = sumdiff;

									sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];

									if ( sum388a == 0)
									{
										sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101+4].Value = 0;
									}
									else
									{
										Percentage = ((sumdiff/sum388a)*100);
								
										sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101+4].Value = Percentage;
									}
									// projectchange_fourthTimes = 0;
								}//closing passingthis_loop >2
								else
								{

									sheet.Cells[8+i+3+passingthis_loop,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
									sheet.Cells[8+i+3+passingthis_loop ,col101].Value = dataSRMain.Tables[0].Rows[i][8];

									// Name of the Project
									sheet.Cells[8+i+3+passingthis_loop,1].Value = dataSRMain.Tables[0].Rows[i][2];

							
									//checking for zero's and adding current value with previous in each col(for 388a and 101)
									if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
									{
										sheet.Cells[8+i+3+1+passingthis_loop,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
										sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
										sheet.Cells[8+i+3+1+passingthis_loop,col388a].Value = sum388a;
									}
									else
									{
										sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
										sheet.Cells[8+i+3+1+passingthis_loop,col388a].Value = sum388a;
									}
									if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
									{
										sheet.Cells[8+i+3+1+passingthis_loop,col101].Value = dataSRMain.Tables[0].Rows[i][8];
										sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
										sheet.Cells[8+i+3+1+passingthis_loop,col101].Value = sum101;
									}
									else
									{
										sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
										sheet.Cells[8+i+3+1+passingthis_loop,col101].Value = sum101;
									}

									if ( sum388a == 0)
									{
										sheet.Cells[8+i+3+1+passingthis_loop,col388a].Value ="";
									}
									if ( sum101 == 0 )
									{
										sheet.Cells[8+i+3+1+passingthis_loop,col101].Value ="";
									}
									sheet.Cells[8+i+3+1+passingthis_loop,1].Value = "STATE TOTAL";

									//FNS-388a minus FNS-101
									sheet.Cells[8+i+3+passingthis_loop,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
									sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
									sheet.Cells[8+i+3+1+passingthis_loop,col101+2].Value = sumdiff;
									//sheet.Cells[8+i,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
						
									//FNS-388a to FNS-101 PERCENT
									int r = dataSRMain.Tables[0].Columns.Count;
								  
									sheet.Cells[8+i+4+passingthis_loop,1].Value = "STATE TOTAL";

									sheet.Cells[8+i+3+passingthis_loop,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];

									if ( sum388a == 0)
									{
										sheet.Cells[8+i+3+1+passingthis_loop,col101+4].Value = 0;
									}
									else
									{
										Percentage = ((sumdiff/sum388a)*100);
								
										sheet.Cells[8+i+3+1+passingthis_loop,col101+4].Value = Percentage;
									}

								}
							}//----Closing else
								
							}//--passingthis_loop > 0
						
						else
						{
							sheet.Cells[9+i,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
							sheet.Cells[9+i,col101].Value = dataSRMain.Tables[0].Rows[i][8];
							// Name of the Project
							sheet.Cells[9+i,1].Value = dataSRMain.Tables[0].Rows[i][2];

							//checking for zero's and adding current value with previous in each col(for 388a and 101)
							if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
							{
								sheet.Cells[9+i+1,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
								sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
								sheet.Cells[9+i+1,col388a].Value = sum388a;
							}
							else
							{
								sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
								sheet.Cells[9+i+1,col388a].Value = sum388a;
							}
							if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
							{
								sheet.Cells[9+i+1,col101].Value = dataSRMain.Tables[0].Rows[i][8];
								sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
								sheet.Cells[9+i+1,col101].Value = sum101;
							}
							else
							{
								sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
								sheet.Cells[9+i+1,col101].Value = sum101;
							}

							if ( sum388a == 0)
							{
								sheet.Cells[9+i+1,col388a].Value ="";
							}
							if ( sum101 == 0 )
							{
								sheet.Cells[9+i+1,col101].Value ="";
							}
							sheet.Cells[9+i+1,1].Value = "STATE TOTAL";

							//FNS-388a minus FNS-101
							sheet.Cells[9+i,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
							sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
							sheet.Cells[9+i+1,col101+2].Value = sumdiff;
							//sheet.Cells[8+i,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
						
							//FNS-388a to FNS-101 PERCENT
							int r = dataSRMain.Tables[0].Columns.Count;

							sheet.Cells[9+i,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];
							//sumPercentage = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][7]) + sumPercentage;
							//sheet.Cells[8+i+1,col101+4].Value = sumPercentage;

							if ( sum388a == 0)
							{
								sheet.Cells[9+i+1,col101+4].Value = 0;
							}
							else
							{
								Percentage = ((sumdiff/sum388a)*100);
								
								sheet.Cells[9+i+1,col101+4].Value = Percentage;
							}
						}

						


					}
					if ((i>0) &&(dataSRMain.Tables[0].Rows[i][1].ToString() != dataSRMain.Tables[0].Rows[i-1][1].ToString()))
					{
						passingthis_loop++;
						sum388a=0.00;
						sum101=0;
						sumdiff=0.00;
						// Parsing this loop when programId changes for the second time in dataset.
						// Variable "passingthis_loop" is use to track when programId changes for the second time and so on
						if( passingthis_loop >1)
						{
							//changes added on March 7th 2005 starts here
							if ( passingthis_loop >2 )
							{
								projectchange_fourthTimes = projectchange_fourthTimes+2;
								sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
								sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,col101].Value = dataSRMain.Tables[0].Rows[i][8];
								
								sheet.Cells[8+i+4+passingthis_loop+projectchange_fourthTimes,1].Format.Font.Bold = 1;

								//Name of the ProgramId
								sheet.Cells[8+i+4+passingthis_loop+projectchange_fourthTimes,1].Value = dataSRMain.Tables[0].Rows[i][0];

								// Name of the Project
								sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,1].Value = dataSRMain.Tables[0].Rows[i][2];

							
								//checking for zero's and adding current value with previous in each col(for 388a and 101)
								if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
								{
									sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
									sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
									sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col388a].Value = sum388a;
								}
								else
								{
									sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
									sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col388a].Value = sum388a;
								}
								if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
								{
									sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101].Value = dataSRMain.Tables[0].Rows[i][8];
									sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
									sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101].Value = sum101;
								}
								else
								{
									sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
									sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101].Value = sum101;
								}
								if ( sum388a == 0)
								{
									sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col388a].Value ="";
								}
								if ( sum101 == 0 )
								{
									sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101].Value ="";
								}
								sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,1].Value = "STATE TOTAL";
								//FNS-388a minus FNS-101
								sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
								sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
								sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101+2].Value = sumdiff;

								sheet.Cells[8+i+5+passingthis_loop+projectchange_fourthTimes,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];

								if ( sum388a == 0)
								{
									sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101+4].Value = 0;
								}
								else
								{
									Percentage = ((sumdiff/sum388a)*100);
								
									sheet.Cells[8+i+5+1+passingthis_loop+projectchange_fourthTimes,col101+4].Value = Percentage;
								}
								//projectchange_fourthTimes = 0;
							}//closing passingthis_loop >2
							else
							{
								//changes added on March 7th 2005 ends here


								sheet.Cells[8+i+5+passingthis_loop,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
								sheet.Cells[8+i+5+passingthis_loop ,col101].Value = dataSRMain.Tables[0].Rows[i][8];
								
								sheet.Cells[8+i+4+passingthis_loop,1].Format.Font.Bold = 1;

								//Name of the ProgramId
								sheet.Cells[8+i+4+passingthis_loop,1].Value = dataSRMain.Tables[0].Rows[i][0];

								// Name of the Project
								sheet.Cells[8+i+5+passingthis_loop,1].Value = dataSRMain.Tables[0].Rows[i][2];

							
								//checking for zero's and adding current value with previous in each col(for 388a and 101)
								if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
								{
									sheet.Cells[8+i+5+1+passingthis_loop,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
									sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
									sheet.Cells[8+i+5+1+passingthis_loop,col388a].Value = sum388a;
								}
								else
								{
									sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
									sheet.Cells[8+i+5+1+passingthis_loop,col388a].Value = sum388a;
								}
								if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
								{
									sheet.Cells[8+i+5+1+passingthis_loop,col101].Value = dataSRMain.Tables[0].Rows[i][8];
									sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
									sheet.Cells[8+i+5+1+passingthis_loop,col101].Value = sum101;
								}
								else
								{
									sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
									sheet.Cells[8+i+5+1+passingthis_loop,col101].Value = sum101;
								}
								if ( sum388a == 0)
								{
									sheet.Cells[8+i+5+1+passingthis_loop,col388a].Value ="";
								}
								if ( sum101 == 0 )
								{
									sheet.Cells[8+i+5+1+passingthis_loop,col101].Value ="";
								}
								sheet.Cells[8+i+5+1+passingthis_loop,1].Value = "STATE TOTAL";
								//FNS-388a minus FNS-101
								sheet.Cells[8+i+5+passingthis_loop,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
								sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
								sheet.Cells[8+i+5+1+passingthis_loop,col101+2].Value = sumdiff;

								sheet.Cells[8+i+5+passingthis_loop,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];

								if ( sum388a == 0)
								{
									sheet.Cells[8+i+5+1+passingthis_loop,col101+4].Value = 0;
								}
								else
								{
									Percentage = ((sumdiff/sum388a)*100);
								
									sheet.Cells[8+i+5+1+passingthis_loop,col101+4].Value = Percentage;
								}
							}//closing else
						}// closing if passingthis_loop >1
							// Enters here for the first time when programId changes
						else
						{

							//Displaying ProgramId
							sheet.Cells[8+i+3,1].Format.Font.Bold = 1;

							sheet.Cells[8+i+3,1].Value = dataSRMain.Tables[0].Rows[i][0];

							sheet.Cells[8+i+4,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
							sheet.Cells[8+i+4,col101].Value = dataSRMain.Tables[0].Rows[i][8];

							// Name of the Project
							sheet.Cells[8+i+4,1].Value = dataSRMain.Tables[0].Rows[i][2];

							
							//checking for zero's and adding current value with previous in each col(for 388a and 101)
							if (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4])==0)
							{
								sheet.Cells[8+i+4+1,col388a].Value = dataSRMain.Tables[0].Rows[i][7];
								sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
								sheet.Cells[8+i+4+1,col388a].Value = sum388a;
							}
							else
							{
								sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
								sheet.Cells[8+i+4+1,col388a].Value = sum388a;
							}
							if ( Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5])== 0)
							{
								sheet.Cells[8+i+4+1,col101].Value = dataSRMain.Tables[0].Rows[i][8];
								sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
								sheet.Cells[8+i+4+1,col101].Value = sum101;
							}
							else
							{
								sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
								sheet.Cells[8+i+4+1,col101].Value = sum101;
							}

							if ( sum388a == 0)
							{
								sheet.Cells[8+i+4+1,col388a].Value ="";
							}
							if ( sum101 == 0 )
							{
								sheet.Cells[8+i+4+1,col101].Value ="";
							}
							sheet.Cells[8+i+4+1,1].Value = "STATE TOTAL";

							//FNS-388a minus FNS-101
							sheet.Cells[8+i+4,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
							sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
							sheet.Cells[8+i+4+1,col101+2].Value = sumdiff;
							//sheet.Cells[8+i,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
						
							//FNS-388a to FNS-101 PERCENT
							int r = dataSRMain.Tables[0].Columns.Count;

							sheet.Cells[8+i+4,col101+4].Value = dataSRMain.Tables[0].Rows[i][9];

							if ( sum388a == 0)
							{
								sheet.Cells[8+i+4+1,col101+4].Value = 0;
							}
							else
							{
								Percentage = ((sumdiff/sum388a)*100);
								
								sheet.Cells[8+i+4+1,col101+4].Value = Percentage;
							}
						}
					}


					

							
							
				}
				// Making this variable equal to zero after one state is done.
				projectchange_fourthTimes = 0;
				passingthis_loop = 0;



				/*
				//NEW CODE for StateDisplay function--ends here 11 FEB 2005         
				*/


				/*//Start commenting the OLD CODE for StateDisplay function

				for ( int i=0; i<dataSRMain.Tables[0].Rows.Count; i++)
				{
					if ( i==0 )
					{
						worksheetCount++;
						//WorksheetNames[worksheetCount] = WorksheetName;
						sheet = createOneSheet();
						
						
						sheet.Cells[8+i,col388a].Value = dataSRMain.Tables[0].Rows[i][4];
						sheet.Cells[8+i,col101].Value = dataSRMain.Tables[0].Rows[i][5];
						
						
						// summation of cols for 388a and 101
						sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
						sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
						sheet.Cells[8+i+1,col388a].Value = sum388a;
						sheet.Cells[8+i+1,col101].Value = sum101;
						sheet.Cells[8+i+1,1].Value = "STATE TOTAL";

						//FNS-388a minus FNS-101
						sheet.Cells[8+i,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
						sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
						sheet.Cells[8+i+1,col101+2].Value = sumdiff;
						//sheet.Cells[8+i,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
						
						//FNS-388a to FNS-101 PERCENT
						int r = dataSRMain.Tables[0].Columns.Count;

						sheet.Cells[8+i,col101+4].Value = dataSRMain.Tables[0].Rows[i][7];
						//sumPercentage = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][7]) + sumPercentage;
						//sheet.Cells[8+i+1,col101+4].Value = sumPercentage;

						if ( sum388a == 0)
						{
							sheet.Cells[8+i+1,col101+4].Value = 0;
						}
						else
						{
							Percentage = ((sumdiff/sum388a)*100);
								
							sheet.Cells[8+i+1,col101+4].Value = Percentage;
						}

						
					
						// Name of the Project
						sheet.Cells[8+i,1].Value = dataSRMain.Tables[0].Rows[i][2];

						// TIME AND DATE IN SHEET GENERATED
						sheet.Cells[1,9].Value = "DATE:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
						sheet.Cells[2,9].Value = "TIME:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");
						
				
						
						//Naming header area of sheet
						SheetName = dataSRMain.Tables[0].Rows[i][1].ToString();
					
						
						SheetName = SheetName.Substring(4,8);
						sheet.Name=  datasqlState.Tables[0].Rows[i][1].ToString() + " (" + SheetName +")";			
						
						sheet.Cells[2,1].Value = "Region: "+ datasqlState.Tables[0].Rows[0][2];
						sheet.Cells[3,1].Value = "State: "+ datasqlState.Tables[0].Rows[0][0];;
						
						sheet.Cells[4,1].Value = dataSRMain.Tables[0].Rows[i][0];
						sheet.Cells[5,3].Value = "FISCAL YEAR " + year;
						
					


					
					}
					if ( (i >0) && (dataSRMain.Tables[0].Rows[i][1].ToString() == dataSRMain.Tables[0].Rows[i-1][1].ToString()))
					{
						//SAWorksheet samesheet = xlApp.Worksheets[1];
						//sheet = samesheet;
						if ( pos > 0)
						{
						
							sheet.Cells[8+pos,col388a].Value = dataSRMain.Tables[0].Rows[i][4];
							sheet.Cells[8+pos,col101].Value = dataSRMain.Tables[0].Rows[i][5];

							
							//summation of cols for 388a and 101
							sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
							sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
							sheet.Cells[8+pos+1,col388a].Value = sum388a;
							sheet.Cells[8+pos+1,col101].Value = sum101;
							sheet.Cells[8+pos+1,1].Value = "STATE TOTAL";

							//FNS-388a minus FNS-101
							sheet.Cells[8+pos,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
							sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
							sheet.Cells[8+pos+1,col101+2].Value = sumdiff;
							//sheet.Cells[8+pos,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
							
							//FNS-388a to FNS-101 PERCENT
							sheet.Cells[8+pos,col101+4].Value = dataSRMain.Tables[0].Rows[i][7];
							//sumPercentage = Convert.ToInt32(dataSRMain.Tables[0].Rows[i][7]) + sumPercentage;
							//sheet.Cells[8+pos+1,col101+4].Value = sumPercentage;

							if ( sum388a == 0 )
							{
								sheet.Cells[8+pos+1,col101+4].Value = 0;
							}
							else
							{
								Percentage = ((sumdiff/sum388a)*100);
								sheet.Cells[8+pos+1,col101+4].Value = Percentage;
							}
								
							
							// Name of the Project
							sheet.Cells[8+pos,1].Value = dataSRMain.Tables[0].Rows[i][2];

							pos++;
						}
						else
						{
							sheet.Cells[8+i,col388a].Value = dataSRMain.Tables[0].Rows[i][4];
							sheet.Cells[8+i,col101].Value = dataSRMain.Tables[0].Rows[i][5];
							
							//summation of cols for 388a and 101
							sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
							sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
							sheet.Cells[8+i+1,col388a].Value = sum388a;
							sheet.Cells[8+i+1,col101].Value = sum101;
							sheet.Cells[8+i+1,1].Value = "STATE TOTAL";

							//FNS-388a minus FNS-101
							sheet.Cells[8+i,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
							sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
							sheet.Cells[8+i+1,col101+2].Value = sumdiff;
							//sheet.Cells[8+i,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
							
							//FNS-388a to FNS-101 PERCENT
							sheet.Cells[8+i,col101+4].Value = dataSRMain.Tables[0].Rows[i][7];
							//sumPercentage = Convert.ToInt32(dataSRMain.Tables[0].Rows[i][7]) + sumPercentage;
							//sheet.Cells[8+i+1,col101+4].Value = sumPercentage;

							if ( sum388a == 0 )
							{
								sheet.Cells[8+i+1,col101+4].Value = 0;
							}
							else
							{
								Percentage = ((sumdiff/sum388a)*100);
								sheet.Cells[8+i+1,col101+4].Value = Percentage;
							}


							
							// Name of the Project
							sheet.Cells[8+i,1].Value = dataSRMain.Tables[0].Rows[i][2];
						}
						

					}

					
					if ( ( i >0 ) && (dataSRMain.Tables[0].Rows[i][1].ToString() != dataSRMain.Tables[0].Rows[i-1][1].ToString()))
					{
						worksheetCount++;
						sheet = createOneSheet();
							
						sheet.Cells[8,col388a].Value = dataSRMain.Tables[0].Rows[i][4];
						sheet.Cells[8,col101].Value = dataSRMain.Tables[0].Rows[i][5];

							
						sum388a = 0;
						sum101 = 0;
						sumdiff = 0;
						Percentage = 0.00;

						// summation of cols for 388a and 101
						sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
						sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
						sheet.Cells[8+1,col388a].Value = sum388a;
						sheet.Cells[8+1,col101].Value = sum101;
						sheet.Cells[8+1,1].Value = "STATE TOTAL";

						//FNS-388a minus FNS-101
						sheet.Cells[8,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
						sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
						sheet.Cells[8+1,col101+2].Value = sumdiff;
						//sheet.Cells[8,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
							
						//FNS-388a to FNS-101 PERCENT
						sheet.Cells[8,col101+4].Value = dataSRMain.Tables[0].Rows[i][7];
						//sumPercentage = Convert.ToInt32(dataSRMain.Tables[0].Rows[i][7]) + sumPercentage;
						//sheet.Cells[8+1,col101+4].Value = sumPercentage;
						if( sum388a == 0 )
						{
							sheet.Cells[8+1,col101+4].Value = 0;
						}
						else
						{
							Percentage = ((sumdiff/sum388a)*100);
							sheet.Cells[8+1,col101+4].Value = Percentage;
						}

						//Name of the Project
						sheet.Cells[8,1].Value = dataSRMain.Tables[0].Rows[i][2];

						// TIME AND DATE IN SHEET GENERATED
						sheet.Cells[1,9].Value = "DATE:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
						sheet.Cells[2,9].Value = "TIME:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");
					
						
						// Naming header area of sheet
						SheetName = dataSRMain.Tables[0].Rows[i][1].ToString();
						SheetName = SheetName.Substring(4,8);
						sheet.Name=  datasqlState.Tables[0].Rows[0][1].ToString() + " (" + SheetName +")";
						

						sheet.Cells[4,1].Value = dataSRMain.Tables[0].Rows[i][0];

							
						//sheet.Cells[8+pos,col388a].Value = dataSRMain.Tables[0].Rows[i][4];
						//sheet.Cells[8+pos,col101].Value = dataSRMain.Tables[0].Rows[i][5];
						pos++;
					
						

					}
				}
				pos =0;
				*/
				// End Commenting the OLD CODE for StateDisplay function





			}// closing else loop



		}// closing StateDisplay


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

		private void secondSheetfooter()
		{
			xlApp.Worksheets[2].PageSetup.LeftFooter = FOOTER_LEFT;
			xlApp.Worksheets[2].PageSetup.CenterFooter = FOOTER_CENTER;
			xlApp.Worksheets[2].PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");				
		}

		private string GetMonthAbbreviation (object Month)
		{
			switch (Convert.ToInt32(Month))
			{
				case 1: return "Jan"; 
				case 2: return "Feb"; 
				case 3: return "Mar"; 
				case 4: return "Apr"; 
				case 5: return "May"; 
				case 6: return "Jun"; 
				case 7: return "Jul"; 
				case 8: return "Aug"; 
				case 9: return "Sep"; 
				case 10: return "Oct"; 
				case 11: return "Nov"; 
				case 12: return "Dec"; 
				default: return ""; 
			}
		}

		private SAWorksheet createOneSheet()
		{
			if ( worksheetCount > 1)
				//xlApp.Worksheets[worksheetCount-1].Copy();
				xlApp.Worksheets[1].Copy();

			SAWorksheet sheet = xlApp.Worksheets[worksheetCount];
            sheet.PageSetup.HeaderMargin = 0.25;
            //sheet.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Relese.";
            //sheet.PageSetup.LeftFooter = FOOTER_LEFT;
            //sheet.PageSetup.CenterFooter = FOOTER_CENTER;

            sheet.ShowGridlines = 0;
            for (int rowClear = 8; rowClear < 250; rowClear++)
            {
                for (int colClear = 1; colClear < 10; colClear++)
                {
                    sheet.Cells[rowClear, colClear].Value = "";
                }
            }
            //sheet.Name = SheetName;
            if (worksheetCount > 1)
                sheet.PageSetup.SetPrintTitleRows(1, 7);
			return sheet;
		
		}



		protected override void GetTimeList() {
			
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			string reportHeader = timeStr;
			int reportYear = Convert.ToInt32(reportHeader.Substring(0,4));

			timeArray = new string[DataColumnNumber];
			timeList = "";
			for(int i=0;i<DataColumnNumber;i++){
				timeArray[i] = reportHeader.Replace(reportYear.ToString(), (reportYear-5+i).ToString());
				timeList += timeArray[i] + "," ;
			}

			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}


		protected override void GetLocationList() {
			//this.LocationList = "0";
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}
	}
}