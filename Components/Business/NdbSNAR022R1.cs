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

namespace Ndb8.Business {

	public class NdbSNAR022R1 : NdbReport 
	{
		
		ArrayList AgencyArray = new ArrayList();
		
		int rowNumber;
		int RowJump;
		int copyi;
		int rowsinstate;
		int firstrow;
		int nodata;
		int regionexists;
		//This variable is used to get data from state total dataset
//		int rowposition;
		SAWorksheet Part1,Part2;


		string locationStr;
		int reportYear;
		string MonthAbbr;

		ArrayList nonITOArray = new ArrayList();
		ArrayList ITOArray = new ArrayList();
		int MonthCount;

		decimal[] a = new decimal[12];
		decimal[] b = new decimal[12];
		decimal[] col18val = new decimal[12]; 

		
		
		protected string[] timeArray;
		private string sqlTime, sqlLocation;
		
		
		string  cymonthJuly;
		
		
		
		string CYMonthStart,CYMonthEnd;

		
		string year;
		
		
		int [] couponTotal = new int[36];
		int [] couponStateTotal = new int[36];
		int [] couponRegionTotal = new int[36];
		double [] coupon_US_Total = new double[36];
		string monthbymonth = ""; 
		
		
		

		string FYHeader = "";

		public NdbSNAR022R1() 
		{
			//this.ReportName = "SC12";
			this.ReportName = "SNAR022R1";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{

			string sqlHeaderLoc, Region;//,State;
			
			MonthCount = 12;			
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			string projectStr = this.ProjectIn;		
			
			reportYear = Convert.ToInt32(timeStr.Substring(0,4));

			cymonthJuly = (reportYear) + "07";

			year = Convert.ToString(reportYear);

			CYMonthStart = (reportYear-1) + "10";	
			
			CYMonthEnd = timeStr;
			if(timeStr.Length ==4 )
			{
				CYMonthEnd = reportYear.ToString() + "09";
				MonthCount = 12;
				FYHeader = "FISCAL YEAR : " + reportYear.ToString();
				//FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU SEP " + reportYear.ToString();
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
				MonthAbbr = GetMonthAbbreviation(timeStr.Substring(4,2)).ToUpper();
				FYHeader = "FISCAL YEAR : " + reportYear.ToString();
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
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR022R1.xlsx",false);

			Part1 = xlApp.Worksheets[1];
			Part2 = xlApp.Worksheets[2];

			Part1.Cells[1,15].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			Part1.Cells[2,15].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");
			Part2.Cells[1,15].Value = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			Part2.Cells[2,15].Value = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");

			//When fiscal year selected is 1989
			if (reportYear.ToString() == "1989")
			{
				Part1.Cells[4,4].Value = "SEPTEMBER " + CYMonthEnd.Substring(0,4);
				Part2.Cells[4,4].Value = "SEPTEMBER " + CYMonthEnd.Substring(0,4);
			}
			else
			{
				Part1.Cells[4,4].Value = "APRIL " + CYMonthEnd.Substring(0,4);
				Part2.Cells[4,4].Value = "APRIL " + CYMonthEnd.Substring(0,4);
			}


			
			/*
			 * 
			 */
			locationStr = this.LocationIn.Split(new Char[]{','})[0];

			
			if ( locationStr == "X")
			{	
				RetrievingData("X");
						

			}  //for individual states
			else if ( Convert.ToInt32(locationStr) > 0 && Convert.ToInt32(locationStr) < 80 )
			{	
				RetrievingData("state");

				
			
							
			}
				//for states included inside DOD
			else if ( Convert.ToInt32(locationStr) > 79 && Convert.ToInt32(locationStr) <100 )
			{
				RetrievingData("state");
			}				
			else if (Convert.ToInt32(locationStr) < 0) 
			{

				sqlLocation = "RegionId = " + locationStr;
			
				sqlHeaderLoc = "SELECT Name FROM TRegion WHERE RegionId = " + locationStr;
				DataSet dataHL = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlHeaderLoc);
				Region = dataHL.Tables[0].Rows[0][0].ToString();
				Region = "Region:" + Region.Replace(" Region", "");
				//State ="";

				//DOD Region
				if ( Convert.ToInt32(locationStr)==-1)
				{
					RetrievingData("region");	
				}
				
				// Western Region
				if(Convert.ToInt32(locationStr)==-2)
				{
					RetrievingData("region");
				}//End Of Western Region

				//Mountain Plains
				if(Convert.ToInt32(locationStr)==-3)
				{					
					RetrievingData("region");	
				}//End Of Mountain Plains Region			
	
				// Southwest Region
				if(Convert.ToInt32(locationStr)==-4)
				{					
					RetrievingData("region");				
				}//End of Southwest Region.

				
				// Midwest Region
				if(Convert.ToInt32(locationStr)==-5)
				{					
					RetrievingData("region");
				}//End of Midwest Region


				// Southeast Region
				if(Convert.ToInt32(locationStr)==-6)
				{						
					RetrievingData("region");					
				}//End Of SouthEast Region



				// Mid Atlantic Region
				if(Convert.ToInt32(locationStr)==-7)
				{						
					RetrievingData("region");							
				}// End of MidAtlantic Region

				//Northeast Region
				if(Convert.ToInt32(locationStr)==-8)
				{
					RetrievingData("region");					
					
				}//End of Northeast Region
				//END OF "IF" LOOP
			}//END OF "ELSE IF" LOOP
			
				// US Only
			else
			{			
				RetrievingUSONLY();				
			}
			return xlApp;
		}

		private void RetrievingUSONLY()
		{
			StringBuilder usonly = new StringBuilder(@"								
				SELECT M.CYMonth,
				SUM(case when M.ElementId ='9002' then M.CellValue ELSE 0 END) BWOMEN,
				SUM(case when M.ElementId ='9003' then M.CellValue ELSE 0 END) BINFANTS,
				SUM(case when M.ElementId ='9004' then M.CellValue ELSE 0 END) BCHILDREN,
				SUM(case when M.ElementId ='9005' then M.CellValue ELSE 0 END) BELDERLY,
				SUM(case when M.ElementId ='9007' then M.CellValue ELSE 0 END) HWOMEN,
				SUM(case when M.ElementId ='9008' then M.CellValue ELSE 0 END) HINFANTS,
				SUM(case when M.ElementId ='9009' then M.CellValue ELSE 0 END) HCHILDREN,
				SUM(case when M.ElementId ='9010' then M.CellValue ELSE 0 END) HELDERLY,
				SUM(case when M.ElementId ='9012' then M.CellValue ELSE 0 END) AWOMEN,
				SUM(case when M.ElementId ='9013' then M.CellValue ELSE 0 END) AINFANTS,
				SUM(case when M.ElementId ='9014' then M.CellValue ELSE 0 END) ACHILDREN,
				SUM(case when M.ElementId ='9015' then M.CellValue ELSE 0 END) AELDERLY,
				SUM(case when M.ElementId ='9017' then M.CellValue ELSE 0 END) AMWOMEN,
				SUM(case when M.ElementId ='9018' then M.CellValue ELSE 0 END) AMINFANTS,
				SUM(case when M.ElementId ='9019' then M.CellValue ELSE 0 END) AMCHILDREN,
				SUM(case when M.ElementId ='9020' then M.CellValue ELSE 0 END) AMELDERLY,
				SUM(case when M.ElementId ='9022' then M.CellValue ELSE 0 END) WWOMEN,
				SUM(case when M.ElementId ='9023' then M.CellValue ELSE 0 END) WINFANTS,
				SUM(case when M.ElementId ='9024' then M.CellValue ELSE 0 END) WCHILDREN,
				SUM(case when M.ElementId ='9025' then M.CellValue ELSE 0 END) WELDERLY,
				SUM(case when M.ElementId ='9027' then M.CellValue ELSE 0 END) TotalWOMEN,
				SUM(case when M.ElementId ='9028' then M.CellValue ELSE 0 END) TotalINFANTS,
				SUM(case when M.ElementId ='9029' then M.CellValue ELSE 0 END) TotalCHILDREN,
				SUM(case when M.ElementId ='9030' then M.CellValue ELSE 0 END) TotalELDERLY,
				SUM(case when M.ElementId ='9031' then M.CellValue ELSE 0 END) GrandTotal	
					FROM s1..TMeasure009 M
					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
					AND M.ElementId IN (9002,9003,9004,9005,9007,9008,9009,9010,9012,9013,9014,9015,
							    9017,9018,9019,9020,9022,9023,9024,9025,9027,9028,9029,9030,9031)
					AND M.AgencyId IN
						(SELECT APFW.AgencyId
						 FROM TAgency_Program_FormWhen APFW
						      INNER JOIN TAgency A 
										 ON APFW.AgencyId = A.AgencyId
										 AND APFW.FormId = '191'
										 AND APFW.ProgramId = 'CSFP'
										 AND APFW.CYMonthStart <= $CYMonthEnd$
										 AND APFW.CYMonthEnd >= $CYMonthStart$
						)
                    GROUP BY M.CYMonth
				");

			usonly = usonly.Replace("$CYMonthStart$",CYMonthStart); 
			usonly = usonly.Replace("$CYMonthEnd$",CYMonthEnd); 

			DataSet dsusonly = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, usonly.ToString());
			DataTable usdt=dsusonly.Tables[0];
			if (usdt.Rows.Count ==0)//CHECKING IF US TOTAL EXISTS
			{
				Part1.Cells[9,1].Value = "NO DATA FOUND FOR THE SELECTION CRITERIA";
				Part2.Cells[9,1].Value = "NO DATA FOUND FOR THE SELECTION CRITERIA";
			}
			else
			{
				rowNumber=1;
				copyi=1;
				RowJump=1;
				USlevel(usdt);
			}
			rowNumber=0;
			copyi=0;
			RowJump=0;
		}//end of RetrievingUSONLY

		private void RetrievingData(string locationSelected)
		{
//			string active_region = "Select regionid from TState where stateid = " + locationStr;
//			DataSet dsactive_region = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, active_region);
						
			/*SELECT R.RegionId, REPLACE(R.Name, ' Region', ''), 
                           S.StateId, A.State, A.AgencyId, A.Name, 
                           M.CYMonth,
				SUM(case when M.ElementId ='9002' then M.CellValue ELSE 0 END) BWOMEN,
				SUM(case when M.ElementId ='9003' then M.CellValue ELSE 0 END) BINFANTS,
				SUM(case when M.ElementId ='9004' then M.CellValue ELSE 0 END) BCHILDREN,
				SUM(case when M.ElementId ='9005' then M.CellValue ELSE 0 END) BELDERLY,
				SUM(case when M.ElementId ='9007' then M.CellValue ELSE 0 END) HWOMEN,
				SUM(case when M.ElementId ='9008' then M.CellValue ELSE 0 END) HINFANTS,
				SUM(case when M.ElementId ='9009' then M.CellValue ELSE 0 END) HCHILDREN,
				SUM(case when M.ElementId ='9010' then M.CellValue ELSE 0 END) HELDERLY,
				SUM(case when M.ElementId ='9012' then M.CellValue ELSE 0 END) AWOMEN,
				SUM(case when M.ElementId ='9013' then M.CellValue ELSE 0 END) AINFANTS,
				SUM(case when M.ElementId ='9014' then M.CellValue ELSE 0 END) ACHILDREN,
				SUM(case when M.ElementId ='9015' then M.CellValue ELSE 0 END) AELDERLY,
				SUM(case when M.ElementId ='9017' then M.CellValue ELSE 0 END) AMWOMEN,
				SUM(case when M.ElementId ='9018' then M.CellValue ELSE 0 END) AMINFANTS,
				SUM(case when M.ElementId ='9019' then M.CellValue ELSE 0 END) AMCHILDREN,
				SUM(case when M.ElementId ='9020' then M.CellValue ELSE 0 END) AMELDERLY,
				SUM(case when M.ElementId ='9022' then M.CellValue ELSE 0 END) WWOMEN,
				SUM(case when M.ElementId ='9023' then M.CellValue ELSE 0 END) WINFANTS,
				SUM(case when M.ElementId ='9024' then M.CellValue ELSE 0 END) WCHILDREN,
				SUM(case when M.ElementId ='9025' then M.CellValue ELSE 0 END) WELDERLY,
				SUM(case when M.ElementId ='9027' then M.CellValue ELSE 0 END) TotalWOMEN,
				SUM(case when M.ElementId ='9028' then M.CellValue ELSE 0 END) TotalINFANTS,
				SUM(case when M.ElementId ='9029' then M.CellValue ELSE 0 END) TotalCHILDREN,
				SUM(case when M.ElementId ='9030' then M.CellValue ELSE 0 END) TotalELDERLY,
				SUM(case when M.ElementId ='9031' then M.CellValue ELSE 0 END) GrandTotal
					FROM S1..TMeasure09 M
					     INNER JOIN TAgency A ON A.AgencyId = M.AgencyId
                         INNER JOIN TState S ON S.StateId = A.StateId
                         INNER JOIN TRegion R ON R.RegionId = S.RegionId
					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
					AND M.ElementId IN (9002,9003,9004,9005,9007,9008,9009,9010,9012,9013,9014,9015,
							    9017,9018,9019,9020,9022,9023,9024,9025,9027,9028,9029,9030,
								9031)
					AND M.AgencyId IN
						(SELECT APFW.AgencyId
						 FROM TAgency_Program_FormWhen APFW
						      INNER JOIN TAgency A 
										 ON APFW.AgencyId = A.AgencyId
										 AND APFW.FormId = '191'
										 AND APFW.ProgramId = 'CSFP'
										 AND APFW.CYMonthStart <= $CYMonthStart$
										 AND APFW.CYMonthEnd >= $CYMonthEnd$
							  INNER JOIN TState S 
										 ON A.StateId = S.StateId
										 $LOCATION$)
			GROUP BY R.RegionId,R.NAME,S.StateId, A.State, A.AgencyId, A.Name,M.CYMonth	*/
			
			//SUBQUERY FOR STATE TOTAL(SECOND HALF)
			/*	FROM s1..TMeasure09 M
						 INNER JOIN TAgency A ON A.AgencyId = M.AgencyId
						 INNER JOIN TState S ON S.StateId = A.StateId
					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
					AND M.ElementId IN (9002,9003,9004,9005,9007,9008,9009,9010,9012,9013,9014,9015,
								9017,9018,9019,9020,9022,9023,9024,9025,9027,9028,9029,9030,
								9031 )
					AND M.AgencyId IN
						(SELECT APFW.AgencyId
						 FROM TAgency_Program_FormWhen APFW
							  INNER JOIN TAgency A 
										 ON APFW.AgencyId = A.AgencyId
										 AND APFW.FormId = '191'
										 AND APFW.ProgramId = 'CSFP'
										 AND APFW.CYMonthStart <= $CYMonthEnd$
										 AND APFW.CYMonthEnd >= $CYMonthStart$
							  INNER JOIN TState S 
										 ON A.StateId = S.StateId
										 $LOCATION$)						
					GROUP BY S.RegionId, S.StateId, S.Name, M.CYMonth
					ORDER BY S.RegionId*/


			
			StringBuilder completedata = new StringBuilder(@"
				SELECT R.RegionId, REPLACE(R.Name, ' Region', ''), 
                           S.StateId, A.State, A.AgencyId, A.Name, 
                            ISNULL(M.CYMonth,0) CYMonth,	
				SUM(case when M.ElementId ='9002' then M.CellValue ELSE 0 END) BWOMEN,
				SUM(case when M.ElementId ='9003' then M.CellValue ELSE 0 END) BINFANTS,
				SUM(case when M.ElementId ='9004' then M.CellValue ELSE 0 END) BCHILDREN,
				SUM(case when M.ElementId ='9005' then M.CellValue ELSE 0 END) BELDERLY,
				SUM(case when M.ElementId ='9007' then M.CellValue ELSE 0 END) HWOMEN,
				SUM(case when M.ElementId ='9008' then M.CellValue ELSE 0 END) HINFANTS,
				SUM(case when M.ElementId ='9009' then M.CellValue ELSE 0 END) HCHILDREN,
				SUM(case when M.ElementId ='9010' then M.CellValue ELSE 0 END) HELDERLY,
				SUM(case when M.ElementId ='9012' then M.CellValue ELSE 0 END) AWOMEN,
				SUM(case when M.ElementId ='9013' then M.CellValue ELSE 0 END) AINFANTS,
				SUM(case when M.ElementId ='9014' then M.CellValue ELSE 0 END) ACHILDREN,
				SUM(case when M.ElementId ='9015' then M.CellValue ELSE 0 END) AELDERLY,
				SUM(case when M.ElementId ='9017' then M.CellValue ELSE 0 END) AMWOMEN,
				SUM(case when M.ElementId ='9018' then M.CellValue ELSE 0 END) AMINFANTS,
				SUM(case when M.ElementId ='9019' then M.CellValue ELSE 0 END) AMCHILDREN,
				SUM(case when M.ElementId ='9020' then M.CellValue ELSE 0 END) AMELDERLY,
				SUM(case when M.ElementId ='9022' then M.CellValue ELSE 0 END) WWOMEN,
				SUM(case when M.ElementId ='9023' then M.CellValue ELSE 0 END) WINFANTS,
				SUM(case when M.ElementId ='9024' then M.CellValue ELSE 0 END) WCHILDREN,
				SUM(case when M.ElementId ='9025' then M.CellValue ELSE 0 END) WELDERLY,
				SUM(case when M.ElementId ='9027' then M.CellValue ELSE 0 END) TotalWOMEN,
				SUM(case when M.ElementId ='9028' then M.CellValue ELSE 0 END) TotalINFANTS,
				SUM(case when M.ElementId ='9029' then M.CellValue ELSE 0 END) TotalCHILDREN,
				SUM(case when M.ElementId ='9030' then M.CellValue ELSE 0 END) TotalELDERLY,
				SUM(case when M.ElementId ='9031' then M.CellValue ELSE 0 END) GrandTotal
				 FROM ( SELECT * FROM S1..TMeasure009 WHERE CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$

					AND ElementId IN (9002,9003,9004,9005,9007,9008,9009,9010,9012,9013,9014,9015,
							    9017,9018,9019,9020,9022,9023,9024,9025,9027,9028,9029,9030,
							    9031)) M
					     RIGHT JOIN (SELECT APFW.AgencyId,S.StateId,S.Name State,A.Name,APFW.CYMonthStart,
									APFW.CYMonthEnd
									FROM TAgency_Program_FormWhen APFW
									INNER JOIN TAgency A 
										 ON APFW.AgencyId = A.AgencyId
										 AND APFW.FormId = '191'
										 AND APFW.ProgramId = 'CSFP'
										 AND APFW.CYMonthStart <= $CYMonthEnd$
										 AND APFW.CYMonthEnd >= $CYMonthStart$
							  INNER JOIN TState S 
										 ON A.StateId = S.StateId
										$LOCATION$) A
									 ON A.AgencyId = M.AgencyId
                         INNER JOIN TState S ON S.StateId = A.StateId
                         INNER JOIN TRegion R ON R.RegionId = S.RegionId
			GROUP BY R.RegionId,R.NAME,S.StateId, A.State, A.AgencyId, A.Name,M.CYMonth	
			ORDER BY R.RegionId,S.StateId			

			
			SELECT S.RegionId, S.StateId, S.Name, 
				SUM(case when M.ElementId ='9002' then M.CellValue ELSE 0 END) BWOMEN,
				SUM(case when M.ElementId ='9003' then M.CellValue ELSE 0 END) BINFANTS,
				SUM(case when M.ElementId ='9004' then M.CellValue ELSE 0 END) BCHILDREN,
				SUM(case when M.ElementId ='9005' then M.CellValue ELSE 0 END) BELDERLY,
				SUM(case when M.ElementId ='9007' then M.CellValue ELSE 0 END) HWOMEN,
				SUM(case when M.ElementId ='9008' then M.CellValue ELSE 0 END) HINFANTS,
				SUM(case when M.ElementId ='9009' then M.CellValue ELSE 0 END) HCHILDREN,
				SUM(case when M.ElementId ='9010' then M.CellValue ELSE 0 END) HELDERLY,
				SUM(case when M.ElementId ='9012' then M.CellValue ELSE 0 END) AWOMEN,
				SUM(case when M.ElementId ='9013' then M.CellValue ELSE 0 END) AINFANTS,
				SUM(case when M.ElementId ='9014' then M.CellValue ELSE 0 END) ACHILDREN,
				SUM(case when M.ElementId ='9015' then M.CellValue ELSE 0 END) AELDERLY,
				SUM(case when M.ElementId ='9017' then M.CellValue ELSE 0 END) AMWOMEN,
				SUM(case when M.ElementId ='9018' then M.CellValue ELSE 0 END) AMINFANTS,
				SUM(case when M.ElementId ='9019' then M.CellValue ELSE 0 END) AMCHILDREN,
				SUM(case when M.ElementId ='9020' then M.CellValue ELSE 0 END) AMELDERLY,
				SUM(case when M.ElementId ='9022' then M.CellValue ELSE 0 END) WWOMEN,
				SUM(case when M.ElementId ='9023' then M.CellValue ELSE 0 END) WINFANTS,
				SUM(case when M.ElementId ='9024' then M.CellValue ELSE 0 END) WCHILDREN,
				SUM(case when M.ElementId ='9025' then M.CellValue ELSE 0 END) WELDERLY,
				SUM(case when M.ElementId ='9027' then M.CellValue ELSE 0 END) TotalWOMEN,
				SUM(case when M.ElementId ='9028' then M.CellValue ELSE 0 END) TotalINFANTS,
				SUM(case when M.ElementId ='9029' then M.CellValue ELSE 0 END) TotalCHILDREN,
				SUM(case when M.ElementId ='9030' then M.CellValue ELSE 0 END) TotalELDERLY,
				SUM(case when M.ElementId ='9031' then M.CellValue ELSE 0 END) GrandTotal
				 FROM ( SELECT * FROM S1..TMeasure009 WHERE CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$

					AND ElementId IN (9002,9003,9004,9005,9007,9008,9009,9010,9012,9013,9014,9015,
							    9017,9018,9019,9020,9022,9023,9024,9025,9027,9028,9029,9030,
							    9031)) M
					     RIGHT JOIN (SELECT APFW.AgencyId,S.StateId,S.Name State,A.Name,APFW.CYMonthStart,
									APFW.CYMonthEnd
									FROM TAgency_Program_FormWhen APFW
									INNER JOIN TAgency A 
										 ON APFW.AgencyId = A.AgencyId
										 AND APFW.FormId = '191'
										 AND APFW.ProgramId = 'CSFP'
										 AND APFW.CYMonthStart <= $CYMonthEnd$
										 AND APFW.CYMonthEnd >= $CYMonthStart$
							  INNER JOIN TState S 
										 ON A.StateId = S.StateId
										$LOCATION$) A
									 ON A.AgencyId = M.AgencyId
                         INNER JOIN TState S ON S.StateId = A.StateId
                         INNER JOIN TRegion R ON R.RegionId = S.RegionId
			GROUP BY S.RegionId, S.StateId, S.Name
			ORDER BY S.RegionId			


			SELECT R.RegionId, REPLACE(R.Name, ' Region', ''), 
                SUM(case when M.ElementId ='9002' then M.CellValue ELSE 0 END) BWOMEN,
				SUM(case when M.ElementId ='9003' then M.CellValue ELSE 0 END) BINFANTS,
				SUM(case when M.ElementId ='9004' then M.CellValue ELSE 0 END) BCHILDREN,
				SUM(case when M.ElementId ='9005' then M.CellValue ELSE 0 END) BELDERLY,
				SUM(case when M.ElementId ='9007' then M.CellValue ELSE 0 END) HWOMEN,
				SUM(case when M.ElementId ='9008' then M.CellValue ELSE 0 END) HINFANTS,
				SUM(case when M.ElementId ='9009' then M.CellValue ELSE 0 END) HCHILDREN,
				SUM(case when M.ElementId ='9010' then M.CellValue ELSE 0 END) HELDERLY,
				SUM(case when M.ElementId ='9012' then M.CellValue ELSE 0 END) AWOMEN,
				SUM(case when M.ElementId ='9013' then M.CellValue ELSE 0 END) AINFANTS,
				SUM(case when M.ElementId ='9014' then M.CellValue ELSE 0 END) ACHILDREN,
				SUM(case when M.ElementId ='9015' then M.CellValue ELSE 0 END) AELDERLY,
				SUM(case when M.ElementId ='9017' then M.CellValue ELSE 0 END) AMWOMEN,
				SUM(case when M.ElementId ='9018' then M.CellValue ELSE 0 END) AMINFANTS,
				SUM(case when M.ElementId ='9019' then M.CellValue ELSE 0 END) AMCHILDREN,
				SUM(case when M.ElementId ='9020' then M.CellValue ELSE 0 END) AMELDERLY,
				SUM(case when M.ElementId ='9022' then M.CellValue ELSE 0 END) WWOMEN,
				SUM(case when M.ElementId ='9023' then M.CellValue ELSE 0 END) WINFANTS,
				SUM(case when M.ElementId ='9024' then M.CellValue ELSE 0 END) WCHILDREN,
				SUM(case when M.ElementId ='9025' then M.CellValue ELSE 0 END) WELDERLY,
				SUM(case when M.ElementId ='9027' then M.CellValue ELSE 0 END) TotalWOMEN,
				SUM(case when M.ElementId ='9028' then M.CellValue ELSE 0 END) TotalINFANTS,
				SUM(case when M.ElementId ='9029' then M.CellValue ELSE 0 END) TotalCHILDREN,
				SUM(case when M.ElementId ='9030' then M.CellValue ELSE 0 END) TotalELDERLY,
				SUM(case when M.ElementId ='9031' then M.CellValue ELSE 0 END) GrandTotal					
			 
					 FROM ( SELECT * FROM S1..TMeasure009 WHERE CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$

					AND ElementId IN (9002,9003,9004,9005,9007,9008,9009,9010,9012,9013,9014,9015,
							    9017,9018,9019,9020,9022,9023,9024,9025,9027,9028,9029,9030,
							    9031)) M
					     RIGHT JOIN (SELECT APFW.AgencyId,S.StateId,S.Name State,A.Name,APFW.CYMonthStart,
									APFW.CYMonthEnd
									FROM TAgency_Program_FormWhen APFW
									INNER JOIN TAgency A 
										 ON APFW.AgencyId = A.AgencyId
										 AND APFW.FormId = '191'
										 AND APFW.ProgramId = 'CSFP'
										 AND APFW.CYMonthStart <= $CYMonthEnd$
										 AND APFW.CYMonthEnd >= $CYMonthStart$
							  INNER JOIN TState S 
										 ON A.StateId = S.StateId
										) A
									 ON A.AgencyId = M.AgencyId
                         INNER JOIN TState S ON S.StateId = A.StateId
                         INNER JOIN TRegion R ON R.RegionId = S.RegionId
			GROUP BY R.RegionId,R.Name
			ORDER BY R.RegionId		

				
				
					SELECT M.CYMonth,
				SUM(case when M.ElementId ='9002' then M.CellValue ELSE 0 END) BWOMEN,
				SUM(case when M.ElementId ='9003' then M.CellValue ELSE 0 END) BINFANTS,
				SUM(case when M.ElementId ='9004' then M.CellValue ELSE 0 END) BCHILDREN,
				SUM(case when M.ElementId ='9005' then M.CellValue ELSE 0 END) BELDERLY,
				SUM(case when M.ElementId ='9007' then M.CellValue ELSE 0 END) HWOMEN,
				SUM(case when M.ElementId ='9008' then M.CellValue ELSE 0 END) HINFANTS,
				SUM(case when M.ElementId ='9009' then M.CellValue ELSE 0 END) HCHILDREN,
				SUM(case when M.ElementId ='9010' then M.CellValue ELSE 0 END) HELDERLY,
				SUM(case when M.ElementId ='9012' then M.CellValue ELSE 0 END) AWOMEN,
				SUM(case when M.ElementId ='9013' then M.CellValue ELSE 0 END) AINFANTS,
				SUM(case when M.ElementId ='9014' then M.CellValue ELSE 0 END) ACHILDREN,
				SUM(case when M.ElementId ='9015' then M.CellValue ELSE 0 END) AELDERLY,
				SUM(case when M.ElementId ='9017' then M.CellValue ELSE 0 END) AMWOMEN,
				SUM(case when M.ElementId ='9018' then M.CellValue ELSE 0 END) AMINFANTS,
				SUM(case when M.ElementId ='9019' then M.CellValue ELSE 0 END) AMCHILDREN,
				SUM(case when M.ElementId ='9020' then M.CellValue ELSE 0 END) AMELDERLY,
				SUM(case when M.ElementId ='9022' then M.CellValue ELSE 0 END) WWOMEN,
				SUM(case when M.ElementId ='9023' then M.CellValue ELSE 0 END) WINFANTS,
				SUM(case when M.ElementId ='9024' then M.CellValue ELSE 0 END) WCHILDREN,
				SUM(case when M.ElementId ='9025' then M.CellValue ELSE 0 END) WELDERLY,
				SUM(case when M.ElementId ='9027' then M.CellValue ELSE 0 END) TotalWOMEN,
				SUM(case when M.ElementId ='9028' then M.CellValue ELSE 0 END) TotalINFANTS,
				SUM(case when M.ElementId ='9029' then M.CellValue ELSE 0 END) TotalCHILDREN,
				SUM(case when M.ElementId ='9030' then M.CellValue ELSE 0 END) TotalELDERLY,
				SUM(case when M.ElementId ='9031' then M.CellValue ELSE 0 END) GrandTotal	
					FROM s1..TMeasure009 M
					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
					AND M.ElementId IN (9002,9003,9004,9005,9007,9008,9009,9010,9012,9013,9014,9015,
							    9017,9018,9019,9020,9022,9023,9024,9025,9027,9028,9029,9030,9031)
					AND M.AgencyId IN
						(SELECT APFW.AgencyId
						 FROM TAgency_Program_FormWhen APFW
						      INNER JOIN TAgency A 
										 ON APFW.AgencyId = A.AgencyId
										 AND APFW.FormId = '191'
										 AND APFW.ProgramId = 'CSFP'
										 AND APFW.CYMonthStart <= $CYMonthEnd$
										 AND APFW.CYMonthEnd >= $CYMonthStart$
						)
                    GROUP BY M.CYMonth
			");
			if(locationSelected =="state")
			{
				completedata = completedata.Replace("$LOCATION$"," AND S.STATEID="+locationStr+""); 
				//completedata = completedata.Replace("$LOCATION$", "AND S.REGIONID='"+dsactive_region.Tables[0].Rows[0][0].ToString().Trim()+"'"); 

				completedata = completedata.Replace("$CYMonthStart$",CYMonthStart); 
				completedata = completedata.Replace("$CYMonthEnd$",CYMonthEnd); 

				DataSet dscompletedata = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, completedata.ToString());
				
				BindData(dscompletedata,"state");
			}
			if(locationSelected =="region")
			{
				completedata = completedata.Replace("$LOCATION$"," AND S.REGIONID="+locationStr+""); 

				completedata = completedata.Replace("$CYMonthStart$",CYMonthStart); 
				completedata = completedata.Replace("$CYMonthEnd$",CYMonthEnd); 

				DataSet dscompletedata = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, completedata.ToString());

				BindData(dscompletedata,"region");
			}
			if (locationSelected == "X")
			{
				completedata = completedata.Replace("$LOCATION$"," AND S.REGIONID in (-8,-7,-6,-5,-4,-3,-2,-1)"); 

				completedata = completedata.Replace("$CYMonthStart$",CYMonthStart); 
				completedata = completedata.Replace("$CYMonthEnd$",CYMonthEnd); 

				DataSet dscompletedata = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, completedata.ToString());

				ALLBindData(dscompletedata,"ALL");

			}

			
				
			
				
		}

		private void ALLBindData(DataSet totalData,string locationpassed)
		{
			DataTable dt = totalData.Tables[0];
			DataTable dt2 = totalData.Tables[1]; //for state total
			DataTable dt3 = totalData.Tables[2]; //for region total
			DataTable dt4 = totalData.Tables[3]; //for US total

			rowNumber=9;
			
			for ( int i=0;i<dt.Rows.Count;i++)
			{	
				if ( i==0)
				{
					Part1.Cells[8,1].Value = dt.Rows[i][1].ToString().Trim();
					Part2.Cells[8,1].Value = dt.Rows[i][1].ToString().Trim();
					//Variable is used to detect state with more then one rows starting from first row
					firstrow++;

					Part1.Cells[rowNumber+i+RowJump,1].Value = dt.Rows[i]["State"].ToString().Trim() + " " + dt.Rows[i]["Name"].ToString().Trim();
					//Populating "BLACK" section
					Part1.Cells[rowNumber+i+RowJump,3].Value = dt.Rows[i]["BWOMEN"];
					Part1.Cells[rowNumber+i+RowJump,4].Value = dt.Rows[i]["BINFANTS"];
					Part1.Cells[rowNumber+i+RowJump,5].Value = dt.Rows[i]["BCHILDREN"];
					Part1.Cells[rowNumber+i+RowJump,6].Value = dt.Rows[i]["BELDERLY"];

					//Populating "HISPANIC" section
					Part1.Cells[rowNumber+i+RowJump,7].Value = dt.Rows[i]["HWOMEN"];
					Part1.Cells[rowNumber+i+RowJump,8].Value = dt.Rows[i]["HINFANTS"];
					Part1.Cells[rowNumber+i+RowJump,9].Value = dt.Rows[i]["HCHILDREN"];
					Part1.Cells[rowNumber+i+RowJump,10].Value = dt.Rows[i]["HELDERLY"];

					//Populating "ASIAN PACIFIC ISLANDERS" section
					Part1.Cells[rowNumber+i+RowJump,11].Value = dt.Rows[i]["AWOMEN"];
					Part1.Cells[rowNumber+i+RowJump,12].Value = dt.Rows[i]["AINFANTS"];
					Part1.Cells[rowNumber+i+RowJump,13].Value = dt.Rows[i]["ACHILDREN"];
					Part1.Cells[rowNumber+i+RowJump,14].Value = dt.Rows[i]["AELDERLY"];
				
					                    
					Part2.Cells[rowNumber+i+RowJump,1].Value = dt.Rows[i]["State"].ToString().Trim() + " " + dt.Rows[i]["Name"].ToString().Trim();

					//Populating "AMERICAN INDIAN" section-Second Page
					Part2.Cells[rowNumber+i+RowJump,3].Value = dt.Rows[i]["AMWOMEN"];
					Part2.Cells[rowNumber+i+RowJump,4].Value = dt.Rows[i]["AMINFANTS"];
					Part2.Cells[rowNumber+i+RowJump,5].Value = dt.Rows[i]["AMCHILDREN"];
					Part2.Cells[rowNumber+i+RowJump,6].Value = dt.Rows[i]["AMELDERLY"];

					//Populating "WHITE" section-Second Page
					Part2.Cells[rowNumber+i+RowJump,7].Value = dt.Rows[i]["WWOMEN"];
					Part2.Cells[rowNumber+i+RowJump,8].Value = dt.Rows[i]["WINFANTS"];
					Part2.Cells[rowNumber+i+RowJump,9].Value = dt.Rows[i]["WCHILDREN"];
					Part2.Cells[rowNumber+i+RowJump,10].Value = dt.Rows[i]["WELDERLY"];

					//Populating "TOTAL PARTICIPANTS" section-Second Page
					Part2.Cells[rowNumber+i+RowJump,11].Value = dt.Rows[i]["TotalWOMEN"];
					Part2.Cells[rowNumber+i+RowJump,12].Value = dt.Rows[i]["TotalINFANTS"];
					Part2.Cells[rowNumber+i+RowJump,13].Value = dt.Rows[i]["TotalCHILDREN"];
					Part2.Cells[rowNumber+i+RowJump,14].Value = dt.Rows[i]["TotalELDERLY"];

					//Populating "GRAND TOTAL" section-Second Page
					Part2.Cells[rowNumber+i+RowJump,15].Value = dt.Rows[i]["GrandTotal"];
					
				}

				else 
				{	

			
						if (dt.Rows[i]["StateId"].ToString().Trim()!=dt.Rows[i-1]["StateId"].ToString().Trim())
						{
						

							if(dt.Rows[i]["RegionId"].ToString().Trim()!=dt.Rows[i-1]["RegionId"].ToString().Trim()) 
							{
								
						
								//Call region total here
								copyi = i;
								regiontotalRow(	 dt3,dt.Rows[i-1]["RegionId"].ToString().Trim());
								Part1.Cells[rowNumber+copyi+RowJump+2,1].Value="REGION TOTAL";
								Part2.Cells[rowNumber+copyi+RowJump+2,1].Value="REGION TOTAL";
								if (rowsinstate>0)
								{
									//RowJump=RowJump+2;
									//Populating State Total Row
									copyi = i;
									statetotalRow(rowNumber,RowJump-1,copyi,dt2,dt,dt.Rows[i-1]["StateId"].ToString().Trim());
									//RowJump=RowJump+2;
									
								}
								
								RowJump = RowJump+6;
								Part1.Cells[rowNumber+i+RowJump-1,1].Value = dt.Rows[i][1].ToString().Trim();
								Part2.Cells[rowNumber+i+RowJump-1,1].Value = dt.Rows[i][1].ToString().Trim();
								
						

							}
							//Jump the rows when previous state has more then one record
							//No need of jumping rows as there is no state total if previous state has not more then one record
							if (dt.Rows[i]["RegionId"].ToString().Trim()==dt.Rows[i-1]["RegionId"].ToString().Trim() && rowsinstate>0)
							{
								RowJump=RowJump+2;
								//Populating State Total Row
								copyi = i;
								statetotalRow(rowNumber,RowJump-3,copyi,dt2,dt,dt.Rows[i-1]["StateId"].ToString().Trim());						
							}
							if (firstrow==2 && i==2 )
							{
								RowJump=RowJump+2;
								//Populating State Total Row
								copyi = i;
								statetotalRow(rowNumber,RowJump-3,copyi,dt2,dt,dt.Rows[i-1]["StateId"].ToString().Trim());
							}
						
							Part1.Cells[rowNumber+i+RowJump,1].Value = dt.Rows[i]["State"].ToString().Trim() + " " + dt.Rows[i]["Name"].ToString().Trim();

							//Populating "BLACK" section
							Part1.Cells[rowNumber+i+RowJump,3].Value = dt.Rows[i]["BWOMEN"];
							Part1.Cells[rowNumber+i+RowJump,4].Value = dt.Rows[i]["BINFANTS"];
							Part1.Cells[rowNumber+i+RowJump,5].Value = dt.Rows[i]["BCHILDREN"];
							Part1.Cells[rowNumber+i+RowJump,6].Value = dt.Rows[i]["BELDERLY"];

							//Populating "HISPANIC" section
							Part1.Cells[rowNumber+i+RowJump,7].Value = dt.Rows[i]["HWOMEN"];
							Part1.Cells[rowNumber+i+RowJump,8].Value = dt.Rows[i]["HINFANTS"];
							Part1.Cells[rowNumber+i+RowJump,9].Value = dt.Rows[i]["HCHILDREN"];
							Part1.Cells[rowNumber+i+RowJump,10].Value = dt.Rows[i]["HELDERLY"];

							//Populating "HISPANIC" section
							Part1.Cells[rowNumber+i+RowJump,11].Value = dt.Rows[i]["AWOMEN"];
							Part1.Cells[rowNumber+i+RowJump,12].Value = dt.Rows[i]["AINFANTS"];
							Part1.Cells[rowNumber+i+RowJump,13].Value = dt.Rows[i]["ACHILDREN"];
							Part1.Cells[rowNumber+i+RowJump,14].Value = dt.Rows[i]["AELDERLY"];
							//
							//						//Populating State Total Row
							//						copyi = i;
							//						statetotalRow(rowNumber,RowJump-3,copyi,dt2,dt,dt.Rows[i-1]["StateId"].ToString().Trim());						
							//						

							Part2.Cells[rowNumber+i+RowJump,1].Value = dt.Rows[i]["State"].ToString().Trim() + " " + dt.Rows[i]["Name"].ToString().Trim();

							//Populating "AMERICAN INDIAN" section-Second Page
							Part2.Cells[rowNumber+i+RowJump,3].Value = dt.Rows[i]["AMWOMEN"];
							Part2.Cells[rowNumber+i+RowJump,4].Value = dt.Rows[i]["AMINFANTS"];
							Part2.Cells[rowNumber+i+RowJump,5].Value = dt.Rows[i]["AMCHILDREN"];
							Part2.Cells[rowNumber+i+RowJump,6].Value = dt.Rows[i]["AMELDERLY"];

							//Populating "WHITE" section-Second Page
							Part2.Cells[rowNumber+i+RowJump,7].Value = dt.Rows[i]["WWOMEN"];
							Part2.Cells[rowNumber+i+RowJump,8].Value = dt.Rows[i]["WINFANTS"];
							Part2.Cells[rowNumber+i+RowJump,9].Value = dt.Rows[i]["WCHILDREN"];
							Part2.Cells[rowNumber+i+RowJump,10].Value = dt.Rows[i]["WELDERLY"];

							//Populating "TOTAL PARTICIPANTS" section-Second Page
							Part2.Cells[rowNumber+i+RowJump,11].Value = dt.Rows[i]["TotalWOMEN"];
							Part2.Cells[rowNumber+i+RowJump,12].Value = dt.Rows[i]["TotalINFANTS"];
							Part2.Cells[rowNumber+i+RowJump,13].Value = dt.Rows[i]["TotalCHILDREN"];
							Part2.Cells[rowNumber+i+RowJump,14].Value = dt.Rows[i]["TotalELDERLY"];

							//Populating "GRAND TOTAL" section-Second Page
							Part2.Cells[rowNumber+i+RowJump,15].Value = dt.Rows[i]["GrandTotal"];
						}
						else
						{
							firstrow++;
							rowsinstate++; 
							Part1.Cells[rowNumber+i+RowJump,1].Value = dt.Rows[i]["State"].ToString().Trim() + " " + dt.Rows[i]["Name"].ToString().Trim();
						
							//Populating "BLACK" section
							Part1.Cells[rowNumber+i+RowJump,3].Value = dt.Rows[i]["BWOMEN"];
							Part1.Cells[rowNumber+i+RowJump,4].Value = dt.Rows[i]["BINFANTS"];
							Part1.Cells[rowNumber+i+RowJump,5].Value = dt.Rows[i]["BCHILDREN"];
							Part1.Cells[rowNumber+i+RowJump,6].Value = dt.Rows[i]["BELDERLY"];

							//Populating "HISPANIC" section
							Part1.Cells[rowNumber+i+RowJump,7].Value = dt.Rows[i]["HWOMEN"];
							Part1.Cells[rowNumber+i+RowJump,8].Value = dt.Rows[i]["HINFANTS"];
							Part1.Cells[rowNumber+i+RowJump,9].Value = dt.Rows[i]["HCHILDREN"];
							Part1.Cells[rowNumber+i+RowJump,10].Value = dt.Rows[i]["HELDERLY"];

							//Populating "HISPANIC" section
							Part1.Cells[rowNumber+i+RowJump,11].Value = dt.Rows[i]["AWOMEN"];
							Part1.Cells[rowNumber+i+RowJump,12].Value = dt.Rows[i]["AINFANTS"];
							Part1.Cells[rowNumber+i+RowJump,13].Value = dt.Rows[i]["ACHILDREN"];
							Part1.Cells[rowNumber+i+RowJump,14].Value = dt.Rows[i]["AELDERLY"];

						

							Part2.Cells[rowNumber+i+RowJump,1].Value = dt.Rows[i]["State"].ToString().Trim() + " " + dt.Rows[i]["Name"].ToString().Trim();

							//Populating "AMERICAN INDIAN" section-Second Page
							Part2.Cells[rowNumber+i+RowJump,3].Value = dt.Rows[i]["AMWOMEN"];
							Part2.Cells[rowNumber+i+RowJump,4].Value = dt.Rows[i]["AMINFANTS"];
							Part2.Cells[rowNumber+i+RowJump,5].Value = dt.Rows[i]["AMCHILDREN"];
							Part2.Cells[rowNumber+i+RowJump,6].Value = dt.Rows[i]["AMELDERLY"];

							//Populating "WHITE" section-Second Page
							Part2.Cells[rowNumber+i+RowJump,7].Value = dt.Rows[i]["WWOMEN"];
							Part2.Cells[rowNumber+i+RowJump,8].Value = dt.Rows[i]["WINFANTS"];
							Part2.Cells[rowNumber+i+RowJump,9].Value = dt.Rows[i]["WCHILDREN"];
							Part2.Cells[rowNumber+i+RowJump,10].Value = dt.Rows[i]["WELDERLY"];

							//Populating "TOTAL PARTICIPANTS" section-Second Page
							Part2.Cells[rowNumber+i+RowJump,11].Value = dt.Rows[i]["TotalWOMEN"];
							Part2.Cells[rowNumber+i+RowJump,12].Value = dt.Rows[i]["TotalINFANTS"];
							Part2.Cells[rowNumber+i+RowJump,13].Value = dt.Rows[i]["TotalCHILDREN"];
							Part2.Cells[rowNumber+i+RowJump,14].Value = dt.Rows[i]["TotalELDERLY"];

							//Populating "GRAND TOTAL" section-Second Page
							Part2.Cells[rowNumber+i+RowJump,15].Value = dt.Rows[i]["GrandTotal"];
						}
					
					}
					//Determining last record
					if ( i == (dt.Rows.Count-1))
					{
						//Populating State Total Row
						copyi = i;
						statetotalRow(rowNumber,RowJump,copyi,dt2,dt,dt.Rows[i]["StateId"].ToString().Trim());
						//Call region total for last region	
						regiontotalRow(	 dt3,dt.Rows[i-1]["RegionId"].ToString().Trim());
						Part1.Cells[rowNumber+copyi+RowJump+2,1].Value="REGION TOTAL";
						Part2.Cells[rowNumber+copyi+RowJump+2,1].Value="REGION TOTAL";

						//Calling US Total
						USlevel(dt4);
					}
				}
		//	}
			RowJump=0;
//			rowposition=0;
			rowsinstate=0;
			firstrow=0;
			nodata=0;
		}//CLOSING ALLBindData function
	

	

		private void BindData(DataSet totalData,string locationpassed)
		{
			DataTable dt = totalData.Tables[0];
			DataTable dt2 = totalData.Tables[1]; //for state total
			DataTable dt3 = totalData.Tables[2]; //for region total
			DataTable dt4 = totalData.Tables[3]; //for national total


			
			
			for ( int i=0;i<dt.Rows.Count;i++)
			{	
				//Determining region
				if( locationpassed =="state" && dt.Rows[i]["RegionId"].ToString().Trim()=="-8")
				{
					rowNumber=9;
				
				}
				else if( locationpassed =="state" && dt.Rows[i]["RegionId"].ToString().Trim()=="-7")
				{
					rowNumber=11;

				}
				else if( locationpassed =="state" && dt.Rows[i]["RegionId"].ToString().Trim()=="-6")
				{rowNumber=13;}
				else if( locationpassed =="state" && dt.Rows[i]["RegionId"].ToString().Trim()=="-5")
				{
					rowNumber=15;

				}
				else if( locationpassed =="state" && dt.Rows[i]["RegionId"].ToString().Trim()=="-4")
				{rowNumber=17;}
				else if( locationpassed =="state" && dt.Rows[i]["RegionId"].ToString().Trim()=="-3")
				{rowNumber=19;}
				else if( locationpassed =="state" && dt.Rows[i]["RegionId"].ToString().Trim()=="-2")
				{
					rowNumber=21;				
				}
				else {rowNumber=9;}

				if ( i==0)
				{
					if (dt.Rows[i]["CYMonth"].ToString().Trim()=="0")
					{
						nodata++;
					}
					
					//Variable is used to detect state with more then one rows starting from first row
					firstrow++;

					Part1.Cells[rowNumber+i+RowJump,1].Value = dt.Rows[i]["State"].ToString().Trim() + " " + dt.Rows[i]["Name"].ToString().Trim();
					//Populating "BLACK" section
					Part1.Cells[rowNumber+i+RowJump,3].Value = dt.Rows[i]["BWOMEN"];
					Part1.Cells[rowNumber+i+RowJump,4].Value = dt.Rows[i]["BINFANTS"];
					Part1.Cells[rowNumber+i+RowJump,5].Value = dt.Rows[i]["BCHILDREN"];
					Part1.Cells[rowNumber+i+RowJump,6].Value = dt.Rows[i]["BELDERLY"];

					//Populating "HISPANIC" section
					Part1.Cells[rowNumber+i+RowJump,7].Value = dt.Rows[i]["HWOMEN"];
					Part1.Cells[rowNumber+i+RowJump,8].Value = dt.Rows[i]["HINFANTS"];
					Part1.Cells[rowNumber+i+RowJump,9].Value = dt.Rows[i]["HCHILDREN"];
					Part1.Cells[rowNumber+i+RowJump,10].Value = dt.Rows[i]["HELDERLY"];

					//Populating "ASIAN PACIFIC ISLANDERS" section
					Part1.Cells[rowNumber+i+RowJump,11].Value = dt.Rows[i]["AWOMEN"];
					Part1.Cells[rowNumber+i+RowJump,12].Value = dt.Rows[i]["AINFANTS"];
					Part1.Cells[rowNumber+i+RowJump,13].Value = dt.Rows[i]["ACHILDREN"];
					Part1.Cells[rowNumber+i+RowJump,14].Value = dt.Rows[i]["AELDERLY"];
				
					                    
					Part2.Cells[rowNumber+i+RowJump,1].Value = dt.Rows[i]["State"].ToString().Trim() + " " + dt.Rows[i]["Name"].ToString().Trim();

					//Populating "AMERICAN INDIAN" section-Second Page
					Part2.Cells[rowNumber+i+RowJump,3].Value = dt.Rows[i]["AMWOMEN"];
					Part2.Cells[rowNumber+i+RowJump,4].Value = dt.Rows[i]["AMINFANTS"];
					Part2.Cells[rowNumber+i+RowJump,5].Value = dt.Rows[i]["AMCHILDREN"];
					Part2.Cells[rowNumber+i+RowJump,6].Value = dt.Rows[i]["AMELDERLY"];

					//Populating "WHITE" section-Second Page
					Part2.Cells[rowNumber+i+RowJump,7].Value = dt.Rows[i]["WWOMEN"];
					Part2.Cells[rowNumber+i+RowJump,8].Value = dt.Rows[i]["WINFANTS"];
					Part2.Cells[rowNumber+i+RowJump,9].Value = dt.Rows[i]["WCHILDREN"];
					Part2.Cells[rowNumber+i+RowJump,10].Value = dt.Rows[i]["WELDERLY"];

					//Populating "TOTAL PARTICIPANTS" section-Second Page
					Part2.Cells[rowNumber+i+RowJump,11].Value = dt.Rows[i]["TotalWOMEN"];
					Part2.Cells[rowNumber+i+RowJump,12].Value = dt.Rows[i]["TotalINFANTS"];
					Part2.Cells[rowNumber+i+RowJump,13].Value = dt.Rows[i]["TotalCHILDREN"];
					Part2.Cells[rowNumber+i+RowJump,14].Value = dt.Rows[i]["TotalELDERLY"];

					//Populating "GRAND TOTAL" section-Second Page
					Part2.Cells[rowNumber+i+RowJump,15].Value = dt.Rows[i]["GrandTotal"];
					
				}
				else 
				{
//					if (nodata>0 || Convert.ToInt32(dt.Rows[i]["CYMonth"].ToString().Trim()) >0)
//					{
//					if(dt.Rows[i]["CYMonth"].ToString().Trim()=="0")
//					{
//						i=i-1;
//					}
//			
						if (dt.Rows[i]["StateId"].ToString().Trim()!=dt.Rows[i-1]["StateId"].ToString().Trim())
						{
							//Jump the rows when previous state has more then one record
							//No need of jumping rows as there is no state total if previous state has not more then one record
							if (rowsinstate>0)
							{
								RowJump=RowJump+2;
							}
//							if (firstrow==2 && i==2 )
//							{
//								RowJump=RowJump+2;
//							}
						
							Part1.Cells[rowNumber+i+RowJump,1].Value = dt.Rows[i]["State"].ToString().Trim() + " " + dt.Rows[i]["Name"].ToString().Trim();

							//Populating "BLACK" section
							Part1.Cells[rowNumber+i+RowJump,3].Value = dt.Rows[i]["BWOMEN"];
							Part1.Cells[rowNumber+i+RowJump,4].Value = dt.Rows[i]["BINFANTS"];
							Part1.Cells[rowNumber+i+RowJump,5].Value = dt.Rows[i]["BCHILDREN"];
							Part1.Cells[rowNumber+i+RowJump,6].Value = dt.Rows[i]["BELDERLY"];

							//Populating "HISPANIC" section
							Part1.Cells[rowNumber+i+RowJump,7].Value = dt.Rows[i]["HWOMEN"];
							Part1.Cells[rowNumber+i+RowJump,8].Value = dt.Rows[i]["HINFANTS"];
							Part1.Cells[rowNumber+i+RowJump,9].Value = dt.Rows[i]["HCHILDREN"];
							Part1.Cells[rowNumber+i+RowJump,10].Value = dt.Rows[i]["HELDERLY"];

							//Populating "HISPANIC" section
							Part1.Cells[rowNumber+i+RowJump,11].Value = dt.Rows[i]["AWOMEN"];
							Part1.Cells[rowNumber+i+RowJump,12].Value = dt.Rows[i]["AINFANTS"];
							Part1.Cells[rowNumber+i+RowJump,13].Value = dt.Rows[i]["ACHILDREN"];
							Part1.Cells[rowNumber+i+RowJump,14].Value = dt.Rows[i]["AELDERLY"];

							//Populating State Total Row
							copyi = i;
							statetotalRow(rowNumber,RowJump-3,copyi,dt2,dt,dt.Rows[i-1]["StateId"].ToString().Trim());						
						

							Part2.Cells[rowNumber+i+RowJump,1].Value = dt.Rows[i]["State"].ToString().Trim() + " " + dt.Rows[i]["Name"].ToString().Trim();

							//Populating "AMERICAN INDIAN" section-Second Page
							Part2.Cells[rowNumber+i+RowJump,3].Value = dt.Rows[i]["AMWOMEN"];
							Part2.Cells[rowNumber+i+RowJump,4].Value = dt.Rows[i]["AMINFANTS"];
							Part2.Cells[rowNumber+i+RowJump,5].Value = dt.Rows[i]["AMCHILDREN"];
							Part2.Cells[rowNumber+i+RowJump,6].Value = dt.Rows[i]["AMELDERLY"];

							//Populating "WHITE" section-Second Page
							Part2.Cells[rowNumber+i+RowJump,7].Value = dt.Rows[i]["WWOMEN"];
							Part2.Cells[rowNumber+i+RowJump,8].Value = dt.Rows[i]["WINFANTS"];
							Part2.Cells[rowNumber+i+RowJump,9].Value = dt.Rows[i]["WCHILDREN"];
							Part2.Cells[rowNumber+i+RowJump,10].Value = dt.Rows[i]["WELDERLY"];

							//Populating "TOTAL PARTICIPANTS" section-Second Page
							Part2.Cells[rowNumber+i+RowJump,11].Value = dt.Rows[i]["TotalWOMEN"];
							Part2.Cells[rowNumber+i+RowJump,12].Value = dt.Rows[i]["TotalINFANTS"];
							Part2.Cells[rowNumber+i+RowJump,13].Value = dt.Rows[i]["TotalCHILDREN"];
							Part2.Cells[rowNumber+i+RowJump,14].Value = dt.Rows[i]["TotalELDERLY"];

							//Populating "GRAND TOTAL" section-Second Page
							Part2.Cells[rowNumber+i+RowJump,15].Value = dt.Rows[i]["GrandTotal"];
						}
						else
						{
							firstrow++;
							rowsinstate++; 
							Part1.Cells[rowNumber+i+RowJump,1].Value = dt.Rows[i]["State"].ToString().Trim() + " " + dt.Rows[i]["Name"].ToString().Trim();
						
							//Populating "BLACK" section
							Part1.Cells[rowNumber+i+RowJump,3].Value = dt.Rows[i]["BWOMEN"];
							Part1.Cells[rowNumber+i+RowJump,4].Value = dt.Rows[i]["BINFANTS"];
							Part1.Cells[rowNumber+i+RowJump,5].Value = dt.Rows[i]["BCHILDREN"];
							Part1.Cells[rowNumber+i+RowJump,6].Value = dt.Rows[i]["BELDERLY"];

							//Populating "HISPANIC" section
							Part1.Cells[rowNumber+i+RowJump,7].Value = dt.Rows[i]["HWOMEN"];
							Part1.Cells[rowNumber+i+RowJump,8].Value = dt.Rows[i]["HINFANTS"];
							Part1.Cells[rowNumber+i+RowJump,9].Value = dt.Rows[i]["HCHILDREN"];
							Part1.Cells[rowNumber+i+RowJump,10].Value = dt.Rows[i]["HELDERLY"];

							//Populating "HISPANIC" section
							Part1.Cells[rowNumber+i+RowJump,11].Value = dt.Rows[i]["AWOMEN"];
							Part1.Cells[rowNumber+i+RowJump,12].Value = dt.Rows[i]["AINFANTS"];
							Part1.Cells[rowNumber+i+RowJump,13].Value = dt.Rows[i]["ACHILDREN"];
							Part1.Cells[rowNumber+i+RowJump,14].Value = dt.Rows[i]["AELDERLY"];

						

							Part2.Cells[rowNumber+i+RowJump,1].Value = dt.Rows[i]["State"].ToString().Trim() + " " + dt.Rows[i]["Name"].ToString().Trim();

							//Populating "AMERICAN INDIAN" section-Second Page
							Part2.Cells[rowNumber+i+RowJump,3].Value = dt.Rows[i]["AMWOMEN"];
							Part2.Cells[rowNumber+i+RowJump,4].Value = dt.Rows[i]["AMINFANTS"];
							Part2.Cells[rowNumber+i+RowJump,5].Value = dt.Rows[i]["AMCHILDREN"];
							Part2.Cells[rowNumber+i+RowJump,6].Value = dt.Rows[i]["AMELDERLY"];

							//Populating "WHITE" section-Second Page
							Part2.Cells[rowNumber+i+RowJump,7].Value = dt.Rows[i]["WWOMEN"];
							Part2.Cells[rowNumber+i+RowJump,8].Value = dt.Rows[i]["WINFANTS"];
							Part2.Cells[rowNumber+i+RowJump,9].Value = dt.Rows[i]["WCHILDREN"];
							Part2.Cells[rowNumber+i+RowJump,10].Value = dt.Rows[i]["WELDERLY"];

							//Populating "TOTAL PARTICIPANTS" section-Second Page
							Part2.Cells[rowNumber+i+RowJump,11].Value = dt.Rows[i]["TotalWOMEN"];
							Part2.Cells[rowNumber+i+RowJump,12].Value = dt.Rows[i]["TotalINFANTS"];
							Part2.Cells[rowNumber+i+RowJump,13].Value = dt.Rows[i]["TotalCHILDREN"];
							Part2.Cells[rowNumber+i+RowJump,14].Value = dt.Rows[i]["TotalELDERLY"];

							//Populating "GRAND TOTAL" section-Second Page
							Part2.Cells[rowNumber+i+RowJump,15].Value = dt.Rows[i]["GrandTotal"];
						}
					
				}

				

				//Determining last record
				if ( i == (dt.Rows.Count-1))
				{

					//Populating State Total Row
					copyi = i;
					statetotalRow(rowNumber,RowJump,copyi,dt2,dt,dt.Rows[i]["StateId"].ToString().Trim());
					
					if (locationpassed=="state" && dt.Rows[i]["RegionId"].ToString().Trim()=="-8")
					{
						NationalTotal("nero",dt4);
						regiontotalRow(	 dt3,"-8");
					}
					else if (locationpassed=="state" && dt.Rows[i]["RegionId"].ToString().Trim()=="-7")
					{
						NationalTotal("maro",dt4);
						regiontotalRow(	 dt3,"-7");
					}
					else if (locationpassed=="state" && dt.Rows[i]["RegionId"].ToString().Trim()=="-6")
					{
						NationalTotal("sero",dt4);
						regiontotalRow(	 dt3,"-6");
					}
					else if (locationpassed=="state" && dt.Rows[i]["RegionId"].ToString().Trim()=="-5")
					{
						NationalTotal("mwro",dt4);
						regiontotalRow(	 dt3,"-5");
					}
					else if (locationpassed=="state" && dt.Rows[i]["RegionId"].ToString().Trim()=="-4")
					{
						NationalTotal("swro",dt4);
						regiontotalRow(	 dt3,"-4");
					}
					else if (locationpassed=="state" && dt.Rows[i]["RegionId"].ToString().Trim()=="-3")
					{
						NationalTotal("mpro",dt4);
						regiontotalRow(	 dt3,"-3");
					}
					else if (locationpassed=="state" && dt.Rows[i]["RegionId"].ToString().Trim()=="-2")
					{
						NationalTotal("wro",dt4);
						regiontotalRow(	 dt3,"-2");
					}
					else if (locationpassed=="region")
					{
						Part1.Cells[8,1].Value = dt.Rows[0][1].ToString().Trim();
						Part2.Cells[8,1].Value = dt.Rows[0][1].ToString().Trim();
						regiontotalRow(	 dt3,dt.Rows[0]["RegionId"].ToString().Trim());
						Part1.Cells[rowNumber+copyi+RowJump+2,1].Value="REGION TOTAL";
						Part2.Cells[rowNumber+copyi+RowJump+2,1].Value="REGION TOTAL";
						USlevel(dt4);
						
					}				

				}
		//	}
				
			
			}
			
			//CHECKING IF REGION HAS ANY RECORDS
			if (dt.Rows.Count==0 && locationpassed=="region")
			{
				if (dt4.Rows.Count ==0)//CHECKING IF US TOTAL EXISTS
				{
					Part1.Cells[9,1].Value = "NO DATA FOUND FOR THE SELECTION CRITERIA";
					Part2.Cells[9,1].Value = "NO DATA FOUND FOR THE SELECTION CRITERIA";
				}
				else //ELSE SHOW USONLY DATA
				{
					RetrievingUSONLY();
				}
			}
			if (dt.Rows.Count==0 && locationpassed=="state")
			{
				if (dt3.Rows.Count ==0)//CHECKING IF REGION TOTAL HAS NO RECORDS
				{
					if (dt4.Rows.Count ==0)//CHECKING IF US TOTAL EXISTS
					{
						Part1.Cells[9,1].Value = "NO DATA FOUND FOR THE SELECTION CRITERIA";
						Part2.Cells[9,1].Value = "NO DATA FOUND FOR THE SELECTION CRITERIA";
					}
					else //ELSE SHOW USONLY DATA
					{
						RetrievingUSONLY();
					}

				}
				else//SHOW REGION TOTAL AND US TOTAL
				{
					string regionselected = "Select RegionId from TState where StateId=" +locationStr;
					DataSet dsregionselected = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, regionselected);
					rowNumber=2;
					copyi=2;
					RowJump=2;
					regiontotalRow(	 dt3,dsregionselected.Tables[0].Rows[0][0].ToString().Trim());
					if(regionexists>0)
					{
						Part1.Cells[rowNumber+copyi+RowJump+2,1].Value="REGION TOTAL";
						Part2.Cells[rowNumber+copyi+RowJump+2,1].Value="REGION TOTAL";
					}
					else //if there is no region total then display US total at row 8
					{
						rowNumber=1;
						copyi=1;
						RowJump=1;
					}
					regionexists=0;
					USlevel(dt4);
				}
			}
			RowJump=0;
//			rowposition=0;
			rowsinstate=0;
			firstrow=0;
			nodata=0;
			
					
			
		}//Closing function BindData

		//Function not used when state is selected.
		private void USlevel(DataTable USTotal)
		{
			Part1.Cells[rowNumber+copyi+RowJump+5,1].Value="NATIONAL TOTAL";
			//(First Page)populating national total
			Part1.Cells[rowNumber+copyi+RowJump+5,3].Value=USTotal.Rows[0]["BWOMEN"];
			Part1.Cells[rowNumber+copyi+RowJump+5,4].Value=USTotal.Rows[0]["BINFANTS"];
			Part1.Cells[rowNumber+copyi+RowJump+5,5].Value=USTotal.Rows[0]["BCHILDREN"];
			Part1.Cells[rowNumber+copyi+RowJump+5,6].Value=USTotal.Rows[0]["BELDERLY"];
					
			Part1.Cells[rowNumber+copyi+RowJump+5,7].Value=USTotal.Rows[0]["HWOMEN"];
			Part1.Cells[rowNumber+copyi+RowJump+5,8].Value=USTotal.Rows[0]["HINFANTS"];
			Part1.Cells[rowNumber+copyi+RowJump+5,9].Value=USTotal.Rows[0]["HCHILDREN"];
			Part1.Cells[rowNumber+copyi+RowJump+5,10].Value=USTotal.Rows[0]["HELDERLY"];
						
			Part1.Cells[rowNumber+copyi+RowJump+5,11].Value=USTotal.Rows[0]["AWOMEN"];
			Part1.Cells[rowNumber+copyi+RowJump+5,12].Value=USTotal.Rows[0]["AINFANTS"];
			Part1.Cells[rowNumber+copyi+RowJump+5,13].Value=USTotal.Rows[0]["ACHILDREN"];
			Part1.Cells[rowNumber+copyi+RowJump+5,14].Value=USTotal.Rows[0]["AELDERLY"];

			Part2.Cells[rowNumber+copyi+RowJump+5,1].Value="NATIONAL TOTAL";
			//(Second Page)populating national total
			Part2.Cells[rowNumber+copyi+RowJump+5,3].Value=USTotal.Rows[0]["AMWOMEN"];
			Part2.Cells[rowNumber+copyi+RowJump+5,4].Value=USTotal.Rows[0]["AMINFANTS"];
			Part2.Cells[rowNumber+copyi+RowJump+5,5].Value=USTotal.Rows[0]["AMCHILDREN"];
			Part2.Cells[rowNumber+copyi+RowJump+5,6].Value=USTotal.Rows[0]["AMELDERLY"];
					
			Part2.Cells[rowNumber+copyi+RowJump+5,7].Value=USTotal.Rows[0]["WWOMEN"];
			Part2.Cells[rowNumber+copyi+RowJump+5,8].Value=USTotal.Rows[0]["WINFANTS"];
			Part2.Cells[rowNumber+copyi+RowJump+5,9].Value=USTotal.Rows[0]["WCHILDREN"];
			Part2.Cells[rowNumber+copyi+RowJump+5,10].Value=USTotal.Rows[0]["WELDERLY"];
						
			Part2.Cells[rowNumber+copyi+RowJump+5,11].Value=USTotal.Rows[0]["TotalWOMEN"];
			Part2.Cells[rowNumber+copyi+RowJump+5,12].Value=USTotal.Rows[0]["TotalINFANTS"];
			Part2.Cells[rowNumber+copyi+RowJump+5,13].Value=USTotal.Rows[0]["TotalCHILDREN"];
			Part2.Cells[rowNumber+copyi+RowJump+5,14].Value=USTotal.Rows[0]["TotalELDERLY"];

			Part2.Cells[rowNumber+copyi+RowJump+5,15].Value=USTotal.Rows[0]["GrandTotal"];
		}

		private void NationalTotal(string ActiveRegion,DataTable USTotal)
		{
			if( ActiveRegion == "nero")
			{
				
				Part1.Cells[8,1].Value ="NORTHEAST";
				Part1.Cells[8,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[8,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline;

				Part1.Cells[rowNumber+copyi+RowJump+2,1].Value ="REGION TOTAL";
				Part1.Cells[rowNumber+copyi+RowJump+3,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline;; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+5,1].Value ="MIDATLANTIC";
				Part1.Cells[rowNumber+copyi+RowJump+5,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+7,1].Value ="SOUTHEAST";
				Part1.Cells[rowNumber+copyi+RowJump+7,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+9,1].Value ="MIDWEST";
				Part1.Cells[rowNumber+copyi+RowJump+9,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+11,1].Value ="SOUTHWEST";
				Part1.Cells[rowNumber+copyi+RowJump+11,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+13,1].Value ="MOUNTAIN PLANS";
				Part1.Cells[rowNumber+copyi+RowJump+13,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+15,1].Value ="WESTERN";
				Part1.Cells[rowNumber+copyi+RowJump+15,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+17,1].Value ="NATIONAL TOTAL";
				Part1.Cells[rowNumber+copyi+RowJump+17,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				
				Part2.Cells[rowNumber+copyi+RowJump+2,1].Value ="REGION TOTAL";
				Part2.Cells[rowNumber+copyi+RowJump+3,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline;; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+5,1].Value ="MIDATLANTIC";
				Part2.Cells[rowNumber+copyi+RowJump+5,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+7,1].Value ="SOUTHEAST";
				Part2.Cells[rowNumber+copyi+RowJump+7,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+9,1].Value ="MIDWEST";
				Part2.Cells[rowNumber+copyi+RowJump+9,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+11,1].Value ="SOUTHWEST";
				Part2.Cells[rowNumber+copyi+RowJump+11,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+13,1].Value ="MOUNTAIN PLANS";
				Part2.Cells[rowNumber+copyi+RowJump+13,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+15,1].Value ="WESTERN";
				Part2.Cells[rowNumber+copyi+RowJump+15,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+17,1].Value ="NATIONAL TOTAL";
			
				
				Part2.Cells[rowNumber+copyi+RowJump+17,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				//(First Page)populating national total
				Part1.Cells[rowNumber+copyi+RowJump+17,3].Value=USTotal.Rows[0]["BWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+17,4].Value=USTotal.Rows[0]["BINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+17,5].Value=USTotal.Rows[0]["BCHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+17,6].Value=USTotal.Rows[0]["BELDERLY"];
					
				Part1.Cells[rowNumber+copyi+RowJump+17,7].Value=USTotal.Rows[0]["HWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+17,8].Value=USTotal.Rows[0]["HINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+17,9].Value=USTotal.Rows[0]["HCHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+17,10].Value=USTotal.Rows[0]["HELDERLY"];
						
				Part1.Cells[rowNumber+copyi+RowJump+17,11].Value=USTotal.Rows[0]["AWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+17,12].Value=USTotal.Rows[0]["AINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+17,13].Value=USTotal.Rows[0]["ACHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+17,14].Value=USTotal.Rows[0]["AELDERLY"];
				//(Second Page)populating national total
				Part2.Cells[rowNumber+copyi+RowJump+17,3].Value=USTotal.Rows[0]["AMWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+17,4].Value=USTotal.Rows[0]["AMINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+17,5].Value=USTotal.Rows[0]["AMCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+17,6].Value=USTotal.Rows[0]["AMELDERLY"];
					
				Part2.Cells[rowNumber+copyi+RowJump+17,7].Value=USTotal.Rows[0]["WWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+17,8].Value=USTotal.Rows[0]["WINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+17,9].Value=USTotal.Rows[0]["WCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+17,10].Value=USTotal.Rows[0]["WELDERLY"];
						
				Part2.Cells[rowNumber+copyi+RowJump+17,11].Value=USTotal.Rows[0]["TotalWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+17,12].Value=USTotal.Rows[0]["TotalINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+17,13].Value=USTotal.Rows[0]["TotalCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+17,14].Value=USTotal.Rows[0]["TotalELDERLY"];

				Part2.Cells[rowNumber+copyi+RowJump+17,15].Value=USTotal.Rows[0]["GrandTotal"];
			
			}
			if ( ActiveRegion =="maro")
			{

				Part1.Cells[8,1].Value ="NORTHEAST";
				Part1.Cells[8,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[10,1].Value ="MIDATLANTIC";
				Part1.Cells[10,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[8,1].Value ="NORTHEAST";
				Part2.Cells[8,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[10,1].Value ="MIDATLANTIC";
				Part2.Cells[10,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				Part1.Cells[rowNumber+copyi+RowJump+2,1].Value ="REGION TOTAL";
				
				Part1.Cells[rowNumber+copyi+RowJump+5,1].Value ="SOUTHEAST";
				Part1.Cells[rowNumber+copyi+RowJump+5,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+7,1].Value ="MIDWEST";
				Part1.Cells[rowNumber+copyi+RowJump+7,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+9,1].Value ="SOUTHWEST";
				Part1.Cells[rowNumber+copyi+RowJump+9,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+11,1].Value ="MOUNTAIN PLANS";
				Part1.Cells[rowNumber+copyi+RowJump+11,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+13,1].Value ="WESTERN";
				Part1.Cells[rowNumber+copyi+RowJump+13,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+15,1].Value ="NATIONAL TOTAL";
				Part1.Cells[rowNumber+copyi+RowJump+15,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				Part2.Cells[rowNumber+copyi+RowJump+2,1].Value ="REGION TOTAL";
				
				Part2.Cells[rowNumber+copyi+RowJump+5,1].Value ="SOUTHEAST";
				Part2.Cells[rowNumber+copyi+RowJump+5,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+7,1].Value ="MIDWEST";
				Part2.Cells[rowNumber+copyi+RowJump+7,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+9,1].Value ="SOUTHWEST";
				Part2.Cells[rowNumber+copyi+RowJump+9,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+11,1].Value ="MOUNTAIN PLANS";
				Part2.Cells[rowNumber+copyi+RowJump+11,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+13,1].Value ="WESTERN";
				Part2.Cells[rowNumber+copyi+RowJump+13,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+15,1].Value ="NATIONAL TOTAL";
				Part2.Cells[rowNumber+copyi+RowJump+15,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				//(First Page)populating national total
				Part1.Cells[rowNumber+copyi+RowJump+15,3].Value=USTotal.Rows[0]["BWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+15,4].Value=USTotal.Rows[0]["BINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+15,5].Value=USTotal.Rows[0]["BCHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+15,6].Value=USTotal.Rows[0]["BELDERLY"];
					
				Part1.Cells[rowNumber+copyi+RowJump+15,7].Value=USTotal.Rows[0]["HWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+15,8].Value=USTotal.Rows[0]["HINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+15,9].Value=USTotal.Rows[0]["HCHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+15,10].Value=USTotal.Rows[0]["HELDERLY"];
						
				Part1.Cells[rowNumber+copyi+RowJump+15,11].Value=USTotal.Rows[0]["AWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+15,12].Value=USTotal.Rows[0]["AINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+15,13].Value=USTotal.Rows[0]["ACHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+15,14].Value=USTotal.Rows[0]["AELDERLY"];
				//(Second Page)populating national total
				Part2.Cells[rowNumber+copyi+RowJump+15,3].Value=USTotal.Rows[0]["AMWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+15,4].Value=USTotal.Rows[0]["AMINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+15,5].Value=USTotal.Rows[0]["AMCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+15,6].Value=USTotal.Rows[0]["AMELDERLY"];
					
				Part2.Cells[rowNumber+copyi+RowJump+15,7].Value=USTotal.Rows[0]["WWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+15,8].Value=USTotal.Rows[0]["WINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+15,9].Value=USTotal.Rows[0]["WCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+15,10].Value=USTotal.Rows[0]["WELDERLY"];
						
				Part2.Cells[rowNumber+copyi+RowJump+15,11].Value=USTotal.Rows[0]["TotalWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+15,12].Value=USTotal.Rows[0]["TotalINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+15,13].Value=USTotal.Rows[0]["TotalCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+15,14].Value=USTotal.Rows[0]["TotalELDERLY"];

				Part2.Cells[rowNumber+copyi+RowJump+15,15].Value=USTotal.Rows[0]["GrandTotal"];

			}
			if (ActiveRegion =="sero")
			{
				Part1.Cells[8,1].Value ="NORTHEAST";
				Part1.Cells[8,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[10,1].Value ="MIDATLANTIC";
				Part1.Cells[10,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[12,1].Value ="SOUTHEAST";
				Part1.Cells[12,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
//				Part1.Cells[12,1].Value ="MIDWEST";
//				Part1.Cells[12,1].Format.Font.Underline = SoftArtisans.ExcelWriter.SAXlUnderlineStyle.saxlUnderline; //add underline
//				Part1.Cells[12,1].Value ="SOUTHWEST";
//				Part1.Cells[12,1].Format.Font.Underline = SoftArtisans.ExcelWriter.SAXlUnderlineStyle.saxlUnderline; //add underline

				Part2.Cells[8,1].Value ="NORTHEAST";
				Part2.Cells[8,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[10,1].Value ="MIDATLANTIC";
				Part2.Cells[10,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[12,1].Value ="SOUTHEAST";
				Part2.Cells[12,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
//				Part2.Cells[12,1].Value ="MIDWEST";
//				Part2.Cells[12,1].Format.Font.Underline = SoftArtisans.ExcelWriter.SAXlUnderlineStyle.saxlUnderline; //add underline
//				Part1.Cells[12,1].Value ="SOUTHWEST";
//				Part1.Cells[12,1].Format.Font.Underline = SoftArtisans.ExcelWriter.SAXlUnderlineStyle.saxlUnderline; //add underline

				Part1.Cells[rowNumber+copyi+RowJump+2,1].Value ="REGION TOTAL";
				
				Part1.Cells[rowNumber+copyi+RowJump+5,1].Value ="MIDWEST";
				Part1.Cells[rowNumber+copyi+RowJump+5,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+7,1].Value ="SOUTHWEST";
				Part1.Cells[rowNumber+copyi+RowJump+7,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+9,1].Value ="MOUNTAIN PLANS";
				Part1.Cells[rowNumber+copyi+RowJump+9,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+11,1].Value ="WESTERN";
				Part1.Cells[rowNumber+copyi+RowJump+11,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+13,1].Value ="NATIONAL TOTAL";
				Part1.Cells[rowNumber+copyi+RowJump+13,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				Part2.Cells[rowNumber+copyi+RowJump+2,1].Value ="REGION TOTAL";
				
				Part2.Cells[rowNumber+copyi+RowJump+5,1].Value ="MIDWEST";
				Part2.Cells[rowNumber+copyi+RowJump+5,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+7,1].Value ="SOUTHWEST";
				Part2.Cells[rowNumber+copyi+RowJump+7,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+9,1].Value ="MOUNTAIN PLANS";
				Part2.Cells[rowNumber+copyi+RowJump+9,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+11,1].Value ="WESTERN";
				Part2.Cells[rowNumber+copyi+RowJump+11,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+13,1].Value ="NATIONAL TOTAL";
				Part2.Cells[rowNumber+copyi+RowJump+13,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				//(First Page)populating national total
				Part1.Cells[rowNumber+copyi+RowJump+13,3].Value=USTotal.Rows[0]["BWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+13,4].Value=USTotal.Rows[0]["BINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+13,5].Value=USTotal.Rows[0]["BCHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+13,6].Value=USTotal.Rows[0]["BELDERLY"];
				
				Part1.Cells[rowNumber+copyi+RowJump+13,7].Value=USTotal.Rows[0]["HWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+13,8].Value=USTotal.Rows[0]["HINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+13,9].Value=USTotal.Rows[0]["HCHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+13,10].Value=USTotal.Rows[0]["HELDERLY"];
						
				Part1.Cells[rowNumber+copyi+RowJump+13,11].Value=USTotal.Rows[0]["AWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+13,12].Value=USTotal.Rows[0]["AINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+13,13].Value=USTotal.Rows[0]["ACHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+13,14].Value=USTotal.Rows[0]["AELDERLY"];
				//(Second Page)populating national total
				Part2.Cells[rowNumber+copyi+RowJump+13,3].Value=USTotal.Rows[0]["AMWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+13,4].Value=USTotal.Rows[0]["AMINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+13,5].Value=USTotal.Rows[0]["AMCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+13,6].Value=USTotal.Rows[0]["AMELDERLY"];
					
				Part2.Cells[rowNumber+copyi+RowJump+13,7].Value=USTotal.Rows[0]["WWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+13,8].Value=USTotal.Rows[0]["WINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+13,9].Value=USTotal.Rows[0]["WCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+13,10].Value=USTotal.Rows[0]["WELDERLY"];
						
				Part2.Cells[rowNumber+copyi+RowJump+13,11].Value=USTotal.Rows[0]["TotalWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+13,12].Value=USTotal.Rows[0]["TotalINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+13,13].Value=USTotal.Rows[0]["TotalCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+13,14].Value=USTotal.Rows[0]["TotalELDERLY"];

				Part2.Cells[rowNumber+copyi+RowJump+13,15].Value=USTotal.Rows[0]["GrandTotal"];

			}
			if (ActiveRegion =="mwro")
			{

				Part1.Cells[8,1].Value ="NORTHEAST";
				Part1.Cells[8,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[10,1].Value ="MIDATLANTIC";
				Part1.Cells[10,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[12,1].Value ="SOUTHEAST";
				Part1.Cells[12,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[14,1].Value ="MIDWEST";
				Part1.Cells[14,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				Part2.Cells[8,1].Value ="NORTHEAST";
				Part2.Cells[8,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[10,1].Value ="MIDATLANTIC";
				Part2.Cells[10,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[12,1].Value ="SOUTHEAST";
				Part2.Cells[12,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[14,1].Value ="MIDWEST";
				Part2.Cells[14,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline


				Part1.Cells[rowNumber+copyi+RowJump+2,1].Value ="REGION TOTAL";

				Part1.Cells[rowNumber+copyi+RowJump+5,1].Value ="SOUTHWEST";
				Part1.Cells[rowNumber+copyi+RowJump+5,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+7,1].Value ="MOUNTAIN PLANS";
				Part1.Cells[rowNumber+copyi+RowJump+7,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+9,1].Value ="WESTERN";
				Part1.Cells[rowNumber+copyi+RowJump+9,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+11,1].Value ="NATIONAL TOTAL";
				Part1.Cells[rowNumber+copyi+RowJump+11,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				Part2.Cells[rowNumber+copyi+RowJump+2,1].Value ="REGION TOTAL";

				Part2.Cells[rowNumber+copyi+RowJump+5,1].Value ="SOUTHWEST";
				Part2.Cells[rowNumber+copyi+RowJump+5,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+7,1].Value ="MOUNTAIN PLANS";
				Part2.Cells[rowNumber+copyi+RowJump+7,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+9,1].Value ="WESTERN";
				Part2.Cells[rowNumber+copyi+RowJump+9,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline		
				Part1.Cells[rowNumber+copyi+RowJump+11,1].Value ="NATIONAL TOTAL";
				Part1.Cells[rowNumber+copyi+RowJump+11,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				//(First Page)populating national total
				Part1.Cells[rowNumber+copyi+RowJump+11,3].Value=USTotal.Rows[0]["BWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+11,4].Value=USTotal.Rows[0]["BINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+11,5].Value=USTotal.Rows[0]["BCHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+11,6].Value=USTotal.Rows[0]["BELDERLY"];
					
				Part1.Cells[rowNumber+copyi+RowJump+11,7].Value=USTotal.Rows[0]["HWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+11,8].Value=USTotal.Rows[0]["HINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+11,9].Value=USTotal.Rows[0]["HCHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+11,10].Value=USTotal.Rows[0]["HELDERLY"];
						
				Part1.Cells[rowNumber+copyi+RowJump+11,11].Value=USTotal.Rows[0]["AWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+11,12].Value=USTotal.Rows[0]["AINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+11,13].Value=USTotal.Rows[0]["ACHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+11,14].Value=USTotal.Rows[0]["AELDERLY"];
				//(Second Page)populating national total
				Part2.Cells[rowNumber+copyi+RowJump+11,3].Value=USTotal.Rows[0]["AMWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+11,4].Value=USTotal.Rows[0]["AMINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+11,5].Value=USTotal.Rows[0]["AMCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+11,6].Value=USTotal.Rows[0]["AMELDERLY"];
					
				Part2.Cells[rowNumber+copyi+RowJump+11,7].Value=USTotal.Rows[0]["WWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+11,8].Value=USTotal.Rows[0]["WINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+11,9].Value=USTotal.Rows[0]["WCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+11,10].Value=USTotal.Rows[0]["WELDERLY"];
						
				Part2.Cells[rowNumber+copyi+RowJump+11,11].Value=USTotal.Rows[0]["TotalWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+11,12].Value=USTotal.Rows[0]["TotalINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+11,13].Value=USTotal.Rows[0]["TotalCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+11,14].Value=USTotal.Rows[0]["TotalELDERLY"];

				Part2.Cells[rowNumber+copyi+RowJump+11,15].Value=USTotal.Rows[0]["GrandTotal"];
							
			}
			if(ActiveRegion =="swro")
			{
				Part1.Cells[8,1].Value ="NORTHEAST";
				Part1.Cells[8,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[10,1].Value ="MIDATLANTIC";
				Part1.Cells[10,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[12,1].Value ="SOUTHEAST";
				Part1.Cells[12,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[14,1].Value ="MIDWEST";
				Part1.Cells[14,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[16,1].Value ="SOUTHWEST";
				Part1.Cells[16,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				Part2.Cells[8,1].Value ="NORTHEAST";
				Part2.Cells[8,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[10,1].Value ="MIDATLANTIC";
				Part2.Cells[10,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[12,1].Value ="SOUTHEAST";
				Part2.Cells[12,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[14,1].Value ="MIDWEST";
				Part2.Cells[14,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[16,1].Value ="SOUTHWEST";
				Part2.Cells[16,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				Part1.Cells[rowNumber+copyi+RowJump+2,1].Value ="REGION TOTAL";

				Part1.Cells[rowNumber+copyi+RowJump+5,1].Value ="MOUNTAIN PLANS";
				Part1.Cells[rowNumber+copyi+RowJump+5,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+7,1].Value ="WESTERN";
				Part1.Cells[rowNumber+copyi+RowJump+7,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+9,1].Value ="NATIONAL TOTAL";
				Part1.Cells[rowNumber+copyi+RowJump+9,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				Part2.Cells[rowNumber+copyi+RowJump+2,1].Value ="REGION TOTAL";

				Part2.Cells[rowNumber+copyi+RowJump+5,1].Value ="MOUNTAIN PLANS";
				Part2.Cells[rowNumber+copyi+RowJump+5,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+7,1].Value ="WESTERN";
				Part2.Cells[rowNumber+copyi+RowJump+7,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+9,1].Value ="NATIONAL TOTAL";
				Part2.Cells[rowNumber+copyi+RowJump+9,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				//(First Page)populating national total
				Part1.Cells[rowNumber+copyi+RowJump+9,3].Value=USTotal.Rows[0]["BWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+9,4].Value=USTotal.Rows[0]["BINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+9,5].Value=USTotal.Rows[0]["BCHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+9,6].Value=USTotal.Rows[0]["BELDERLY"];
					
				Part1.Cells[rowNumber+copyi+RowJump+9,7].Value=USTotal.Rows[0]["HWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+9,8].Value=USTotal.Rows[0]["HINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+9,9].Value=USTotal.Rows[0]["HCHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+9,10].Value=USTotal.Rows[0]["HELDERLY"];
						
				Part1.Cells[rowNumber+copyi+RowJump+9,11].Value=USTotal.Rows[0]["AWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+9,12].Value=USTotal.Rows[0]["AINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+9,13].Value=USTotal.Rows[0]["ACHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+9,14].Value=USTotal.Rows[0]["AELDERLY"];
				//(Second Page)populating national total
				Part2.Cells[rowNumber+copyi+RowJump+9,3].Value=USTotal.Rows[0]["AMWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+9,4].Value=USTotal.Rows[0]["AMINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+9,5].Value=USTotal.Rows[0]["AMCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+9,6].Value=USTotal.Rows[0]["AMELDERLY"];
					
				Part2.Cells[rowNumber+copyi+RowJump+9,7].Value=USTotal.Rows[0]["WWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+9,8].Value=USTotal.Rows[0]["WINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+9,9].Value=USTotal.Rows[0]["WCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+9,10].Value=USTotal.Rows[0]["WELDERLY"];
						
				Part2.Cells[rowNumber+copyi+RowJump+9,11].Value=USTotal.Rows[0]["TotalWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+9,12].Value=USTotal.Rows[0]["TotalINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+9,13].Value=USTotal.Rows[0]["TotalCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+9,14].Value=USTotal.Rows[0]["TotalELDERLY"];

				Part2.Cells[rowNumber+copyi+RowJump+9,15].Value=USTotal.Rows[0]["GrandTotal"];
							

			}
			if (ActiveRegion =="mpro")
			{
				Part1.Cells[8,1].Value ="NORTHEAST";
				Part1.Cells[8,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[10,1].Value ="MIDATLANTIC";
				Part1.Cells[10,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[12,1].Value ="SOUTHEAST";
				Part1.Cells[12,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[14,1].Value ="MIDWEST";
				Part1.Cells[14,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[16,1].Value ="SOUTHWEST";
				Part1.Cells[16,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[18,1].Value ="MOUNTAIN PLAINS";
				Part1.Cells[18,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				Part2.Cells[8,1].Value ="NORTHEAST";
				Part2.Cells[8,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[10,1].Value ="MIDATLANTIC";
				Part2.Cells[10,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[12,1].Value ="SOUTHEAST";
				Part2.Cells[12,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[14,1].Value ="MIDWEST";
				Part2.Cells[14,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[16,1].Value ="SOUTHWEST";
				Part2.Cells[16,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[18,1].Value ="MOUNTAIN PLAINS";
				Part2.Cells[18,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				Part1.Cells[rowNumber+copyi+RowJump+2,1].Value ="REGION TOTAL";

				Part1.Cells[rowNumber+copyi+RowJump+5,1].Value ="WESTERN";
				Part1.Cells[rowNumber+copyi+RowJump+5,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[rowNumber+copyi+RowJump+7,1].Value ="NATIONAL TOTAL";
				Part1.Cells[rowNumber+copyi+RowJump+7,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				Part2.Cells[rowNumber+copyi+RowJump+2,1].Value ="REGION TOTAL";

				Part2.Cells[rowNumber+copyi+RowJump+5,1].Value ="WESTERN";
				Part2.Cells[rowNumber+copyi+RowJump+5,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[rowNumber+copyi+RowJump+7,1].Value ="NATIONAL TOTAL";
				Part2.Cells[rowNumber+copyi+RowJump+7,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				//(First Page)populating national total
				Part1.Cells[rowNumber+copyi+RowJump+7,3].Value=USTotal.Rows[0]["BWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+7,4].Value=USTotal.Rows[0]["BINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+7,5].Value=USTotal.Rows[0]["BCHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+7,6].Value=USTotal.Rows[0]["BELDERLY"];
					
				Part1.Cells[rowNumber+copyi+RowJump+7,7].Value=USTotal.Rows[0]["HWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+7,8].Value=USTotal.Rows[0]["HINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+7,9].Value=USTotal.Rows[0]["HCHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+7,10].Value=USTotal.Rows[0]["HELDERLY"];
						
				Part1.Cells[rowNumber+copyi+RowJump+7,11].Value=USTotal.Rows[0]["AWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+7,12].Value=USTotal.Rows[0]["AINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+7,13].Value=USTotal.Rows[0]["ACHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+7,14].Value=USTotal.Rows[0]["AELDERLY"];
				//(Second Page)populating national total
				Part2.Cells[rowNumber+copyi+RowJump+7,3].Value=USTotal.Rows[0]["AMWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+7,4].Value=USTotal.Rows[0]["AMINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+7,5].Value=USTotal.Rows[0]["AMCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+7,6].Value=USTotal.Rows[0]["AMELDERLY"];
					
				Part2.Cells[rowNumber+copyi+RowJump+7,7].Value=USTotal.Rows[0]["WWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+7,8].Value=USTotal.Rows[0]["WINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+7,9].Value=USTotal.Rows[0]["WCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+7,10].Value=USTotal.Rows[0]["WELDERLY"];
						
				Part2.Cells[rowNumber+copyi+RowJump+7,11].Value=USTotal.Rows[0]["TotalWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+7,12].Value=USTotal.Rows[0]["TotalINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+7,13].Value=USTotal.Rows[0]["TotalCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+7,14].Value=USTotal.Rows[0]["TotalELDERLY"];

				Part2.Cells[rowNumber+copyi+RowJump+7,15].Value=USTotal.Rows[0]["GrandTotal"];
				

			}
			if (ActiveRegion =="wro")
			{

				Part1.Cells[8,1].Value ="NORTHEAST";
				Part1.Cells[8,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[10,1].Value ="MIDATLANTIC";
				Part1.Cells[10,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[12,1].Value ="SOUTHEAST";
				Part1.Cells[12,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[14,1].Value ="MIDWEST";
				Part1.Cells[14,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[16,1].Value ="SOUTHWEST";
				Part1.Cells[16,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[18,1].Value ="MOUNTAIN PLAINS";
				Part1.Cells[18,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part1.Cells[20,1].Value ="WESTERN";
				Part1.Cells[20,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				Part2.Cells[8,1].Value ="NORTHEAST";
				Part2.Cells[8,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[10,1].Value ="MIDATLANTIC";
				Part2.Cells[10,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[12,1].Value ="SOUTHEAST";
				Part2.Cells[12,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[14,1].Value ="MIDWEST";
				Part2.Cells[14,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[16,1].Value ="SOUTHWEST";
				Part2.Cells[16,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[18,1].Value ="MOUNTAIN PLAINS";
				Part2.Cells[18,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline
				Part2.Cells[20,1].Value ="WESTERN";
				Part2.Cells[20,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				Part1.Cells[rowNumber+copyi+RowJump+2,1].Value ="REGION TOTAL";

				Part1.Cells[rowNumber+copyi+RowJump+5,1].Value ="NATIONAL TOTAL";
				Part1.Cells[rowNumber+copyi+RowJump+5,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline

				Part2.Cells[rowNumber+copyi+RowJump+2,1].Value ="REGION TOTAL";

				Part2.Cells[rowNumber+copyi+RowJump+5,1].Value ="NATIONAL TOTAL";
				Part2.Cells[rowNumber+copyi+RowJump+5,1].Format.Font.Underline = SAXlUnderlineStyle.saxlUnderline; //add underline


				//(First Page)populating national total
				Part1.Cells[rowNumber+copyi+RowJump+5,3].Value=USTotal.Rows[0]["BWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+5,4].Value=USTotal.Rows[0]["BINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+5,5].Value=USTotal.Rows[0]["BCHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+5,6].Value=USTotal.Rows[0]["BELDERLY"];
					
				Part1.Cells[rowNumber+copyi+RowJump+5,7].Value=USTotal.Rows[0]["HWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+5,8].Value=USTotal.Rows[0]["HINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+5,9].Value=USTotal.Rows[0]["HCHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+5,10].Value=USTotal.Rows[0]["HELDERLY"];
						
				Part1.Cells[rowNumber+copyi+RowJump+5,11].Value=USTotal.Rows[0]["AWOMEN"];
				Part1.Cells[rowNumber+copyi+RowJump+5,12].Value=USTotal.Rows[0]["AINFANTS"];
				Part1.Cells[rowNumber+copyi+RowJump+5,13].Value=USTotal.Rows[0]["ACHILDREN"];
				Part1.Cells[rowNumber+copyi+RowJump+5,14].Value=USTotal.Rows[0]["AELDERLY"];
				//(Second Page)populating national total
				Part2.Cells[rowNumber+copyi+RowJump+5,3].Value=USTotal.Rows[0]["AMWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+5,4].Value=USTotal.Rows[0]["AMINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+5,5].Value=USTotal.Rows[0]["AMCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+5,6].Value=USTotal.Rows[0]["AMELDERLY"];
					
				Part2.Cells[rowNumber+copyi+RowJump+5,7].Value=USTotal.Rows[0]["WWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+5,8].Value=USTotal.Rows[0]["WINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+5,9].Value=USTotal.Rows[0]["WCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+5,10].Value=USTotal.Rows[0]["WELDERLY"];
						
				Part2.Cells[rowNumber+copyi+RowJump+5,11].Value=USTotal.Rows[0]["TotalWOMEN"];
				Part2.Cells[rowNumber+copyi+RowJump+5,12].Value=USTotal.Rows[0]["TotalINFANTS"];
				Part2.Cells[rowNumber+copyi+RowJump+5,13].Value=USTotal.Rows[0]["TotalCHILDREN"];
				Part2.Cells[rowNumber+copyi+RowJump+5,14].Value=USTotal.Rows[0]["TotalELDERLY"];

				Part2.Cells[rowNumber+copyi+RowJump+5,15].Value=USTotal.Rows[0]["GrandTotal"];


			}



		}

		private void regiontotalRow(DataTable regionTotal,string Currentregion)
		{
			//Populating Region Total
			for(int k=0;k<regionTotal.Rows.Count;k++)
			{	
				if (regionTotal.Rows[k]["RegionId"].ToString().Trim()==Currentregion)
				{
					regionexists++;
					Part1.Cells[rowNumber+copyi+RowJump+2,3].Value=regionTotal.Rows[k]["BWOMEN"];
					Part1.Cells[rowNumber+copyi+RowJump+2,4].Value=regionTotal.Rows[k]["BINFANTS"];
					Part1.Cells[rowNumber+copyi+RowJump+2,5].Value=regionTotal.Rows[k]["BCHILDREN"];
					Part1.Cells[rowNumber+copyi+RowJump+2,6].Value=regionTotal.Rows[k]["BELDERLY"];
					
					Part1.Cells[rowNumber+copyi+RowJump+2,7].Value=regionTotal.Rows[k]["HWOMEN"];
					Part1.Cells[rowNumber+copyi+RowJump+2,8].Value=regionTotal.Rows[k]["HINFANTS"];
					Part1.Cells[rowNumber+copyi+RowJump+2,9].Value=regionTotal.Rows[k]["HCHILDREN"];
					Part1.Cells[rowNumber+copyi+RowJump+2,10].Value=regionTotal.Rows[k]["HELDERLY"];
						
					Part1.Cells[rowNumber+copyi+RowJump+2,11].Value=regionTotal.Rows[k]["AWOMEN"];
					Part1.Cells[rowNumber+copyi+RowJump+2,12].Value=regionTotal.Rows[k]["AINFANTS"];
					Part1.Cells[rowNumber+copyi+RowJump+2,13].Value=regionTotal.Rows[k]["ACHILDREN"];
					Part1.Cells[rowNumber+copyi+RowJump+2,14].Value=regionTotal.Rows[k]["AELDERLY"];
					
					//POPULATING SECOND PAGE
					Part2.Cells[rowNumber+copyi+RowJump+2,3].Value=regionTotal.Rows[k]["AMWOMEN"];
					Part2.Cells[rowNumber+copyi+RowJump+2,4].Value=regionTotal.Rows[k]["AMINFANTS"];
					Part2.Cells[rowNumber+copyi+RowJump+2,5].Value=regionTotal.Rows[k]["AMCHILDREN"];
					Part2.Cells[rowNumber+copyi+RowJump+2,6].Value=regionTotal.Rows[k]["AMELDERLY"];
				
					Part2.Cells[rowNumber+copyi+RowJump+2,7].Value=regionTotal.Rows[k]["WWOMEN"];
					Part2.Cells[rowNumber+copyi+RowJump+2,8].Value=regionTotal.Rows[k]["WINFANTS"];
					Part2.Cells[rowNumber+copyi+RowJump+2,9].Value=regionTotal.Rows[k]["WCHILDREN"];
					Part2.Cells[rowNumber+copyi+RowJump+2,10].Value=regionTotal.Rows[k]["WELDERLY"];
					Part2.Cells[rowNumber+copyi+RowJump+2,11].Value=regionTotal.Rows[k]["TotalWOMEN"];
					Part2.Cells[rowNumber+copyi+RowJump+2,12].Value=regionTotal.Rows[k]["TotalINFANTS"];
					Part2.Cells[rowNumber+copyi+RowJump+2,13].Value=regionTotal.Rows[k]["TotalCHILDREN"];
					Part2.Cells[rowNumber+copyi+RowJump+2,14].Value=regionTotal.Rows[k]["TotalELDERLY"];
					
					Part2.Cells[rowNumber+copyi+RowJump+2,15].Value=regionTotal.Rows[k]["GrandTotal"];
				}
				
				
			}
								
							
		}//closing function regiontotalRow

		private void statetotalRow(int currRow,int currRowJump,int curri,DataTable stateTotal,DataTable stateRows,string currentState)
		{

			//if (stateRows.Rows.Count>1)
			if (rowsinstate>0 || firstrow>1)
			{
				for(int l=0;l<stateTotal.Rows.Count;l++)
				{
					if (stateTotal.Rows[l]["StateId"].ToString().Trim()==currentState)
					{
						Part1.Cells[currRow+curri+currRowJump+1,1].Value = stateTotal.Rows[l]["Name"].ToString().Trim() +  " Total";
						Part2.Cells[currRow+curri+currRowJump+1,1].Value = stateTotal.Rows[l]["Name"].ToString().Trim() +  " Total";
			

						//Populating "BLACK" section
						Part1.Cells[currRow+curri+currRowJump+1,3].Value = stateTotal.Rows[l]["BWOMEN"];
						Part1.Cells[currRow+curri+currRowJump+1,4].Value = stateTotal.Rows[l]["BINFANTS"];
						Part1.Cells[currRow+curri+currRowJump+1,5].Value = stateTotal.Rows[l]["BCHILDREN"];
						Part1.Cells[currRow+curri+currRowJump+1,6].Value = stateTotal.Rows[l]["BELDERLY"];

						//Populating "HISPANIC" section
						Part1.Cells[currRow+curri+currRowJump+1,7].Value = stateTotal.Rows[l]["HWOMEN"];
						Part1.Cells[currRow+curri+currRowJump+1,8].Value = stateTotal.Rows[l]["HINFANTS"];
						Part1.Cells[currRow+curri+currRowJump+1,9].Value = stateTotal.Rows[l]["HCHILDREN"];
						Part1.Cells[currRow+curri+currRowJump+1,10].Value = stateTotal.Rows[l]["HELDERLY"];

						//Populating "ASIAN/PACIFIC ISLANDERS" section
						Part1.Cells[currRow+curri+currRowJump+1,11].Value = stateTotal.Rows[l]["AWOMEN"];
						Part1.Cells[currRow+curri+currRowJump+1,12].Value = stateTotal.Rows[l]["AINFANTS"];
						Part1.Cells[currRow+curri+currRowJump+1,13].Value = stateTotal.Rows[l]["ACHILDREN"];
						Part1.Cells[currRow+curri+currRowJump+1,14].Value = stateTotal.Rows[l]["AELDERLY"];

						//Populating "AMERICAN INDIAN" section
						Part2.Cells[currRow+curri+currRowJump+1,3].Value = stateTotal.Rows[l]["AMWOMEN"];
						Part2.Cells[currRow+curri+currRowJump+1,4].Value = stateTotal.Rows[l]["AMINFANTS"];
						Part2.Cells[currRow+curri+currRowJump+1,5].Value = stateTotal.Rows[l]["AMCHILDREN"];
						Part2.Cells[currRow+curri+currRowJump+1,6].Value = stateTotal.Rows[l]["AMELDERLY"];

						//Populating "WHITE" section
						Part2.Cells[currRow+curri+currRowJump+1,7].Value = stateTotal.Rows[l]["WWOMEN"];
						Part2.Cells[currRow+curri+currRowJump+1,8].Value = stateTotal.Rows[l]["WINFANTS"];
						Part2.Cells[currRow+curri+currRowJump+1,9].Value = stateTotal.Rows[l]["WCHILDREN"];
						Part2.Cells[currRow+curri+currRowJump+1,10].Value = stateTotal.Rows[l]["WELDERLY"];

						//Populating "TOTAL PARTICIPANTS" section
						Part2.Cells[currRow+curri+currRowJump+1,11].Value = stateTotal.Rows[l]["TotalWOMEN"];
						Part2.Cells[currRow+curri+currRowJump+1,12].Value = stateTotal.Rows[l]["TotalINFANTS"];
						Part2.Cells[currRow+curri+currRowJump+1,13].Value = stateTotal.Rows[l]["TotalCHILDREN"];
						Part2.Cells[currRow+curri+currRowJump+1,14].Value = stateTotal.Rows[l]["TotalELDERLY"];

						Part2.Cells[currRow+curri+currRowJump+1,15].Value = stateTotal.Rows[l]["GrandTotal"];

						rowsinstate=0;//Making this varibale zero once state is changed 
						firstrow=0;
						//rowposition++;
					}
				}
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

	



		protected override void GetTimeList() 
		{
			
			//			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			//			string reportHeader = timeStr;
			//			int reportYear = Convert.ToInt32(reportHeader.Substring(0,4));
			//
			//			timeArray = new string[DataColumnNumber];
			//			timeList = "";
			//			for(int i=0;i<DataColumnNumber;i++){
			//				timeArray[i] = reportHeader.Replace(reportYear.ToString(), (reportYear-5+i).ToString());
			//				timeList += timeArray[i] + "," ;
			//			}
			//
			//			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}


		protected override void GetLocationList() 
		{
			//this.LocationList = "0";
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}
	}
}