using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbFSPA007R4 : NdbReport 
	{

		new Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();

		int report_Year;
		string month_abbr;
		int DataColumnNumber = 6;
		string timeList;
		protected string[] timeArray;
		private string sqlTime, sqlLocation;
		//static int counter=0;
		string regionQuery;
		string sqlTotal;
		string sqlState;
		string sqlRegion;
		DataSet datasqlSR_1;
		DataSet dataSetRegion;
		DataSet Total;
		DataSet dataSetAllregionTotal;
		
		string sqlBenefitType;
		string CYMonthStart,CYMonthEnd;

		SAWorksheet RegionSheetDisplay;
		SAWorksheet USSheetDisplay;

		int locationId;
		int USColCount=2;
		int counter=1;
		int clearRow;
		int col=1;


		public NdbFSPA007R4() 
		{
			this.ReportName = "FSPA007R4";
		}

		public void addDataSRC (DataSet ds) 
		{
			object[,] empData = new Object[45, 1];
			for ( int i = 0; i < 45; i++)
				empData[i,0] = " ";
				
			if ( ds.Tables[0].Rows.Count < 1 )
				xlw.set_DataSource("", 10, empData);
			else
				xlw.set_DataSource("", 65000, ds);
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			string sqlHeaderLoc, Region, State;
			string sqlTest;
			int MonthCount = 12;
		//	string header0Val, header1Val, header2Val, header3Val, header4Val, header5Val, header6Val,header7Val, header8Val, header9Val, header10Val, header11Val, header12Val;

			string FYHeader = "";
			
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			string projectStr = this.ProjectIn;
			//int reportYear;
			int reportYear = Convert.ToInt32(timeStr.Substring(0,4));
			CYMonthStart = (reportYear-1) + "10";	
			
			CYMonthEnd = timeStr;
			if(timeStr.Length ==4 )
			{
//				CYMonthEnd = reportYear.ToString() + "09";
//				MonthCount = 12;
//				FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU SEP " + reportYear.ToString();
				string cutoff = lookup.GetReportCutOffTime("FSPA007R4",NdbConstant.DB_ANALYSIS).ToString();

				int cutoffYear = Convert.ToInt32(cutoff.Substring(0,4));
				int cutoffMonth = Convert.ToInt32(cutoff.Substring(4));
				int cutoffFY = cutoffYear;
				if(cutoffMonth >= 10) cutoffFY++;

				if (reportYear == cutoffFY)
				{
					/*
					 *  If the report year is the current fiscal year,
					 * then run report up to the current cutoff month.
					 */
					CYMonthStart = (reportYear-1) + "10";
					CYMonthEnd = cutoff;
					if(10 <= cutoffMonth)
						MonthCount = cutoffMonth - 9;
					else
						MonthCount = cutoffMonth + 3;
					
				    month_abbr = GetMonthAbbreviation(CYMonthEnd.Substring(4,2)).ToUpper();
					FYHeader = "FISCAL YEAR : " + reportYear.ToString()+ " THRU " + month_abbr +" "+ CYMonthEnd.Substring(0,4);
				}
				else
				{
					/*
					 * If the report year is prior to the current fiscal year,
					 * then run reoprt for all 12 months.
					 */
 
					CYMonthStart = (reportYear-1) + "10";
					CYMonthEnd = reportYear.ToString() + "09";
					MonthCount = 12;
					month_abbr = GetMonthAbbreviation(CYMonthEnd.Substring(4,2)).ToUpper();
					FYHeader = "FISCAL YEAR : " + reportYear.ToString()+ " THRU " + month_abbr +" "+ CYMonthEnd.Substring(0,4);
					//FYHeader = "FISCAL YEAR : " + reportYear.ToString();
				}
			}
			else if (timeStr.Length == 6 )
			{
				if (Convert.ToInt32(timeStr.Substring(4,2)) > 9)
				{
					reportYear = Convert.ToInt32(timeStr.Substring(0,4));
					report_Year = reportYear + 1;
					CYMonthStart = reportYear.ToString() + "10";
					month_abbr = GetMonthAbbreviation(CYMonthEnd.Substring(4,2)).ToUpper();
					FYHeader = "FISCAL YEAR : " + report_Year.ToString()+ " THRU " + month_abbr +" "+ CYMonthEnd.Substring(0,4);
				}
				else
				{
					reportYear = Convert.ToInt32(timeStr.Substring(0,4));
					CYMonthStart = Convert.ToString(reportYear-1) + "10";
					month_abbr = GetMonthAbbreviation(CYMonthEnd.Substring(4,2)).ToUpper();
					FYHeader = "FISCAL YEAR : " + reportYear.ToString()+ " THRU " + month_abbr +" "+ CYMonthEnd.Substring(0,4);
				}				


				CYMonthEnd = timeStr;
				MonthCount = 3 + Convert.ToInt32(timeStr.Substring(4,2));
				string MonthAbbr = GetMonthAbbreviation(timeStr.Substring(4,2)).ToUpper();
				//FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU " + MonthAbbr +" " + reportYear.ToString();
				
			}

			sqlTime = "CYMONTH BETWEEN '" + CYMonthStart + "' AND '" +
				CYMonthEnd + "'";

			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA007R4sh_1.xlsx",false);

			SAWorksheet RegionSheet = xlApp.Worksheets[1];

			// TIME AND DATE IN SHEET GENERATED
			RegionSheet.Cells[1,12].Value = "DATE:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			RegionSheet.Cells[2,12].Value = "TIME:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");
			
			/*
			 * SQL for FNS-388 Estimated Issuance columns
			 */
			string locationStr = this.LocationIn.Split(new Char[]{','})[0];

			if ( locationStr == "X")
			{	
				SAWorksheet NERO_Region = xlApp.Worksheets[1].Copy();
				NERO_Region.PageSetup.HeaderMargin = 0.25;
				NERO_Region.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Relese.";
				NERO_Region.PageSetup.LeftFooter = FOOTER_LEFT;
				NERO_Region.PageSetup.CenterFooter= FOOTER_CENTER;

				SAWorksheet MARO_Region = xlApp.Worksheets[1].Copy();
				MARO_Region.PageSetup.HeaderMargin = 0.25;
				MARO_Region.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Relese.";
				MARO_Region.PageSetup.LeftFooter = FOOTER_LEFT;
				MARO_Region.PageSetup.CenterFooter= FOOTER_CENTER;

				SAWorksheet SERO_Region = xlApp.Worksheets[1].Copy();
				SERO_Region.PageSetup.HeaderMargin = 0.25;
				SERO_Region.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Relese.";
				SERO_Region.PageSetup.LeftFooter = FOOTER_LEFT;
				SERO_Region.PageSetup.CenterFooter= FOOTER_CENTER;

				SAWorksheet MWRO_Region = xlApp.Worksheets[1].Copy();
				MWRO_Region.PageSetup.HeaderMargin = 0.25;
				MWRO_Region.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Relese.";
				MWRO_Region.PageSetup.LeftFooter = FOOTER_LEFT;
				MWRO_Region.PageSetup.CenterFooter= FOOTER_CENTER;

				SAWorksheet SWRO_Region = xlApp.Worksheets[1].Copy();
				SWRO_Region.PageSetup.HeaderMargin = 0.25;
				SWRO_Region.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Relese.";
				SWRO_Region.PageSetup.LeftFooter = FOOTER_LEFT;
				SWRO_Region.PageSetup.CenterFooter= FOOTER_CENTER;

				SAWorksheet MPRO_Region = xlApp.Worksheets[1].Copy();
				MPRO_Region.PageSetup.HeaderMargin = 0.25;
				MPRO_Region.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Relese.";
				MPRO_Region.PageSetup.LeftFooter = FOOTER_LEFT;
				MPRO_Region.PageSetup.CenterFooter= FOOTER_CENTER;

				SAWorksheet WRO_Region = xlApp.Worksheets[1].Copy();
				WRO_Region.PageSetup.HeaderMargin = 0.25;
				WRO_Region.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Relese.";
				WRO_Region.PageSetup.LeftFooter = FOOTER_LEFT;
				WRO_Region.PageSetup.CenterFooter= FOOTER_CENTER;

				RegionSheet.Cells[2,1].Value = "REGION: National Total";	

				RegionSheet.Cells[4,3].Value = FYHeader;	

				RegionSheet.Name = "US";
				RegionSheet.PageSetup.HeaderMargin = 0.25;
				RegionSheet.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Relese.";
				RegionSheet.PageSetup.LeftFooter = FOOTER_LEFT;
				RegionSheet.PageSetup.CenterFooter= FOOTER_CENTER;

				USTotal ( RegionSheet );
				 
				// NERO Region
				NERO_Region.ShowGridlines = 0;

				NERO_Region.Cells[2,1].Value = "REGION: NORTHEAST";	

				NERO_Region.Cells[4,3].Value = FYHeader;	

				NERO_Region.Name = "NERO";

				sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-8'";
				locationId = -8;
				regionData ( locationId,sqlTest,NERO_Region );
				
				// MARO Region
				MARO_Region.ShowGridlines = 0;

				MARO_Region.Cells[2,1].Value = "REGION: MIDATLANTIC";	

				MARO_Region.Cells[4,3].Value = FYHeader;	

				MARO_Region.Name = "MARO";
				
				string sqlTest_MARO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-7'";
				int locationId_MARO = -7;
				regionData ( locationId_MARO,sqlTest_MARO,MARO_Region );

				//SERO Region
				SERO_Region.ShowGridlines = 0;

				SERO_Region.Cells[2,1].Value = "REGION: SOUTHEAST";	

				SERO_Region.Cells[4,3].Value = FYHeader;	

				SERO_Region.Name = "SERO";

				string sqlTest_SERO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-6'";
				int locationId_SERO = -6;
				regionData ( locationId_SERO,sqlTest_SERO,SERO_Region );
				
				//MWRO Region
				MWRO_Region.ShowGridlines = 0;

				MWRO_Region.Cells[2,1].Value = "REGION: MIDWEST";	

				MWRO_Region.Cells[4,3].Value = FYHeader;	

				MWRO_Region.Name = "MWRO";
				
				string sqlTest_MWRO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-5'";
				int locationId_MWRO = -5;
				regionData ( locationId_MWRO,sqlTest_MWRO,MWRO_Region );

				//SWRO Region
				SWRO_Region.ShowGridlines = 0;

				SWRO_Region.Cells[2,1].Value = "REGION: SOUTHWEST";	

				SWRO_Region.Cells[4,3].Value = FYHeader;	

				SWRO_Region.Name = "SWRO";
				
				string sqlTest_SWRO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-4'";
				int locationId_SWRO = -4;
				regionData ( locationId_SWRO,sqlTest_SWRO,SWRO_Region );

				//MPRO Region
				MPRO_Region.ShowGridlines = 0;

				MPRO_Region.Cells[2,1].Value = "REGION: MOUNTAINPLAINS";	

				MPRO_Region.Cells[4,3].Value = FYHeader;	

				MPRO_Region.Name = "MPRO";
				
				string sqlTest_MPRO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-3'";
				int locationId_MPRO = -3;
				regionData ( locationId_MPRO,sqlTest_MPRO,MPRO_Region );

				//WRO Region
				WRO_Region.ShowGridlines = 0;

				WRO_Region.Cells[2,1].Value = "REGION: WESTERN";	

				WRO_Region.Cells[4,3].Value = FYHeader;	

				WRO_Region.Name = "WRO";
				
				string sqlTest_WRO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-2'";
				int locationId_WRO = -2;
				regionData ( locationId_WRO,sqlTest_WRO,WRO_Region );
				
			}

			else if (Convert.ToInt32(locationStr) > 0) 
			{
				sqlLocation = "StateId = " + locationStr;
				sqlHeaderLoc = "SELECT R.Name, S.Name FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND S.StateId = " + locationStr;
				DataSet dataHL = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlHeaderLoc);
				Region = dataHL.Tables[0].Rows[0][0].ToString();
				Region = "Region:" + Region.Replace(" Region", "");
				State = "State:" + dataHL.Tables[0].Rows[0][1].ToString();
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

					RegionSheet.Cells[2,1].Value = "REGION: Dept. of Defense";	

					RegionSheet.Cells[4,3].Value = FYHeader;	

					RegionSheet.Name = "DOD";
				
					RegionSheet.Cells[9,3].Value = "NO DATA FOR THE SELECTION CRITERIA";

					RegionSheet.Cells[9,3].Format.Font.Bold = 1;


				}
				// Western Region
				if(Convert.ToInt32(locationStr)==-2)
				{
					locationId = Convert.ToInt32(locationStr);	

					RegionSheet.Cells[2,1].Value = "REGION: Western Region";	

					RegionSheet.Cells[4,3].Value = FYHeader;	

					RegionSheet.Name = "WRO";					
					
					SAWorksheet USSheet = xlApp.Worksheets[1].Copy();

					secondSheetfooter();

					USSheet.ShowGridlines = 0;

					USSheet.Cells[2,1].Value = "REGION: NATIONAL TOTAL";

					USSheet.Cells[4,3].Value = FYHeader;	
					
					USSheet.Name = "US";

					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest,RegionSheet );

					USTotal ( USSheet );					
				
				}

			
				//Mountain Plains

				if(Convert.ToInt32(locationStr)==-3)
				{	
					locationId = Convert.ToInt32(locationStr);	

					RegionSheet.Cells[2,1].Value = "REGION: Mountain Plains";	

					RegionSheet.Cells[4,3].Value = FYHeader;	

					RegionSheet.Name = "MPRO";
					
					SAWorksheet USSheet = xlApp.Worksheets[1].Copy();

					secondSheetfooter();

					USSheet.ShowGridlines = 0;

					USSheet.Cells[2,1].Value = "REGION: NATIONAL TOTAL";

					USSheet.Cells[4,3].Value = FYHeader;	

					USSheet.Name = "US";

					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest,RegionSheet );

					USTotal ( USSheet );						

				}

				
	
				// Southwest Region
				if(Convert.ToInt32(locationStr)==-4)
				{
					locationId = Convert.ToInt32(locationStr);	

					RegionSheet.Cells[2,1].Value = "REGION: SOUTHWEST";	

					RegionSheet.Cells[4,3].Value = FYHeader;	

					RegionSheet.Name = "SWRO";
					
					SAWorksheet USSheet = xlApp.Worksheets[1].Copy();

					secondSheetfooter();

					USSheet.ShowGridlines = 0;

					USSheet.Cells[2,1].Value = "REGION: NATIONAL TOTAL";

					USSheet.Cells[4,3].Value = FYHeader;	

					USSheet.Name = "US";

					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest,RegionSheet );

					USTotal ( USSheet );					
					
					
				}

				
				// Midwest Region
				if(Convert.ToInt32(locationStr)==-5)
				{
					locationId = Convert.ToInt32(locationStr);	
					
					RegionSheet.Cells[2,1].Value = "REGION: MIDWEST";	

					RegionSheet.Cells[4,3].Value = FYHeader;	

					RegionSheet.Name = "MWRO";
					
					SAWorksheet USSheet = xlApp.Worksheets[1].Copy();

					secondSheetfooter();

					USSheet.ShowGridlines = 0;

					USSheet.Cells[2,1].Value = "REGION: NATIONAL TOTAL";

					USSheet.Cells[4,3].Value = FYHeader;	

					USSheet.Name = "US";

					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest,RegionSheet );

					USTotal ( USSheet );					
					
				}


				// Southeast Region
				if(Convert.ToInt32(locationStr)==-6)
				{
	
					locationId = Convert.ToInt32(locationStr);	
					
					RegionSheet.Cells[2,1].Value = "REGION: SOUTHEAST";	

					RegionSheet.Cells[4,3].Value = FYHeader;	

					RegionSheet.Name = "SERO";
					
					SAWorksheet USSheet = xlApp.Worksheets[1].Copy();

					secondSheetfooter();

					USSheet.ShowGridlines = 0;

					USSheet.Cells[2,1].Value = "REGION: NATIONAL TOTAL";

					USSheet.Cells[4,3].Value = FYHeader;	

					USSheet.Name = "US";

					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest,RegionSheet);

					USTotal ( USSheet );

				}



				// Mid Atlantic Region
				if(Convert.ToInt32(locationStr)==-7)
				{
					locationId = Convert.ToInt32(locationStr);	
					
					
					RegionSheet.Cells[2,1].Value = "REGION: MIDATLANTIC";	

					RegionSheet.Cells[4,3].Value = FYHeader;	

					RegionSheet.Name = "MARO";

					SAWorksheet USSheet = xlApp.Worksheets[1].Copy();

					secondSheetfooter();

					USSheet.ShowGridlines = 0;

					USSheet.Cells[2,1].Value = "REGION: NATIONAL TOTAL";

					USSheet.Cells[4,3].Value = FYHeader;	

					USSheet.Name = "US";
			
					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest,RegionSheet );

					USTotal ( USSheet );

					
				}

				//Northeast Region
				if(Convert.ToInt32(locationStr)==-8)
				{
					locationId = Convert.ToInt32(locationStr);						
					
					RegionSheet.Cells[2,1].Value = "REGION: NORTHEAST";	

					RegionSheet.Cells[4,3].Value = FYHeader;	

					RegionSheet.Name = "NERO";

					SAWorksheet USSheet = xlApp.Worksheets[1].Copy();

					secondSheetfooter();

					USSheet.ShowGridlines = 0;

					USSheet.Cells[4,3].Value = FYHeader;
	
					USSheet.Name = "US";

					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest,RegionSheet );

					USTotal ( USSheet );

				}
			}
				// US
			else
			{
				RegionSheet.Cells[2,1].Value = "REGION: National Total";	

				RegionSheet.Cells[4,3].Value = FYHeader;	

				RegionSheet.Name = "US";
				
				USTotal ( RegionSheet );

				/*
				// NERO Region
				NERO_Region.ShowGridlines = 0;

				NERO_Region.Cells[2,1].Value = "REGION: NORTHEAST";	

				NERO_Region.Cells[4,3].Value = FYHeader;	

				NERO_Region.Name = "NERO";

				sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-8'";
				locationId = -8;
				regionData ( locationId,sqlTest,NERO_Region );
				
				// MARO Region
				MARO_Region.ShowGridlines = 0;

				MARO_Region.Cells[2,1].Value = "REGION: MIDATLANTIC";	

				MARO_Region.Cells[4,3].Value = FYHeader;	

				MARO_Region.Name = "MARO";
				
				string sqlTest_MARO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-7'";
				int locationId_MARO = -7;
				regionData ( locationId_MARO,sqlTest_MARO,MARO_Region );

				//SERO Region
				SERO_Region.ShowGridlines = 0;

				SERO_Region.Cells[2,1].Value = "REGION: SOUTHEAST";	

				SERO_Region.Cells[4,3].Value = FYHeader;	

				SERO_Region.Name = "SERO";

				string sqlTest_SERO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-6'";
				int locationId_SERO = -6;
				regionData ( locationId_SERO,sqlTest_SERO,SERO_Region );
				
				//MWRO Region
				MWRO_Region.ShowGridlines = 0;

				MWRO_Region.Cells[2,1].Value = "REGION: MIDWEST";	

				MWRO_Region.Cells[4,3].Value = FYHeader;	

				MWRO_Region.Name = "MWRO";
				
				string sqlTest_MWRO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-5'";
				int locationId_MWRO = -5;
				regionData ( locationId_MWRO,sqlTest_MWRO,MWRO_Region );

				//SWRO Region
				SWRO_Region.ShowGridlines = 0;

				SWRO_Region.Cells[2,1].Value = "REGION: SOUTHWEST";	

				SWRO_Region.Cells[4,3].Value = FYHeader;	

				SWRO_Region.Name = "SWRO";
				
				string sqlTest_SWRO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-4'";
				int locationId_SWRO = -4;
				regionData ( locationId_SWRO,sqlTest_SWRO,SWRO_Region );

				//MPRO Region
				MPRO_Region.ShowGridlines = 0;

				MPRO_Region.Cells[2,1].Value = "REGION: MOUNTAINPLAINS";	

				MPRO_Region.Cells[4,3].Value = FYHeader;	

				MPRO_Region.Name = "MPRO";
				
				string sqlTest_MPRO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-3'";
				int locationId_MPRO = -3;
				regionData ( locationId_MPRO,sqlTest_MPRO,MPRO_Region );

				//WRO Region
				WRO_Region.ShowGridlines = 0;

				WRO_Region.Cells[2,1].Value = "REGION: WESTERN";	

				WRO_Region.Cells[4,3].Value = FYHeader;	

				WRO_Region.Name = "WRO";
				
				string sqlTest_WRO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = '-2'";
				int locationId_WRO = -2;
				regionData ( locationId_WRO,sqlTest_WRO,WRO_Region );
				*/
				
				
				
				
			
				
			}
		
		//SetFooter();
			RegionSheet.PageSetup.HeaderMargin = 0.25;
			RegionSheet.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Relese.";
			RegionSheet.PageSetup.LeftFooter = FOOTER_LEFT;
			RegionSheet.PageSetup.CenterFooter= FOOTER_CENTER;

		return xlApp;
	}


		//Getting Regions and USTotal
		
		private void USTotal ( SAWorksheet USSheet )
		{
			USSheetDisplay = USSheet;

			// Getting all regions in US
			string sqlUS = "Select RegionId, Name, Shortname from tregion";

			SqlDataReader drRegion = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text,sqlUS);
			
			// Going through region one by one
			while (drRegion.Read())
			{
				string Region_Id = drRegion[0].ToString();
				string Region_Name = drRegion["Name"].ToString();
				string RegionShortName = drRegion[2].ToString();

				sqlBenefitType = "BenefitId = 'FS'";
				
				//sql for each Region Total depending on regionid in US Sheet
				//Added IsSystemEstimate, IsUserEstimate on 17Feb2005
				sqlRegion = "SELECT M.CELLVALUE, CYM.CYMONTH FROM  (SELECT CYMONTH FROM TCYMONTH WHERE " + sqlTime + ")" +
                            "CYM LEFT JOIN(SELECT SUM(CellValue) AS CELLVALUE, cymonth " + "FROM $DB$.dbo.TMeasure060 T where " +  
					        "ElementId = 60001 AND ProgramId = 'FSP.FSPO1.FS' " +
					        "AND " + sqlTime +" AND IsSystemEstimate ='0' AND IsUserEstimate = '0' AND Regionid='$REGIONID$' GROUP BY CYMONTH) M ON CYM.CYMONTH = M.CYMONTH"; 
					
				sqlRegion = sqlRegion.Replace("$DB$", SqlAccess.SqlDB_Analysis);

				sqlRegion = sqlRegion.Replace("$REGIONID$", Region_Id.ToString());

			dataSetRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,sqlRegion);

				USSheetDisplay.Cells[7,1].Value = "FISCAL YEAR" + "\n" + "YEAR/MONTH";
 
				if ( dataSetRegion.Tables[0].Rows.Count!=0)
				{

					USSheetDisplay.Cells[7,USColCount].Value = RegionShortName;
					USSheetDisplay.Cells[7,USColCount].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;

					for ( int i=0; i <dataSetRegion.Tables[0].Rows.Count; i++)
					{
						
						USSheetDisplay.Cells[8+i,USColCount].Value = dataSetRegion.Tables[0].Rows[i][0];
						
						USSheetDisplay.Cells[8+i,1].Value = dataSetRegion.Tables[0].Rows[i][1];
		
					}
				}
				USColCount++;	
					
			} // end of while
			USColCount--;

			
			// Getting Total for all regions
			//Added IsSystemEstimate, IsUserEstimate on 17Feb2005
		/*string AllregionTotal = "SELECT SUM(CellValue) AS CELLVALUE, cymonth " + "FROM $DB$.dbo.TMeasure60 T where " +  
					        "ElementId = 60001 AND ProgramId = 'FSP.FSPO1.FS' " +
					        "AND " + sqlTime +" AND IsSystemEstimate ='0' AND IsUserEstimate = '0' AND Regionid between '-8' and '-1' GROUP BY CYMONTH ORDER BY CYMonth";
		*/	
			// Francis replaced the above query by the following one to fix the logic of TOTAL displayed under Region for CER1502
				
		string AllregionTotal =	"SELECT SUM(CellValue) AS CELLVALUE ,T1.CYMONTH   " +
				" FROM (SELECT CYMONTH FROM TCYMONTH where " + sqlTime + ") T1" +
				" LEFT JOIN (Select * FROM $DB$.dbo.Tmeasure060 where " +
				"ElementId = 60001 AND ProgramId = 'FSP.FSPO1.FS' " +
				" AND IsSystemEstimate ='0' AND IsUserEstimate = '0' AND Regionid between '-8' and '-1') T2 on T1.CYMONTH=T2.CYMONTH GROUP BY T1.CYMONTH order by T1.CYMONTH ";
			/////////////////////////////////////////////////////////////////////////////////////////////////////////////
			AllregionTotal = AllregionTotal.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			dataSetAllregionTotal = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,AllregionTotal);
		
			USSheetDisplay.Cells[7,USColCount].Value = "TOTALS";
			USSheetDisplay.Cells[7,USColCount].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;


			for ( int i=0; i <dataSetAllregionTotal.Tables[0].Rows.Count; i++)
			{

				
				if (i==0)
				{
					if (dataSetAllregionTotal.Tables[0].Rows[i][0] != System.DBNull.Value)
					{
						USSheetDisplay.Cells[8+i,USColCount].Value = dataSetAllregionTotal.Tables[0].Rows[i][0];
					}
				}
				else
				{
					if (dataSetAllregionTotal.Tables[0].Rows[i][0] != System.DBNull.Value && USSheetDisplay.Cells[8+i-1,USColCount].Value != System.DBNull.Value)
					{
						USSheetDisplay.Cells[8+i,USColCount].Value = Convert.ToInt64(dataSetAllregionTotal.Tables[0].Rows[i][0])+ Convert.ToInt64(USSheetDisplay.Cells[8+i-1,USColCount].Value);			
					}
					else 
					{
						USSheetDisplay.Cells[8+i,USColCount].Value = USSheetDisplay.Cells[8+i-1,USColCount].Value;
					}
				}

			}

			clearUsedRows ( USColCount, USSheetDisplay);

			


		} // end of USTotal


		//Getting data for States in Region

		private void regionData ( int locId,string QueryString, SAWorksheet RegionSheet)
		{
			RegionSheetDisplay = RegionSheet;

			regionQuery = QueryString;

			SqlDataReader drState = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text,regionQuery);
			
			RegionSheetDisplay.Cells[7,counter].Value = "FISCAL YEAR" + "\n" + "YEAR/MONTH"; 

			while (drState.Read())
			{
				string StateId = drState[0].ToString();
				string StateName = drState["Name"].ToString();
				string StateShortName = drState["Shortname"].ToString();
						
				
				sqlBenefitType = "BenefitId = 'FS'"; 	
						
				sqlState = "select distinct APFW.ProgramId,P.Description " +
					"FROM TAgency_Program_FormWhen APFW,TAgency A, " +
					"TProgram P,TState S, TCYMonth CYM " +
					"WHERE APFW.AgencyId=A.AgencyId " +
					"AND APFW.ProgramId=P.ProgramId " +
					"AND P." + sqlBenefitType + "" +
					"AND A.StateId= " + StateId + "" +
					" AND APFW.FormId in( '388','46') " +
					"AND APFW.ProgramId <> 'FSP.46' " +
					"AND (APFW.cymonthstart <=  '$CYMONTHEND$' and APFW.cymonthend >= '$CYMONTHSTART$')";
				sqlState = sqlState.Replace("$CYMONTHEND$", CYMonthEnd.ToString());
				sqlState = sqlState.Replace("$CYMONTHSTART$", CYMonthStart.ToString());

				DataSet dataSR_1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlState);

				string ProgramId;
				
				//Populating cymonth col in sheet
				string populateCYMONTH = "SELECT CYMONTH FROM TCYMONTH where CYMONTH BETWEEN '" +CYMonthStart+ "' AND ' " + CYMonthEnd+"'";
				DataSet dspopulateCYMONTH = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, populateCYMONTH);
				for ( int cym = 0; cym < dspopulateCYMONTH.Tables[0].Rows.Count; cym++)
				{
					RegionSheetDisplay.Cells[8+cym,1].Value = dspopulateCYMONTH.Tables[0].Rows[cym][0];

				}
																					 


				//If program exist for particular state in that region
				if (dataSR_1.Tables[0].Rows.Count != 0)
				{
							
					ProgramId = dataSR_1.Tables[0].Rows[0][0].ToString();
					//Added IsSystemEstimate, IsUserEstimate on 17Feb2005
					string sqlSR_1 = "SELECT M.CELLVALUE, CYM.CYMONTH, ISNULL(M.CELLVALUE, 0) AS FORSUBTOTAL " +
						"FROM  (SELECT CYMONTH FROM TCYMONTH WHERE " + sqlTime + ") " +
						"CYM LEFT JOIN (SELECT CellValue, cymonth FROM $DB$.dbo.Tmeasure060 where " +
						"ElementId = 60001 AND ProgramId = 'FSP.FSPO1.FS' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' " +
						"AND " + sqlTime +" AND stateid = '$STATEID$' ) M ON CYM.CYMONTH = M.CYMONTH order by CYM.CYMONTH";
					sqlSR_1 = sqlSR_1.Replace("$DB$", SqlAccess.SqlDB_Analysis);		 
					sqlSR_1 = sqlSR_1.Replace("$STATEID$", StateId.ToString());
										

					datasqlSR_1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSR_1);
					counter++;
					col++;
					RegionSheetDisplay.Cells[7,col].Value = StateShortName;
					RegionSheetDisplay.Cells[7,col].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;

					for ( int i=0; i <datasqlSR_1.Tables[0].Rows.Count; i++)
					{
						RegionSheetDisplay.Cells[8+i,col].Value = datasqlSR_1.Tables[0].Rows[i][0];
						//RegionSheetDisplay.Cells[8+i,1].Value = datasqlSR_1.Tables[0].Rows[i][1];
						//SheetOne.Cells[8+i,1].Value = dataSRcymonth.Tables[0].Rows[i][0];
									
					}						

				}						
			}
			counter++;
			

			RegionSheetDisplay.Cells[7,counter].Value = "TOTALS";
			RegionSheetDisplay.Cells[7,counter].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;

			// sql for column "TOTAL" in Region sheet
			sqlTotal =	"SELECT SUM(CellValue) AS CELLVALUE ,T1.CYMONTH   " +
						" FROM (SELECT CYMONTH FROM TCYMONTH where " + sqlTime + ") T1" +
						" LEFT JOIN (Select * FROM $DB$.dbo.Tmeasure060 where " +
				"ElementId = 60001 AND ProgramId = 'FSP.FSPO1.FS' " +
				" AND IsSystemEstimate ='0' AND IsUserEstimate = '0' AND regionid = '$REGIONID$') T2 on T1.CYMONTH=T2.CYMONTH GROUP BY T1.CYMONTH order by T1.CYMONTH ";
			sqlTotal = sqlTotal.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sqlTotal = sqlTotal.Replace("$REGIONID$", locId.ToString());

			Total = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlTotal);

			for ( int i=0; i <Total.Tables[0].Rows.Count; i++)
			{
				//Francis commented the following lines to fix the logic of TOTAL displayed under Region for CER1502

				//RegionSheetDisplay.Cells[8+i,counter].Value = Total.Tables[0].Rows[i][0];

				// Francis replaced the above line by the following ones to fix the logic of TOTAL displayed under Region for CER1502
				if (i==0)
				{
					if (Total.Tables[0].Rows[i][0] != System.DBNull.Value)
					{
						RegionSheetDisplay.Cells[8+i,counter].Value = Total.Tables[0].Rows[i][0];
					}
				}
				else
				{
					//if (Total.Tables[0].Rows[i][0] != System.DBNull.Value && RegionSheetDisplay.Cells[8+i-1,counter].Value != "")
					if (Total.Tables[0].Rows[i][0] != System.DBNull.Value)
					{
						RegionSheetDisplay.Cells[8+i,counter].Value = Convert.ToInt64(Total.Tables[0].Rows[i][0])+ Convert.ToInt64(RegionSheetDisplay.Cells[8+i-1,counter].Value);			
					}
					else 
					{
						RegionSheetDisplay.Cells[8+i,counter].Value = RegionSheetDisplay.Cells[8+i-1,counter].Value;
					}
				}

			}
			
		
			clearUsedRows ( counter, RegionSheetDisplay );			

			counter = 1;
			col = 1;

		}// closing regionData Function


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
			xlApp.Worksheets[2].PageSetup.HeaderMargin = 0.25;
			xlApp.Worksheets[2].PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Relese.";
			xlApp.Worksheets[2].PageSetup.LeftFooter = FOOTER_LEFT;
			xlApp.Worksheets[2].PageSetup.CenterFooter = FOOTER_CENTER;
			//xlApp.Worksheets[2].PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");				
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
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}
	}
}