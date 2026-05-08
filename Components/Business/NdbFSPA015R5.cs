using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Collections;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbFSPA015R5 : NdbReport 
	{
		int DataColumnNumber = 6;
		string timeList;
		protected string[] timeArray;
		private string sqlTime, sqlLocation;
		//static int counter=0;
		string regionQuery;
//		string sqlState;
//		string sqlMain;
		
		string  cymonthJuly;


		DataSet dsAgency;
		//DataSet dsNonCoupon;
		
		string CYMonthStart,CYMonthEnd;

//		string SheetName;
		string year;
		
		//Variables used in this program
		string sqlforNonCouponSheet; 
		string sqlforCouponSheet; 
		string StateId;	
		int [] couponTotal = new int[36];
		int [] couponStateTotal = new int[36];
		int [] couponRegionTotal = new int[36];
		double [] coupon_US_Total = new double[36];
		string monthbymonth = ""; 
		int checkingtrack = 0;		
		SAWorksheet sheet;

		
		int locationId;
		int clearRow;
//		int col388a = 3;
//		int col101 = 5; 	
		int worksheetCount;
//		int pos;

		string FYHeader = "";

		public NdbFSPA015R5() 
		{
			//this.ReportName = "SC12";
			this.ReportName = "FSPA015R5";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{

			string sqlHeaderLoc, Region;//, State;
			string sqlTest;
			int MonthCount = 12;			
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			string projectStr = this.ProjectIn;		
			
			int reportYear = Convert.ToInt32(timeStr.Substring(0,4));

			int Fyear = 0;

			cymonthJuly = (reportYear) + "07";

			year = Convert.ToString(reportYear);

			CYMonthStart = (reportYear-1) + "10";	
			
			CYMonthEnd = timeStr;
			if(timeStr.Length ==4 )
			{
				string cutoff = lookup.GetReportCutOffTime("FSPA015R5", NdbConstant.DB_ANALYSIS).ToString();
				int cutoffYear = Convert.ToInt32(cutoff.Substring(0,4));
				int cutoffMonth = Convert.ToInt32(cutoff.Substring(4));
				string[] monthAbrv = new string[] {"JAN","FEB","MAR","APR","MAY","JUN","JUL","AUG","SEP","OCT","NOV","DEC",};
				int cutoffFY = cutoffYear;
				if (cutoffMonth >= 10) 
					cutoffFY++;
				CYMonthEnd = reportYear.ToString() + "09";
				MonthCount = 12;
				if(reportYear == cutoffFY)
					FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU " + monthAbrv[cutoffMonth-1] +" " + cutoffYear.ToString();
				else 
					FYHeader = "FISCAL YEAR " + reportYear.ToString() + " THRU SEP " + reportYear.ToString();
			}
			else if (timeStr.Length == 6 )
			{
				if (Convert.ToInt32(timeStr.Substring(4,2)) > 9)
				{
					reportYear = Convert.ToInt32(timeStr.Substring(0,4));
					CYMonthStart = reportYear.ToString() + "10";
					Fyear = reportYear+1;
				}
				else
				{
					reportYear = Convert.ToInt32(timeStr.Substring(0,4));
					CYMonthStart = Convert.ToString(reportYear-1) + "10";
					Fyear = reportYear;
				}				


				CYMonthEnd = timeStr;
				MonthCount = 3 + Convert.ToInt32(timeStr.Substring(4,2));
				string MonthAbbr = GetMonthAbbreviation(timeStr.Substring(4,2)).ToUpper();
				FYHeader = "FISCAL YEAR " + Fyear.ToString() + " THRU " + MonthAbbr +" "+ reportYear.ToString();
			}		

			sqlTime = "CYMONTH BETWEEN '" + CYMonthStart + "' AND '" +
				CYMonthEnd + "'";
			
			for ( int monthGroup = Convert.ToInt32(CYMonthStart); monthGroup <= Convert.ToInt32(CYMonthEnd); monthGroup++)
			{
				monthbymonth = monthbymonth + monthGroup + ",";
				if ( (monthGroup % 100) ==12 )
				{
					monthGroup = monthGroup + 88;
				}
			}


			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA015R5.xlsx",false);

			/*
			 * SQL for FNS-388 Estimated Issuance columns
			 */
			string locationStr = this.LocationIn.Split(new Char[]{','})[0];

            
			if ( locationStr == "X")
			{	
				checkingtrack++; 
				string sqlforNERO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = -8";
				regionData ( -8 ,sqlforNERO );
				string sqlforMARO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = -7";
				regionData( -7,sqlforMARO );
				string sqlforSERO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = -6";
				regionData( -6, sqlforSERO );
				string sqlforMWRO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = -5";
				regionData( -5, sqlforMWRO );
				string sqlforSWRO ="SELECT StateId, Name, Shortname FROM TState WHERE RegionId = -4";
				regionData( -4, sqlforSWRO );
				string sqlforMPRO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = -3";
				regionData( -3, sqlforMPRO);
				string sqlforWRO = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = -2";
				regionData ( -2, sqlforWRO );	
		
				if ( checkingtrack > 0)
				{
					USOnly();
					checkingtrack = 0;
				}

			}
			else if ( Convert.ToInt32(locationStr) > 0 && Convert.ToInt32(locationStr) < 80 )
			{
				DataSet dsAgenciesfor_State = GetAgencyIdforStateOnly ( locationStr );

				for ( int i=0; i<dsAgenciesfor_State.Tables[0].Rows.Count; i++)
				{
					checkAgenciesforsheetdisplay(dsAgenciesfor_State.Tables[0].Rows[i][0].ToString(), dsAgenciesfor_State,i+1);
				}
               

			}
				//for states included inside DOD
			else if ( Convert.ToInt32(locationStr) > 79 && Convert.ToInt32(locationStr) <100 )
			{
				
				worksheetCount++;
				sheet = createOneSheet();
				
				// Clearing sheet first before displaying message
				for ( int rowClear = 6; rowClear<250; rowClear++)
				{
					for ( int colClear = 1; colClear<10; colClear++)
					{
						sheet.Cells[rowClear,colClear].Value = "";
						//sheet.Cells[rowClear,colClear].Format.set_BorderLineStyle(SACellBorderIndex.sabpOutline, SABorderLineStyle.sadgNone);
					}
				}

				sheet.Cells[4,2].Value = FYHeader;
				sheet.Cells[9,2].Value = "NO DATA FOR THE SELECTION CRITERIA";
				sheet.Cells[9,2].Format.Font.Bold = 1;
				sheet.Cells[2,1].Value = "REGION: Dept. of Defense";
				string DOD_State = " Select Name from TState where StateId=" + Convert.ToInt32(locationStr);
				DataSet dsforDOD_State = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, DOD_State);
				sheet.Cells[3,1].Value = "STATE: " + dsforDOD_State.Tables[0].Rows[0][0];

			}
			else if (Convert.ToInt64(locationStr) > 100)
			{
				string checkifagencyisactive = "Select * from tagency_program_formwhen where agencyid='" + locationStr +  
					"' AND ProgramId like 'FSP.%' AND cymonthstart <= '" + CYMonthEnd + "' and cymonthend >= '" + CYMonthStart + "'"; 
				
				//DataSet to determine the programIds participating 
				DataSet dsforcheckifagencyisactive = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, checkifagencyisactive);

				if ( dsforcheckifagencyisactive.Tables[0].Rows.Count !=0)
				{

					DataSet dsrowsforCoupNonCoupOpNonCoupDe = rowsforCoupNonCoupOpNonCoupDe(locationStr);

					if ( dsrowsforCoupNonCoupOpNonCoupDe.Tables[0].Rows.Count == 0)
					{
						USOnly();
					}
					else
					{
						checkAgenciesforsheetdisplay(locationStr, dsrowsforCoupNonCoupOpNonCoupDe,1);
                        
					}
				}
				else
				{
					//Clear sheet first in case agency is not active
					worksheetCount++;
					sheet = createOneSheet();
					for ( int rowClear = 6; rowClear<250; rowClear++)
					{
						for ( int colClear = 1; colClear<10; colClear++)
						{
							sheet.Cells[rowClear,colClear].Value = "";
							sheet.Cells[rowClear,colClear].Format.set_BorderLineStyle(SACellBorderIndex.sabpOutline, SABorderLineStyle.sadgNone);
						}
					}
					
					sheet.Cells[8,2].Value = "STATE AGENCY " + locationStr.Substring(0,2)+"-"+locationStr.Substring(2,3)+"-"+locationStr.Substring(5,2) + " INACTIVE";
					sheet.Cells[8,2].Format.Font.Bold = 1;
					string stateFromAgency = locationStr.Substring(0,2);
					string sqlfor_RegionDisplay = "Select R.Name,S.Name, S.Shortname from tregion R,tstate S " +
						"where R.Regionid = S.Regionid and S.stateid =" +  stateFromAgency;
					DataSet dsforsqlfor_RegionDisplay = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlfor_RegionDisplay); 

					sheet.Cells[2,1].Value = "REGION: " + dsforsqlfor_RegionDisplay.Tables[0].Rows[0][0];
					sheet.Cells[3,1].Value = "STATE: " + dsforsqlfor_RegionDisplay.Tables[0].Rows[0][1];
					//sheet.Cells[4,1].Format.Number = "00-000-00";
					sheet.Cells[5,1].Value = "RECONCILIATION POINT: " + locationStr.Substring(0,2)+"-"+locationStr.Substring(2,3)+"-"+locationStr.Substring(5,2);
						//+"-"+locationStr.Substring(2,4)+"-"+locationStr.Substring(5,6);
					sheet.Name = dsforsqlfor_RegionDisplay.Tables[0].Rows[0][2] + " ("  + locationStr.Substring(0,2)+"-"+locationStr.Substring(2,3)+"-"+locationStr.Substring(5,2) + ")";
				}// end of else
			}
				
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
					sheet = createOneSheet();
					// Clearing sheet first before displaying message
					for ( int rowClear = 6; rowClear<250; rowClear++)
					{
						for ( int colClear = 1; colClear<10; colClear++)
						{
							sheet.Cells[rowClear,colClear].Value = "";
							sheet.Cells[rowClear,colClear].Format.set_BorderLineStyle(SACellBorderIndex.sabpOutline, SABorderLineStyle.sadgNone);
						}
					}

					sheet.Cells[4,2].Value = FYHeader;
					sheet.Cells[9,3].Value = "NO DATA FOR THE SELECTION CRITERIA";
					sheet.Cells[9,3].Format.Font.Bold = 1;
					sheet.Cells[2,1].Value = "REGION: Dept. of Defense";
					sheet.Name = "DOD";
				}
				
				// Western Region
				if(Convert.ToInt32(locationStr)==-2)
				{
					locationId = Convert.ToInt32(locationStr);						

					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest );
					
				}

			
				//Mountain Plains

				if(Convert.ToInt32(locationStr)==-3)
				{	
					locationId = Convert.ToInt32(locationStr);	


					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest );									

				}

				
	
				// Southwest Region
				if(Convert.ToInt32(locationStr)==-4)
				{
					locationId = Convert.ToInt32(locationStr);						

					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest );										
					
					
				}

				
				// Midwest Region
				if(Convert.ToInt32(locationStr)==-5)
				{
					locationId = Convert.ToInt32(locationStr);					

					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest );			
					
				}


				// Southeast Region
				if(Convert.ToInt32(locationStr)==-6)
				{
	
					locationId = Convert.ToInt32(locationStr);
					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);
					regionData ( locationId,sqlTest);
				}



				// Mid Atlantic Region
				if(Convert.ToInt32(locationStr)==-7)
				{
					locationId = Convert.ToInt32(locationStr);						
			
					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr);

					regionData ( locationId,sqlTest);

					//RegionNationalDisplay( locationId );					
				}

				//Northeast Region
				if(Convert.ToInt32(locationStr)==-8)
				{
					locationId = Convert.ToInt32(locationStr);						
					

					sqlTest = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + Convert.ToInt32(locationStr) + " order by stateId";

					regionData ( locationId,sqlTest );

					//RegionNationalDisplay( locationId );


				}
			}
				// US
			else
			{
				USOnly ( );
			}
				
		//SetFooter();
            if (worksheetCount < 1)
            {
                worksheetCount++;
                sheet = createOneSheet();
            }
			sheet.PageSetup.HeaderMargin = 0.25;
			sheet.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Relese.";
			sheet.PageSetup.LeftFooter = FOOTER_LEFT;
			sheet.PageSetup.CenterFooter= FOOTER_CENTER;
		//SoftArtisans.ExcelWriter.SACells cells = xlApp.Worksheets[tabIndex].Cells;
		//cells[3,1].Value = getElementDescription(this.ElementList.ToUpper());
		//formatDecimalElements();
		return xlApp;
	}

		

		private void checkAgenciesforsheetdisplay (string AgencyPassed, DataSet DatasetPassed,int index)
		{

			string sqlSumCouponAgencyOnly= "Select ISNULL(sum(cellValue),0) " +
				"from $DB$.dbo.tmeasure032 " +
				"where agencyid = '" + AgencyPassed + 
				"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and programid in ('FSP.FSPO1.FS','FSP.SSID1.FS','FSP.SSIO1.FS','FSP.WRID1.FS') " +
				"and elementid in ('32015','32016', '32017', '32018', '32019', '32020','32099','32100', " +
				"'32101','32102','32103','32104','32105','32106','32107','32108','32109', " +
				"'32110') " +
				"and cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd + "'" ;

		sqlSumCouponAgencyOnly = sqlSumCouponAgencyOnly.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			DataSet dsforsqlSumCouponAgencyOnly;

			dsforsqlSumCouponAgencyOnly = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSumCouponAgencyOnly);

			string sqlSumNonCouponOpAgencyOnly ="Select ISNULL(sum(cellValue),0) " +
				"from $DB$.dbo.tmeasure032 " +
				"where agencyid= '" + AgencyPassed +
				"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and programid in ('FSP.FPKO1.FP','FSP.EBTO1.EB','FSP.PCOO1.CA','FSP.SSIO1.CA') " +
				"and elementid in  ('32020','32104','32110') " +
				"and cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd + "'";

			sqlSumNonCouponOpAgencyOnly = sqlSumNonCouponOpAgencyOnly.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			DataSet dsforsqlSumNonCouponOpAgencyOnly;

			dsforsqlSumNonCouponOpAgencyOnly = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSumNonCouponOpAgencyOnly);

			string sqlSumNonCouponDeAgencyOnly ="Select ISNULL(sum(cellValue),0) " +
				"from $DB$.dbo.tmeasure032 " +
				"where agencyid = '" + AgencyPassed +
				"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and programid in ('FSP.PCOD1.CA','FSP.SSID1.CA','FSP.WRID1.CA','FSP.WRID2.CA') " +
				"and elementid in ('32020','32104','32110') " +
				"and cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd + "'";

			sqlSumNonCouponDeAgencyOnly = sqlSumNonCouponDeAgencyOnly.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			DataSet dsforsqlSumNonCouponDeAgencyOnly;

			dsforsqlSumNonCouponDeAgencyOnly = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSumNonCouponDeAgencyOnly);

			string getting_state = AgencyPassed.Substring(0,2);
			int Cou_RegionAgencyOnly =0;
			int NonCouOp_RegionAgencyOnly=0;
			int NonCouDe_RegionAgencyOnly=0;

			int coupStateTotalDisplayAgencyOnly = 0;
			int NoncoupStateTotalDisplayAgencyOnly = 0;
			int NoncoupDeStateOnlyDisplayAgencyOnly=0;
			int NoncoupDeStateTotalDisplayAgencyOnly=0;


			//110
			if ( Convert.ToInt32(DatasetPassed.Tables[0].Rows[0][1]) > 0 && Convert.ToInt32(DatasetPassed.Tables[0].Rows[0][2]) > 0 &&  DatasetPassed.Tables[0].Rows[0][3].ToString() =="0" )
			{
				if ( Convert.ToDouble(dsforsqlSumCouponAgencyOnly.Tables[0].Rows[0][0]) != 0 && Convert.ToDouble(dsforsqlSumNonCouponOpAgencyOnly.Tables[0].Rows[0][0]) != 0 )
				{
					Cou_RegionAgencyOnly++;
					NonCouOp_RegionAgencyOnly++;

					coupStateTotalDisplayAgencyOnly++;
					NoncoupStateTotalDisplayAgencyOnly++;

					CouponSqlFunction ( AgencyPassed, getting_state);
					NonCouponOpSqlFunction( AgencyPassed,getting_state );
				}
				if( Convert.ToDouble(dsforsqlSumCouponAgencyOnly.Tables[0].Rows[0][0]) != 0  && Convert.ToDouble(dsforsqlSumNonCouponOpAgencyOnly.Tables[0].Rows[0][0]) == 0 )
				{
					Cou_RegionAgencyOnly++;

					coupStateTotalDisplayAgencyOnly++;
					CouponSqlFunction ( AgencyPassed,getting_state );
				}
				if (Convert.ToDouble(dsforsqlSumCouponAgencyOnly.Tables[0].Rows[0][0]) == 0 && Convert.ToDouble(dsforsqlSumNonCouponOpAgencyOnly.Tables[0].Rows[0][0]) != 0 )
				{
					Cou_RegionAgencyOnly++;
					NonCouOp_RegionAgencyOnly++;

					coupStateTotalDisplayAgencyOnly++;
					NoncoupStateTotalDisplayAgencyOnly++;
					CouponSqlFunction ( AgencyPassed, getting_state );
					NonCouponOpSqlFunction( AgencyPassed,getting_state );

				}											
					

			}
			//010
			if ( DatasetPassed.Tables[0].Rows[0][1].ToString() =="0" && Convert.ToInt32(DatasetPassed.Tables[0].Rows[0][2]) > 0 &&  DatasetPassed.Tables[0].Rows[0][3].ToString() =="0" )
			{
//				if ( Convert.ToInt32(dsforsqlSumNonCouponOpAgencyOnly.Tables[0].Rows[0][0]) != 0 )
				if ( Convert.ToInt64(dsforsqlSumNonCouponOpAgencyOnly.Tables[0].Rows[0][0]) != 0 )
				{

					Cou_RegionAgencyOnly++;
					NonCouOp_RegionAgencyOnly++;

					coupStateTotalDisplayAgencyOnly++;
					NoncoupStateTotalDisplayAgencyOnly++;
					CouponSqlFunction ( AgencyPassed,getting_state );
					NonCouponOpSqlFunction( AgencyPassed,getting_state );
				}
			}

			//001
			if ( DatasetPassed.Tables[0].Rows[0][1].ToString() =="0"  && DatasetPassed.Tables[0].Rows[0][2].ToString() =="0" && Convert.ToInt32(DatasetPassed.Tables[0].Rows[0][3]) > 0 )
			{
//				if ( Convert.ToInt32(dsforsqlSumNonCouponDeAgencyOnly.Tables[0].Rows[0][0]) != 0)
				if ( Convert.ToInt64(dsforsqlSumNonCouponDeAgencyOnly.Tables[0].Rows[0][0]) != 0)
				{
					Cou_RegionAgencyOnly++;
							
					NonCouDe_RegionAgencyOnly++;


					coupStateTotalDisplayAgencyOnly++;
					//NoncoupStateTotalDisplay++;
					NoncoupDeStateTotalDisplayAgencyOnly++;
					NoncoupDeStateOnlyDisplayAgencyOnly++;
					CouponSqlFunction ( AgencyPassed,getting_state );
					NonCouponDeSqlFunction ( AgencyPassed, getting_state );
				}
			}

			//111
			if ( Convert.ToInt32(DatasetPassed.Tables[0].Rows[0][1]) > 0 && Convert.ToInt32(DatasetPassed.Tables[0].Rows[0][2]) > 0 && Convert.ToInt32(DatasetPassed.Tables[0].Rows[0][3]) > 0)
			{
				if ( Convert.ToInt32(dsforsqlSumCouponAgencyOnly.Tables[0].Rows[0][0]) != 0 || Convert.ToInt32(dsforsqlSumNonCouponOpAgencyOnly.Tables[0].Rows[0][0]) != 0 )
				{
					Cou_RegionAgencyOnly++;
					NonCouOp_RegionAgencyOnly++;
					NonCouDe_RegionAgencyOnly++;

					coupStateTotalDisplayAgencyOnly++;
					NoncoupStateTotalDisplayAgencyOnly++;
					NoncoupDeStateTotalDisplayAgencyOnly++;
					NoncoupDeStateOnlyDisplayAgencyOnly++;

					CouponSqlFunction ( AgencyPassed,getting_state );
					NonCouponOpSqlFunction ( AgencyPassed,getting_state );
					NonCouponDeSqlFunction ( AgencyPassed, getting_state );
				}
						
			}

			//100
			if (DatasetPassed.Tables[0].Rows[0][1].ToString() == "1" && DatasetPassed.Tables[0].Rows[0][2].ToString() == "0" && DatasetPassed.Tables[0].Rows[0][3].ToString() == "0")
			{

				Cou_RegionAgencyOnly++;

				coupStateTotalDisplayAgencyOnly++;
				CouponSqlFunction ( AgencyPassed,getting_state ) ;
			}

			//101
			if( Convert.ToInt32(DatasetPassed.Tables[0].Rows[0][1]) > 0 && DatasetPassed.Tables[0].Rows[0][2].ToString() == "0"  && Convert.ToInt32(DatasetPassed.Tables[0].Rows[0][3]) > 0)
			{
				if ( Convert.ToInt32(dsforsqlSumCouponAgencyOnly.Tables[0].Rows[0][0]) != 0 && Convert.ToInt32(dsforsqlSumNonCouponDeAgencyOnly.Tables[0].Rows[0][0]) != 0)
				{

					Cou_RegionAgencyOnly++;
					NonCouDe_RegionAgencyOnly++;

					coupStateTotalDisplayAgencyOnly++;
					NoncoupDeStateTotalDisplayAgencyOnly++;
					NoncoupDeStateOnlyDisplayAgencyOnly++;
					CouponSqlFunction ( AgencyPassed,getting_state );
					NonCouponDeSqlFunction ( AgencyPassed, getting_state );
				}
				// to be tested as I think demo should also be included even if sum demo is zero
				if ( Convert.ToInt32(dsforsqlSumCouponAgencyOnly.Tables[0].Rows[0][0]) != 0 && Convert.ToInt32(dsforsqlSumNonCouponDeAgencyOnly.Tables[0].Rows[0][0]) == 0)
				{
					Cou_RegionAgencyOnly++;
					NonCouDe_RegionAgencyOnly++;

					coupStateTotalDisplayAgencyOnly++;
					NoncoupDeStateOnlyDisplayAgencyOnly++;
					CouponSqlFunction ( AgencyPassed,getting_state );
					NonCouponDeSqlFunction ( AgencyPassed,getting_state );
				}
				if ( Convert.ToInt32(dsforsqlSumCouponAgencyOnly.Tables[0].Rows[0][0]) == 0 && Convert.ToInt32(dsforsqlSumNonCouponDeAgencyOnly.Tables[0].Rows[0][0]) != 0)
				{
					Cou_RegionAgencyOnly++;
					NonCouDe_RegionAgencyOnly++;


					coupStateTotalDisplayAgencyOnly++;
					NoncoupDeStateTotalDisplayAgencyOnly++;
					NoncoupDeStateOnlyDisplayAgencyOnly++;
					CouponSqlFunction ( AgencyPassed,getting_state );
					NonCouponDeSqlFunction ( AgencyPassed, getting_state );
				}

			}

			//011
			if ( DatasetPassed.Tables[0].Rows[0][1].ToString() =="0" && Convert.ToInt32(DatasetPassed.Tables[0].Rows[0][2]) > 0 && Convert.ToInt32(DatasetPassed.Tables[0].Rows[0][3]) > 0)
			{
				if ( Convert.ToInt64(dsforsqlSumNonCouponOpAgencyOnly.Tables[0].Rows[0][0]) != 0 && Convert.ToInt64(dsforsqlSumNonCouponDeAgencyOnly.Tables[0].Rows[0][0]) != 0)
				{
					Cou_RegionAgencyOnly++;
					NonCouOp_RegionAgencyOnly++;
					NonCouDe_RegionAgencyOnly++;



					// Display Coupon/NonCoupOp/NonCouponDe
					coupStateTotalDisplayAgencyOnly++;
					NoncoupStateTotalDisplayAgencyOnly++;
					NoncoupDeStateTotalDisplayAgencyOnly++;
					NoncoupDeStateOnlyDisplayAgencyOnly++;

					CouponSqlFunction ( AgencyPassed,getting_state );
					NonCouponOpSqlFunction ( AgencyPassed,getting_state );
					NonCouponDeSqlFunction ( AgencyPassed, getting_state );

				}
				if (  Convert.ToInt64(dsforsqlSumNonCouponOpAgencyOnly.Tables[0].Rows[0][0]) == 0 && Convert.ToInt64(dsforsqlSumNonCouponDeAgencyOnly.Tables[0].Rows[0][0]) != 0)
				{
					Cou_RegionAgencyOnly++;
					NonCouOp_RegionAgencyOnly++;
					NonCouDe_RegionAgencyOnly++;
							



					//Display Coupon/NonCouponOp/NonCouponDe
					coupStateTotalDisplayAgencyOnly++;
					NoncoupStateTotalDisplayAgencyOnly++;
					NoncoupDeStateTotalDisplayAgencyOnly++;
					NoncoupDeStateOnlyDisplayAgencyOnly++;
					CouponSqlFunction ( AgencyPassed,getting_state );
					NonCouponOpSqlFunction ( AgencyPassed,getting_state );
					NonCouponDeSqlFunction (AgencyPassed, getting_state );
				}
				if (  Convert.ToInt64(dsforsqlSumNonCouponOpAgencyOnly.Tables[0].Rows[0][0]) != 0 && Convert.ToInt64(dsforsqlSumNonCouponDeAgencyOnly.Tables[0].Rows[0][0]) == 0)
				{

					Cou_RegionAgencyOnly++;
					NonCouOp_RegionAgencyOnly++;
					NonCouDe_RegionAgencyOnly++;

					//Display Coupon/NonCouponOp/NonCouponDe
					coupStateTotalDisplayAgencyOnly++;
					NoncoupStateTotalDisplayAgencyOnly++;
					NoncoupDeStateTotalDisplayAgencyOnly++;
					NoncoupDeStateOnlyDisplayAgencyOnly++;
					CouponSqlFunction ( AgencyPassed,getting_state );
					NonCouponOpSqlFunction ( AgencyPassed,getting_state );
					NonCouponDeSqlFunction ( AgencyPassed,getting_state );

				}


			}

            /*
             * until the last agencid,we will calculate the state total
             */

			// State Coupon Total
            if (index == DatasetPassed.Tables[0].Rows.Count)
            {
                if (coupStateTotalDisplayAgencyOnly > 0)
                {
                    BindCoupStateTotal(getting_state);
                }
                if (NoncoupStateTotalDisplayAgencyOnly > 0)
                {
                    BindNonCoupStateTotal(getting_state, couponStateTotal);
                }
                if (NoncoupDeStateOnlyDisplayAgencyOnly > 0)
                {
                    BindNonCoupDemoStateTotal(getting_state);
                    NoncoupDeStateOnlyDisplayAgencyOnly = 0;
                }

                string sqlgettingregionid = "Select regionid from tstate where stateid = " + Convert.ToInt32(getting_state);
                DataSet dsforsqlgettingregionid = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlgettingregionid);

                // Displaying CouponTotal for Region
                if (Cou_RegionAgencyOnly > 0)
                {
                    BindCoupRegionTotal(Convert.ToInt32(dsforsqlgettingregionid.Tables[0].Rows[0][0]));
                    coupStateTotalDisplayAgencyOnly = 0;
                }
                // Displaying CouponTotal Operational for Region
                if (NonCouOp_RegionAgencyOnly > 0)
                {
                    BindNonCoupRegionTotal(Convert.ToInt32(dsforsqlgettingregionid.Tables[0].Rows[0][0]), couponRegionTotal);
                    NoncoupStateTotalDisplayAgencyOnly = 0;
                }
                // Displaying CouponTotal Demo for Region
                if (NonCouDe_RegionAgencyOnly > 0)
                {
                    BindNonCoupDemoRegionTotal(Convert.ToInt32(dsforsqlgettingregionid.Tables[0].Rows[0][0]));
                    NoncoupDeStateTotalDisplayAgencyOnly = 0;
                }
                USOnly();
            }
		}



		//Getting data for States in Region
		private void regionData ( int locId,string QueryString )
		{
			//RegionSheetDisplay = RegionSheet;

			regionQuery = QueryString;

			//SqlDataReader drState = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text,regionQuery);
			DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text,regionQuery);

			
			//RegionSheetDisplay.Cells[7,counter].Value = "FY"; 

			string sqlRegion = "Select name,shortname from tregion where regionId = " + locId;

			DataSet datasqlRegion= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlRegion);

			int coupStateTotalDisplay = 0;
			int NoncoupStateTotalDisplay = 0;
			int NoncoupDeStateTotalDisplay = 0;
			int NoncoupDeStateOnlyDisplay = 0; //Variable to determine display of demo sheet for one state at one time.

			int Cou_Region =0;
			int NonCouOp_Region=0;
			int NonCouDe_Region=0;
			
			
			
			// Reading State by State from Region
			//while (drState.Read())
			for (int xyz=0; xyz<dsState.Tables[0].Rows.Count; xyz++)
			{		

				
				StateId = dsState.Tables[0].Rows[xyz][0].ToString();
				
				//string StateName = dsState.Tables[0].Rows[xyz][1].ToString();
				string StateShortName = dsState.Tables[0].Rows[xyz][2].ToString();				
				
				
			

				if ( Convert.ToInt32(StateId) < 10 )
				{
					StateId = "0" + StateId;
				}							

				// Calling Agencies for State
				dsAgency = GetAgencyIdforState ( StateId );
			if ( dsAgency.Tables[0].Rows.Count > 0 )

			{

				for ( int i=0; i<dsAgency.Tables[0].Rows.Count; i++)
				{
							
			
					for ( int trackarray = 0; trackarray<36; trackarray++ )
					{
						couponTotal[trackarray] = 0; // for IndividualStateNonCoupon
						couponStateTotal[trackarray] = 0; //for TotalStateNonCoupon
						couponRegionTotal[trackarray]= 0; //for TotalRegionNonCoupon
					}
					string sqlSumCoupon= "Select ISNULL(sum(cellValue),0) " +
						"from $DB$.dbo.tmeasure032 " +
						"where agencyid = '" +  dsAgency.Tables[0].Rows[i][1] + 
						"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and programid in ('FSP.FSPO1.FS','FSP.SSID1.FS','FSP.SSIO1.FS','FSP.WRID1.FS') " +
						"and elementid in ('32015','32016', '32017', '32018', '32019', '32020','32099','32100', " +
						"'32101','32102','32103','32104','32105','32106','32107','32108','32109', " +
						"'32110') " +
						"and cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd + "'" ;

					sqlSumCoupon = sqlSumCoupon.Replace("$DB$", SqlAccess.SqlDB_Analysis);

					DataSet dsforsqlSumCoupon;

					dsforsqlSumCoupon = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSumCoupon);

					string sqlSumNonCouponOp ="Select ISNULL(sum(cellValue),0) " +
						"from $DB$.dbo.tmeasure032 " +
						"where agencyid= '" + dsAgency.Tables[0].Rows[i][1] +
						"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and programid in ('FSP.FPKO1.FP','FSP.EBTO1.EB','FSP.PCOO1.CA','FSP.SSIO1.CA') " +
						"and elementid in  ('32020','32104','32110') " +
						"and cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd + "'";

					sqlSumNonCouponOp = sqlSumNonCouponOp.Replace("$DB$", SqlAccess.SqlDB_Analysis);

					DataSet dsforsqlSumNonCouponOp;

					dsforsqlSumNonCouponOp = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSumNonCouponOp);

					string sqlSumNonCouponDe ="Select ISNULL(sum(cellValue),0) " +
						"from $DB$.dbo.tmeasure032 " +
						"where agencyid = '" + dsAgency.Tables[0].Rows[i][1] +
						"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and programid in ('FSP.PCOD1.CA','FSP.SSID1.CA','FSP.WRID1.CA','FSP.WRID2.CA') " +
						"and elementid in ('32020','32104','32110') " +
						"and cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd + "'";

					sqlSumNonCouponDe = sqlSumNonCouponDe.Replace("$DB$", SqlAccess.SqlDB_Analysis);

					DataSet dsforsqlSumNonCouponDe;

					dsforsqlSumNonCouponDe = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSumNonCouponDe);
					
					

					//110
					//checking the number of programIds that particular agency is participating in
					if ( Convert.ToInt32(dsAgency.Tables[0].Rows[i][2]) > 0 && Convert.ToInt32(dsAgency.Tables[0].Rows[i][3]) > 0 &&  dsAgency.Tables[0].Rows[i][4].ToString() =="0" )
					{
						if ( Convert.ToInt64(dsforsqlSumCoupon.Tables[0].Rows[0][0]) != 0 && Convert.ToInt64(dsforsqlSumNonCouponOp.Tables[0].Rows[0][0]) != 0 )
						{
							Cou_Region++;
							NonCouOp_Region++;

							coupStateTotalDisplay ++;
							NoncoupStateTotalDisplay++;

							CouponSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(), dsAgency.Tables[0].Rows[i][0].ToString());
							NonCouponOpSqlFunction( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );
						}
						if( Convert.ToInt64(dsforsqlSumCoupon.Tables[0].Rows[0][0]) != 0  && Convert.ToInt64(dsforsqlSumNonCouponOp.Tables[0].Rows[0][0]) == 0 )
						{
							Cou_Region++;

							coupStateTotalDisplay ++;
							CouponSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );
						}
						if (Convert.ToInt64(dsforsqlSumCoupon.Tables[0].Rows[0][0]) == 0 && Convert.ToInt64(dsforsqlSumNonCouponOp.Tables[0].Rows[0][0]) != 0 )
						{
							Cou_Region++;
							NonCouOp_Region++;

							coupStateTotalDisplay ++;
							NoncoupStateTotalDisplay++;
							CouponSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(), dsAgency.Tables[0].Rows[i][0].ToString() );
							NonCouponOpSqlFunction( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );

						}																	
																																								
																																								
					}
				
					//010
					if ( dsAgency.Tables[0].Rows[i][2].ToString() =="0" && Convert.ToInt32(dsAgency.Tables[0].Rows[i][3]) > 0 &&  dsAgency.Tables[0].Rows[i][4].ToString() =="0" )
					{
						if ( Convert.ToInt64(dsforsqlSumNonCouponOp.Tables[0].Rows[0][0]) != 0 )
						{

							Cou_Region++;
							NonCouOp_Region++;

							coupStateTotalDisplay ++;
							NoncoupStateTotalDisplay++;
							CouponSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );
							NonCouponOpSqlFunction( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );
						}
					}
					
					//001
					if ( dsAgency.Tables[0].Rows[i][2].ToString() =="0"  && dsAgency.Tables[0].Rows[i][3].ToString() =="0" && Convert.ToInt32(dsAgency.Tables[0].Rows[i][4]) > 0 )
					{
						if ( Convert.ToInt64(dsforsqlSumNonCouponDe.Tables[0].Rows[0][0]) != 0)
						{
							Cou_Region++;
							
							NonCouDe_Region++;


							coupStateTotalDisplay ++;
							//NoncoupStateTotalDisplay++;
							NoncoupDeStateTotalDisplay++;
							NoncoupDeStateOnlyDisplay++;
							CouponSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );
							NonCouponDeSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(), dsAgency.Tables[0].Rows[i][0].ToString() );
						}
					}
					//111
					if ( Convert.ToInt32(dsAgency.Tables[0].Rows[i][2]) > 0 && Convert.ToInt32(dsAgency.Tables[0].Rows[i][3]) > 0 && Convert.ToInt32(dsAgency.Tables[0].Rows[i][4]) > 0)
					{
						if ( Convert.ToInt64(dsforsqlSumCoupon.Tables[0].Rows[0][0]) != 0 || Convert.ToInt64(dsforsqlSumNonCouponOp.Tables[0].Rows[0][0]) != 0 )
						{
							Cou_Region++;
							NonCouOp_Region++;
							NonCouDe_Region++;

							coupStateTotalDisplay ++;
							NoncoupStateTotalDisplay++;
							NoncoupDeStateTotalDisplay++;
							NoncoupDeStateOnlyDisplay++;

							CouponSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );
							NonCouponOpSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );
							NonCouponDeSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(), dsAgency.Tables[0].Rows[i][0].ToString() );
						}
						
					}
					// To be Tested cases below

					//100
					if (dsAgency.Tables[0].Rows[i][2].ToString() == "1" && dsAgency.Tables[0].Rows[i][3].ToString() == "0" && dsAgency.Tables[0].Rows[i][4].ToString() == "0")
					{

						Cou_Region++;

						coupStateTotalDisplay ++;
						CouponSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() ) ;
					}

					//101
					if( Convert.ToInt32(dsAgency.Tables[0].Rows[i][2]) > 0 && dsAgency.Tables[0].Rows[i][3].ToString() == "0"  && Convert.ToInt32(dsAgency.Tables[0].Rows[i][4]) > 0)
					{
						if ( Convert.ToInt64(dsforsqlSumCoupon.Tables[0].Rows[0][0]) != 0 && Convert.ToInt64(dsforsqlSumNonCouponDe.Tables[0].Rows[0][0]) != 0)
						{

							Cou_Region++;
							NonCouDe_Region++;

							coupStateTotalDisplay ++;
							NoncoupDeStateTotalDisplay++;
							NoncoupDeStateOnlyDisplay++;
							CouponSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );
							NonCouponDeSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(), dsAgency.Tables[0].Rows[i][0].ToString() );
						}
						// to be tested as I think demo should also be included even if sum demo is zero
						if ( Convert.ToInt64(dsforsqlSumCoupon.Tables[0].Rows[0][0]) != 0 && Convert.ToInt64(dsforsqlSumNonCouponDe.Tables[0].Rows[0][0]) == 0)
						{
							Cou_Region++;
							NonCouDe_Region++;

							coupStateTotalDisplay ++;
							NoncoupDeStateOnlyDisplay++;
							CouponSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );
							NonCouponDeSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(), dsAgency.Tables[0].Rows[i][0].ToString() );
						}
						if ( Convert.ToInt64(dsforsqlSumCoupon.Tables[0].Rows[0][0]) == 0 && Convert.ToInt64(dsforsqlSumNonCouponDe.Tables[0].Rows[0][0]) != 0)
						{
							Cou_Region++;
							NonCouDe_Region++;


							coupStateTotalDisplay ++;
							NoncoupDeStateTotalDisplay++;
							NoncoupDeStateOnlyDisplay++;
							CouponSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );
							NonCouponDeSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(), dsAgency.Tables[0].Rows[i][0].ToString() );
						}

					}
					//011
					if ( dsAgency.Tables[0].Rows[i][2].ToString() =="0" && Convert.ToInt32(dsAgency.Tables[0].Rows[i][3]) > 0 && Convert.ToInt32(dsAgency.Tables[0].Rows[i][4]) > 0)
					{
						if ( Convert.ToInt64(dsforsqlSumNonCouponOp.Tables[0].Rows[0][0]) != 0 && Convert.ToInt64(dsforsqlSumNonCouponDe.Tables[0].Rows[0][0]) != 0)
						{
							Cou_Region++;
							NonCouOp_Region++;
							NonCouDe_Region++;



							// Display Coupon/NonCoupOp/NonCouponDe
							coupStateTotalDisplay ++;
							NoncoupStateTotalDisplay++;
							NoncoupDeStateTotalDisplay++;
							NoncoupDeStateOnlyDisplay++;

							CouponSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );
							NonCouponOpSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );
							NonCouponDeSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(), dsAgency.Tables[0].Rows[i][0].ToString() );

						}
						if (  Convert.ToInt64(dsforsqlSumNonCouponOp.Tables[0].Rows[0][0]) == 0 && Convert.ToInt64(dsforsqlSumNonCouponDe.Tables[0].Rows[0][0]) != 0)
						{
							Cou_Region++;
							NonCouOp_Region++;
							NonCouDe_Region++;
							



							//Display Coupon/NonCouponOp/NonCouponDe
							coupStateTotalDisplay ++;
							NoncoupStateTotalDisplay++;
							NoncoupDeStateTotalDisplay++;
							NoncoupDeStateOnlyDisplay++;
							CouponSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );
							NonCouponOpSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );
							NonCouponDeSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(), dsAgency.Tables[0].Rows[i][0].ToString() );
						}
						if (  Convert.ToInt64(dsforsqlSumNonCouponOp.Tables[0].Rows[0][0]) != 0 && Convert.ToInt64(dsforsqlSumNonCouponDe.Tables[0].Rows[0][0]) == 0)
						{

							Cou_Region++;
							NonCouOp_Region++;
							NonCouDe_Region++;

							//Display Coupon/NonCouponOp/NonCouponDe
							coupStateTotalDisplay ++;
							NoncoupStateTotalDisplay++;
							NoncoupDeStateTotalDisplay++;
							NoncoupDeStateOnlyDisplay++;
							CouponSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );
							NonCouponOpSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );
							NonCouponDeSqlFunction ( dsAgency.Tables[0].Rows[i][1].ToString(),dsAgency.Tables[0].Rows[i][0].ToString() );

						}


					}




				}
			
				

					
				// State Coupon Total
				if (coupStateTotalDisplay > 0)
				{
					BindCoupStateTotal(StateId);
				}
				if ( NoncoupStateTotalDisplay > 0)
				{
					BindNonCoupStateTotal(StateId, couponStateTotal );	
				}
				if ( NoncoupDeStateOnlyDisplay > 0 )
				{
						BindNonCoupDemoStateTotal ( StateId );
						NoncoupDeStateOnlyDisplay = 0;

				}
							
			}// closing if row count >0	
				 coupStateTotalDisplay = 0;
				 NoncoupStateTotalDisplay = 0;
				 NoncoupDeStateTotalDisplay = 0;
				 NoncoupDeStateOnlyDisplay = 0;
			} // closing for-loop	

			// Displaying CouponTotal for Region
			if ( Cou_Region > 0)
			{
				BindCoupRegionTotal(locId);				
				coupStateTotalDisplay = 0;
			}
				// Displaying CouponTotal Operational for Region
				if ( NonCouOp_Region > 0)
				{
					BindNonCoupRegionTotal(locId, couponRegionTotal);				
					NoncoupStateTotalDisplay = 0;
				}

				// Displaying CouponTotal Demo for Region
				if ( NonCouDe_Region > 0 )
				{
					BindNonCoupDemoRegionTotal(locId);
					NoncoupDeStateTotalDisplay = 0;
				}
			if (checkingtrack == 0)
			{
				USOnly();		
			}

			}// closing regionData Function

		private void CouponSqlFunction( string Agency_I_D, string State_I_D ) 
		{			

			DataSet dsforCouponSheet;

			sqlforCouponSheet = "select T1.cymonth, T1.roworder, " +
				"SUM(case elementid when 32015 then cellvalue when 32099 then cellvalue when 32105 then cellvalue else 0 end) col1, " +
				"SUM(case elementid when 32016 then cellvalue when 32100 then cellvalue when 32106 then cellvalue else 0 end) col2, " +
				"SUM(case elementid when 32017 then cellvalue when 32101 then cellvalue when 32107 then cellvalue else 0 end) col3, " +
				"SUM(case elementid when 32019 then cellvalue when 32103 then cellvalue when 32109 then cellvalue else 0 end) col4, " +
				"SUM(case elementid when 32018 then cellvalue when 32102 then cellvalue when 32108 then cellvalue else 0 end) col5, " +
				"SUM(case elementid when 32020 then cellvalue when 32104 then cellvalue when 32110 then cellvalue else 0 end) col6, " +
				"(SUM(case elementid when 32015 then cellvalue when 32099 then cellvalue when 32105 then cellvalue else 0 end)+  " +
				"SUM(case elementid when 32016 then cellvalue when 32100 then cellvalue when 32106 then cellvalue else 0 end)+ " +
				"SUM(case elementid when 32017 then cellvalue when 32101 then cellvalue when 32107 then cellvalue else 0 end)+ " +
				"SUM(case elementid when 32018 then cellvalue when 32102 then cellvalue when 32108 then cellvalue else 0 end)+ " +  
				"SUM(case elementid when 32019 then cellvalue when 32103 then cellvalue when 32109 then cellvalue else 0 end)+ " +
				"SUM(case elementid when 32020 then cellvalue when 32104 then cellvalue when 32110 then cellvalue else 0 end)) Total " +
				"from " +
				"( " +
				"SELECT C.PART_STRING CYMONTH, O.PART_STRING ROWORDER FROM dbo.FSplit('" + monthbymonth +" ', ',') C CROSS JOIN dbo.FSplit('1,2,3',',') O " +
				") T1 " +
				"LEFT JOIN ( " +
				"select *, " + 
				"case elementid when 32015 then 1 when 32016 then 1 when 32017 then 1 when 32018 then 1 when 32019 then 1 when 32020 then 1 " + 
				"when 32099 then 2 when 32100 then 2 when 32101 then 2 when 32102 then 2 when 32103 then 2 when 32104 then 2 " + 	
				"else 3 end roworder " +
				"from $DB$.dbo.tmeasure032 " +	
				//--where regionid= '-7'
				"where agencyId = '" + Agency_I_D + 
				//"where agencyId = '" + dsAgency.Tables[0].Rows[i][1].ToString() + 
				// and --5110501
				"' and cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd +
				//--where stateid='10' and cymonth between '200210' and '200309'
				//--and agencyid  in ('5200501', '5200101')
				"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and elementid in ('32015','32016', '32017', '32018', '32019', '32020','32099','32100', " +
				"'32101','32102','32103','32104','32105','32106','32107','32108','32109', " +
				"'32110') " +
				"and programid in ('FSP.FSPO1.FS','FSP.SSID1.FS','FSP.SSIO1.FS','FSP.WRID1.FS') " +
				") M ON T1.cymonth = M.cymonth AND T1.roworder= M.roworder " +
				"group by T1.cymonth, T1.roworder " +
				"order by T1.cymonth, T1.roworder"; 

		sqlforCouponSheet = sqlforCouponSheet.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			
			dsforCouponSheet = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlforCouponSheet);
			BindCouponData ( dsforCouponSheet, State_I_D, Agency_I_D );
			
					
			if (dsforCouponSheet.Tables[0].Rows.Count > 0)
			{
				for (int loop3 =0; loop3<dsforCouponSheet.Tables[0].Rows.Count;loop3++)
				{
					couponTotal[loop3] = Convert.ToInt32(dsforCouponSheet.Tables[0].Rows[loop3][8]);
				}
			}

		
		}// closing function

		private void NonCouponOpSqlFunction( string Agency_I_D,string State_I_D )
		{
			sqlforNonCouponSheet = "select T1.cymonth, T1.roworder, " + 
				"SUM(case Programid when 'FSP.FPKO1.FP' then cellvalue  else 0 end) col1, " +
				"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) col2, " +
				"SUM(case Programid when 'FSP.PCOO1.CA' then cellvalue  else 0 end) col3, " +
				"SUM(case Programid when 'FSP.SSIO1.CA' then cellvalue  else 0 end) col4, " +
				"SUM(case Programid when 'FSP.WRIO1.CA' then cellvalue  else 0 end) col5, " +
				"(SUM(case Programid when 'FSP.FPKO1.FP' then cellvalue  else 0 end) + " +
				"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) + " +
				"SUM(case Programid when 'FSP.PCOO1.CA' then cellvalue  else 0 end) + " +
				"SUM(case Programid when 'FSP.SSIO1.CA' then cellvalue  else 0 end) + " +
				"SUM(case Programid when 'FSP.WRIO1.CA' then cellvalue  else 0 end)) TotalNonCoupon " +
				"from " +  
				"( " +
				"SELECT C.PART_STRING CYMONTH, O.PART_STRING ROWORDER FROM dbo.FSplit('" + monthbymonth +" ', ',') C CROSS JOIN dbo.FSplit('1,2,3',',') O " + 
				")  T1 " +
				"LEFT JOIN ( " +
				"select *, " +
				"case elementid when 32020 then 1 when 32104 then 2 " +
				"else 3 end roworder " +
				"from $DB$.dbo.tmeasure032 "+
				"where agencyId = '" + Agency_I_D + 
				//"where agencyId = '" + dsAgency.Tables[0].Rows[i][1].ToString() +
				"'and cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd +
				"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and elementid in  ('32020','32104','32110') " +
				"and programid in ('FSP.FPKO1.FP','FSP.EBTO1.EB','FSP.PCOO1.CA','FSP.SSIO1.CA','FSP.WRIO1.CA') " +
				") M ON T1.cymonth = M.cymonth AND T1.roworder= M.roworder " +
				"group by T1.cymonth, T1.roworder " +
				"order by T1.cymonth, T1.roworder ";
			
			sqlforNonCouponSheet = sqlforNonCouponSheet.Replace("$DB$", SqlAccess.SqlDB_Analysis);								

			BindNonCouponData ( sqlforNonCouponSheet , couponTotal, State_I_D, Agency_I_D );
					

		
		
		}// Closing Function

		private void NonCouponDeSqlFunction( string Agency_I_D, string State_I_D  )
		{
			DataSet dsforNonCouponDemoSheet;

			string sqlforNonCouponDemoSheet = "select T1.cymonth, T1.roworder, " +
				"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) col1, " +
				"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) col2, " +
				"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) col3, " +
				"SUM(case Programid when 'FSP.PCOD1.CA' then cellvalue  else 0 end) col4, " +
				"SUM(case Programid when 'FSP.SSID1.CA' then cellvalue  else 0 end) col5, " +
				"SUM(case Programid when 'FSP.WRID1.CA' then cellvalue when 'FSP.WRID2.CA' then cellvalue  else 0 end) col6, " +
				"(SUM(case Programid when 'FSP.PCOD1.CA' then cellvalue  else 0 end) + " +
				"SUM(case Programid when 'FSP.SSID1.CA' then cellvalue  else 0 end) + " +
				"SUM(case Programid when 'FSP.WRID1.CA' then cellvalue when 'FSP.WRID2.CA' then cellvalue  else 0 end)) TotalNonCoupon " +
				"from " +  
				"( " +
				"SELECT C.PART_STRING CYMONTH, O.PART_STRING ROWORDER FROM dbo.FSplit('" + monthbymonth +" ', ',') C CROSS JOIN dbo.FSplit('1,2,3',',') O " + 
				")  T1 " +
				"LEFT JOIN ( " +
				"select *, " +
				"case elementid when 32020 then 1 when 32104 then 2 " +
				"else 3 end roworder " +
				"from $DB$.dbo.tmeasure032 "+
				"where agencyId = '" + Agency_I_D + 
				//"where agencyId = '" + dsAgency.Tables[0].Rows[i][1].ToString() +
				"'and cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd +
				"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and elementid in  ('32020','32104','32110') " +
				"and programid in ('FSP.PCOD1.CA','FSPSSID1.CA','FSP.WRID1.CA','FSP.WRID2.CA') " +
				") M ON T1.cymonth = M.cymonth AND T1.roworder= M.roworder " +
				"group by T1.cymonth, T1.roworder " +
				"order by T1.cymonth, T1.roworder ";

			sqlforNonCouponDemoSheet = sqlforNonCouponDemoSheet.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			dsforNonCouponDemoSheet = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlforNonCouponDemoSheet);
			BindNonCouponDemoData ( dsforNonCouponDemoSheet, State_I_D, Agency_I_D  );

		}
		
		private void BindNonCouponDemoData ( DataSet dsNonCoupDemoData, string St_ID, string Ag_ID )
		{
			//Getting StateShortName
			string NonCouponDemo_sql_shortName = "SELECT  Name, Shortname,RegionId FROM TState where stateid= " + St_ID;
			DataSet dsforNonCouponDemo_sql_shortName = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, NonCouponDemo_sql_shortName);

			//Getting RegionName
			string sql_Region_NameforNonCoupDemo = "Select Name from TRegion where regionId = " + dsforNonCouponDemo_sql_shortName.Tables[0].Rows[0][2];
			DataSet dsforsql_Region_NameforNonCoupDemo = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_Region_NameforNonCoupDemo);
				
			worksheetCount++;
			sheet = createOneSheet();
			sheet.Cells[4,2].Value = FYHeader;
			//Getting State Abbreviation
			sheet.Name = Convert.ToString(dsforNonCouponDemo_sql_shortName.Tables[0].Rows[0][1]);
			// Naming the State Coupon Sheet
			sheet.Name = sheet.Name + " (" + Ag_ID+ " NonCoupon(Demons))";

			sheet.Cells[6,1].Value = "NONCOUPON PROJECTS (DEMONSTRATION)";
			sheet.Cells[2,1].Value = "REGION: " +  dsforsql_Region_NameforNonCoupDemo.Tables[0].Rows[0][0];
			sheet.Cells[3,1].Value = "STATE: " + dsforNonCouponDemo_sql_shortName.Tables[0].Rows[0][0];
			//sheet.Cells[4,1].Format.Number = "00-000-00";
			sheet.Cells[5,1].Value = "RECONCILIATION POINT: " + Ag_ID.Substring(0,2)+"-"+Ag_ID.Substring(2,3)+"-"+Ag_ID.Substring(5,2);
			//.Substring(0,1)+"-"+Ag_ID.Substring(2,4)+"-"+Ag_ID.Substring(5,6);
			
			sheet.Cells[7,2].Value = "";
			sheet.Cells[7,3].Value = "";
			sheet.Cells[7,4].Value = "ELECTRONIC BENEFITS TRANSFER" +"\n"+ "(EBT)";
			sheet.Cells[7,5].Value ="PURE TEST CASH OUT" +"\n"+ "(PCO)";
			sheet.Cells[7,6].Value ="SUPPLEMENTAL SECURITY INCOME" +"\n"+ "(SSI)";
			sheet.Cells[7,7].Value ="WELFARE REFORM INITIATIVE CASH"+"\n"+"(WRI)";
			sheet.Cells[7,8].Value ="TOTAL NONCOUPON ISSUANCE";
			int col_Demo = 0;

			int [] sum1_NonCoupDe = new int[7];
			int [] sum2_NonCoupDe = new int[7];
			int [] sum3_NonCoupDe = new int[7];

			for ( int i=0; i<dsNonCoupDemoData.Tables[0].Rows.Count; i++)
			{
				for (int v=2; v<dsNonCoupDemoData.Tables[0].Columns.Count; v++)
				{	
					
					
					sheet.Cells[9+col_Demo,v].Value = dsNonCoupDemoData.Tables[0].Rows[i][v];
				}

				if (i%3==0)
				{
					sum1_NonCoupDe[0] = sum1_NonCoupDe[0]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][2]); 
					sum1_NonCoupDe[1] = sum1_NonCoupDe[1]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][3]); 
					sum1_NonCoupDe[2] = sum1_NonCoupDe[2]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][4]); 
					sum1_NonCoupDe[3] = sum1_NonCoupDe[3]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][5]); 
					sum1_NonCoupDe[4] = sum1_NonCoupDe[4]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][6]); 
					sum1_NonCoupDe[5] = sum1_NonCoupDe[5]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][7]); 
					sum1_NonCoupDe[6] = sum1_NonCoupDe[6]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][8]); 
				}	

				
				else if (i%3==1)
				{
				
					sum2_NonCoupDe[0] = sum2_NonCoupDe[0]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][2]); 
					sum2_NonCoupDe[1] = sum2_NonCoupDe[1]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][3]);
					sum2_NonCoupDe[2] = sum2_NonCoupDe[2]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][4]);
					sum2_NonCoupDe[3] = sum2_NonCoupDe[3]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][5]);
					sum2_NonCoupDe[4] = sum2_NonCoupDe[4]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][6]);
					sum2_NonCoupDe[5] = sum2_NonCoupDe[5]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][7]);
					sum2_NonCoupDe[6] = sum2_NonCoupDe[6]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][8]);
				}
				
				else 
				{
				
					sum3_NonCoupDe[0] = sum3_NonCoupDe[0]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][2]);
					sum3_NonCoupDe[1] = sum3_NonCoupDe[1]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][3]); 
					sum3_NonCoupDe[2] = sum3_NonCoupDe[2]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][4]);
					sum3_NonCoupDe[3] = sum3_NonCoupDe[3]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][5]);
					sum3_NonCoupDe[4] = sum3_NonCoupDe[4]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][6]);
					sum3_NonCoupDe[5] = sum3_NonCoupDe[5]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][7]);
					sum3_NonCoupDe[6] = sum3_NonCoupDe[6]+Convert.ToInt32(dsNonCoupDemoData.Tables[0].Rows[i][8]);
				}
				if (i%3==2)
					col_Demo=col_Demo+3;
				else
					col_Demo++;

			}

			for (int k=2; k<9; k++)
			{
				sheet.Cells[col_Demo+9,k].Value = sum1_NonCoupDe[k-2];
				sheet.Cells[col_Demo+10,k].Value = sum2_NonCoupDe[k-2];
				sheet.Cells[col_Demo+11,k].Value = sum3_NonCoupDe[k-2];
			}
		}// closing function

		private void BindCouponData ( DataSet dsCouponData, string St_ID, string Ag_ID)
		{
			//Getting StateShortName
			string Coupon_sql_shortName = "SELECT  Name, Shortname, RegionId FROM TState where stateid= " + St_ID;
			DataSet dsforCoupon_sql_shortName = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, Coupon_sql_shortName);
			
			//Getting RegionName
			string sql_Region_Name = "Select Name from TRegion where regionId = " + dsforCoupon_sql_shortName.Tables[0].Rows[0][2];
			DataSet dsforsql_Region_Name = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_Region_Name);



			worksheetCount++;
			sheet = createOneSheet();
			sheet.Name = Convert.ToString(dsforCoupon_sql_shortName.Tables[0].Rows[0][1]);
			// Naming the State Coupon Sheet
			sheet.Name = sheet.Name + " (" + Ag_ID+ " Coupon)";

			sheet.Cells[6,1].Value = "COUPONS ONLY";
			sheet.Cells[2,1].Value = "REGION: " +  dsforsql_Region_Name.Tables[0].Rows[0][0];
			sheet.Cells[3,1].Value = "STATE: " + dsforCoupon_sql_shortName.Tables[0].Rows[0][0];
			//sheet.Cells[4,1].Format.Number = "00-000-00";
			sheet.Cells[5,1].Value = "RECONCILIATION POINT: " + Ag_ID.Substring(0,2)+"-"+Ag_ID.Substring(2,3)+"-"+Ag_ID.Substring(5,2);
			//.Substring(0,1)+"-"+Ag_ID.Substring(2,4)+"-"+Ag_ID.Substring(5,6);

			sheet.Cells[4,2].Value = FYHeader;
			sheet.Cells[7,2].Value = "AUTHORIZATION DOCUMENT" +"\n"+ "(ATP)";
			sheet.Cells[7,3].Value = "DIRECT ACCESS" +"\n"+"(ONLY)";
			sheet.Cells[7,4].Value ="DIRECT MAIL"+"\n"+"(DD)";
            sheet.Cells[7,5].Value ="DIRECT DELIVERY"+"\n"+"(DDI)";
			sheet.Cells[7,6].Value ="OVER THE COUNTER"+"\n"+"(OTC)";
			sheet.Cells[7,7].Value ="WELFARE REFORM INITIATIVE COUPON"+"\n"+"(WRI)";
			sheet.Cells[7,8].Value ="TOTAL COUPON ISSUANCE";
			int j=0;
			
			
			int [] sum1 = new int[7];
			int [] sum2 = new int[7];
			int [] sum3 = new int[7];

			//int sumcol1 = 0; int sumcol2,sumcol4,sumcol5,sumcol6,sumcol7 ;
			
			for ( int i=0; i<dsCouponData.Tables[0].Rows.Count; i++)
			{
				for (int v=2; v<dsCouponData.Tables[0].Columns.Count; v++)
				{	
					
					
					sheet.Cells[9+j,v].Value = dsCouponData.Tables[0].Rows[i][v];
					//sheet.Cells[9+j,2].Value = dsCouponData.Tables[0].Rows[i][v] + dsCouponData.Tables[0].Rows[i-1][v];
					
				}				
				
				if (i%3==0)
				{
					sum1[0] = sum1[0]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][2]); 
					sum1[1] = sum1[1]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][3]); 
					sum1[2] = sum1[2]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][4]); 
					sum1[3] = sum1[3]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][5]); 
					sum1[4] = sum1[4]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][6]); 
					sum1[5] = sum1[5]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][7]); 
					sum1[6] = sum1[6]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][8]); 
				}	

				
				else if (i%3==1)
				{
				
					sum2[0] = sum2[0]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][2]); 
					sum2[1] = sum2[1]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][3]);
					sum2[2] = sum2[2]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][4]);
					sum2[3] = sum2[3]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][5]);
					sum2[4] = sum2[4]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][6]);
					sum2[5] = sum2[5]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][7]);
					sum2[6] = sum2[6]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][8]);
				}
				
				else 
				{
				
					sum3[0] = sum3[0]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][2]);
					sum3[1] = sum3[1]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][3]); 
					sum3[2] = sum3[2]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][4]);
					sum3[3] = sum3[3]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][5]);
					sum3[4] = sum3[4]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][6]);
					sum3[5] = sum3[5]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][7]);
					sum3[6] = sum3[6]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][8]);
				}
					
				


				if (i%3==2)
					j=j+3;
				else
					j++;

			}

			for (int k=2; k<9; k++)
			{
				sheet.Cells[j+9,k].Value = sum1[k-2];
				sheet.Cells[j+10,k].Value = sum2[k-2];
				sheet.Cells[j+11,k].Value = sum3[k-2];
			}

			// Labeling the 1st col and and last rows of the sheet
			sheet.Cells[j+8,1].Value = "TOTAL:";
			sheet.Cells[j+9,1].Value = "NET ISS";
			sheet.Cells[j+10,1].Value = "OVER - ISS";
			sheet.Cells[j+11,1].Value = "VALID ISS";


			// Deleting the extra rows and cols
			for ( int rowclear = j+12; rowclear<250; rowclear++)
			{
				for ( int colclear = 1; colclear<10; colclear++)
				{
					sheet.Cells[rowclear,colclear].Value = "";
				}
			}		

			}
		
		// Binding Individual State/agency for NonCoupon 
		private void BindNonCouponData ( string Non_Coup, int[] couponTotal, string St_ID,string Ag_ID )
		{
			//Getting StateShortName
			string NonCoupon_sql_shortName = "SELECT  Name, Shortname,RegionId FROM TState where stateid= " + St_ID;
			DataSet dsforNonCoupon_sql_shortName = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, NonCoupon_sql_shortName);


			//Getting RegionName
			string sql_Region_NameforNonCoupOp = "Select Name from TRegion where regionId = " + dsforNonCoupon_sql_shortName.Tables[0].Rows[0][2];
			DataSet dsforsql_Region_NameforNonCoupOp = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_Region_NameforNonCoupOp);
			
			worksheetCount++;
			sheet = createOneSheet();

			sheet.Name = Convert.ToString(dsforNonCoupon_sql_shortName.Tables[0].Rows[0][1]);
			//Naming the Non Coupon State Sheet
			sheet.Name = sheet.Name + " (" + Ag_ID+ " NonCoupon(Oper))";

			sheet.Cells[6,1].Value = "NONCOUPON PROJECTS (OPERATIONAL)";
			sheet.Cells[2,1].Value = "REGION: " + dsforsql_Region_NameforNonCoupOp.Tables[0].Rows[0][0];
			sheet.Cells[3,1].Value = "STATE: " + dsforNonCoupon_sql_shortName.Tables[0].Rows[0][0];
			//sheet.Cells[4,1].Format.Number = "00-000-00";
			sheet.Cells[5,1].Value = "RECONCILIATION POINT: " + Ag_ID.Substring(0,2)+"-"+Ag_ID.Substring(2,3)+"-"+Ag_ID.Substring(5,2);
			//.Substring(0,1)+"-"+Ag_ID.Substring(2,4)+"-"+Ag_ID.Substring(5,6);

			sheet.Cells[4,2].Value = FYHeader;
			sheet.Cells[7,2].Value = "FOOD PACKAGE PROGRAM" +"\n"+ "(FPK)";
			sheet.Cells[7,3].Value = "ELECTRONIC BENEFITS TRANSFER" +"\n"+ "(EBT)";
			sheet.Cells[7,4].Value ="PURE TEST CASH OUT" +"\n"+ "(PCO)";
			sheet.Cells[7,5].Value ="SUPPLEMENTAL SECURITY INCOME" +"\n"+ "(SSI)";
			sheet.Cells[7,6].Value ="WELFARE REFORM INITIATIVE CASH" +"\n"+ "(WRI)";
			sheet.Cells[7,7].Value ="TOTAL NONCOUPON ISSUANCE";
			sheet.Cells[7,8].Value ="GRAND TOTAL ISSUANCE";
			int k=0;
			int t=0;

//			int [] sum1_NonCoup = new int[6];
//			int [] sum2_NonCoup = new int[6];
//			int [] sum3_NonCoup = new int[6];
//			
//
//			int [] sum1_GTotal = new int[1];
//			int [] sum2_GTotal = new int[1];
//			int [] sum3_GTotal = new int[1];

			double [] sum1_NonCoup = new double[6];
			double [] sum2_NonCoup = new double[6];
			double [] sum3_NonCoup = new double[6];
			

			double [] sum1_GTotal = new double[1];
			double [] sum2_GTotal = new double[1];
			double [] sum3_GTotal = new double[1];

			DataSet dsforNonCouponSheet;
	
			dsforNonCouponSheet = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, Non_Coup);
			int checking = couponTotal.Length;

			if (dsforNonCouponSheet.Tables[0].Rows.Count == 0)
			{
				for (int loop=0; loop<36; loop++)
				{

					sheet.Cells[9+t,8].Value = couponTotal[loop];
				}
			}
			else
			{

				for ( int i=0; i<dsforNonCouponSheet.Tables[0].Rows.Count; i++)
			
				{
					for (int w=2; w<dsforNonCouponSheet.Tables[0].Columns.Count; w++)
					{	
					
					
						sheet.Cells[9+k,w].Value = dsforNonCouponSheet.Tables[0].Rows[i][w];
				
					
									
					}


					if (i%3==0)
					{
						sum1_NonCoup[0] = sum1_NonCoup[0]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][2]); 
						sum1_NonCoup[1] = sum1_NonCoup[1]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][3]); 
						sum1_NonCoup[2] = sum1_NonCoup[2]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][4]); 
						sum1_NonCoup[3] = sum1_NonCoup[3]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][5]); 
						sum1_NonCoup[4] = sum1_NonCoup[4]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][6]); 
						sum1_NonCoup[5] = sum1_NonCoup[5]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][7]); 
						//sum1_NonCoup[6] = sum1_NonCoup[6]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][8]); 
					}	

				
					else if (i%3==1)
					{
				
						sum2_NonCoup[0] = sum2_NonCoup[0]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][2]); 
						sum2_NonCoup[1] = sum2_NonCoup[1]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][3]);
						sum2_NonCoup[2] = sum2_NonCoup[2]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][4]);
						sum2_NonCoup[3] = sum2_NonCoup[3]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][5]);
						sum2_NonCoup[4] = sum2_NonCoup[4]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][6]);
						sum2_NonCoup[5] = sum2_NonCoup[5]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][7]);
						//sum2_NonCoup[6] = sum2_NonCoup[6]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][8]);
					}
				
					else 
					{
				
						sum3_NonCoup[0] = sum3_NonCoup[0]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][2]);
						sum3_NonCoup[1] = sum3_NonCoup[1]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][3]); 
						sum3_NonCoup[2] = sum3_NonCoup[2]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][4]);
						sum3_NonCoup[3] = sum3_NonCoup[3]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][5]);
						sum3_NonCoup[4] = sum3_NonCoup[4]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][6]);
						sum3_NonCoup[5] = sum3_NonCoup[5]+Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][7]);
						//sum3_NonCoup[6] = sum3_NonCoup[6]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][8]);
					}


					if (i%3==2)
						k=k+3;
					else
						k++;
				}

				for (int q=2; q<8; q++)
				{
					sheet.Cells[k+9,q].Value = sum1_NonCoup[q-2];
					sheet.Cells[k+10,q].Value = sum2_NonCoup[q-2];
					sheet.Cells[k+11,q].Value = sum3_NonCoup[q-2];
				}				

			}// closing else

			// Grand Total Issuance in Non Coupon(Operational Sheet)
//			int grandTotal1 =0;
//			int grandTotal2 =0;
//			int grandTotal3 = 0;
			double grandTotal1 =0;
			double grandTotal2 =0;
			double grandTotal3 = 0;
			if (dsforNonCouponSheet.Tables[0].Rows.Count == 0)
			{
				for (int loop2=0; loop2<36; loop2++)
				{

					sheet.Cells[9+t,8].Value = couponTotal[loop2];
				}
			}
			else
				for ( int i=0; i<dsforNonCouponSheet.Tables[0].Rows.Count; i++ )
				{								
					sheet.Cells[9+t,8].Value = Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][7]) + couponTotal[i];
				
					if (i%3 == 0)
					{
						grandTotal1 = grandTotal1 + Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][7]) + couponTotal[i];
					}
					else if (i%3 == 1)
					{
						grandTotal2 = grandTotal2 + Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][7]) + couponTotal[i];
					}
					else
					{
						grandTotal3 = grandTotal3 + Convert.ToInt64(dsforNonCouponSheet.Tables[0].Rows[i][7]) + couponTotal[i];
					}
					if (i%3==2)
						t=t+3;
					else
						t++;
				}				
			sheet.Cells[k+9,8].Value = grandTotal1;
			sheet.Cells[k+10,8].Value = grandTotal2;
			sheet.Cells[k+11,8].Value = grandTotal3;		
		}
	
		// State Total for NonCoupDemo
		private void BindNonCoupDemoStateTotal ( string NonCoupDe_ST_ID)
		{
			//Getting StateShortName
			string NonCoupDeStateTotal_sql_shortName = "SELECT  Name, Shortname,RegionId FROM TState where stateid= " + NonCoupDe_ST_ID;
			DataSet dsforNonCoupDeStateTotal_sql_shortName = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, NonCoupDeStateTotal_sql_shortName);

			//Getting RegionName
			string sql_Region_NameforNonCoupDemoStateTotal = "SELECT  name FROM TRegion where regionid=" + dsforNonCoupDeStateTotal_sql_shortName.Tables[0].Rows[0][2];
			DataSet dsforsql_Region_NameforNonCoupDemoStateTotal = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_Region_NameforNonCoupDemoStateTotal);

//			int [] sum1_StateNonCoupDe = new int[7];
//			int [] sum2_StateNonCoupDe = new int[7];
//			int [] sum3_StateNonCoupDe = new int[7];
			double [] sum1_StateNonCoupDe = new double[7];
			double [] sum2_StateNonCoupDe = new double[7];
			double [] sum3_StateNonCoupDe = new double[7];
			worksheetCount++;
			sheet = createOneSheet();
			sheet.Name = Convert.ToString(dsforNonCoupDeStateTotal_sql_shortName.Tables[0].Rows[0][1]);
			// Naming the State Coupon Sheet
			sheet.Name = sheet.Name + "( NonCoupon(Demons)Total)";

			sheet.Cells[2,1].Value = "REGION: " + dsforsql_Region_NameforNonCoupDemoStateTotal.Tables[0].Rows[0][0];
			sheet.Cells[3,1].Value = "STATE: " + dsforNonCoupDeStateTotal_sql_shortName.Tables[0].Rows[0][0];
			sheet.Cells[4,1].Value = "";

			sheet.Cells[6,1].Value = "STATE NONCOUPON PROJECTS (DEMONSTRATION) TOTAL";
			// Overwriting Reconciliation Point
			sheet.Cells[5,1].Value = "";

			sheet.Cells[4,2].Value = FYHeader;
			sheet.Cells[7,2].Value = "";
			sheet.Cells[7,3].Value = "";
			sheet.Cells[7,4].Value = "ELECTRONIC BENEFITS TRANSFER" +"\n"+ "(EBT)";
			sheet.Cells[7,5].Value ="PURE TEST CASH OUT" +"\n"+ "(PCO)";
			sheet.Cells[7,6].Value ="SUPPLEMENTAL SECURITY INCOME" +"\n"+ "(SSI)";
			sheet.Cells[7,7].Value ="WELFARE REFORM INITIATIVE CASH"+"\n"+"(WRI)";
			sheet.Cells[7,8].Value ="TOTAL NONCOUPON ISSUANCE";

			DataSet dsStateNonCoupDe_Total;

			string StateNonCoupDe_Total  = "select T1.cymonth, T1.roworder, " +
				"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) col1, " +
				"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) col2, " +
				"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) col3, " +
				"SUM(case Programid when 'FSP.PCOD1.CA' then cellvalue  else 0 end) col4, " +
				"SUM(case Programid when 'FSP.SSID1.CA' then cellvalue  else 0 end) col5, " +
				"SUM(case Programid when 'FSP.WRID1.CA' then cellvalue when 'FSP.WRID2.CA' then cellvalue  else 0 end) col6, " +
				"(SUM(case Programid when 'FSP.PCOD1.CA' then cellvalue  else 0 end) + " +
				"SUM(case Programid when 'FSP.SSID1.CA' then cellvalue  else 0 end) + " +
				"SUM(case Programid when 'FSP.WRID1.CA' then cellvalue when 'FSP.WRID2.CA' then cellvalue  else 0 end)) TotalNonCoupon " +
				"from " +  
				"( " +
				"SELECT C.PART_STRING CYMONTH, O.PART_STRING ROWORDER FROM dbo.FSplit('" + monthbymonth +" ', ',') C CROSS JOIN dbo.FSplit('1,2,3',',') O " + 
				")  T1 " +
				"LEFT JOIN ( " +
				"select *, " +
				"case elementid when 32020 then 1 when 32104 then 2 " +
				"else 3 end roworder " +
				"from $DB$.dbo.tmeasure032 "+
				"where subString(agencyId,1,2) = '" + NonCoupDe_ST_ID + 
				//"where agencyId = '" + dsAgency.Tables[0].Rows[i][1].ToString() +
				"'and cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd +
				"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and elementid in  ('32020','32104','32110') " +
				"and programid in ('FSP.PCOD1.CA','FSPSSID1.CA','FSP.WRID1.CA','FSP.WRID2.CA') " +
				") M ON T1.cymonth = M.cymonth AND T1.roworder= M.roworder " +
				"group by T1.cymonth, T1.roworder " +
				"order by T1.cymonth, T1.roworder ";

			StateNonCoupDe_Total = StateNonCoupDe_Total.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			dsStateNonCoupDe_Total = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, StateNonCoupDe_Total);
			
			int NCDemoT = 0;

			for ( int i=0; i<dsStateNonCoupDe_Total.Tables[0].Rows.Count; i++)
			
			{
				for (int w=2; w<dsStateNonCoupDe_Total.Tables[0].Columns.Count; w++)
				{	
					
					
					sheet.Cells[9+NCDemoT,w].Value = dsStateNonCoupDe_Total.Tables[0].Rows[i][w];
													
				}
				if (i%3==0)
				{
					sum1_StateNonCoupDe[0] = sum1_StateNonCoupDe[0]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][2]); 
					sum1_StateNonCoupDe[1] = sum1_StateNonCoupDe[1]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][3]); 
					sum1_StateNonCoupDe[2] = sum1_StateNonCoupDe[2]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][4]); 
					sum1_StateNonCoupDe[3] = sum1_StateNonCoupDe[3]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][5]); 
					sum1_StateNonCoupDe[4] = sum1_StateNonCoupDe[4]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][6]); 
					sum1_StateNonCoupDe[5] = sum1_StateNonCoupDe[5]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][7]); 
					sum1_StateNonCoupDe[6] = sum1_StateNonCoupDe[6]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][8]); 
				}	

				
				else if (i%3==1)
				{
				
					sum2_StateNonCoupDe[0] = sum2_StateNonCoupDe[0]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][2]); 
					sum2_StateNonCoupDe[1] = sum2_StateNonCoupDe[1]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][3]);
					sum2_StateNonCoupDe[2] = sum2_StateNonCoupDe[2]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][4]);
					sum2_StateNonCoupDe[3] = sum2_StateNonCoupDe[3]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][5]);
					sum2_StateNonCoupDe[4] = sum2_StateNonCoupDe[4]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][6]);
					sum2_StateNonCoupDe[5] = sum2_StateNonCoupDe[5]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][7]);
					sum2_StateNonCoupDe[6] = sum2_StateNonCoupDe[6]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][8]);
				}
				
				else 
				{
				
					sum3_StateNonCoupDe[0] = sum3_StateNonCoupDe[0]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][2]);
					sum3_StateNonCoupDe[1] = sum3_StateNonCoupDe[1]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][3]); 
					sum3_StateNonCoupDe[2] = sum3_StateNonCoupDe[2]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][4]);
					sum3_StateNonCoupDe[3] = sum3_StateNonCoupDe[3]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][5]);
					sum3_StateNonCoupDe[4] = sum3_StateNonCoupDe[4]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][6]);
					sum3_StateNonCoupDe[5] = sum3_StateNonCoupDe[5]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][7]);
					sum3_StateNonCoupDe[6] = sum3_StateNonCoupDe[6]+Convert.ToInt32(dsStateNonCoupDe_Total.Tables[0].Rows[i][8]);
				}

				if (i%3==2)
					NCDemoT=NCDemoT+3;
				else
					NCDemoT++;



			}


			for (int k=2; k<9; k++)
			{
				sheet.Cells[NCDemoT+9,k].Value = sum1_StateNonCoupDe[k-2];
				sheet.Cells[NCDemoT+10,k].Value = sum2_StateNonCoupDe[k-2];
				sheet.Cells[NCDemoT+11,k].Value = sum3_StateNonCoupDe[k-2];
			}

		}// Closing of Function
		
		// State Total for Coupon
		private void BindCoupStateTotal ( string Coup_ST_ID)
		{
			//Getting StateShortName
			string CoupStateTotal_sql_shortName = "SELECT  Name, Shortname,RegionId FROM TState where stateid= " + Coup_ST_ID;
			DataSet dsforCoupStateTotal_sql_shortName = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, CoupStateTotal_sql_shortName);
			
			//Getting RegionName
			string sql_Region_NameforCoupStateTotal = "SELECT  name FROM TRegion where regionid=" + dsforCoupStateTotal_sql_shortName.Tables[0].Rows[0][2];
			DataSet dsforsql_Region_NameforCoupStateTotal = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_Region_NameforCoupStateTotal);



//			int [] sum1_StateCoup = new int[7];
//			int [] sum2_StateCoup = new int[7];
//			int [] sum3_StateCoup = new int[7];
			double [] sum1_StateCoup = new double[7];
			double [] sum2_StateCoup = new double[7];
			double [] sum3_StateCoup = new double[7];

			worksheetCount++;
			sheet = createOneSheet();
			sheet.Name = Convert.ToString(dsforCoupStateTotal_sql_shortName.Tables[0].Rows[0][1]);
			// Naming the State Coupon Sheet
			sheet.Name = sheet.Name + "( CouponTotal)";

			
			sheet.Cells[6,1].Value = "STATE COUPONS TOTAL ONLY";
			// Overwriting Reconciliation Point
			sheet.Cells[5,1].Value = "";

			sheet.Cells[2,1].Value = "REGION: " +dsforsql_Region_NameforCoupStateTotal.Tables[0].Rows[0][0];
			sheet.Cells[3,1].Value = "STATE: " + dsforCoupStateTotal_sql_shortName.Tables[0].Rows[0][0];
			sheet.Cells[4,1].Value = "";

			sheet.Cells[4,2].Value = FYHeader;
			sheet.Cells[7,2].Value = "AUTHORIZATION DOCUMENT" +"\n"+ "(ATP)";
			sheet.Cells[7,3].Value = "DIRECT ACCESS" +"\n"+"(ONLY)";
			sheet.Cells[7,4].Value ="DIRECT MAIL"+"\n"+"(DD)";
			sheet.Cells[7,5].Value ="DIRECT DELIVERY"+"\n"+"(DDI)";
			sheet.Cells[7,6].Value ="OVER THE COUNTER"+"\n"+"(OTC)";
			sheet.Cells[7,7].Value ="WELFARE REFORM INITIATIVE COUPON"+"\n"+"(WRI)";
			sheet.Cells[7,8].Value ="TOTAL COUPON ISSUANCE";


			DataSet dsStateCoup_Total ;	
		


			
			string StateCoup_Total = "select T1.cymonth, T1.roworder, " +
								"SUM(case elementid when 32015 then cellvalue when 32099 then cellvalue when 32105 then cellvalue else 0 end) col1, " +
								"SUM(case elementid when 32016 then cellvalue when 32100 then cellvalue when 32106 then cellvalue else 0 end) col2, " +
								"SUM(case elementid when 32017 then cellvalue when 32101 then cellvalue when 32107 then cellvalue else 0 end) col3, " +
								"SUM(case elementid when 32019 then cellvalue when 32103 then cellvalue when 32109 then cellvalue else 0 end) col4, " +
								"SUM(case elementid when 32018 then cellvalue when 32102 then cellvalue when 32108 then cellvalue else 0 end) col5, " +
								"SUM(case elementid when 32020 then cellvalue when 32104 then cellvalue when 32110 then cellvalue else 0 end) col6, " +
								"(SUM(case elementid when 32015 then cellvalue when 32099 then cellvalue when 32105 then cellvalue else 0 end)+  " +
								"SUM(case elementid when 32016 then cellvalue when 32100 then cellvalue when 32106 then cellvalue else 0 end)+  " +
								"SUM(case elementid when 32017 then cellvalue when 32101 then cellvalue when 32107 then cellvalue else 0 end)+  " +
								"SUM(case elementid when 32018 then cellvalue when 32102 then cellvalue when 32108 then cellvalue else 0 end)+  " +
								"SUM(case elementid when 32019 then cellvalue when 32103 then cellvalue when 32109 then cellvalue else 0 end)+  " +
								"SUM(case elementid when 32020 then cellvalue when 32104 then cellvalue when 32110 then cellvalue else 0 end)) Total  " +
								"from " +
								"( " +
								"SELECT C.PART_STRING CYMONTH, O.PART_STRING ROWORDER FROM dbo.FSplit('" + monthbymonth +" ', ',') C CROSS JOIN dbo.FSplit('1,2,3',',') O  " +
								") T1  " +
								"LEFT JOIN ( " +
								"select *, " +
								"case elementid when 32015 then 1 when 32016 then 1 when 32017 then 1 when 32018 then 1 when 32019 then 1 when 32020 then 1  " +
								"when 32099 then 2 when 32100 then 2 when 32101 then 2 when 32102 then 2 when 32103 then 2 when 32104 then 2  " +
								"else 3 end roworder " +
								"from $DB$.dbo.tmeasure032 " +
								"where subString(agencyId,1,2) = '" + Coup_ST_ID +
								"' and cymonth between '" +  CYMonthStart + "' and '" + CYMonthEnd + 
								"'  AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and elementid in ('32015','32016', '32017', '32018', '32019', '32020','32099','32100', " + 
								"'32101','32102','32103','32104','32105','32106','32107','32108','32109', " +
								"'32110') " +
								"and programid in ('FSP.FSPO1.FS','FSP.SSID1.FS','FSP.SSIO1.FS','FSP.WRID1.FS') " +
								") M ON T1.cymonth = M.cymonth AND T1.roworder= M.roworder " +
								"group by T1.cymonth, T1.roworder " +
								"order by T1.cymonth, T1.roworder ";

			StateCoup_Total = StateCoup_Total.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			dsStateCoup_Total = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, StateCoup_Total);
			
			// Storing CouponData in an array to transfer it to StateNonCouponTotal
			if (dsStateCoup_Total.Tables[0].Rows.Count > 0)
			{
				for (int loop3 =0; loop3<dsStateCoup_Total.Tables[0].Rows.Count;loop3++)
				{
					couponStateTotal[loop3] = Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[loop3][8]);
				}
			}

		
			int CT_col = 0;

			for ( int i=0; i<dsStateCoup_Total.Tables[0].Rows.Count; i++)
			
			{
				for (int w=2; w<dsStateCoup_Total.Tables[0].Columns.Count; w++)
				{	
					
					
					sheet.Cells[9+CT_col,w].Value = dsStateCoup_Total.Tables[0].Rows[i][w];
													
				}

				if (i%3==0)
				{
					sum1_StateCoup[0] = sum1_StateCoup[0]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][2]); 
					sum1_StateCoup[1] = sum1_StateCoup[1]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][3]); 
					sum1_StateCoup[2] = sum1_StateCoup[2]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][4]); 
					sum1_StateCoup[3] = sum1_StateCoup[3]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][5]); 
					sum1_StateCoup[4] = sum1_StateCoup[4]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][6]); 
					sum1_StateCoup[5] = sum1_StateCoup[5]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][7]); 
					sum1_StateCoup[6] = sum1_StateCoup[6]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][8]); 
				}
				else if (i%3==1)
				{
					sum2_StateCoup[0] = sum2_StateCoup[0]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][2]); 
					sum2_StateCoup[1] = sum2_StateCoup[1]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][3]); 
					sum2_StateCoup[2] = sum2_StateCoup[2]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][4]); 
					sum2_StateCoup[3] = sum2_StateCoup[3]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][5]); 
					sum2_StateCoup[4] = sum2_StateCoup[4]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][6]); 
					sum2_StateCoup[5] = sum2_StateCoup[5]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][7]); 
					sum2_StateCoup[6] = sum2_StateCoup[6]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][8]); 
				}
				else
				{
					sum3_StateCoup[0] = sum3_StateCoup[0]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][2]); 
					sum3_StateCoup[1] = sum3_StateCoup[1]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][3]); 
					sum3_StateCoup[2] = sum3_StateCoup[2]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][4]); 
					sum3_StateCoup[3] = sum3_StateCoup[3]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][5]); 
					sum3_StateCoup[4] = sum3_StateCoup[4]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][6]); 
					sum3_StateCoup[5] = sum3_StateCoup[5]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][7]); 
					sum3_StateCoup[6] = sum3_StateCoup[6]+Convert.ToInt32(dsStateCoup_Total.Tables[0].Rows[i][8]); 
				}

				if (i%3==2)
					CT_col=CT_col+3;
				else
					CT_col++;
			}

			for (int k=2; k<9; k++)
			{
				sheet.Cells[CT_col+9,k].Value = sum1_StateCoup[k-2];
				sheet.Cells[CT_col+10,k].Value = sum2_StateCoup[k-2];
				sheet.Cells[CT_col+11,k].Value = sum3_StateCoup[k-2];
			}

			// Labeling the 1st col and and last rows of the sheet
			sheet.Cells[CT_col+8,1].Value = "TOTAL:";
			sheet.Cells[CT_col+9,1].Value = "NET ISS";
			sheet.Cells[CT_col+10,1].Value = "OVER - ISS";
			sheet.Cells[CT_col+11,1].Value = "VALID ISS";


			// Deleting the extra rows and cols
			for ( int rowclear = CT_col+12; rowclear<250; rowclear++)
			{
				for ( int colclear = 1; colclear<10; colclear++)
				{
					sheet.Cells[rowclear,colclear].Value = "";
				}
			}


											
			}// Closing function
		
		// State Total for Non Coupon Operational
		private void BindNonCoupStateTotal(string Non_ST_ID, int[] CoupStateTotal)
		{

			//Getting StateShortName
			string NonCoupOpStateTotal_sql_shortName = "SELECT  Name, Shortname,RegionId FROM TState where stateid= " + Non_ST_ID;
			DataSet dsforNonCoupOpStateTotal_sql_shortName = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, NonCoupOpStateTotal_sql_shortName);

			//Getting RegionName
			string sql_Region_NameforNonCoupOpStateTotal = "SELECT  name FROM TRegion where regionid=" + dsforNonCoupOpStateTotal_sql_shortName.Tables[0].Rows[0][2];
			DataSet dsforsql_Region_NameforNonCoupOpStateTotal = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_Region_NameforNonCoupOpStateTotal);

//			int [] sum1_StateNonCoup = new int[6];
//			int [] sum2_StateNonCoup = new int[6];
//			int [] sum3_StateNonCoup = new int[6];
			double [] sum1_StateNonCoup = new double[6];
			double [] sum2_StateNonCoup = new double[6];
			double [] sum3_StateNonCoup = new double[6];
			worksheetCount++;
			sheet = createOneSheet();
			sheet.Name = Convert.ToString(dsforNonCoupOpStateTotal_sql_shortName.Tables[0].Rows[0][1]);
			// Naming the State Coupon Sheet
			sheet.Name = sheet.Name + "( NonCoupon(Oper)Total)";

			sheet.Cells[2,1].Value = "REGION: " + dsforsql_Region_NameforNonCoupOpStateTotal.Tables[0].Rows[0][0];
			sheet.Cells[3,1].Value = "STATE: " + dsforNonCoupOpStateTotal_sql_shortName.Tables[0].Rows[0][0];
			sheet.Cells[4,1].Value = "";

			sheet.Cells[6,1].Value = "STATE NONCOUPON PROJECTS (OPERATIONAL) TOTAL";
			// Overwriting Reconciliation Point
			sheet.Cells[5,1].Value = "";

			sheet.Cells[4,2].Value = FYHeader;
			sheet.Cells[7,2].Value = "FOOD PACKAGE PROGRAM" +"\n"+ "(FPK)";
			sheet.Cells[7,3].Value = "ELECTRONIC BENEFITS TRANSFER" +"\n"+ "(EBT)";
			sheet.Cells[7,4].Value ="PURE TEST CASH OUT" +"\n"+ "(PCO)";
			sheet.Cells[7,5].Value ="SUPPLEMENTAL SECURITY INCOME" +"\n"+ "(SSI)";
			sheet.Cells[7,6].Value ="WELFARE REFORM INITIATIVE CASH"+"\n"+"(WRI)";
			sheet.Cells[7,7].Value ="TOTAL NONCOUPON ISSUANCE";
			sheet.Cells[7,8].Value ="GRAND TOTAL ISSUANCE";


			DataSet dsStateNonCoup_Total;

			// Non_Coupon State Total
			string StateNonCoup_Total = "select T1.cymonth, T1.roworder, " +
						"SUM(case Programid when 'FSP.FPKO1.FP' then cellvalue  else 0 end) col1, " +
						"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) col2, " +
						"SUM(case Programid when 'FSP.PCOO1.CA' then cellvalue  else 0 end) col3, " +
						"SUM(case Programid when 'FSP.SSIO1.CA' then cellvalue  else 0 end) col4, " +
						"SUM(case Programid when 'FSP.WRIO1.CA' then cellvalue  else 0 end) col5, " +
						"(SUM(case Programid when 'FSP.FPKO1.FP' then cellvalue  else 0 end) + " +
						"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) + " +
						"SUM(case Programid when 'FSP.PCOO1.CA' then cellvalue  else 0 end) + " +
						"SUM(case Programid when 'FSP.SSIO1.CA' then cellvalue  else 0 end) + " +
						"SUM(case Programid when 'FSP.WRIO1.CA' then cellvalue  else 0 end)) TotalNonCoupon " +
						"from " +
						"( " +
						"SELECT C.PART_STRING CYMONTH, O.PART_STRING ROWORDER FROM dbo.FSplit('" + monthbymonth +" ', ',') C CROSS JOIN dbo.FSplit('1,2,3',',') O  " +
						")  T1 " +
						"LEFT JOIN ( " +
						"select *, " +
						"case elementid when 32020 then 1 when 32104 then 2 " +
						"else 3 end roworder " +
						"from $DB$.dbo.tmeasure032 " +
						"where subString(agencyId,1,2) = '" + Non_ST_ID +
						"' and cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd + 
						"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and elementid in  ('32020','32104','32110') " +
						"and programid in " +
						"('FSP.FPKO1.FP','FSP.EBTO1.EB','FSP.PCOO1.CA','FSP.SSIO1.CA','FSP.WRIO1.CA') " +
						") M ON T1.cymonth = M.cymonth AND T1.roworder= M.roworder " +
						"group by T1.cymonth, T1.roworder " +
						"order by T1.cymonth, T1.roworder ";

			StateNonCoup_Total = StateNonCoup_Total.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			dsStateNonCoup_Total = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, StateNonCoup_Total);


			int NCT_col = 0;

			for ( int i=0; i<dsStateNonCoup_Total.Tables[0].Rows.Count; i++)
			
			{
				for (int w=2; w<dsStateNonCoup_Total.Tables[0].Columns.Count; w++)
				{	
					
					
					sheet.Cells[9+NCT_col,w].Value = dsStateNonCoup_Total.Tables[0].Rows[i][w];
								
									
				}

				if (i%3==0)
				{
					sum1_StateNonCoup[0] = sum1_StateNonCoup[0]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][2]); 
					sum1_StateNonCoup[1] = sum1_StateNonCoup[1]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][3]); 
					sum1_StateNonCoup[2] = sum1_StateNonCoup[2]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][4]); 
					sum1_StateNonCoup[3] = sum1_StateNonCoup[3]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][5]); 
					sum1_StateNonCoup[4] = sum1_StateNonCoup[4]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][6]); 
					sum1_StateNonCoup[5] = sum1_StateNonCoup[5]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][7]); 
					//sum1_NonCoup[6] = sum1_NonCoup[6]+Convert.ToInt32(dsCouponData.Tables[0].Rows[i][8]); 
				}
				else if (i%3==1)
				{
					sum2_StateNonCoup[0] = sum2_StateNonCoup[0]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][2]); 
					sum2_StateNonCoup[1] = sum2_StateNonCoup[1]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][3]);
					sum2_StateNonCoup[2] = sum2_StateNonCoup[2]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][4]);
					sum2_StateNonCoup[3] = sum2_StateNonCoup[3]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][5]);
					sum2_StateNonCoup[4] = sum2_StateNonCoup[4]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][6]);
					sum2_StateNonCoup[5] = sum2_StateNonCoup[5]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][7]);
				}
				else
				{
					sum3_StateNonCoup[0] = sum3_StateNonCoup[0]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][2]);
					sum3_StateNonCoup[1] = sum3_StateNonCoup[1]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][3]); 
					sum3_StateNonCoup[2] = sum3_StateNonCoup[2]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][4]);
					sum3_StateNonCoup[3] = sum3_StateNonCoup[3]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][5]);
					sum3_StateNonCoup[4] = sum3_StateNonCoup[4]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][6]);
					sum3_StateNonCoup[5] = sum3_StateNonCoup[5]+Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][7]);
				}


				if (i%3==2)
					NCT_col=NCT_col+3;
				else
					NCT_col++;
			}

			for (int k=2; k<8; k++)
			{
				sheet.Cells[NCT_col+9,k].Value = sum1_StateNonCoup[k-2];
				sheet.Cells[NCT_col+10,k].Value = sum2_StateNonCoup[k-2];
				sheet.Cells[NCT_col+11,k].Value = sum3_StateNonCoup[k-2];
			}
			// State NonCoupon 
			int row_no = 0;
//			int State_grand_Total1 =0;
//			int State_grand_Total2 =0;
//			int State_grand_Total3 = 0;
			double State_grand_Total1 =0;
			double State_grand_Total2 =0;
			double State_grand_Total3 = 0;
			for ( int i=0; i<dsStateNonCoup_Total.Tables[0].Rows.Count; i++ )
			{

				sheet.Cells[9+row_no,8].Value = Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][7]) + CoupStateTotal[i];

				if (i%3 == 0)
				{
					State_grand_Total1 = State_grand_Total1 + Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][7]) + CoupStateTotal[i];
				}
				else if (i%3 == 1)
				{
					State_grand_Total2 = State_grand_Total2 + Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][7]) + CoupStateTotal[i];
				}
				else
				{
					State_grand_Total3 = State_grand_Total3 + Convert.ToInt64(dsStateNonCoup_Total.Tables[0].Rows[i][7]) + CoupStateTotal[i];
				}
				if (i%3==2)
					row_no=row_no+3;
				else
					row_no++;
			}				
			sheet.Cells[NCT_col+9,8].Value = State_grand_Total1;
			sheet.Cells[NCT_col+10,8].Value = State_grand_Total2;
			sheet.Cells[NCT_col+11,8].Value = State_grand_Total3;





		}

		// Region Total for NonCoupon Demo
		private void BindNonCoupDemoRegionTotal( int Region_I_D )
		{
			//Getting StateShortName
			string NonCoupDemoRegionTotal_sql_shortName = "SELECT  Name, Shortname FROM TRegion where regionid= " + Region_I_D;
			DataSet dsforNonCoupDemoRegionTotal_sql_shortName = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, NonCoupDemoRegionTotal_sql_shortName);

			int [] sum1_RegionNonCoupDemo = new int[7];
			int [] sum2_RegionNonCoupDemo = new int[7];
			int [] sum3_RegionNonCoupDemo = new int[7];

			worksheetCount++;
			sheet = createOneSheet();
			sheet.Name = Convert.ToString(dsforNonCoupDemoRegionTotal_sql_shortName.Tables[0].Rows[0][1]);
			// Naming the State Coupon Sheet
			sheet.Name = sheet.Name + "( NonCoupon(Demons)Total)";

			sheet.Cells[2,1].Value = "REGION: " + dsforNonCoupDemoRegionTotal_sql_shortName.Tables[0].Rows[0][0];
			sheet.Cells[3,1].Value = "";
			sheet.Cells[4,1].Value = "";

			sheet.Cells[6,1].Value = "NONCOUPON PROJECTS (DEMONSTRATION)";
			//Overwriting Reconciliation Point
			sheet.Cells[5,1].Value = "";
			
			sheet.Cells[4,2].Value = FYHeader;
			sheet.Cells[7,2].Value = "";
			sheet.Cells[7,3].Value = "";
			sheet.Cells[7,4].Value = "ELECTRONIC BENEFITS TRANSFER"+"\n"+ "(EBT)";
			sheet.Cells[7,5].Value ="PURE TEST CASH OUT"+"\n"+ "(PCO)";
			sheet.Cells[7,6].Value ="SUPPLEMENTAL SECURITY INCOME"+"\n"+ "(SSI)";
			sheet.Cells[7,7].Value ="WELFARE REFORM INITIATIVE CASH"+"\n"+"(WRI)";
			sheet.Cells[7,8].Value ="TOTAL NONCOUPON ISSUANCE";

			DataSet dsNonCoupDemoRegionTotal;

			string sqlNonCoupDemoRegionTotal = "select T1.cymonth, T1.roworder, " +
				"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) col1, " +
				"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) col2, " +
				"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) col3, " +
				"SUM(case Programid when 'FSP.PCOD1.CA' then cellvalue  else 0 end) col4, " +
				"SUM(case Programid when 'FSP.SSID1.CA' then cellvalue  else 0 end) col5, " +
				"SUM(case Programid when 'FSP.WRID1.CA' then cellvalue when 'FSP.WRID2.CA' then cellvalue  else 0 end) col6, " +
				"(SUM(case Programid when 'FSP.PCOD1.CA' then cellvalue  else 0 end) + " +
				"SUM(case Programid when 'FSP.SSID1.CA' then cellvalue  else 0 end) + " +
				"SUM(case Programid when 'FSP.WRID1.CA' then cellvalue when 'FSP.WRID2.CA' then cellvalue  else 0 end)) TotalNonCoupon " +
				"from " +  
				"( " +
				"SELECT C.PART_STRING CYMONTH, O.PART_STRING ROWORDER FROM dbo.FSplit('" + monthbymonth +" ', ',') C CROSS JOIN dbo.FSplit('1,2,3',',') O " + 
				")  T1 " +
				"LEFT JOIN ( " +
				"select *, " +
				"case elementid when 32020 then 1 when 32104 then 2 " +
				"else 3 end roworder " +
				"from $DB$.dbo.tmeasure032 "+
				"where regionid = '" + Region_I_D +  
				//"where agencyId = '" + dsAgency.Tables[0].Rows[i][1].ToString() +
				"'and cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd +
				"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and elementid in  ('32020','32104','32110') " +
				"and programid in ('FSP.PCOD1.CA','FSPSSID1.CA','FSP.WRID1.CA','FSP.WRID2.CA') " +
				") M ON T1.cymonth = M.cymonth AND T1.roworder= M.roworder " +
				"group by T1.cymonth, T1.roworder " +
				"order by T1.cymonth, T1.roworder ";

			sqlNonCoupDemoRegionTotal = sqlNonCoupDemoRegionTotal.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			dsNonCoupDemoRegionTotal = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlNonCoupDemoRegionTotal );

			int NCDeRT_col = 0;

			for ( int i=0; i<dsNonCoupDemoRegionTotal.Tables[0].Rows.Count; i++)
			
			{
				for (int w=2; w<dsNonCoupDemoRegionTotal.Tables[0].Columns.Count; w++)
				{	
					
					
					sheet.Cells[9+NCDeRT_col,w].Value = dsNonCoupDemoRegionTotal.Tables[0].Rows[i][w];	
									
				}

				if (i%3==0)
				{
					sum1_RegionNonCoupDemo[0] = sum1_RegionNonCoupDemo[0]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][2]); 
					sum1_RegionNonCoupDemo[1] = sum1_RegionNonCoupDemo[1]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][3]); 
					sum1_RegionNonCoupDemo[2] = sum1_RegionNonCoupDemo[2]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][4]); 
					sum1_RegionNonCoupDemo[3] = sum1_RegionNonCoupDemo[3]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][5]); 
					sum1_RegionNonCoupDemo[4] = sum1_RegionNonCoupDemo[4]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][6]); 
					sum1_RegionNonCoupDemo[5] = sum1_RegionNonCoupDemo[5]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][7]); 
					sum1_RegionNonCoupDemo[6] = sum1_RegionNonCoupDemo[6]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][8]); 
				}
				else if (i%3==1)
				{
					sum2_RegionNonCoupDemo[0] = sum2_RegionNonCoupDemo[0]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][2]); 
					sum2_RegionNonCoupDemo[1] = sum2_RegionNonCoupDemo[1]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][3]); 
					sum2_RegionNonCoupDemo[2] = sum2_RegionNonCoupDemo[2]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][4]); 
					sum2_RegionNonCoupDemo[3] = sum2_RegionNonCoupDemo[3]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][5]); 
					sum2_RegionNonCoupDemo[4] = sum2_RegionNonCoupDemo[4]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][6]); 
					sum2_RegionNonCoupDemo[5] = sum2_RegionNonCoupDemo[5]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][7]); 
					sum2_RegionNonCoupDemo[6] = sum2_RegionNonCoupDemo[6]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][8]); 
				}
				else
				{
					sum3_RegionNonCoupDemo[0] = sum3_RegionNonCoupDemo[0]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][2]); 
					sum3_RegionNonCoupDemo[1] = sum3_RegionNonCoupDemo[1]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][3]); 
					sum3_RegionNonCoupDemo[2] = sum3_RegionNonCoupDemo[2]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][4]); 
					sum3_RegionNonCoupDemo[3] = sum3_RegionNonCoupDemo[3]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][5]); 
					sum3_RegionNonCoupDemo[4] = sum3_RegionNonCoupDemo[4]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][6]); 
					sum3_RegionNonCoupDemo[5] = sum3_RegionNonCoupDemo[5]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][7]); 
					sum3_RegionNonCoupDemo[6] = sum3_RegionNonCoupDemo[6]+Convert.ToInt32(dsNonCoupDemoRegionTotal.Tables[0].Rows[i][8]); 
				}


				if (i%3==2)
					NCDeRT_col=NCDeRT_col+3;
				else
					NCDeRT_col++;
			}


			for (int k=2; k<9; k++)
			{
				sheet.Cells[NCDeRT_col+9,k].Value = sum1_RegionNonCoupDemo[k-2];
				sheet.Cells[NCDeRT_col+10,k].Value = sum2_RegionNonCoupDemo[k-2];
				sheet.Cells[NCDeRT_col+11,k].Value = sum3_RegionNonCoupDemo[k-2];
			}
		}

		private void BindCoupRegionTotal(int Region_I_D )
		{
			//Getting StateShortName
			string CoupRegionTotal_sql_shortName = "SELECT  Name, Shortname FROM TRegion where regionid= " + Region_I_D;
			DataSet dsforCoupRegionTotal_sql_shortName = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, CoupRegionTotal_sql_shortName);

			int [] sum1_RegionCoup = new int[7];
			int [] sum2_RegionCoup = new int[7];
			int [] sum3_RegionCoup = new int[7];

			worksheetCount++;
			sheet = createOneSheet();
			sheet.Name = Convert.ToString(dsforCoupRegionTotal_sql_shortName.Tables[0].Rows[0][1]);
			// Naming the State Coupon Sheet
			sheet.Name = sheet.Name + "( CouponTotal)";

			sheet.Cells[2,1].Value = "REGION: " + dsforCoupRegionTotal_sql_shortName.Tables[0].Rows[0][0];
			sheet.Cells[3,1].Value = "";
			sheet.Cells[4,1].Value = "";

			sheet.Cells[6,1].Value = "COUPONS ONLY";
			//Overwriting Reconciliation Point
			sheet.Cells[5,1].Value = "";

			sheet.Cells[4,2].Value = FYHeader;
			sheet.Cells[7,2].Value = "AUTHORIZATION DOCUMENT" +"\n"+ "(ATP)";
			sheet.Cells[7,3].Value = "DIRECT ACCESS" +"\n"+"(ONLY)";
			sheet.Cells[7,4].Value ="DIRECT MAIL"+"\n"+"(DD)";
			sheet.Cells[7,5].Value ="DIRECT DELIVERY"+"\n"+"(DDI)";
			sheet.Cells[7,6].Value ="OVER THE COUNTER"+"\n"+"(OTC)";
			sheet.Cells[7,7].Value ="WELFARE REFORM INITIATIVE COUPON"+"\n"+"(WRI)";
			sheet.Cells[7,8].Value ="TOTAL COUPON ISSUANCE";

			DataSet dsCoupRegionTotal;


			string sqlCoupRegionTotal = "select T1.cymonth, T1.roworder, " +
								"SUM(case elementid when 32015 then cellvalue when 32099 then cellvalue when 32105 then cellvalue else 0 end) col1, " +
								"SUM(case elementid when 32016 then cellvalue when 32100 then cellvalue when 32106 then cellvalue else 0 end) col2, " +
								"SUM(case elementid when 32017 then cellvalue when 32101 then cellvalue when 32107 then cellvalue else 0 end) col3, " +
								"SUM(case elementid when 32019 then cellvalue when 32103 then cellvalue when 32109 then cellvalue else 0 end) col4, " +
								"SUM(case elementid when 32018 then cellvalue when 32102 then cellvalue when 32108 then cellvalue else 0 end) col5, " +
								"SUM(case elementid when 32020 then cellvalue when 32104 then cellvalue when 32110 then cellvalue else 0 end) col6, " +
								"(SUM(case elementid when 32015 then cellvalue when 32099 then cellvalue when 32105 then cellvalue else 0 end) + " +
								"SUM(case elementid when 32016 then cellvalue when 32100 then cellvalue when 32106 then cellvalue else 0 end) + " +
								"SUM(case elementid when 32017 then cellvalue when 32101 then cellvalue when 32107 then cellvalue else 0 end) + " +
								"SUM(case elementid when 32018 then cellvalue when 32102 then cellvalue when 32108 then cellvalue else 0 end) +  " +
								"SUM(case elementid when 32019 then cellvalue when 32103 then cellvalue when 32109 then cellvalue else 0 end) +  " +
								"SUM(case elementid when 32020 then cellvalue when 32104 then cellvalue when 32110 then cellvalue else 0 end)) Total  " +
								"from " +
								"( " +
								"SELECT C.PART_STRING CYMONTH, O.PART_STRING ROWORDER FROM dbo.FSplit('" + monthbymonth +" ', ',') C CROSS JOIN dbo.FSplit('1,2,3',',') O " +
								")  T1 " +
								"LEFT JOIN ( " +
								"select *, " +
								"case elementid when 32015 then 1 when 32016 then 1 when 32017 then 1 when 32018 then 1 when 32019 then 1 when 32020 then 1 " +
								"when 32099 then 2 when 32100 then 2 when 32101 then 2 when 32102 then 2 when 32103 then 2 when 32104 then 2 " +
								"else 3 end roworder " +
								"from $DB$.dbo.tmeasure032 " +
								"where regionid= '" + Region_I_D +  
								"' and cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd + 
								"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and elementid in " +
								"('32015','32016', '32017', '32018', '32019', '32020','32099','32100',  " +
								"'32101','32102','32103','32104','32105','32106','32107','32108','32109', " +
								"'32110') " +
								"and programid in " +
								"('FSP.FSPO1.FS','FSP.SSID1.FS','FSP.SSIO1.FS','FSP.WRID1.FS') " +
								") M ON T1.cymonth = M.cymonth AND T1.roworder= M.roworder " +
								"group by T1.cymonth, T1.roworder " +
								"order by T1.cymonth, T1.roworder";

			sqlCoupRegionTotal = sqlCoupRegionTotal.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			dsCoupRegionTotal = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlCoupRegionTotal);

			
			// Storing CouponData in an array to transfer it to RegionNonCouponTotal
			if (dsCoupRegionTotal.Tables[0].Rows.Count > 0)
			{
				for (int loop3 =0; loop3<dsCoupRegionTotal.Tables[0].Rows.Count;loop3++)
				{
					couponRegionTotal[loop3] = Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[loop3][8]);
				}
			}



			int CRT_col = 0;

			for ( int i=0; i<dsCoupRegionTotal.Tables[0].Rows.Count; i++)
			
			{
				for (int w=2; w<dsCoupRegionTotal.Tables[0].Columns.Count; w++)
				{					
					sheet.Cells[9+CRT_col,w].Value = dsCoupRegionTotal.Tables[0].Rows[i][w];							
				}

				if (i%3==0)
				{
					sum1_RegionCoup[0] = sum1_RegionCoup[0]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][2]); 
					sum1_RegionCoup[1] = sum1_RegionCoup[1]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][3]); 
					sum1_RegionCoup[2] = sum1_RegionCoup[2]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][4]); 
					sum1_RegionCoup[3] = sum1_RegionCoup[3]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][5]); 
					sum1_RegionCoup[4] = sum1_RegionCoup[4]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][6]); 
					sum1_RegionCoup[5] = sum1_RegionCoup[5]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][7]); 
					sum1_RegionCoup[6] = sum1_RegionCoup[6]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][8]); 
				}
				else if (i%3==1)
				{
					sum2_RegionCoup[0] = sum2_RegionCoup[0]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][2]); 
					sum2_RegionCoup[1] = sum2_RegionCoup[1]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][3]); 
					sum2_RegionCoup[2] = sum2_RegionCoup[2]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][4]); 
					sum2_RegionCoup[3] = sum2_RegionCoup[3]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][5]); 
					sum2_RegionCoup[4] = sum2_RegionCoup[4]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][6]); 
					sum2_RegionCoup[5] = sum2_RegionCoup[5]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][7]); 
					sum2_RegionCoup[6] = sum2_RegionCoup[6]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][8]); 
				}
				else
				{
					sum3_RegionCoup[0] = sum3_RegionCoup[0]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][2]); 
					sum3_RegionCoup[1] = sum3_RegionCoup[1]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][3]); 
					sum3_RegionCoup[2] = sum3_RegionCoup[2]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][4]); 
					sum3_RegionCoup[3] = sum3_RegionCoup[3]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][5]); 
					sum3_RegionCoup[4] = sum3_RegionCoup[4]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][6]); 
					sum3_RegionCoup[5] = sum3_RegionCoup[5]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][7]); 
					sum3_RegionCoup[6] = sum3_RegionCoup[6]+Convert.ToInt32(dsCoupRegionTotal.Tables[0].Rows[i][8]); 
				}
				if (i%3==2)
				CRT_col=CRT_col+3;
				else
				CRT_col++;
			}

			for (int k=2; k<9; k++)
			{
				sheet.Cells[CRT_col+9,k].Value = sum1_RegionCoup[k-2];
				sheet.Cells[CRT_col+10,k].Value = sum2_RegionCoup[k-2];
				sheet.Cells[CRT_col+11,k].Value = sum3_RegionCoup[k-2];
			}

			// Labeling the 1st col and and last rows of the sheet
			sheet.Cells[CRT_col+8,1].Value = "TOTAL:";
			sheet.Cells[CRT_col+9,1].Value = "NET ISS";
			sheet.Cells[CRT_col+10,1].Value = "OVER - ISS";
			sheet.Cells[CRT_col+11,1].Value = "VALID ISS";


			// Deleting the extra rows and cols
			for ( int rowclear = CRT_col+12; rowclear<250; rowclear++)
			{
				for ( int colclear = 1; colclear<10; colclear++)
				{
					sheet.Cells[rowclear,colclear].Value = "";
				}
			}		
		
		}//Closing Function

		private void BindNonCoupRegionTotal( int Region_I_D, int[] CoupRegionTotal)
		{
			string NonCoupOpRegionTotal_sql_shortName = "SELECT  Name, Shortname FROM TRegion where regionid= " + Region_I_D;

			DataSet dsforNonCoupOpRegionTotal_sql_shortName = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, NonCoupOpRegionTotal_sql_shortName);


			double [] sum1_RegionNonCoup = new double[6];
			double [] sum2_RegionNonCoup = new double[6];
			double [] sum3_RegionNonCoup = new double[6];

			worksheetCount++;
			sheet = createOneSheet();
			sheet.Name = Convert.ToString(dsforNonCoupOpRegionTotal_sql_shortName.Tables[0].Rows[0][1]);
			// Naming the State Coupon Sheet
			sheet.Name = sheet.Name + "( NonCoupon(Opera)Total)";

			sheet.Cells[2,1].Value = "REGION: " + dsforNonCoupOpRegionTotal_sql_shortName.Tables[0].Rows[0][0];
			sheet.Cells[3,1].Value = "";
			sheet.Cells[4,1].Value = "";


			sheet.Cells[6,1].Value = "NONCOUPON PROJECTS (OPERATIONAL)";
			//Overwriting Reconciliation Point
			sheet.Cells[5,1].Value = "";

			sheet.Cells[4,2].Value = FYHeader;
			sheet.Cells[7,2].Value = "FOOD PACKAGE PROGRAM" +"\n"+ "(FPK)";
			sheet.Cells[7,3].Value = "ELECTRONIC BENEFITS TRANSFER" +"\n"+ "(EBT)";
			sheet.Cells[7,4].Value ="PURE TEST CASH OUT" +"\n"+ "(PCO)";
			sheet.Cells[7,5].Value ="SUPPLEMENTAL SECURITY INCOME" +"\n"+ "(SSI)";
			sheet.Cells[7,6].Value ="WELFARE REFORM INITIATIVE CASH"+"\n"+"(WRI)";
			sheet.Cells[7,7].Value ="TOTAL NONCOUPON ISSUANCE";
			sheet.Cells[7,8].Value ="GRAND TOTAL ISSUANCE";

			DataSet dsNonCoupRegionTotal;

			string sqlNonCoupRegionTotal = "select T1.cymonth, T1.roworder, "  +
							"SUM(case Programid when 'FSP.FPKO1.FP' then cellvalue  else 0 end) col1, " +
							"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) col2, " +
							"SUM(case Programid when 'FSP.PCOO1.CA' then cellvalue  else 0 end) col3, " +
							"SUM(case Programid when 'FSP.SSIO1.CA' then cellvalue  else 0 end) col4, " +
							"SUM(case Programid when 'FSP.WRIO1.CA' then cellvalue  else 0 end) col5, " +
							"(SUM(case Programid when 'FSP.FPKO1.FP' then cellvalue  else 0 end) +  " +
							"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) +  " +
							"SUM(case Programid when 'FSP.PCOO1.CA' then cellvalue  else 0 end) +  " +
							"SUM(case Programid when 'FSP.SSIO1.CA' then cellvalue  else 0 end) +  " +
							"SUM(case Programid when 'FSP.WRIO1.CA' then cellvalue  else 0 end)) TotalNonCoupon " +
							"from  " +
							"( " +
							"SELECT C.PART_STRING CYMONTH, O.PART_STRING ROWORDER FROM dbo.FSplit('" + monthbymonth +" ', ',') C CROSS JOIN dbo.FSplit('1,2,3',',') O  " +
							")  T1 " +
							"LEFT JOIN ( " +
							"select *,  " +
							"case elementid when 32020 then 1 when 32104 then 2  " +
							"else 3 end roworder  " +
							"from $DB$.dbo.tmeasure032 " +
							"where regionid = '" + Region_I_D +
							"' and cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd + 
							"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and elementid in  ('32020','32104','32110') " +
							"and programid in  " +
							"('FSP.FPKO1.FP','FSP.EBTO1.EB','FSP.PCOO1.CA','FSP.SSIO1.CA','FSP.WRIO1.CA') " +
							") M ON T1.cymonth = M.cymonth AND T1.roworder= M.roworder " +
							"group by T1.cymonth, T1.roworder " +
							"order by T1.cymonth, T1.roworder"; 

				sqlNonCoupRegionTotal = sqlNonCoupRegionTotal.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			dsNonCoupRegionTotal = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlNonCoupRegionTotal);

			int NCRT_col = 0;

			for ( int i=0; i<dsNonCoupRegionTotal.Tables[0].Rows.Count; i++)
			
			{
				for (int w=2; w<dsNonCoupRegionTotal.Tables[0].Columns.Count; w++)
				{	
					
					
					sheet.Cells[9+NCRT_col,w].Value = dsNonCoupRegionTotal.Tables[0].Rows[i][w];	
									
				}

				if (i%3==0)
				{
					sum1_RegionNonCoup[0] = sum1_RegionNonCoup[0]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][2]); 
					sum1_RegionNonCoup[1] = sum1_RegionNonCoup[1]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][3]); 
					sum1_RegionNonCoup[2] = sum1_RegionNonCoup[2]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][4]); 
					sum1_RegionNonCoup[3] = sum1_RegionNonCoup[3]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][5]); 
					sum1_RegionNonCoup[4] = sum1_RegionNonCoup[4]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][6]); 
					sum1_RegionNonCoup[5] = sum1_RegionNonCoup[5]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][7]); 
					
				}
				else if (i%3==1)
				{
					sum2_RegionNonCoup[0] = sum2_RegionNonCoup[0]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][2]); 
					sum2_RegionNonCoup[1] = sum2_RegionNonCoup[1]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][3]);
					sum2_RegionNonCoup[2] = sum2_RegionNonCoup[2]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][4]);
					sum2_RegionNonCoup[3] = sum2_RegionNonCoup[3]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][5]);
					sum2_RegionNonCoup[4] = sum2_RegionNonCoup[4]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][6]);
					sum2_RegionNonCoup[5] = sum2_RegionNonCoup[5]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][7]);
				}
				else
				{
					sum3_RegionNonCoup[0] = sum3_RegionNonCoup[0]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][2]);
					sum3_RegionNonCoup[1] = sum3_RegionNonCoup[1]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][3]); 
					sum3_RegionNonCoup[2] = sum3_RegionNonCoup[2]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][4]);
					sum3_RegionNonCoup[3] = sum3_RegionNonCoup[3]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][5]);
					sum3_RegionNonCoup[4] = sum3_RegionNonCoup[4]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][6]);
					sum3_RegionNonCoup[5] = sum3_RegionNonCoup[5]+Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][7]);
				}
				if (i%3==2)
					NCRT_col=NCRT_col+3;
				else
					NCRT_col++;
			}

			for (int k=2; k<8; k++)
			{
				sheet.Cells[NCRT_col+9,k].Value = sum1_RegionNonCoup[k-2];
				sheet.Cells[NCRT_col+10,k].Value = sum2_RegionNonCoup[k-2];
				sheet.Cells[NCRT_col+11,k].Value = sum3_RegionNonCoup[k-2];
			}

			
			//NonCouponOperational Region Grand Total Issuance
			int row_number = 0;
			double Region_grand_Total1 =0;
			double Region_grand_Total2 =0;
			double Region_grand_Total3 = 0;
			for ( int i=0; i<dsNonCoupRegionTotal.Tables[0].Rows.Count; i++ )
			{
				
				sheet.Cells[9+row_number,8].Value = Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][7]) + CoupRegionTotal[i];
				if (i%3 == 0)
				{
					Region_grand_Total1 = Region_grand_Total1 + Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][7]) + CoupRegionTotal[i];
				}
				else if (i%3 == 1)
				{
					Region_grand_Total2 = Region_grand_Total2 + Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][7]) + CoupRegionTotal[i];
				}
				else
				{
					Region_grand_Total3 = Region_grand_Total3 + Convert.ToInt64(dsNonCoupRegionTotal.Tables[0].Rows[i][7]) + CoupRegionTotal[i];
				}
				if (i%3==2)
					row_number=row_number+3;
				else
					row_number++;
			}				
			sheet.Cells[NCRT_col+9,8].Value = Region_grand_Total1;
			sheet.Cells[NCRT_col+10,8].Value = Region_grand_Total2;
			sheet.Cells[NCRT_col+11,8].Value = Region_grand_Total3;



			


		}// Closing Function



		private DataSet GetAgencyIdforState ( string STATE_ID)
		{


			string sql_State = "select distinct S.StateId,A.AGENCYID, " +
							"sum(case APFW.ProgramId when 'FSP.FSPO1.FS' then 1 " +
							"when 'FSP.SSID1.FS' then 1 when 'FSP.SSIO1.FS' then 1 " +
							"when 'FSP.WRID1.FS' then 1 else 0 end) Coup, " +
							"sum(case APFW.ProgramId when 'FSP.FPKO1.FP' then 1 when 'FSP.EBTO1.EB' then 1 " +
							"when 'FSP.PCOO1.CA' then 1 when 'FSP.SSIO1.CA' then 1 else 0 end) NonCoupOp, " +
							"sum(case APFW.ProgramId when 'FSP.PCOD1.CA' then 1 " +
							"when 'FSP.SSID1.CA' then 1 when 'FSP.WRID1.CA' then 1 " +
							"when 'FSP.WRID2.CA'  then 1 else 0 end) NonCoupDe " +
							"FROM " +
							"TAgency_Program_FormWhen APFW,TAgency A, TProgram P, TState S " +
							"WHERE APFW.AgencyId=A.AgencyId " +
							"AND APFW.ProgramId=P.ProgramId " +
							"AND A.StateId = '" + STATE_ID +
							"' AND S.STATEID = A.STATEID " +
							"AND APFW.FormId in( '46') " +
							"and (APFW.cymonthstart <= '" + CYMonthEnd + "' and APFW.cymonthend >= '" + CYMonthStart + "') " +
							"group by S.StateId,A.AGENCYID " +
							"Order by  A.AGENCYID";
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_State);
		}

		private DataSet rowsforCoupNonCoupOpNonCoupDe ( string Agency_ID_Passed)
		{
			string sqlforAgencyPassed = "select distinct A.AGENCYID, " +
										"sum(case APFW.ProgramId when 'FSP.FSPO1.FS' then 1 " +
										"when 'FSP.SSID1.FS' then 1 when 'FSP.SSIO1.FS' then 1 " +
										"when 'FSP.WRID1.FS' then 1 else 0 end) Coup, " +
										"sum(case APFW.ProgramId when 'FSP.FPKO1.FP' then 1 when 'FSP.EBTO1.EB' then 1 " +
										"when 'FSP.PCOO1.CA' then 1 when 'FSP.SSIO1.CA' then 1 else 0 end) NonCoupOp, " +
										"sum(case APFW.ProgramId when 'FSP.PCOD1.CA' then 1 " +
										"when 'FSP.SSID1.CA' then 1 when 'FSP.WRID1.CA' then 1 " +
										"when 'FSP.WRID2.CA'  then 1 else 0 end) NonCoupDe " +
										"FROM " +
										"TAgency_Program_FormWhen APFW,TAgency A, TProgram P, " +
										"TState S WHERE APFW.AgencyId=A.AgencyId " +
										"AND APFW.ProgramId=P.ProgramId  " +
										"AND A.AGENCYID = '" +  Agency_ID_Passed +
										"' AND APFW.FormId in( '46') " + 
										"and (APFW.cymonthstart <= '" + CYMonthEnd + "' and APFW.cymonthend >= '" + CYMonthStart + "') " +
										"group by A.AGENCYID " +
										"Order by  A.AGENCYID";

			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlforAgencyPassed);

		}

		private DataSet GetAgencyIdforStateOnly ( string State_ID_Passed)
		{
			string sql_AgenicesforStateOnly = "select distinct A.AGENCYID, " +
										"sum(case APFW.ProgramId when 'FSP.FSPO1.FS' then 1 " +
										"when 'FSP.SSID1.FS' then 1 when 'FSP.SSIO1.FS' then 1 " +
										"when 'FSP.WRID1.FS' then 1 else 0 end) Coup, " +
										"sum(case APFW.ProgramId when 'FSP.FPKO1.FP' then 1 when 'FSP.EBTO1.EB' then 1 " +
										"when 'FSP.PCOO1.CA' then 1 when 'FSP.SSIO1.CA' then 1 else 0 end) NonCoupOp, " +
										"sum(case APFW.ProgramId when 'FSP.PCOD1.CA' then 1 " +
										"when 'FSP.SSID1.CA' then 1 when 'FSP.WRID1.CA' then 1 " +
										"when 'FSP.WRID2.CA'  then 1 else 0 end) NonCoupDe " +
										"FROM " +
										"TAgency_Program_FormWhen APFW,TAgency A, TProgram P " +
										"WHERE APFW.AgencyId=A.AgencyId " +
										"AND APFW.ProgramId=P.ProgramId " +
										"AND A.StateId = '" + State_ID_Passed +
										"' AND APFW.FormId in( '46') " +
										"and (APFW.cymonthstart <= '" + CYMonthEnd + "' and APFW.cymonthend >= '" + CYMonthStart + "') " + 
										"group by A.StateId,A.AGENCYID " +
										"Order by  A.AGENCYID";
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql_AgenicesforStateOnly);

		}
		private void USOnly ()
		{
			int coupUSTotalDisplay = 0;
			int NoncoupUSTotalDisplay = 0;
			int NoncoupDeUSTotalDisplay = 0;

			string US_Agencies = "Select distinct S.StateId,A.AGENCYID, " +
							"sum(case APFW.ProgramId when 'FSP.FSPO1.FS' then 1 " +
							"when 'FSP.SSID1.FS' then 1 when 'FSP.SSIO1.FS' then 1 " +
							"when 'FSP.WRID1.FS' then 1 else 0 end) Coup, " +
							"sum(case APFW.ProgramId when 'FSP.FPKO1.FP' then 1 when 'FSP.EBTO1.EB' then 1 " +
							"when 'FSP.PCOO1.CA' then 1 when 'FSP.SSIO1.CA' then 1 " +
							"when 'FSP.WRIO1.CA' then 1 else 0 end) NonCoupOp, " +
							"sum(case APFW.ProgramId when 'FSP.PCOD1.CA' then 1 " +
							"when 'FSP.SSID1.CA' then 1 when 'FSP.WRID1.CA' then 1 " +
							"when 'FSP.WRID2.CA'  then 1 else 0 end) NonCoupDe  " +
							"FROM " +
							"TAgency_Program_FormWhen APFW,TAgency A, TProgram P, " +
							"TState S WHERE APFW.AgencyId=A.AgencyId " +
							"AND APFW.ProgramId=P.ProgramId " +
							"AND S.STATEID = A.STATEID " +
							"AND APFW.FormId in( '46') " +
							"and (APFW.cymonthstart <= '" + CYMonthEnd + "' and APFW.cymonthend >= '" + CYMonthStart + "') " +
							"group by S.StateId,A.AGENCYID " +
							"Order by  A.AGENCYID";

			DataSet dsUS_Agencies  = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, US_Agencies);
			
			// loop for all the agencies in one fiscal year
			for ( int agency_count = 0; agency_count < dsUS_Agencies.Tables[0].Rows.Count; agency_count++)
			{

			string sqlSumUSCoupon= "Select ISNULL(sum(cellValue),0) " +
				"from $DB$.dbo.tmeasure032 " +
				"where agencyid = '" +  dsUS_Agencies.Tables[0].Rows[agency_count][1] + 
				"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and programid in ('FSP.FSPO1.FS','FSP.SSID1.FS','FSP.SSIO1.FS','FSP.WRID1.FS') " +
				"and elementid in ('32015','32016', '32017', '32018', '32019', '32020','32099','32100', " +
				"'32101','32102','32103','32104','32105','32106','32107','32108','32109', " +
				"'32110') " +
				"and cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd + "'" ;

				sqlSumUSCoupon = sqlSumUSCoupon.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			DataSet dsforsqlSumUSCoupon;

			dsforsqlSumUSCoupon = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSumUSCoupon);

			string sqlSumUSNonCouponOp ="Select ISNULL(sum(cellValue),0) " +
				"from $DB$.dbo.tmeasure032 " +
				"where agencyid= '" + dsUS_Agencies.Tables[0].Rows[agency_count][1] +
				"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and programid in ('FSP.FPKO1.FP','FSP.EBTO1.EB','FSP.PCOO1.CA','FSP.SSIO1.CA') " +
				"and elementid in  ('32020','32104','32110') " +
				"and cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd + "'";

			sqlSumUSNonCouponOp = sqlSumUSNonCouponOp.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			DataSet dsforsqlSumUSNonCouponOp;

			dsforsqlSumUSNonCouponOp = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSumUSNonCouponOp);

			string sqlSumUSNonCouponDe ="Select ISNULL(sum(cellValue),0) " +
				"from $DB$.dbo.tmeasure032 " +
				"where agencyid = '" + dsUS_Agencies.Tables[0].Rows[agency_count][1] +
				"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and programid in ('FSP.PCOD1.CA','FSP.SSID1.CA','FSP.WRID1.CA','FSP.WRID2.CA') " +
				"and elementid in ('32020','32104','32110') " +
				"and cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd + "'";

				sqlSumUSNonCouponDe = sqlSumUSNonCouponDe.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			DataSet dsforsqlSumUSNonCouponDe;

			dsforsqlSumUSNonCouponDe = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSumUSNonCouponDe);

				//110
				if ( Convert.ToInt32(dsUS_Agencies.Tables[0].Rows[agency_count][2]) > 0 && Convert.ToInt32(dsUS_Agencies.Tables[0].Rows[agency_count][3]) > 0 &&  dsUS_Agencies.Tables[0].Rows[agency_count][4].ToString() =="0" )
				{
					if ( Convert.ToDouble(dsforsqlSumUSCoupon.Tables[0].Rows[0][0]) != 0 && Convert.ToDouble(dsforsqlSumUSNonCouponOp.Tables[0].Rows[0][0]) != 0 )
					{
						coupUSTotalDisplay ++;
						NoncoupUSTotalDisplay++;
					}
					if( Convert.ToDouble(dsforsqlSumUSCoupon.Tables[0].Rows[0][0]) != 0  && Convert.ToDouble(dsforsqlSumUSNonCouponOp.Tables[0].Rows[0][0]) == 0 )
					{
						coupUSTotalDisplay ++;
						
					}
					if (Convert.ToDouble(dsforsqlSumUSCoupon.Tables[0].Rows[0][0]) == 0 && Convert.ToDouble(dsforsqlSumUSNonCouponOp.Tables[0].Rows[0][0]) != 0 )
					{
						coupUSTotalDisplay ++;
						NoncoupUSTotalDisplay++;
					}																	
																																								
																																								
				}
				
				//010
				if ( dsUS_Agencies.Tables[0].Rows[agency_count][2].ToString() =="0" && Convert.ToInt32(dsUS_Agencies.Tables[0].Rows[agency_count][3]) > 0 &&  dsUS_Agencies.Tables[0].Rows[agency_count][4].ToString() =="0" )
				{
					if ( Convert.ToDouble(dsforsqlSumUSNonCouponOp.Tables[0].Rows[0][0]) != 0 )
					{
						coupUSTotalDisplay ++;
						NoncoupUSTotalDisplay++;
					}
				}

				//001
				if ( dsUS_Agencies.Tables[0].Rows[agency_count][2].ToString() =="0"  && dsUS_Agencies.Tables[0].Rows[agency_count][3].ToString() =="0" && Convert.ToInt32(dsUS_Agencies.Tables[0].Rows[agency_count][4]) > 0 )
				{
					if ( Convert.ToDouble(dsforsqlSumUSNonCouponDe.Tables[0].Rows[0][0]) != 0)
					{	
						coupUSTotalDisplay ++;
						NoncoupDeUSTotalDisplay++;						
					}
				}
				
				//111
				if ( Convert.ToInt32(dsUS_Agencies.Tables[0].Rows[agency_count][2]) > 0 && Convert.ToInt32(dsUS_Agencies.Tables[0].Rows[agency_count][3]) > 0 && Convert.ToInt32(dsUS_Agencies.Tables[0].Rows[agency_count][4]) > 0)
				{
					if ( Convert.ToDouble(dsforsqlSumUSCoupon.Tables[0].Rows[0][0]) != 0 || Convert.ToDouble(dsforsqlSumUSNonCouponOp.Tables[0].Rows[0][0]) != 0 )
					{
						coupUSTotalDisplay ++;
						NoncoupUSTotalDisplay++;
						NoncoupDeUSTotalDisplay++;
						
					}
						
				}

				//100
				if (dsUS_Agencies.Tables[0].Rows[agency_count][2].ToString() == "1" && dsUS_Agencies.Tables[0].Rows[agency_count][3].ToString() == "0" && dsUS_Agencies.Tables[0].Rows[agency_count][4].ToString() == "0")
				{
					coupUSTotalDisplay ++;					
				}

				//101
				if( Convert.ToInt32(dsUS_Agencies.Tables[0].Rows[agency_count][2]) > 0 && dsUS_Agencies.Tables[0].Rows[agency_count][3].ToString() == "0"  && Convert.ToInt32(dsUS_Agencies.Tables[0].Rows[agency_count][4]) > 0)
				{
					if ( Convert.ToDouble(dsforsqlSumUSCoupon.Tables[0].Rows[0][0]) != 0 && Convert.ToDouble(dsforsqlSumUSNonCouponDe.Tables[0].Rows[0][0]) != 0)
					{
						coupUSTotalDisplay ++;
						NoncoupDeUSTotalDisplay++;
					}
					// to be tested as I think demo should also be included even if sum demo is zero
					if ( Convert.ToDouble(dsforsqlSumUSCoupon.Tables[0].Rows[0][0]) != 0 && Convert.ToDouble(dsforsqlSumUSNonCouponDe.Tables[0].Rows[0][0]) == 0)
					{
						coupUSTotalDisplay ++;
						NoncoupDeUSTotalDisplay++;
					}
					if ( Convert.ToDouble(dsforsqlSumUSCoupon.Tables[0].Rows[0][0]) == 0 && Convert.ToDouble(dsforsqlSumUSNonCouponDe.Tables[0].Rows[0][0]) != 0)
					{
						coupUSTotalDisplay ++;
						NoncoupDeUSTotalDisplay++;
					}

				}

				//011
				if ( dsUS_Agencies.Tables[0].Rows[agency_count][2].ToString() =="0" && Convert.ToInt32(dsUS_Agencies.Tables[0].Rows[agency_count][3]) > 0 && Convert.ToInt32(dsUS_Agencies.Tables[0].Rows[agency_count][4]) > 0)
				{
					if ( Convert.ToDouble(dsforsqlSumUSNonCouponOp.Tables[0].Rows[0][0]) != 0 && Convert.ToDouble(dsforsqlSumUSNonCouponDe.Tables[0].Rows[0][0]) != 0)
					{
						// Display Coupon/NonCoupOp/NonCouponDe
						coupUSTotalDisplay ++;
						NoncoupUSTotalDisplay++;
						NoncoupDeUSTotalDisplay++;
					}
					if (  Convert.ToDouble(dsforsqlSumUSNonCouponOp.Tables[0].Rows[0][0]) == 0 && Convert.ToDouble(dsforsqlSumUSNonCouponDe.Tables[0].Rows[0][0]) != 0)
					{
						//Display Coupon/NonCouponOp/NonCouponDe
						coupUSTotalDisplay ++;
						NoncoupUSTotalDisplay++;
						NoncoupDeUSTotalDisplay++;
					}
					if (  Convert.ToDouble(dsforsqlSumUSNonCouponOp.Tables[0].Rows[0][0]) != 0 && Convert.ToDouble(dsforsqlSumUSNonCouponDe.Tables[0].Rows[0][0]) == 0)
					{
						//Display Coupon/NonCouponOp/NonCouponDe
						coupUSTotalDisplay ++;
						NoncoupUSTotalDisplay++;
						NoncoupDeUSTotalDisplay++;
					}


				}               			
		
			
			}// closing for loop

			//add loop to empty the coupon_US_Total Array
			for ( int trackarray = 0; trackarray<36; trackarray++ )
			{
				coupon_US_Total[trackarray] = 0; // for USNonCouponTotal
			}

			if (coupUSTotalDisplay > 0 )
			{
				US_CouponDisplay();	
			}
			if ( NoncoupUSTotalDisplay > 0)
			{
				US_NonCouponOpDisplay( coupon_US_Total );
			}
			if ( NoncoupDeUSTotalDisplay >0)
			{
				US_NonCouponDeDisplay();

			}	
																								 


		}// Closing Function USOnly()


		private void US_CouponDisplay()
		{

			double [] sum1_USCoup = new double[7];
			double [] sum2_USCoup = new double[7];
			double [] sum3_USCoup = new double[7];

			worksheetCount++;
			sheet = createOneSheet();
			sheet.Name = "NATIONAL TOTAL (Coupon)";
			sheet.Cells[6,1].Value = "COUPONS ONLY";
			//Overwriting Reconciliation Point
			sheet.Cells[5,1].Value = "";

			sheet.Cells[2,1].Value = "NATIONAL TOTAL";
			sheet.Cells[3,1].Value = "";
			sheet.Cells[4,1].Value = "";
			sheet.Cells[4,2].Value = FYHeader;
			sheet.Cells[7,2].Value = "AUTHORIZATION DOCUMENT" +"\n"+ "(ATP)";
			sheet.Cells[7,3].Value = "DIRECT ACCESS" +"\n"+"(ONLY)";
			sheet.Cells[7,4].Value ="DIRECT MAIL"+"\n"+"(DD)";
			sheet.Cells[7,5].Value ="DIRECT DELIVERY"+"\n"+"(DDI)";
			sheet.Cells[7,6].Value ="OVER THE COUNTER"+"\n"+"(OTC)";
			sheet.Cells[7,7].Value ="WELFARE REFORM INITIATIVE COUPON"+"\n"+"(WRI)";
			sheet.Cells[7,8].Value ="TOTAL COUPON ISSUANCE";
			
			

			string US_Coup_Total = "select T1.cymonth, T1.roworder, " +
									"SUM(case elementid when 32015 then cellvalue when 32099 then cellvalue when 32105 then cellvalue else 0 end) col1, " +
									"SUM(case elementid when 32016 then cellvalue when 32100 then cellvalue when 32106 then cellvalue else 0 end) col2, " +
									"SUM(case elementid when 32017 then cellvalue when 32101 then cellvalue when 32107 then cellvalue else 0 end) col3, " +
									"SUM(case elementid when 32019 then cellvalue when 32103 then cellvalue when 32109 then cellvalue else 0 end) col4, " +
									"SUM(case elementid when 32018 then cellvalue when 32102 then cellvalue when 32108 then cellvalue else 0 end) col5, " +
									"SUM(case elementid when 32020 then cellvalue when 32104 then cellvalue when 32110 then cellvalue else 0 end) col6, " +
									"(SUM(case elementid when 32015 then cellvalue when 32099 then cellvalue when 32105 then cellvalue else 0 end) + " +
									"SUM(case elementid when 32016 then cellvalue when 32100 then cellvalue when 32106 then cellvalue else 0 end) + " +
									"SUM(case elementid when 32017 then cellvalue when 32101 then cellvalue when 32107 then cellvalue else 0 end) + " +
									"SUM(case elementid when 32018 then cellvalue when 32102 then cellvalue when 32108 then cellvalue else 0 end) +  " +
									"SUM(case elementid when 32019 then cellvalue when 32103 then cellvalue when 32109 then cellvalue else 0 end) +  " +
									"SUM(case elementid when 32020 then cellvalue when 32104 then cellvalue when 32110 then cellvalue else 0 end)) Total  " +
									"from " +
									"( " +
									"SELECT C.PART_STRING CYMONTH, O.PART_STRING ROWORDER FROM dbo.FSplit('" + monthbymonth +" ', ',') C CROSS JOIN dbo.FSplit('1,2,3',',') O " +
									")  T1 " +
									"LEFT JOIN ( " +
									"select *, " +
									"case elementid when 32015 then 1 when 32016 then 1 when 32017 then 1 when 32018 then 1 when 32019 then 1 when 32020 then 1  " +
									"when 32099 then 2 when 32100 then 2 when 32101 then 2 when 32102 then 2 when 32103 then 2 when 32104 then 2 " +
									"else 3 end roworder " +
									"from $DB$.dbo.tmeasure032 " +
									"where cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd + 
									"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and elementid in ('32015','32016', '32017', '32018', '32019', '32020','32099','32100', " +
									"'32101','32102','32103','32104','32105','32106','32107','32108','32109', " +
									"'32110') " +
									"and programid in ('FSP.FSPO1.FS','FSP.SSID1.FS','FSP.SSIO1.FS','FSP.WRID1.FS') " +
									") M ON T1.cymonth = M.cymonth AND T1.roworder= M.roworder " +
									"group by T1.cymonth, T1.roworder " +
									"order by T1.cymonth, T1.roworder";

			US_Coup_Total = US_Coup_Total.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			DataSet dsUS_Coup_Total = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, US_Coup_Total);

             



			// Storing CouponData in an array to transfer it to USNonCouponTotal
			if (dsUS_Coup_Total.Tables[0].Rows.Count > 0)
			{
				for (int loop3 =0; loop3<dsUS_Coup_Total.Tables[0].Rows.Count;loop3++)
				{
					coupon_US_Total[loop3] = Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[loop3][8]);
				}
			}


			int USCoup_row = 0;

			for ( int i=0; i<dsUS_Coup_Total.Tables[0].Rows.Count; i++)
			
			{
				for (int w=2; w<dsUS_Coup_Total.Tables[0].Columns.Count; w++)
				{					
					sheet.Cells[9+USCoup_row,w].Value = dsUS_Coup_Total.Tables[0].Rows[i][w];							
				}

				if (i%3==0)
				{
					sum1_USCoup[0] = sum1_USCoup[0]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][2]); 
					sum1_USCoup[1] = sum1_USCoup[1]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][3]); 
					sum1_USCoup[2] = sum1_USCoup[2]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][4]); 
					sum1_USCoup[3] = sum1_USCoup[3]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][5]); 
					sum1_USCoup[4] = sum1_USCoup[4]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][6]); 
					sum1_USCoup[5] = sum1_USCoup[5]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][7]); 
					sum1_USCoup[6] = sum1_USCoup[6]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][8]); 
				}
				else if (i%3==1)
				{
					sum2_USCoup[0] = sum2_USCoup[0]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][2]); 
					sum2_USCoup[1] = sum2_USCoup[1]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][3]); 
					sum2_USCoup[2] = sum2_USCoup[2]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][4]); 
					sum2_USCoup[3] = sum2_USCoup[3]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][5]); 
					sum2_USCoup[4] = sum2_USCoup[4]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][6]); 
					sum2_USCoup[5] = sum2_USCoup[5]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][7]); 
					sum2_USCoup[6] = sum2_USCoup[6]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][8]); 
				}
				else
				{
					sum3_USCoup[0] = sum3_USCoup[0]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][2]); 
					sum3_USCoup[1] = sum3_USCoup[1]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][3]); 
					sum3_USCoup[2] = sum3_USCoup[2]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][4]); 
					sum3_USCoup[3] = sum3_USCoup[3]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][5]); 
					sum3_USCoup[4] = sum3_USCoup[4]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][6]); 
					sum3_USCoup[5] = sum3_USCoup[5]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][7]); 
					sum3_USCoup[6] = sum3_USCoup[6]+Convert.ToDouble(dsUS_Coup_Total.Tables[0].Rows[i][8]); 
				}
				if (i%3==2)
					USCoup_row=USCoup_row+3;
				else
					USCoup_row++;
			}

			for (int k=2; k<9; k++){
				sheet.Cells[USCoup_row+9,k].Value = sum1_USCoup[k-2];
				sheet.Cells[USCoup_row+10,k].Value = sum2_USCoup[k-2];
				sheet.Cells[USCoup_row+11,k].Value = sum3_USCoup[k-2];
			}
			
			// Labeling the 1st col and and last rows of the sheet
			sheet.Cells[USCoup_row+8,1].Value = "TOTAL:";
			sheet.Cells[USCoup_row+9,1].Value = "NET ISS";
			sheet.Cells[USCoup_row+10,1].Value = "OVER - ISS";
			sheet.Cells[USCoup_row+11,1].Value = "VALID ISS";


			// Deleting the extra rows and cols
			for ( int rowclear = USCoup_row+12; rowclear<250; rowclear++)
			{
				for ( int colclear = 1; colclear<10; colclear++)
				{
					sheet.Cells[rowclear,colclear].Value = "";
				}
			}

			
		}// Closing function US_CouponDisplay

		private void US_NonCouponOpDisplay( double[] Grand_Total_Issuance)
		{
			double [] sum1_USNonCoupOp = new double[6];
			double [] sum2_USNonCoupOp = new double[6];
			double [] sum3_USNonCoupOp = new double[6];


			worksheetCount++;
			sheet = createOneSheet();
			sheet.Name = "NAT TOTAL (NonCoupon(Opera))";

			sheet.Cells[2,1].Value = "NATIONAL TOTAL";
			sheet.Cells[3,1].Value = "";
			sheet.Cells[4,1].Value = "";
			sheet.Cells[6,1].Value = "NONCOUPON PROJECTS (OPERATIONAL)";
			//Overwriting Reconciliation Point
			sheet.Cells[5,1].Value = "";

			sheet.Cells[4,2].Value = FYHeader;
			sheet.Cells[7,2].Value = "FOOD PACKAGE PROGRAM"+"\n"+ "(FPK)";
			sheet.Cells[7,3].Value = "ELECTRONIC BENEFITS TRANSFER" +"\n"+ "(EBT)";
			sheet.Cells[7,4].Value ="PURE TEST CASH OUT"+"\n"+ "(PCO)";
			sheet.Cells[7,5].Value ="SUPPLEMENTAL SECURITY INCOME" +"\n"+ "(SSI)";
			sheet.Cells[7,6].Value ="WELFARE REFORM INITIATIVE CASH"+"\n"+"(WRI)";
			sheet.Cells[7,7].Value ="TOTAL NONCOUPON ISSUANCE";
			sheet.Cells[7,8].Value ="GRAND TOTAL ISSUANCE";

			string US_NonCoupOp_Total = "select T1.cymonth, T1.roworder, " +
									"SUM(case Programid when 'FSP.FPKO1.FP' then cellvalue  else 0 end) col1, " +
									"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) col2, " +
									"SUM(case Programid when 'FSP.PCOO1.CA' then cellvalue  else 0 end) col3, " +
									"SUM(case Programid when 'FSP.SSIO1.CA' then cellvalue  else 0 end) col4, " +
									"SUM(case Programid when 'FSP.WRIO1.CA' then cellvalue  else 0 end) col5, " +
									"(SUM(case Programid when 'FSP.FPKO1.FP' then cellvalue  else 0 end) + " +
									"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) +  " +
									"SUM(case Programid when 'FSP.PCOO1.CA' then cellvalue  else 0 end) + " +
									"SUM(case Programid when 'FSP.SSIO1.CA' then cellvalue  else 0 end) + " +
									"SUM(case Programid when 'FSP.WRIO1.CA' then cellvalue  else 0 end)) TotalNonCoupon " +
									"from " +
									"( " +
									"SELECT C.PART_STRING CYMONTH, O.PART_STRING ROWORDER FROM dbo.FSplit('" + monthbymonth +" ', ',') C CROSS JOIN dbo.FSplit('1,2,3',',')O  " +
									")  T1 " +
									"LEFT JOIN ( " +
									"select *, " +
									"case elementid when 32020 then 1 when 32104 then 2 " +
									"else 3 end roworder " +
									"from $DB$.dbo.tmeasure032 " +
									"where cymonth between '" + CYMonthStart + "' and '" + CYMonthEnd +
									"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and elementid in  ('32020','32104','32110') " +
									"and programid in " +
									"('FSP.FPKO1.FP','FSP.EBTO1.EB','FSP.PCOO1.CA','FSP.SSIO1.CA','FSP.WRIO1.CA') " +
									") M ON T1.cymonth = M.cymonth AND T1.roworder= M.roworder " +
									"group by T1.cymonth, T1.roworder " +
									"order by T1.cymonth, T1.roworder";

			US_NonCoupOp_Total = US_NonCoupOp_Total.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			DataSet dsUS_NonCoupOp_Total = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, US_NonCoupOp_Total);

			int USNonCoupOp_row = 0;

			for ( int i=0; i<dsUS_NonCoupOp_Total.Tables[0].Rows.Count; i++)
			
			{
				for (int w=2; w<dsUS_NonCoupOp_Total.Tables[0].Columns.Count; w++)
				{	
					
					
					sheet.Cells[9+USNonCoupOp_row,w].Value = dsUS_NonCoupOp_Total.Tables[0].Rows[i][w];	
									
				}

				if (i%3==0)
				{
					sum1_USNonCoupOp[0] = sum1_USNonCoupOp[0]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][2]); 
					sum1_USNonCoupOp[1] = sum1_USNonCoupOp[1]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][3]); 
					sum1_USNonCoupOp[2] = sum1_USNonCoupOp[2]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][4]); 
					sum1_USNonCoupOp[3] = sum1_USNonCoupOp[3]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][5]); 
					sum1_USNonCoupOp[4] = sum1_USNonCoupOp[4]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][6]); 
					sum1_USNonCoupOp[5] = sum1_USNonCoupOp[5]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][7]); 
					
				}
				else if (i%3==1)
				{
					sum2_USNonCoupOp[0] = sum2_USNonCoupOp[0]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][2]); 
					sum2_USNonCoupOp[1] = sum2_USNonCoupOp[1]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][3]);
					sum2_USNonCoupOp[2] = sum2_USNonCoupOp[2]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][4]);
					sum2_USNonCoupOp[3] = sum2_USNonCoupOp[3]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][5]);
					sum2_USNonCoupOp[4] = sum2_USNonCoupOp[4]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][6]);
					sum2_USNonCoupOp[5] = sum2_USNonCoupOp[5]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][7]);
				}
				else
				{
					sum3_USNonCoupOp[0] = sum3_USNonCoupOp[0]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][2]);
					sum3_USNonCoupOp[1] = sum3_USNonCoupOp[1]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][3]); 
					sum3_USNonCoupOp[2] = sum3_USNonCoupOp[2]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][4]);
					sum3_USNonCoupOp[3] = sum3_USNonCoupOp[3]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][5]);
					sum3_USNonCoupOp[4] = sum3_USNonCoupOp[4]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][6]);
					sum3_USNonCoupOp[5] = sum3_USNonCoupOp[5]+Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][7]);
				}
				if (i%3==2)
					USNonCoupOp_row=USNonCoupOp_row+3;
				else
					USNonCoupOp_row++;
			}

			for (int k=2; k<8; k++)
			{
				sheet.Cells[USNonCoupOp_row+9,k].Value = sum1_USNonCoupOp[k-2];
				sheet.Cells[USNonCoupOp_row+10,k].Value = sum2_USNonCoupOp[k-2];
				sheet.Cells[USNonCoupOp_row+11,k].Value = sum3_USNonCoupOp[k-2];
			}

			//NonCouponOperational US Grand Total Issuance
			int US_row_number = 0;
			double US_grand_Total1 =0;
			double US_grand_Total2 =0;
			double US_grand_Total3 = 0;
			for ( int i=0; i<dsUS_NonCoupOp_Total.Tables[0].Rows.Count; i++ )
			{
				
				sheet.Cells[9+US_row_number,8].Value = Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][7]) + Grand_Total_Issuance[i];
				if (i%3 == 0)
				{
					US_grand_Total1 = US_grand_Total1 + Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][7]) + Grand_Total_Issuance[i];
				}
				else if (i%3 == 1)
				{
					US_grand_Total2 = US_grand_Total2 + Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][7]) + Grand_Total_Issuance[i];
				}
				else
				{
					US_grand_Total3 = US_grand_Total3 + Convert.ToDouble(dsUS_NonCoupOp_Total.Tables[0].Rows[i][7]) + Grand_Total_Issuance[i];
				}
				if (i%3==2)
					US_row_number=US_row_number+3;
				else
					US_row_number++;
			}

//			for (int k=2; k<8; k++)
//			{	
				sheet.Cells[USNonCoupOp_row+9,8].Value = US_grand_Total1;
				sheet.Cells[USNonCoupOp_row+10,8].Value = US_grand_Total2;
				sheet.Cells[USNonCoupOp_row+11,8].Value = US_grand_Total3;
//			}


		}// Closing Function

		private void US_NonCouponDeDisplay()
		{
			double [] sum1_USNonCoupDemo = new double[7];
			double [] sum2_USNonCoupDemo = new double[7];
			double [] sum3_USNonCoupDemo = new double[7];

			worksheetCount++;
			sheet = createOneSheet();
			sheet.Name = "NATIONAL TOT(NonCoupon(Demons))";
			sheet.Cells[2,1].Value = "NATIONAL TOTAL";
			sheet.Cells[3,1].Value = "";
			sheet.Cells[4,1].Value = "";
			sheet.Cells[6,1].Value = "NONCOUPON PROJECTS (DEMONSTRATION)";
			//Overwriting Reconciliation Point
			sheet.Cells[5,1].Value = "";
			
			sheet.Cells[4,2].Value = FYHeader;
			sheet.Cells[7,2].Value = "";
			sheet.Cells[7,3].Value = "";
			sheet.Cells[7,4].Value = "ELECTRONIC BENEFITS TRANSFER" +"\n"+ "(EBT)";
			sheet.Cells[7,5].Value ="PURE TEST CASH OUT" +"\n"+ "(PCO)";
			sheet.Cells[7,6].Value ="SUPPLEMENTAL SECURITY INCOME" +"\n"+ "(SSI)";
			sheet.Cells[7,7].Value ="WELFARE REFORM INITIATIVE CASH"+"\n"+"(WRI)";
			sheet.Cells[7,8].Value ="TOTAL NONCOUPON ISSUANCE";


			string US_NonCoupDe_Total = "select T1.cymonth, T1.roworder, " +
									"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) col1, " +
									"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) col2, " +
									"SUM(case Programid when 'FSP.EBTO1.EB' then cellvalue  else 0 end) col3, " +
									"SUM(case Programid when 'FSP.PCOD1.CA' then cellvalue  else 0 end) col4, " +
									"SUM(case Programid when 'FSP.SSID1.CA' then cellvalue  else 0 end) col5, " +
									"SUM(case Programid when 'FSP.WRID1.CA' then cellvalue when 'FSP.WRID2.CA' then cellvalue  else 0 end) col6, " +
									"(SUM(case Programid when 'FSP.PCOD1.CA' then cellvalue  else 0 end) + " +
									"SUM(case Programid when 'FSP.SSID1.CA' then cellvalue  else 0 end) + " +
									"SUM(case Programid when 'FSP.WRID1.CA' then cellvalue when 'FSP.WRID2.CA' then cellvalue  else 0 end)) TotalNonCoupon " +
									"from " +
									"( " +
									"SELECT C.PART_STRING CYMONTH, O.PART_STRING ROWORDER FROM dbo.FSplit('" + monthbymonth +" ', ',') C CROSS JOIN dbo.FSplit('1,2,3',',') O  " +
									")  T1 " +
									"LEFT JOIN ( " +
									"select *, " +
									"case elementid when 32020 then 1 when 32104 then 2 " +
									"else 3 end roworder " +
									"from $DB$.dbo.tmeasure032 " +
									"where cymonth between '" + CYMonthStart +"' and '" + CYMonthEnd + 
									"' AND IsSystemEstimate ='0' AND IsUserEstimate = '0' and elementid in  ('32020','32104','32110') " + 
									"and programid in " +
									"('FSP.PCOD1.CA','FSP.SSID1.CA','FSP.WRID1.CA','FSP.WRID2.CA') " +
									") M ON T1.cymonth = M.cymonth AND T1.roworder= M.roworder " +
									"group by T1.cymonth, T1.roworder " +
									"order by T1.cymonth, T1.roworder"; 

			US_NonCoupDe_Total = US_NonCoupDe_Total.Replace("$DB$", SqlAccess.SqlDB_Analysis);

			DataSet dsUS_NonCoupDe_Total = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, US_NonCoupDe_Total);

			

			int USNonCoupDe_row = 0;

			for ( int i=0; i<dsUS_NonCoupDe_Total.Tables[0].Rows.Count; i++)
			
			{
				for (int w=2; w<dsUS_NonCoupDe_Total.Tables[0].Columns.Count; w++)
				{	
					
					
					sheet.Cells[9+USNonCoupDe_row,w].Value = dsUS_NonCoupDe_Total.Tables[0].Rows[i][w];	
									
				}

				if (i%3==0)
				{
					sum1_USNonCoupDemo[0] = sum1_USNonCoupDemo[0]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][2]); 
					sum1_USNonCoupDemo[1] = sum1_USNonCoupDemo[1]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][3]); 
					sum1_USNonCoupDemo[2] = sum1_USNonCoupDemo[2]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][4]); 
					sum1_USNonCoupDemo[3] = sum1_USNonCoupDemo[3]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][5]); 
					sum1_USNonCoupDemo[4] = sum1_USNonCoupDemo[4]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][6]); 
					sum1_USNonCoupDemo[5] = sum1_USNonCoupDemo[5]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][7]); 
					sum1_USNonCoupDemo[6] = sum1_USNonCoupDemo[6]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][8]); 
				}
				else if (i%3==1)
				{
					sum2_USNonCoupDemo[0] = sum2_USNonCoupDemo[0]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][2]); 
					sum2_USNonCoupDemo[1] = sum2_USNonCoupDemo[1]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][3]); 
					sum2_USNonCoupDemo[2] = sum2_USNonCoupDemo[2]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][4]); 
					sum2_USNonCoupDemo[3] = sum2_USNonCoupDemo[3]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][5]); 
					sum2_USNonCoupDemo[4] = sum2_USNonCoupDemo[4]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][6]); 
					sum2_USNonCoupDemo[5] = sum2_USNonCoupDemo[5]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][7]); 
					sum2_USNonCoupDemo[6] = sum2_USNonCoupDemo[6]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][8]); 
				}
				else
				{
					sum3_USNonCoupDemo[0] = sum3_USNonCoupDemo[0]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][2]); 
					sum3_USNonCoupDemo[1] = sum3_USNonCoupDemo[1]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][3]); 
					sum3_USNonCoupDemo[2] = sum3_USNonCoupDemo[2]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][4]); 
					sum3_USNonCoupDemo[3] = sum3_USNonCoupDemo[3]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][5]); 
					sum3_USNonCoupDemo[4] = sum3_USNonCoupDemo[4]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][6]); 
					sum3_USNonCoupDemo[5] = sum3_USNonCoupDemo[5]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][7]); 
					sum3_USNonCoupDemo[6] = sum3_USNonCoupDemo[6]+Convert.ToDouble(dsUS_NonCoupDe_Total.Tables[0].Rows[i][8]); 
				}


				if (i%3==2)
					USNonCoupDe_row=USNonCoupDe_row+3;
				else
					USNonCoupDe_row++;
			}


			for (int k=2; k<9; k++)
			{
				sheet.Cells[USNonCoupDe_row+9,k].Value = sum1_USNonCoupDemo[k-2];
				sheet.Cells[USNonCoupDe_row+10,k].Value = sum2_USNonCoupDemo[k-2];
				sheet.Cells[USNonCoupDe_row+11,k].Value = sum3_USNonCoupDemo[k-2];
			}


		}// Closing Function

		//Not using StateDisplayFunction in this report.
//		private void StateDisplay ( int StateID )
//		{
//			
//
//			string sqlState = "Select ts.name,ts.shortname,tr.name from "+
//				"(Select name,shortname,regionid from tstate where stateid= " + StateID + ") " +
//				"ts join (Select name,regionid from tregion) tr on tr.regionid = ts.regionid";
//
//			DataSet datasqlState= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlState);
//
//			sqlMain = "Select *, case forCal1 when 0 then 0 else ((diff / forCal1)*100) end percentage from (Select  tp.description,TAP.programid, ta.name, TAP.agencyid, ISNULL(m31.cellvalue,0) forCal1, ISNULL(m23.cellvalue,0) forCal2, " +
//				"(ISNULL(m31.cellvalue,0) - ISNULL(m23.cellvalue,0)) diff " +
//				" " +
//				"from (select distinct agencyid, programid from tagency_program_formwhen " + 
//				"where formid in ('388a','101') and " + cymonthJuly + " between cymonthstart and cymonthend " +
//				"and programid like 'FSP.%') TAP " +
//				"left join (Select ElementId,ProgramId,AgencyId, CellValue from TMeasure31 " +
//				"Where Cymonth = " + cymonthJuly + " and  ElementId =31702) m31 " +
//				"on TAP.agencyid = m31.agencyid and  TAP.programid = m31.programid "+ 
//				"left join (Select ElementId,ProgramId,AgencyId, CellValue from TMeasure23 "+
//				"Where Cymonth =" + cymonthJuly + " and  ElementId =23006) m23 "+
//				"on TAP.agencyid = m23.agencyid and  TAP.programid = m23.programid "+ 
//				"inner join tprogram tp on tp.programid = tap.programid "+
//				"inner join tagency ta on ta.agencyid = tap.agencyid "+
//				"where  TA.stateid = " + StateID + " ) TR WHERE forCal1 <>forCal2 order by programid,agencyid";
//
//			double sum388a=0.00;
//			double sum101=0.00;
//			double sumdiff=0.00;
//			double Percentage=0.00;
//
//			DataSet dataSRMain= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlMain);
//				
//			for ( int i=0; i<dataSRMain.Tables[0].Rows.Count; i++)
//			{
//				if ( i==0 )
//				{
//					worksheetCount++;
//					//WorksheetNames[worksheetCount] = WorksheetName;
//					sheet = createOneSheet();
//						
//						
//					sheet.Cells[8+i,col388a].Value = dataSRMain.Tables[0].Rows[i][4];
//					sheet.Cells[8+i,col101].Value = dataSRMain.Tables[0].Rows[i][5];
//						
//						
//					// summation of cols for 388a and 101
//					sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
//					sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
//					sheet.Cells[8+i+1,col388a].Value = sum388a;
//					sheet.Cells[8+i+1,col101].Value = sum101;
//					sheet.Cells[8+i+1,1].Value = "STATE TOTAL";
//
//					//FNS-388a minus FNS-101
//					sheet.Cells[8+i,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
//					sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
//					sheet.Cells[8+i+1,col101+2].Value = sumdiff;
//					//sheet.Cells[8+i,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
//						
//					//FNS-388a to FNS-101 PERCENT
//					int r = dataSRMain.Tables[0].Columns.Count;
//
//					sheet.Cells[8+i,col101+4].Value = dataSRMain.Tables[0].Rows[i][7];
//					//sumPercentage = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][7]) + sumPercentage;
//					//sheet.Cells[8+i+1,col101+4].Value = sumPercentage;
//
//					if ( sum388a == 0)
//					{
//						sheet.Cells[8+i+1,col101+4].Value = 0;
//					}
//					else
//					{
//						Percentage = ((sumdiff/sum388a)*100);
//								
//						sheet.Cells[8+i+1,col101+4].Value = Percentage;
//					}
//
//						
//					
//					// Name of the Project
//					sheet.Cells[8+i,1].Value = dataSRMain.Tables[0].Rows[i][2];
//
//					// TIME AND DATE IN SHEET GENERATED
//					sheet.Cells[1,8].Value = "DATE:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
//					sheet.Cells[2,8].Value = "TIME:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");
//						
//				
//						
//					//Naming header area of sheet
//					SheetName = dataSRMain.Tables[0].Rows[i][1].ToString();
//					
//						
//					SheetName = SheetName.Substring(4,8);
//					sheet.Name=  datasqlState.Tables[0].Rows[i][1].ToString() + " (" + SheetName +")";			
//						
//					sheet.Cells[2,1].Value = "Region: "+ datasqlState.Tables[0].Rows[0][2];
//					sheet.Cells[3,1].Value = "State: "+ datasqlState.Tables[0].Rows[0][0];;
//						
//					sheet.Cells[4,1].Value = dataSRMain.Tables[0].Rows[i][0];
//					sheet.Cells[5,3].Value = "FISCAL YEAR " + year;
//						
//					
//
//
//					
//				}
//				if ( (i >0) && (dataSRMain.Tables[0].Rows[i][1].ToString() == dataSRMain.Tables[0].Rows[i-1][1].ToString()))
//				{
//					//SAWorksheet samesheet = xlApp.Worksheets[1];
//					//sheet = samesheet;
//					if ( pos > 0)
//					{
//						
//						sheet.Cells[8+pos,col388a].Value = dataSRMain.Tables[0].Rows[i][4];
//						sheet.Cells[8+pos,col101].Value = dataSRMain.Tables[0].Rows[i][5];
//
//							
//						//summation of cols for 388a and 101
//						sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
//						sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
//						sheet.Cells[8+pos+1,col388a].Value = sum388a;
//						sheet.Cells[8+pos+1,col101].Value = sum101;
//						sheet.Cells[8+pos+1,1].Value = "STATE TOTAL";
//
//						//FNS-388a minus FNS-101
//						sheet.Cells[8+pos,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
//						sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
//						sheet.Cells[8+pos+1,col101+2].Value = sumdiff;
//						//sheet.Cells[8+pos,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
//							
//						//FNS-388a to FNS-101 PERCENT
//						sheet.Cells[8+pos,col101+4].Value = dataSRMain.Tables[0].Rows[i][7];
//						//sumPercentage = Convert.ToInt32(dataSRMain.Tables[0].Rows[i][7]) + sumPercentage;
//						//sheet.Cells[8+pos+1,col101+4].Value = sumPercentage;
//
//						if ( sum388a == 0 )
//						{
//							sheet.Cells[8+pos+1,col101+4].Value = 0;
//						}
//						else
//						{
//							Percentage = ((sumdiff/sum388a)*100);
//							sheet.Cells[8+pos+1,col101+4].Value = Percentage;
//						}
//								
//							
//						// Name of the Project
//						sheet.Cells[8+pos,1].Value = dataSRMain.Tables[0].Rows[i][2];
//
//						pos++;
//					}
//					else
//					{
//						sheet.Cells[8+i,col388a].Value = dataSRMain.Tables[0].Rows[i][4];
//						sheet.Cells[8+i,col101].Value = dataSRMain.Tables[0].Rows[i][5];
//							
//						//summation of cols for 388a and 101
//						sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
//						sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
//						sheet.Cells[8+i+1,col388a].Value = sum388a;
//						sheet.Cells[8+i+1,col101].Value = sum101;
//						sheet.Cells[8+i+1,1].Value = "STATE TOTAL";
//
//						//FNS-388a minus FNS-101
//						sheet.Cells[8+i,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
//						sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
//						sheet.Cells[8+i+1,col101+2].Value = sumdiff;
//						//sheet.Cells[8+i,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
//							
//						//FNS-388a to FNS-101 PERCENT
//						sheet.Cells[8+i,col101+4].Value = dataSRMain.Tables[0].Rows[i][7];
//						//sumPercentage = Convert.ToInt32(dataSRMain.Tables[0].Rows[i][7]) + sumPercentage;
//						//sheet.Cells[8+i+1,col101+4].Value = sumPercentage;
//
//						if ( sum388a == 0 )
//						{
//							sheet.Cells[8+i+1,col101+4].Value = 0;
//						}
//						else
//						{
//							Percentage = ((sumdiff/sum388a)*100);
//							sheet.Cells[8+i+1,col101+4].Value = Percentage;
//						}
//
//
//							
//						// Name of the Project
//						sheet.Cells[8+i,1].Value = dataSRMain.Tables[0].Rows[i][2];
//					}
//						
//
//				}
//
//					
//				if ( ( i >0 ) && (dataSRMain.Tables[0].Rows[i][1].ToString() != dataSRMain.Tables[0].Rows[i-1][1].ToString()))
//				{
//					worksheetCount++;
//					sheet = createOneSheet();
//							
//					sheet.Cells[8,col388a].Value = dataSRMain.Tables[0].Rows[i][4];
//					sheet.Cells[8,col101].Value = dataSRMain.Tables[0].Rows[i][5];
//
//							
//					sum388a = 0;
//					sum101 = 0;
//					sumdiff = 0;
//					Percentage = 0.00;
//
//					// summation of cols for 388a and 101
//					sum388a = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][4]) + sum388a;
//					sum101 = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][5]) + sum101;
//					sheet.Cells[8+1,col388a].Value = sum388a;
//					sheet.Cells[8+1,col101].Value = sum101;
//					sheet.Cells[8+1,1].Value = "STATE TOTAL";
//
//					//FNS-388a minus FNS-101
//					sheet.Cells[8,col101+2].Value = dataSRMain.Tables[0].Rows[i][6];
//					sumdiff = Convert.ToDouble(dataSRMain.Tables[0].Rows[i][6]) + sumdiff;
//					sheet.Cells[8+1,col101+2].Value = sumdiff;
//					//sheet.Cells[8,col101+2].Value = (Convert.ToInt32(dataSRMain.Tables[0].Rows[i][4]) - Convert.ToInt32(dataSRMain.Tables[0].Rows[i][5]));
//							
//					//FNS-388a to FNS-101 PERCENT
//					sheet.Cells[8,col101+4].Value = dataSRMain.Tables[0].Rows[i][7];
//					//sumPercentage = Convert.ToInt32(dataSRMain.Tables[0].Rows[i][7]) + sumPercentage;
//					//sheet.Cells[8+1,col101+4].Value = sumPercentage;
//					if( sum388a == 0 )
//					{
//						sheet.Cells[8+1,col101+4].Value = 0;
//					}
//					else
//					{
//						Percentage = ((sumdiff/sum388a)*100);
//						sheet.Cells[8+1,col101+4].Value = Percentage;
//					}
//
//					//Name of the Project
//					sheet.Cells[8,1].Value = dataSRMain.Tables[0].Rows[i][2];
//
//					// TIME AND DATE IN SHEET GENERATED
//					sheet.Cells[1,8].Value = "DATE:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
//					sheet.Cells[2,8].Value = "TIME:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");
//					
//						
//					// Naming header area of sheet
//					SheetName = dataSRMain.Tables[0].Rows[i][1].ToString();
//					SheetName = SheetName.Substring(4,8);
//					sheet.Name=  datasqlState.Tables[0].Rows[0][1].ToString() + " (" + SheetName +")";
//						
//
//					sheet.Cells[4,1].Value = dataSRMain.Tables[0].Rows[i][0];
//
//							
//					//sheet.Cells[8+pos,col388a].Value = dataSRMain.Tables[0].Rows[i][4];
//					//sheet.Cells[8+pos,col101].Value = dataSRMain.Tables[0].Rows[i][5];
//					pos++;
//					
//						
//
//				}
//			}
//			pos =0;
//
//
//
//		}// closing StateDisplay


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
			sheet.ShowGridlines = 0;
			for ( int rowClear = 8; rowClear<250; rowClear++)
			{
				for ( int colClear = 2; colClear<10; colClear++)
				{
					sheet.Cells[rowClear,colClear].Value = "";
				}
			}

            //sheet.PageSetup.HeaderMargin = 0.25;
            //sheet.PageSetup.LeftHeader = @"&""Arial""&&09&B&I&UInternal Use Only. Not Authorized For Relese.";
            //sheet.PageSetup.LeftFooter = FOOTER_LEFT;
            //sheet.PageSetup.CenterFooter= FOOTER_CENTER;

			// TIME AND DATE IN SHEET GENERATED
			sheet.Cells[1,8].Value = "DATE:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			sheet.Cells[2,8].Value = "TIME:"+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

			//sheet.Name = SheetName;
			if (worksheetCount > 1)
				sheet.PageSetup.SetPrintTitleRows(1,7);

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