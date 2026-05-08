using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Collections;
using System.Configuration;

namespace Ndb8.Business 
{
	#region NDBCSFPWEBTAB Summary
	/// <summary>
	/// Description: Implement CER 1749, NSFP
	///	Created By:  Xiuping Xu
	///	Created On:  06/30/2010
	///	Last Modified Date: 06/30/2010
	///	Version   :  1.0
	///	Revision  :  0.0			 
	/// </summary>
	#endregion 

	public class NdbCSFPWEBTAB : SCReport 
	{
//		protected string[] timeArray;
//		int timeNumber;
//		string timeList;
//		int reportTimeYear;
//		int reportCYMonth;
//		string reportTimeType;
//		bool pre = true;

		//new definitions
		int KD4Row = 28, FY = 1989, previousFY = 0, reportColumns = 6;
        string [] reportArray = new string[3];		//hold all nine report names
		Hashtable htPrintArea = new Hashtable();	//hold all nine report rows/columns
		Hashtable htNSLPAnnualPercentage = new Hashtable(); //hold NSLP Annual Percentage
		//for the second report
		Hashtable htColumn2 = new Hashtable(); //hold Coulmn 2 data
		Hashtable htColumn3 = new Hashtable(); //hold Coulmn 3 data
		Hashtable htColumn4 = new Hashtable(); //hold Coulmn 4 data
		Hashtable htColumn5 = new Hashtable(); //hold Coulmn 5 data
		Hashtable htColumn6 = new Hashtable(); //hold Coulmn 6 data
		Hashtable htColumn7 = new Hashtable(); //hold Coulmn 7 data
		//for the third report
		Hashtable htColumn32 = new Hashtable(); //hold Coulmn 2 data
		Hashtable htColumn33 = new Hashtable(); //hold Coulmn 3 data
		Hashtable htColumn34 = new Hashtable(); //hold Coulmn 4 data
		Hashtable htColumn36 = new Hashtable(); //hold Coulmn 6 data

		string templatePath = "";	
		SAExcelApplication xla, xlaWhole;

		public NdbCSFPWEBTAB() 
		{
			//save report names
			reportArray[0] = "CSFP";	//Misc. report 20
			reportArray[1] = "";		//customized
			reportArray[2] = "";		//customized

			//create SAExcelApplication objects
			xla = new SAExcelApplicationClass();	
			templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/CSFPWEBTAB.xlsx";
			xla.Open(templatePath, false);

			xlaWhole = new SAExcelApplicationClass();
			templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/CSFPWEBTAB.xlsx";
			xlaWhole.Open(templatePath, false);
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			int startFY = FY;

			if(int.Parse(TimeIn.ToString().Substring(4, 2)) >= 9)
				previousFY = int.Parse(TimeIn.ToString().Substring(0, 4));
			else
				previousFY = int.Parse(TimeIn.ToString().Substring(0, 4)) - 1;

			//set up individual report printing area rows 
			htPrintArea[reportArray[0]] = "65";	
			htPrintArea[reportArray[1]] = Convert.ToString(previousFY - FY + KD4Row);
			htPrintArea[reportArray[2]] = "65";
		
			//process first sheet
			for (int i = 0; i < reportArray.Length - 2; i++)	
			{
				ReportName = reportArray[i];
				reportName = reportArray[i];
				NdbReport report = NdbReportFactory.GetNdbReport(reportName);
				report.DataBaseName = NdbConstant.DB_PRELOAD;
				report.ReportName = reportName;

				report.NdbUser = NdbUser;
				reportTime = TimeIn.ToString();
				report.TimeIn = TimeIn.ToString();

				xla = report.GenerateWorkBook();

				SAWorksheet sheet1 = xla.Worksheets[1];
				SAWorksheet sheetWhole = xlaWhole.Worksheets[i + 1];

				TransferData(sheet1, sheetWhole, reportName);
			}
			
			//load data for second report
			if (htColumn2.Count == 0)
			{
				GetReportata2();
				GetReportata26();
			}
			
			//process second report
			//Load Total data
			if (htColumn7.Count == 0)
				GetReportata2Total();

			for (int y = startFY; y <= previousFY; y++)
			{
				SAWorksheet sheetWhole = xlaWhole.Worksheets[2];

				//set up date
				sheetWhole.Cells[2, 1].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM dd, yyyy") + ")";

				sheetWhole.Cells[KD4Row, 1].Value = y;
				sheetWhole.Cells[KD4Row, 1].Format = sheetWhole.Cells[26, 1].Format;

				if (htColumn2.ContainsKey(y))
					sheetWhole.Cells[KD4Row, 2].Value = htColumn2[y];
				else
					sheetWhole.Cells[KD4Row, 2].Value = 0.0;
				sheetWhole.Cells[KD4Row, 2].Format = sheetWhole.Cells[27, 2].Format;

				if (htColumn3.ContainsKey(y))
					sheetWhole.Cells[KD4Row, 3].Value = htColumn3[y];
				else
					sheetWhole.Cells[KD4Row, 3].Value = 0.0;
				sheetWhole.Cells[KD4Row, 3].Format = sheetWhole.Cells[27, 3].Format;

				if (htColumn4.ContainsKey(y))
					sheetWhole.Cells[KD4Row, 4].Value = htColumn4[y];
				else
					sheetWhole.Cells[KD4Row, 4].Value = 0.0;
				sheetWhole.Cells[KD4Row, 4].Format = sheetWhole.Cells[27, 4].Format;

				if (htColumn5.ContainsKey(y))
					sheetWhole.Cells[KD4Row, 5].Value = htColumn5[y];
				else
					sheetWhole.Cells[KD4Row, 5].Value = 0.0;
				sheetWhole.Cells[KD4Row, 5].Format = sheetWhole.Cells[27, 5].Format;

				if (htColumn6.ContainsKey(y))
					sheetWhole.Cells[KD4Row, 6].Value = htColumn6[y];
				else
					sheetWhole.Cells[KD4Row, 6].Value = 0.0;
				sheetWhole.Cells[KD4Row, 6].Format = sheetWhole.Cells[27, 6].Format;

				if (htColumn7.Contains(y))
					sheetWhole.Cells[KD4Row, 7].Value = htColumn7[y];
				else
					sheetWhole.Cells[KD4Row, 7].Value = 0.0;
				sheetWhole.Cells[KD4Row, 7].Format = sheetWhole.Cells[27, 7].Format;

				//put footnotes
				if (y == previousFY)	
				{
                    for (int i = 1; i <= 8; i++)
                    {
                        //sheetWhole.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgMedium);
                        //sheetWhole.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgMedium);
                        sheetWhole.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                        sheetWhole.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
                        if (i == 8)
                        {
                          for (int j=1;j<=7;j++)
                                //sheetWhole.Cells[KD4Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgMedium);
                                sheetWhole.Cells[KD4Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
                        }
                        sheetWhole.Cells.MergeCells(KD4Row + i, 1, 1, 7);
                    }

					
					sheetWhole.Cells[KD4Row + 2, 1].Value = "All data are subject to revision. ";
					sheetWhole.Cells[KD4Row + 2, 1].Format.Font.Bold = 1;
                    sheetWhole.Cells[KD4Row + 2, 1].Style.HorizontalAlignment = Style.HAlign.Left;
					

					sheetWhole.Cells[KD4Row + 3, 1].Value = "1] Formerly known as Nutrition Program for the Elderly.  Includes the value of commodities delivered to State warehouses and cash-in-lieu of commodities.    Beginning in FY 2001, grants are based on the proportion of total meals served the previous year by each State agency and Indian tribal organization.  In FY 2003, administration of the program was transferred to the Agency on Aging (Department of Health and Human Services); FNS' role was limited to providing commodities for State or Indian agencies which elect food distribution for a portion of their grant.";
					sheetWhole.Cells[KD4Row + 3, 1].Format.Font.Bold = 1;
					sheetWhole.Cells[KD4Row + 3, 1].Format.WrapText = 1;
					sheetWhole.Cells.set_RowHeight(KD4Row + 3, 95.0);
                    sheetWhole.Cells[KD4Row + 3, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					sheetWhole.Cells[KD4Row + 4, 1].Value = "2] Includes the value of commodities distributed to participants, the Federal share of State administrative expenses, and other costs (e.g., storage and transportation, demo. projects, and food losses--FY 1996 onward).  Originally established to provide commodity assistance to needy families, the program was gradually replaced by the Food Stamp Program (FSP).  After FY 1975--when the  FSP attained nationwide coverage--it was limited to Indian reservations which preferred food distribution to food stamps, and to certain Pacific islands.  The latter were  gradually phased out from the late 1980's to the mid 1990's as the islands converted from U.S. territorial status to commonwealths.";
					sheetWhole.Cells[KD4Row + 4, 1].Format.Font.Bold = 1;
					sheetWhole.Cells[KD4Row + 4, 1].Format.WrapText = 1;
					sheetWhole.Cells.set_RowHeight(KD4Row + 4, 105.0);
                    sheetWhole.Cells[KD4Row + 4, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					sheetWhole.Cells[KD4Row + 5, 1].Value = "3] Includes the value of surplus commodities delivered to State warehouses for distribution to charitable institutions and summer camps.";
					sheetWhole.Cells[KD4Row + 5, 1].Format.Font.Bold = 1;
					sheetWhole.Cells[KD4Row + 5, 1].Format.WrapText = 1;
					sheetWhole.Cells.set_RowHeight(KD4Row + 5, 30.0);
                    sheetWhole.Cells[KD4Row + 5, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					sheetWhole.Cells[KD4Row + 6, 1].Value = "4] Includes the value of commodities distributed to participants, the Federal share of State administrative expenses, and other costs (e.g., storage and transportation, demo. projects, and food losses--FY 1996 onward).  CSFP has two components--women, infants and children (a food distribution alternative to the WIC Program) and low-income elderly persons.  FY 2006 excludes supplemental disaster assistance provided to gulf states affected by Hurricane Katrina.";
					sheetWhole.Cells[KD4Row + 6, 1].Format.Font.Bold = 1;
					sheetWhole.Cells[KD4Row + 6, 1].Format.WrapText = 1;
					sheetWhole.Cells.set_RowHeight(KD4Row + 6, 90.0);
                    sheetWhole.Cells[KD4Row + 6, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					sheetWhole.Cells[KD4Row + 7, 1].Value = "5] Includes the value of commodities delivered to State warehouses under The Emergency Food Assistance Program (TEFAP--all years) and the Soup Kitchens/Food Banks Program (FY 1989-96) which  provided benefits analogous to TEFAP under a separate appropriation.  Also includes the Federal share of State administrative expenses.";
					sheetWhole.Cells[KD4Row + 7, 1].Format.Font.Bold = 1;
					sheetWhole.Cells[KD4Row + 7, 1].Format.WrapText = 1;
					sheetWhole.Cells.set_RowHeight(KD4Row + 7, 75.0);
                    sheetWhole.Cells[KD4Row + 7, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					sheetWhole.Cells[KD4Row + 8, 1].Value = "6] The total includes commodity disaster assistance.  It does not include commodity costs of Child Nutrition Programs.  Most disaster assistance is provided through SNAP and is included in SNAP benefit costs.  Also includes food distributed to the Bureau of Prisons, the Veterans Administration, and the SNAP Elderly Pilot Project.";
					sheetWhole.Cells[KD4Row + 8, 1].Format.Font.Bold = 1;
					sheetWhole.Cells[KD4Row + 8, 1].Format.WrapText = 1;
					sheetWhole.Cells.set_RowHeight(KD4Row + 8, 60.0);
                    sheetWhole.Cells[KD4Row + 8, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					
				}

				KD4Row++;
				FY++;
			}

			//load data for third report
			if (htColumn32.Count == 0)
				GetReportata3();

			KD4Row = 27;

			//process third report
			for (int y = startFY; y <= previousFY; y++)
			{
				SAWorksheet sheetWhole = xlaWhole.Worksheets[3];
			
				//set up date
				sheetWhole.Cells[2, 1].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM dd, yyyy") + ")";

				if (y == 2006)
					sheetWhole.Cells[KD4Row, 1].Value = y.ToString() + " 5]";
				else
					sheetWhole.Cells[KD4Row, 1].Value = y.ToString();
				sheetWhole.Cells[KD4Row, 1].Format = sheetWhole.Cells[26, 1].Format;

				if (htColumn32.ContainsKey(y))
					sheetWhole.Cells[KD4Row, 2].Value = htColumn32[y].ToString();
				else
					sheetWhole.Cells[KD4Row, 2].Value = 0.0;
				sheetWhole.Cells[KD4Row, 2].Format = sheetWhole.Cells[26, 2].Format;

				if (htColumn33.ContainsKey(y))
					sheetWhole.Cells[KD4Row, 3].Value = htColumn33[y].ToString();
				else
					sheetWhole.Cells[KD4Row, 3].Value = 0.0;
				sheetWhole.Cells[KD4Row, 3].Format = sheetWhole.Cells[26, 3].Format;

				if (htColumn34.ContainsKey(y))
					sheetWhole.Cells[KD4Row, 4].Value = htColumn34[y].ToString();
				else
					sheetWhole.Cells[KD4Row, 4].Value = 0.0;
				sheetWhole.Cells[KD4Row, 4].Format = sheetWhole.Cells[26, 4].Format;

				if (htColumn36.ContainsKey(y))
					sheetWhole.Cells[KD4Row, 6].Value = htColumn36[y].ToString();
				else
					sheetWhole.Cells[KD4Row, 6].Value = "--";
				sheetWhole.Cells[KD4Row, 6].Format = sheetWhole.Cells[26, 6].Format;

				sheetWhole.Cells[KD4Row, 5].Value = double.Parse(sheetWhole.Cells[KD4Row, 3].Value.ToString()) + double.Parse(sheetWhole.Cells[KD4Row, 4].Value.ToString());
				sheetWhole.Cells[KD4Row, 5].Format = sheetWhole.Cells[26, 5].Format;

				//put footnotes
				if (y == previousFY)	
				{
                    for (int i = 1; i <= 8; i++)
                    {
                        //sheetWhole.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgMedium);
                        //sheetWhole.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgMedium);

                        sheetWhole.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                        sheetWhole.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
                        if (i == 8)
                        {
                            for (int j = 1; j <= 6; j++)
                            {
                                //sheetWhole.Cells[KD4Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgMedium);
                                sheetWhole.Cells[KD4Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
                            }
                        }

                        sheetWhole.Cells.MergeCells(KD4Row + i, 1, 1, 6);
                    }
					sheetWhole.Cells[KD4Row + 1, 1].Value = "FY " + previousFY.ToString() + " data are preliminary; all data are subject to revision.";
					sheetWhole.Cells[KD4Row + 1, 1].Format.Font.Bold = 1;
                    sheetWhole.Cells[KD4Row + 1, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					

					sheetWhole.Cells[KD4Row + 3, 1].Value = "1] Participation data are twelve-month averages.";
					sheetWhole.Cells[KD4Row + 3, 1].Format.Font.Bold = 1;
					sheetWhole.Cells[KD4Row + 3, 1].Format.WrapText = 1;
                    sheetWhole.Cells[KD4Row + 3, 1].Style.HorizontalAlignment = Style.HAlign.Left;
					
					sheetWhole.Cells[KD4Row + 4, 1].Value = "2] Formerly known as the Needy Family Program.  Program participation was limited to Indian reservations and to certain Pacific islands after nationwide conversion to the Food Stamp Program (completed by the end of FY 1975).   Most Pacific island assistance was phased out as islands converted from U.S. territorial status to commonwealths.";
					sheetWhole.Cells[KD4Row + 4, 1].Format.Font.Bold = 1;
					sheetWhole.Cells[KD4Row + 4, 1].Format.WrapText = 1;
					sheetWhole.Cells.set_RowHeight(KD4Row + 4, 75.0);
                    sheetWhole.Cells[KD4Row + 4, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					sheetWhole.Cells[KD4Row + 5, 1].Value = "3] Initiated operations in November 1968. W-I-C is the women, infants and children component, a food distribution alternative to the WIC program.  Elderly participation was initiated on a pilot project basis in FY 1982.";
					sheetWhole.Cells[KD4Row + 5, 1].Format.Font.Bold = 1;
					sheetWhole.Cells[KD4Row + 5, 1].Format.WrapText = 1;
					sheetWhole.Cells.set_RowHeight(KD4Row + 5, 45.0);
                    sheetWhole.Cells[KD4Row + 5, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					sheetWhole.Cells[KD4Row + 6, 1].Value = "4] Until re-titled by legislation in FY 2001, this program was called Nutrition Program for the Elderly.  Meals are home delivered (meals on wheels) or served in congregate settings.  It was initiated in FY 1975 but data on meals served were not collected prior to FY 1977.  As of FY 2002,  NSIP meal counts are collected by the Administration on Aging.  As of FY 2003, NSIP is administered by AoA except for food distribution; most State/Indian agencies receive cash grants, but a small number elect to receive part of their grants as commodities.  Data collection was transferred a year early because the FY 2001 legislation mandated that the proportion of total funds received by each grantee is based on its percentage of total meals served during the previous year.";
					sheetWhole.Cells[KD4Row + 6, 1].Format.Font.Bold = 1;
					sheetWhole.Cells[KD4Row + 6, 1].Format.WrapText = 1;
					sheetWhole.Cells.set_RowHeight(KD4Row + 6, 150.0);
                    sheetWhole.Cells[KD4Row + 6, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					sheetWhole.Cells[KD4Row + 7, 1].Value = "5] The decline in FY 2006 participation is due primarily to reduced activity in New Orleans following the devastation of Hurricane Katrina; it also reflects a reduction in program caseload due to funding constraints.  FY 2006 does not include supplemental disaster assistance provided to the gulf states beginning in July.";
					sheetWhole.Cells[KD4Row + 7, 1].Format.Font.Bold = 1;
					sheetWhole.Cells[KD4Row + 7, 1].Format.WrapText = 1;
					sheetWhole.Cells.set_RowHeight(KD4Row + 7, 75.0);
                    sheetWhole.Cells[KD4Row + 7, 1].Style.HorizontalAlignment = Style.HAlign.Left;
				}

				KD4Row++;
				FY++;
			}

			return xlaWhole;
		}

		//transfer data into final reports sheet
		private void TransferData(SAWorksheet SourceSheet, SAWorksheet DestinationSheet,string reportname)
		{
			string cellValue = "";
			int row = 0;

			if (reportname != "")
			{
				row = int.Parse(htPrintArea[reportname].ToString());
	
				if (reportname == reportArray[0])
					reportColumns = 7;
				else
					reportColumns = 6;
			}

			for (int i = 1; i <= row; i++)
				for (int j = 1; j <= reportColumns; j++)
				{
					try
					{
						cellValue = SourceSheet.Cells[i, j].Value.ToString();
					}
					catch//(Exception e1)
					{
						cellValue = "";
					}

					if (cellValue != "")
					{
						DestinationSheet.Cells[i, j].Value = SourceSheet.Cells[i, j].Value;
						DestinationSheet.Cells.set_RowHeight(i, SourceSheet.Cells.get_RowHeight(i));
					}

//					//for SLMONTHLY
//					if (reportname == "SLMONTHLY")
//						if (cellValue == "--")
//							DestinationSheet.Cells.set_RowHeight(i, 0.00);
//						else
//							DestinationSheet.Cells.set_RowHeight(i, DestinationSheet.Cells.get_RowHeight(7));

					if (i == row)
						DestinationSheet.Cells[i + 2, 1].Value = "FY " + previousFY.ToString() + "  data are preliminary; all data are subject to revision.";
				}
		}

		//Get second report data
		private void GetReportata2()
		{
			SqlDataReader dr;
			string sql = "";

			sql = @"Select FiscalYear, ElementID, Round(Sum(CellValue)/1000000, 2) TotalValues
					From S2.dbo.TMeasure Where ElementID In (60009, 60008, 50727, 50728, 8706, 50733) 
					And FiscalYear Between 1989 And " + int.Parse(previousFY.ToString()) + 
					" Group By ElementID, FiscalYear Order By FiscalYear";	

			try
			{
				dr = SqlAccess.ExecuteReader(ConfigurationManager.AppSettings.Get(0), CommandType.Text, sql);

				while (dr.Read())
				{
					if (dr["ElementID"].ToString() == "60009")
						htColumn2[int.Parse(dr["FiscalYear"].ToString())] = double.Parse(dr["TotalValues"].ToString());
					else if (dr["ElementID"].ToString() == "60008")
						htColumn3[int.Parse(dr["FiscalYear"].ToString())] = double.Parse(dr["TotalValues"].ToString());
					else if ((dr["ElementID"].ToString() == "50727") || (dr["ElementID"].ToString() == "50728"))
					{
						if (htColumn4.Contains(int.Parse(dr["FiscalYear"].ToString())))
							htColumn4[int.Parse(dr["FiscalYear"].ToString())] = double.Parse(dr["TotalValues"].ToString()) + double.Parse(htColumn4[int.Parse(dr["FiscalYear"].ToString())].ToString());
						else
							htColumn4[int.Parse(dr["FiscalYear"].ToString())] = double.Parse(dr["TotalValues"].ToString());
					}
					else if (dr["ElementID"].ToString() == "8706")
						htColumn5[int.Parse(dr["FiscalYear"].ToString())] = double.Parse(dr["TotalValues"].ToString());
				}

				dr.Close();
			}
			catch//(Exception e)
			{
			}
		}

		//Get second report total data
		private void GetReportata2Total()
		{
			SqlDataReader dr;
			string sql = "";

			sql = @"Select FiscalYear, Round(Sum(CellValue)/1000000, 1) TotalValues
					From S2.dbo.TMeasure Where ElementID In (60009, 60008, 50727, 50728, 8706, 
					50733, 50731, 50732, 50730, 50169, 50171, 50181, 50183, 50193, 50195, 50729) 
					And FiscalYear Between 1989 And " + int.Parse(previousFY.ToString()) + 
				   " Group By FiscalYear Order By FiscalYear";	

			try
			{
				dr = SqlAccess.ExecuteReader(ConfigurationManager.AppSettings.Get(0), CommandType.Text, sql);

				while (dr.Read())
					htColumn7[int.Parse(dr["FiscalYear"].ToString())] = double.Parse(dr["TotalValues"].ToString());

				dr.Close();
			}
			catch//(Exception e)
			{
			}
		}

		//Get second report column 6 data
		private void GetReportata26()
		{
			SqlDataReader dr;
			string sql = "";

			sql = @"Select FiscalYear, Round(Sum(CellValue)/1000000, 1) TotalValues
					From S2.dbo.TMeasure Where ElementID In (50733, 50731, 50732, 50730) 
					And FiscalYear Between 1989 And " + int.Parse(previousFY.ToString()) + 
				  " Group By FiscalYear Order By FiscalYear";	

			try
			{
				dr = SqlAccess.ExecuteReader(ConfigurationManager.AppSettings.Get(0), CommandType.Text, sql);

				while (dr.Read())
					htColumn6[int.Parse(dr["FiscalYear"].ToString())] = double.Parse(dr["TotalValues"].ToString());

				dr.Close();
			}
			catch//(Exception e)
			{
			}
		}

		//Get third report data
		private void GetReportata3()
		{
			SqlDataReader dr;
			string sql = "";

			sql = @"Select FiscalYear, ElementID, Sum(CellValue) As TotalValues
					From S2.dbo.TMeasure Where ElementID In (16003, 59019, 8008, 60019) 
					And FiscalYear Between 1989 And " + int.Parse(previousFY.ToString()) + 
				" Group By ElementID, FiscalYear Order By FiscalYear";	

			try
			{
				dr = SqlAccess.ExecuteReader(ConfigurationManager.AppSettings.Get(0), CommandType.Text, sql);

				while (dr.Read())
				{
					if (dr["ElementID"].ToString() == "16003")
						htColumn32[int.Parse(dr["FiscalYear"].ToString())] = Math.Round(double.Parse(dr["TotalValues"].ToString()) / 12000.0, 1);
					else if (dr["ElementID"].ToString() == "59019")
						htColumn33[int.Parse(dr["FiscalYear"].ToString())] = Math.Round(double.Parse(dr["TotalValues"].ToString()) / 12000.0, 1);
					else if (dr["ElementID"].ToString() == "8008")
						htColumn34[int.Parse(dr["FiscalYear"].ToString())] = Math.Round(double.Parse(dr["TotalValues"].ToString()) / 12000.0, 1);
					else if (dr["ElementID"].ToString() == "60019")
						htColumn36[int.Parse(dr["FiscalYear"].ToString())] = Math.Round(double.Parse(dr["TotalValues"].ToString()) / 1000000.0, 1);
				}

				dr.Close();
			}
			catch//(Exception e)
			{
			}
		}

		protected override void formatElementCol(int elementIndex, string formatString) 
		{
			formatWholePage( 13, xlApp.Worksheets[1], formatString);
		}
	}
}