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
	#region NDBTEFAWEBTAB Summary
	/// <summary>
	/// Description: Implement CER 1751, TEFAP
	///	Created By:  Xiuping Xu
	///	Created On:  07/01/2010
	///	Last Modified Date: 07/01/2010
	///	Version   :  1.0
	///	Revision  :  0.0			 
	/// </summary>
	#endregion 

	public class NdbTEFAWEBTAB : SCReport 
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
        string [] reportArray = new string[2];		//hold all nine report names
		Hashtable htPrintArea = new Hashtable();	//hold all nine report rows/columns
		Hashtable htNSLPAnnualPercentage = new Hashtable(); //hold NSLP Annual Percentage
		//for the second report
		Hashtable htColumn2 = new Hashtable(); //hold Coulmn 2 data
		Hashtable htColumn3 = new Hashtable(); //hold Coulmn 3 data
		Hashtable htColumn4 = new Hashtable(); //hold Coulmn 4 data
		Hashtable htColumn5 = new Hashtable(); //hold Coulmn 5 data
		Hashtable htColumn6 = new Hashtable(); //hold Coulmn 6 data
		Hashtable htColumn7 = new Hashtable(); //hold Coulmn 7 data

		string templatePath = "";	
		SAExcelApplication xla, xlaWhole;

		public NdbTEFAWEBTAB() 
		{
			//save report names
			reportArray[0] = "TEFAP";	//Misc. report 22
			reportArray[1] = "";		//customized

			//create SAExcelApplication objects
			xla = new SAExcelApplicationClass();	
			templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/TEFAWEBTAB.xlsx";
			xla.Open(templatePath, false);

			xlaWhole = new SAExcelApplicationClass();
			templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/TEFAWEBTAB.xlsx";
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
			htPrintArea[reportArray[0]] = "66";	
			htPrintArea[reportArray[1]] = Convert.ToString(previousFY - FY + KD4Row);
		
			//process first sheet
			for (int i = 0; i < reportArray.Length - 1; i++)	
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
				GetReportata2();
			
			//process second report
			//Load Total data
			if (htColumn7.Count == 0)
			{
				GetReportata2Total();
				GetReportata26();
			}

			for (int y = startFY; y <= previousFY; y++)
			{
				SAWorksheet sheetWhole = xlaWhole.Worksheets[2];

				//set up date
				sheetWhole.Cells[2, 1].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM dd, yyyy") + ")";

				sheetWhole.Cells[KD4Row, 1].Value = y;
				sheetWhole.Cells[KD4Row, 1].Format = sheetWhole.Cells[27, 1].Format;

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
                            for (int j = 1; j <= 7; j++)
                            {
                                //sheetWhole.Cells[KD4Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgMedium);
                                sheetWhole.Cells[KD4Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
                            }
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
					sheetWhole.Cells.set_RowHeight(KD4Row + 4, 115.0);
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
				
			return xlaWhole;
		}

		//transfer data into final reports sheet
		private void TransferData(SAWorksheet SourceSheet, SAWorksheet DestinationSheet,string reportname)
		{
			string cellValue = "";
			int row = 0;
			//double d = 0.00;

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

					//for SLMONTHLY
					if (reportname == "SLMONTHLY")
					if (cellValue == "--")
						DestinationSheet.Cells.set_RowHeight(i, 0.00);
					else
						DestinationSheet.Cells.set_RowHeight(i, DestinationSheet.Cells.get_RowHeight(7));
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
			catch //(Exception e)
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
			//catch(Exception e)
            catch
			{
			}
		}

		protected override void formatElementCol(int elementIndex, string formatString) 
		{
			formatWholePage( 13, xlApp.Worksheets[1], formatString);
		}
	}
}