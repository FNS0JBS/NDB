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
	#region NDBSFSPWEBTAB Summary
	/// <summary>
	/// Description: Implement CER 1744, Summer Food Service Program
	///	Created By:  Xiuping Xu
	///	Created On:  06/30/2010
	///	Last Modified Date: 06/23/2010
	///	Version   :  1.0
	///	Revision  :  0.0			 
	/// </summary>
	#endregion 

	public class NdbSFSPWEBTAB : SCReport 
	{
//		protected string[] timeArray;
//		int timeNumber;
//		string timeList;
//		int reportTimeYear;
//		int reportCYMonth;
//		string reportTimeType;
//		bool pre = true;

		//new definitions
		int KD4Row = 27, FY = 1989, previousFY = 0, reportColumns = 6;
        string [] reportArray = new string[4];		//hold all nine report names
		Hashtable htPrintArea = new Hashtable();	//hold all nine report rows/columns
		Hashtable htNSLPAnnualPercentage = new Hashtable(); //hold NSLP Annual Percentage
		Hashtable htColumn2 = new Hashtable(); //hold second column data
		Hashtable htColumn3 = new Hashtable(); //hold third column data
		Hashtable htColumn4 = new Hashtable(); //hold fourth column data
		Hashtable htColumn5 = new Hashtable(); //hold fifth column data
		string templatePath = "";	
		SAExcelApplication xla, xlaWhole;

		public NdbSFSPWEBTAB() 
		{
			//save report names
			reportArray[0] = "KD4";			//KD4 report
			reportArray[1] = "SFCASH";		//Misc. report 2
			reportArray[2] = "SFSMEALS";	//Misc. report 3
			reportArray[3] = "SFFYPART";	//Misc. report 4

			//create SAExcelApplication objects
			xla = new SAExcelApplicationClass();	
			templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SFSPWEBTAB.xlsx";
			xla.Open(templatePath, false);

			xlaWhole = new SAExcelApplicationClass();
			templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SFSPWEBTAB.xlsx";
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
			htPrintArea[reportArray[0]] = Convert.ToString(previousFY - FY + KD4Row);
			htPrintArea[reportArray[1]] = "65";
			htPrintArea[reportArray[2]] = "65";
			htPrintArea[reportArray[3]] = "65";

			//get first report data
			GetFirstReportData();

			//process first sheet
			for (int y = startFY; y <= previousFY; y++)
			{
				SAWorksheet sheetWhole = xlaWhole.Worksheets[1];

				if (y == 1997)
					sheetWhole.Cells[KD4Row, 1].Value = y.ToString() + " 4]";
				else if (y == 2002)
					sheetWhole.Cells[KD4Row, 1].Value = y.ToString() + " 5]";
				else
					sheetWhole.Cells[KD4Row, 1].Value = y;
				sheetWhole.Cells[KD4Row, 1].Format = sheetWhole.Cells[25, 1].Format;

				sheetWhole.Cells[KD4Row, 2].Value = htColumn2[y];
				sheetWhole.Cells[KD4Row, 2].Format = sheetWhole.Cells[25, 2].Format;

				sheetWhole.Cells[KD4Row, 3].Value = htColumn3[y];
				sheetWhole.Cells[KD4Row, 3].Format = sheetWhole.Cells[25, 3].Format;

				sheetWhole.Cells[KD4Row, 4].Value = htColumn4[y];
				sheetWhole.Cells[KD4Row, 4].Format = sheetWhole.Cells[25, 4].Format;

				sheetWhole.Cells[KD4Row, 5].Value = htColumn5[y];
				sheetWhole.Cells[KD4Row, 5].Format = sheetWhole.Cells[25, 5].Format;

				//update tab name
				if (y == previousFY)
				{
					sheetWhole.Name = "SFSP Part Mls $ AnnSum FY69-" + previousFY.ToString().Substring(2);
					
					sheetWhole.Cells[2, 1].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM dd, yyyy") + ")";
	
					//handle footnote
                    for (int i = 1; i <= 7; i++)
                    {
                        sheetWhole.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgMedium);
                        sheetWhole.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgMedium);
                        if (i == 7)
                        {
                            for (int j = 1; j < 6; j++)
                            {
                                sheetWhole.Cells[KD4Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgMedium);                                
                            }
                        }
                        sheetWhole.Cells.MergeCells(KD4Row + i, 1, 1, 5);
                    }
					
					sheetWhole.Cells[KD4Row + 1, 1].Value = "FT " + previousFY.ToString() + " data are preliminary; all data are subject to revision."; 
					sheetWhole.Cells[KD4Row + 1, 1].Format.Font.Bold = 1;
                    sheetWhole.Cells[KD4Row + 1, 1].Style.HorizontalAlignment = Style.HAlign.Left;	


					sheetWhole.Cells[KD4Row + 2, 1].Value = "1] Fiscal Year 1969 through 1975 data are for the summer component of the Special Food Service Program."; 
					sheetWhole.Cells.set_RowHeight(KD4Row + 2, 45.00);
					sheetWhole.Cells[KD4Row + 2, 1].Format.Font.Bold = 1;
                    sheetWhole.Cells[KD4Row + 2, 1].Style.HorizontalAlignment = Style.HAlign.Left;
                    sheetWhole.Cells[KD4Row + 2, 1].Style.WrapText = 1;

					sheetWhole.Cells[KD4Row + 3, 1].Value = "2] Includes cash payments for meals served, sponsor administrative costs, State administrative expenses, and health inspection costs.  Also includes entitlement and bonus commodity costs for FY 1978 onward; prior year data  are included under the Child and Adult Care Food Program."; 
					sheetWhole.Cells.set_RowHeight(KD4Row + 3, 75.00);
					sheetWhole.Cells[KD4Row + 3, 1].Format.Font.Bold = 1;
                    sheetWhole.Cells[KD4Row + 3, 1].Style.HorizontalAlignment = Style.HAlign.Left;
                    sheetWhole.Cells[KD4Row + 3, 1].Style.WrapText = 1;

					sheetWhole.Cells[KD4Row + 4, 1].Value = "3] TQ = Transitional Quarter, the interim between the old definition of  fiscal year (July through June) and the current one (October through September)."; 
					sheetWhole.Cells.set_RowHeight(KD4Row + 4, 45.00);
					sheetWhole.Cells[KD4Row + 4, 1].Format.Font.Bold = 1;
                    sheetWhole.Cells[KD4Row + 4, 1].Style.HorizontalAlignment = Style.HAlign.Left;
                    sheetWhole.Cells[KD4Row + 4, 1].Style.WrapText = 1;

					sheetWhole.Cells[KD4Row + 5, 1].Value = "4] The decline in costs from FY 1996 to FY 1997 reflects legislated reduction of payment rates."; 
					sheetWhole.Cells.set_RowHeight(KD4Row + 5, 45.00);
					sheetWhole.Cells[KD4Row + 5, 1].Format.Font.Bold = 1;
                    sheetWhole.Cells[KD4Row + 5, 1].Style.HorizontalAlignment = Style.HAlign.Left;
					sheetWhole.Cells[KD4Row + 5, 1].Style.WrapText = 1;

					sheetWhole.Cells[KD4Row + 6, 1].Value = "5] The decrease in FY 2002 activity is largely attributable to alternative Seamless Waiver meal service in the National School Lunch and School Breakfast Programs, an outreach initiative which enables sponsors to operate summer meal service with reduced paperwork requirements.";
                    sheetWhole.Cells.set_RowHeight(KD4Row + 6, 75.00);
                    sheetWhole.Cells[KD4Row + 6, 1].Style.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
                    sheetWhole.Cells[KD4Row + 6, 1].Style.WrapText = 1;
                    sheetWhole.Cells[KD4Row + 6, 1].Format.Font.Bold = 1;

					//sheetWhole.Cells.AddHyperLink(KD4Row + 6, 1, 1, 1, "http://devel.public.fnsnet/cnd/Summer/Sponsors/index.html", "");
                    Hyperlink link = sheetWhole.Cells[KD4Row + 7, 1].theCell.CreateHyperlink("http://www.fns.usda.gov/sfsp/resources-for-sponsors");
					
					
				}

				KD4Row++;
				FY++;
			}
			
			//process 2nd to 4th sheet
			for (int i = 1; i < reportArray.Length; i++)	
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
			
			return xlaWhole;
		}

		//transfer data into final reports sheet
		private void TransferData(SAWorksheet SourceSheet, SAWorksheet DestinationSheet,string reportname)
		{
			string cellValue = "";
			int row = 0;
			double d = 0.00;

			if (reportname != "")
			{
				row = int.Parse(htPrintArea[reportname].ToString());
	
				if (reportname == reportArray[0])
					reportColumns = 7;
				else
					reportColumns = 6;
			}

			if (reportname == "KD4")	//for first sheet report
			{
				DestinationSheet.Cells[KD4Row, 1].Value = FY.ToString();
				DestinationSheet.Cells[KD4Row, 1].Format = DestinationSheet.Cells[KD4Row - 1, 1].Format;

				d = Math.Round(double.Parse(SourceSheet.Cells[35, 2].Value.ToString()) / 1000000, 1);	
				cellValue = d.ToString();
				DestinationSheet.Cells[KD4Row, 2].Value = cellValue;
				DestinationSheet.Cells[KD4Row, 2].Format = DestinationSheet.Cells[KD4Row - 1, 2].Format;

				d = Math.Round(double.Parse(SourceSheet.Cells[35, 3].Value.ToString()) / 1000000, 1);
				cellValue = d.ToString();
				DestinationSheet.Cells[KD4Row, 3].Value = cellValue;
				DestinationSheet.Cells[KD4Row, 3].Format = DestinationSheet.Cells[KD4Row - 1, 3].Format;

				d = Math.Round(double.Parse(SourceSheet.Cells[35, 4].Value.ToString()) / 1000000, 1);
				cellValue = d.ToString();
				DestinationSheet.Cells[KD4Row, 4].Value =cellValue;
				DestinationSheet.Cells[KD4Row, 4].Format = DestinationSheet.Cells[KD4Row - 1, 4].Format;

				d = Math.Round((double.Parse(SourceSheet.Cells[35, 5].Value.ToString())) / 1000000, 1);
				cellValue = d.ToString();
				DestinationSheet.Cells[KD4Row, 5].Value = cellValue;
				DestinationSheet.Cells[KD4Row, 5].Format = DestinationSheet.Cells[KD4Row - 1, 5].Format;
				
				d = Math.Round(double.Parse(SourceSheet.Cells[35, 9].Value.ToString()) / 1000000, 2);
				cellValue = d.ToString();
				DestinationSheet.Cells[KD4Row, 6].Value = cellValue;
				DestinationSheet.Cells[KD4Row, 6].Format = DestinationSheet.Cells[KD4Row - 1, 6].Format;

				DestinationSheet.Cells[KD4Row, 7].Value = htNSLPAnnualPercentage[FY.ToString()].ToString();
				DestinationSheet.Cells[KD4Row, 7].Format = DestinationSheet.Cells[KD4Row - 1, 7].Format;

				//put footnotes
				if (KD4Row == row)
				{
					for (int i = 1; i < 5; i++)
					{
						DestinationSheet.Cells.MergeCells(KD4Row + i, 1, 1, 7);
						DestinationSheet.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
						DestinationSheet.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
					}
					for (int i = 1; i < 8; i++)
						DestinationSheet.Cells[KD4Row + 4, i].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);

					//put footnotes
					DestinationSheet.Cells[KD4Row + 1, 1].Value = " ";
					DestinationSheet.Cells[KD4Row + 2, 1].Value = "FY " + previousFY.ToString() + " data are preliminary; all data are subject to revision.";
					DestinationSheet.Cells[KD4Row + 2, 1].Format.Font.Bold = 1;
					DestinationSheet.Cells[KD4Row + 3, 1].Value = "Participation data are 9 month averages (summer months are excluded).";
					DestinationSheet.Cells[KD4Row + 4, 1].Value = "1] Included with free meals.";

					DestinationSheet.Cells[2, 1].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM dd, yyyy") + ")";
				}
			}
			else	//for second to 7th reports
			{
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
		}

		//Get first report data
		private void GetFirstReportData()
		{
			SqlDataReader dr;
			string sql = "";

			sql = @"Select FiscalYear, ElementID, Sum(CellValue)/1000 As TotalValues 
					From S2.dbo.TMeasure Where FiscalYear Between 1989 And " +
					int.Parse(previousFY.ToString()) + @" And ElementID 
					In (4073, 4085, 4704, 60016) Group By FiscalYear, 
					ElementID Order By FiscalYear, ElementID";

			try
			{
				dr = SqlAccess.ExecuteReader(ConfigurationManager.AppSettings.Get(0), CommandType.Text, sql);

				while (dr.Read())
				{
					if (dr["ElementID"].ToString() == "4073")	//column 2
						htColumn2[int.Parse(dr["FiscalYear"].ToString())] = double.Parse(dr["TotalValues"].ToString());
					else if (dr["ElementID"].ToString() == "4085")	//column 3
						htColumn3[int.Parse(dr["FiscalYear"].ToString())] = double.Parse(dr["TotalValues"].ToString());
					else if (dr["ElementID"].ToString() == "4704")	//column 4
						htColumn4[int.Parse(dr["FiscalYear"].ToString())] = double.Parse(dr["TotalValues"].ToString()) / 1000.00;
					else if (dr["ElementID"].ToString() == "60016")	//column 5
						htColumn5[int.Parse(dr["FiscalYear"].ToString())] = double.Parse(dr["TotalValues"].ToString()) / 1000.00;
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