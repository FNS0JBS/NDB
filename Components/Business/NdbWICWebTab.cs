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
	#region SNAPWEBTAB Summary
	/// <summary>
	/// Description: Implement CER 1745, WIC
	///	Created By:  Xiuping Xu
	///	Created On:  06/29/2010
	///	Last Modified Date: 07/02/2010
	///	Version   :  1.1
	///	Revision  :  0.1			 
	/// </summary>
	#endregion 

	public class NdbWICWEBTAB : SCReport 
	{
//		protected string[] timeArray;
//		int timeNumber;
//		string timeList;
//		int reportTimeYear;
//		int reportCYMonth;
//		string reportTimeType;
//		bool pre = true;

		//new definitions
		int KD2Row = 22, FY = 1989, previousFY = 0, reportColumns = 6;
        string [] reportArray = new string[7];		//hold all nine report names
		Hashtable htPrintArea = new Hashtable();	//hold all nine report rows/columns
		Hashtable htGetMonth = new Hashtable();		//hold full 12 month names
		Hashtable htColumn2 = new Hashtable();		//hold column 2 data
		Hashtable htColumn3 = new Hashtable();		//hold column 3 data
		Hashtable htColumn4 = new Hashtable();		//hold column 4 data
		Hashtable htColumn5 = new Hashtable();		//hold column 5 data
		string templatePath = "";	
		SAExcelApplication xla, xlaWhole;
        bool mer;

		public NdbWICWEBTAB() 
		{
			//save report names
			reportArray[0] = "WICADM";		//Misc. report 23
			reportArray[1] = "WICFOOD";		//Misc. report 24
			reportArray[2] = "WIFYAVGFD";	//Misc. report 25	
			reportArray[3] = "WIFYPART";	//Misc. report 26
			reportArray[4] = "WILATEST";	//Misc. report 27
			reportArray[5] = "WICMONTHLY";	//Misc. report 37
			reportArray[6] = "ADC";			//Misc. report 44

			//create SAExcelApplication objects
			xla = new SAExcelApplicationClass();	
			templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/WICWebTab.xlsx";
			xla.Open(templatePath, false);

			xlaWhole = new SAExcelApplicationClass();
			templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/WICWebTab.xlsx";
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
			htPrintArea[reportArray[0]] = "110";
			htPrintArea[reportArray[1]] = "110";
			htPrintArea[reportArray[2]] = "110";
			htPrintArea[reportArray[3]] = "110";
			htPrintArea[reportArray[4]] = "112";
			htPrintArea[reportArray[5]] = "62";
			htPrintArea[reportArray[6]] = Convert.ToString(previousFY - FY + KD2Row);
            
			//process 1st to 6th sheet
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
                mer = true;
				TransferData(sheet1, sheetWhole, reportName);
			}

			//process lastsheet
			//populate report data for last sheet
			if(htColumn2.Count == 0)
				GetReportData();

			for (int y = startFY; y <= previousFY; y++)
			{
				SAWorksheet sheetWhole = xlaWhole.Worksheets[7];

				sheetWhole.Cells[KD2Row, 1].Value = FY.ToString();
				sheetWhole.Cells[KD2Row, 1].Format = sheetWhole.Cells[21, 1].Format;
				sheetWhole.Cells[KD2Row, 2].Value = htColumn2[FY];
				sheetWhole.Cells[KD2Row, 2].Format = sheetWhole.Cells[21, 2].Format;
				sheetWhole.Cells[KD2Row, 3].Value = htColumn3[FY];
				sheetWhole.Cells[KD2Row, 3].Format = sheetWhole.Cells[21, 3].Format;
				sheetWhole.Cells[KD2Row, 4].Value = htColumn4[FY];
				sheetWhole.Cells[KD2Row, 4].Format = sheetWhole.Cells[21, 4].Format;
				sheetWhole.Cells[KD2Row, 5].Value = htColumn5[FY];
				sheetWhole.Cells[KD2Row, 5].Format = sheetWhole.Cells[21, 5].Format;
                if(htColumn2[FY] != null)
				 if (double.Parse(htColumn2[FY].ToString()) != 0.0)
					sheetWhole.Cells[KD2Row, 6].Value = Math.Round(double.Parse(htColumn3[FY].ToString()) * 1000000 / 12.0 / double.Parse(htColumn2[FY].ToString()) / 1000, 2);
				sheetWhole.Cells[KD2Row, 6].Format = sheetWhole.Cells[21, 6].Format;

				//put footnotes
				if (y == previousFY)
				{
                    for (int i = 1; i <= 8; i++)
                    {
                        sheetWhole.Cells[KD2Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                        sheetWhole.Cells[KD2Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
                        if (i == 8)
                        {
                            for(int j=1;j<=6;j++)
                            sheetWhole.Cells[KD2Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
                        }
                        sheetWhole.Cells.MergeCells(KD2Row + i, 1, 1, 6);
                    }
					
					sheetWhole.Cells[KD2Row + 1, 1].Value = "* Participation data are annual averages (6 months in FY 1974; 12 months all subsequent years).";
					sheetWhole.Cells.set_RowHeight(KD2Row + 1, 30.00);
					sheetWhole.Cells[KD2Row + 1, 1].Format.WrapText = 1;
                    sheetWhole.Cells[KD2Row + 1, 1].Style.HorizontalAlignment = Style.HAlign.Left;
					

					sheetWhole.Cells[KD2Row + 3, 1].Value = "1] In addition to food and NSA costs, total expenditures includes funds for program evaluation, Farmers' Market Nutrition Program (FY 1989 onward), special projects and infrastructure.";
					sheetWhole.Cells.set_RowHeight(KD2Row + 3, 45.00);
					sheetWhole.Cells[KD2Row + 3, 1].Format.WrapText = 1;
                    sheetWhole.Cells[KD2Row + 3, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					sheetWhole.Cells[KD2Row + 4, 1].Value = "";
                    sheetWhole.Cells[KD2Row + 4, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					sheetWhole.Cells[KD2Row + 5, 1].Value = "NSA = Nutrition Services and Administrative costs.  Nutrition Services includes nutrition education, preventative and coordination services (such as health care), and promotion of breastfeeding and immunization.";
					sheetWhole.Cells.set_RowHeight(KD2Row + 5, 60.00);
					sheetWhole.Cells[KD2Row + 5, 1].Format.WrapText = 1;
                    sheetWhole.Cells[KD2Row + 5, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					sheetWhole.Cells[KD2Row + 6, 1].Value = "";
                    sheetWhole.Cells[KD2Row + 6, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					sheetWhole.Cells[KD2Row + 7, 1].Value = "FY " + previousFY.ToString() + " data are preliminary; all data are subject to revision.";
					sheetWhole.Cells[KD2Row + 7, 1].Format.Font.Bold = 1;
                    sheetWhole.Cells[KD2Row + 7, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					sheetWhole.Cells[KD2Row + 8, 1].Value = "";
                    sheetWhole.Cells[KD2Row + 8, 1].Style.HorizontalAlignment = Style.HAlign.Left;					
 
					sheetWhole.Cells[2, 1].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM dd, yyyy") + ")";
				}

				KD2Row++;
				FY++;
			}

			return xlaWhole;
		}

		//transfer data into final reports sheet
		private void TransferData(SAWorksheet SourceSheet, SAWorksheet DestinationSheet,string reportname)
		{
			string cellValue = "";
			int row = 0;

			row = int.Parse(htPrintArea[reportname].ToString());	

			if (reportname == "WICMONTHLY")
				reportColumns = 8;

			//get first 5 report rows
			if ((reportname != "WICMONTHLY") && (reportname != "ADC"))
				row = CountReportRows(SourceSheet);
            
			if (reportname != "ADC")	//for first to sixth reports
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
							if ((reportname != "WICMONTHLY") && (reportname != "ADC"))	//(reportname == "WILATEST")
							{
								DestinationSheet.Cells[i, j].Value = SourceSheet.Cells[i, j].Value;
								if (i > 7)
								{
									DestinationSheet.Cells[i, j].Format = DestinationSheet.Cells[7, j].Format;
                                    if (SourceSheet.Cells[i, j].theCell.Style.Font.Underline == Font.UnderlineStyle.Single)
                                        DestinationSheet.Cells[i, j].theCell.Style.Font.Underline = Font.UnderlineStyle.Single; 
								}
								if (i == row)
								{
									DestinationSheet.Cells[i, j].Format.Font.Bold = 1;

                                    
									//put footnotes

                                    
									if (reportname == "WICADM")
									{
                                        
                                        if (mer)
                                        {
                                            for (int k = 1; k <= 2; k++)
                                            {
                                                DestinationSheet.Cells[i + k, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                                                DestinationSheet.Cells[i + k, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
                                                if (k == 2)
                                                {
                                                    for (int n = 1; n <= 6; n++)
                                                    {
                                                        DestinationSheet.Cells[i + k, n].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
                                                    }
                                                }
                                                DestinationSheet.Cells.MergeCells(k + i, 1, 1, 6);
                                            }
                                            mer = false;
                                        }
                                        DestinationSheet.Cells[i + 1, j].Value = "WIC is the common abbreviation for Special Supplemental Nutrition Program for Women,Infants and Children. The above costs include certifying participant eligibility,nutrition education,breastfeeding promotion,health care coordination and referral, drug abuse education, clinic operations, food delivery and warehousing, vendor monitoring, financial management, program integrity, and systems development and operations.";
                                        DestinationSheet.Cells[i + 1, j].Style.HorizontalAlignment = Style.HAlign.Left;
										DestinationSheet.Cells.set_RowHeight(i + 1, 50.0);
									}
									else if (reportname == "WICFOOD")
									{
                                        
                                        if (mer)
                                        {
                                            for (int k = 1; k <= 2; k++)
                                            {
                                                DestinationSheet.Cells[i + k, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                                                DestinationSheet.Cells[i + k, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
                                                if (k == 2)
                                                {
                                                    for (int n = 1; n <= 6; n++)
                                                    {
                                                        DestinationSheet.Cells[i + k, n].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
                                                    }
                                                }
                                                DestinationSheet.Cells.MergeCells(k + i, 1, 1, 6);
                                            }
                                            mer = false;
                                        }
										DestinationSheet.Cells[i + 1, j].Value = "WIC is the common abbreviation for Special Supplemental Nutrition Program for Women, Infants and Children. Food costs do not include Farmers Market benefits.";
                                        DestinationSheet.Cells[i + 1, j].Style.HorizontalAlignment = Style.HAlign.Left;
										DestinationSheet.Cells.set_RowHeight(i + 1, 30.0);
									}
									else if (reportname == "WIFYAVGFD")
									{
                                        
                                        if (mer)
                                        {
                                            for (int k = 1; k <= 2; k++)
                                            {
                                                DestinationSheet.Cells[i + k, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                                                DestinationSheet.Cells[i + k, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
                                                if (k == 2)
                                                {
                                                    for (int n = 1; n <= 6; n++)
                                                    {
                                                        DestinationSheet.Cells[i + k, n].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
                                                    }
                                                }
                                                DestinationSheet.Cells.MergeCells(k + i, 1, 1, 6);
                                            }
                                            mer = false;
                                        }
										DestinationSheet.Cells[i + 1, j].Value = "WIC is the common abbreviation for Special Supplemental Nutrition Program for Women, Infants and Children. The average monthly benefit equals total annual food cost divided by average monthly participation, divided by 12.  Farmers Market benefits are not included.";
                                        DestinationSheet.Cells[i + 1, j].Style.HorizontalAlignment = Style.HAlign.Left;
										DestinationSheet.Cells.set_RowHeight(i + 1, 40.0);
									}
									else if (reportname == "WIFYPART")
									{
                                       
                                        if (mer)
                                        {
                                            for (int k = 1; k <= 2; k++)
                                            {
                                                DestinationSheet.Cells[i + k, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                                                DestinationSheet.Cells[i + k, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
                                                if (k == 2)
                                                {
                                                    for (int n = 1; n <= 6; n++)
                                                    {
                                                        DestinationSheet.Cells[i + k, n].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
                                                    }
                                                }
                                                DestinationSheet.Cells.MergeCells(k + i, 1, 1, 6);
                                            }
                                            mer = false;
                                        }
                                        
                                        DestinationSheet.Cells[i + 1, j].Value = "WIC is the common abbreviation for Special Supplemental Nutrition Program for Women, Infants and Children. Participation data are 12-month averages. The sum of the substates may not add to the state total due to rounding.";
                                        DestinationSheet.Cells[i + 1, j].Style.HorizontalAlignment = Style.HAlign.Left;
										DestinationSheet.Cells.set_RowHeight(i + 1, 40.0);
									}
									else if (reportname == "WILATEST")
									{
                                       
                                        if (mer)
                                        {
                                            for (int k = 1; k <= 2; k++)
                                            {
                                                DestinationSheet.Cells[i + k, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                                                DestinationSheet.Cells[i + k, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
                                                if (k == 2)
                                                {
                                                    for (int n = 1; n <= 6; n++)
                                                    {
                                                        DestinationSheet.Cells[i + k, n].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
                                                    }
                                                }
                                                DestinationSheet.Cells.MergeCells(k + i, 1, 1, 6);
                                            }
                                            mer = false;
                                        }
                                        DestinationSheet.Cells[i + 1, j].Value = "WIC is the common abbreviation for Special Supplemental Nutrition Program for Women, Infants and Children.";
                                        DestinationSheet.Cells[i + 1, j].Style.HorizontalAlignment = Style.HAlign.Left;
										DestinationSheet.Cells.set_RowHeight(i + 1, 30.0);
									}

									DestinationSheet.Cells[i + 1, j].Format.Font.Size = 9;
									DestinationSheet.Cells[i + 1, j].Format.Font.Name = "Arial";
									DestinationSheet.Cells[i + 1, j].Format.WrapText = 1;
									
                                    
									DestinationSheet.Cells[i + 2, j].Value = "Data are subject to revision.";
                                    DestinationSheet.Cells[i + 2, j].Style.HorizontalAlignment = Style.HAlign.Left;
									DestinationSheet.Cells[i + 2, j].Format.Font.Bold = 1;
                                   
                                    								
								}
								DestinationSheet.Cells.set_RowHeight(i, SourceSheet.Cells.get_RowHeight(i));
							}
							else
							{
								DestinationSheet.Cells[i, j].Value = SourceSheet.Cells[i, j].Value;
								DestinationSheet.Cells.set_RowHeight(i, SourceSheet.Cells.get_RowHeight(i));
							}
						}
						else
							DestinationSheet.Cells[i, j].Format = DestinationSheet.Cells[7, j].Format;

						//hide month rows without data for WICMONTHLY report
						if ((reportname == "WICMONTHLY") && (j == 8) && (cellValue == "--") && (i > 50))
							DestinationSheet.Cells.set_RowHeight(i, 0.0);
						else if (reportname == "WICMONTHLY")
							DestinationSheet.Cells.set_RowHeight(i, 12.0);
					}

				//For reports' footnotes
				if (reportname == "WICMONTHLY")
				{
					string mesg = DestinationSheet.Cells[64, 1].Value.ToString();
					if(int.Parse(TimeIn.ToString().Substring(4, 2))==9)
					{
						DestinationSheet.Cells[64, 1].Value = mesg.Replace("FY 2010", "FY " + (previousFY).ToString());
					}
					else 
					{
                         DestinationSheet.Cells[64, 1].Value = mesg.Replace("FY 2010", "FY " + (previousFY+1).ToString());
					}
				}
			}
		}

		//Get last report data	
		private void GetReportData()
		{
			SqlDataReader dr;
			string sql = "";

			sql = @"Select FiscalYear, ElementID, Sum(CellValue) TotalValue
					From S2.dbo.TMeasure Where ElementID In (48755, 48026, 48549, 48711) 
					And FiscalYear Between 1989 And " + int.Parse(previousFY.ToString()) + 
					" Group By ElementID, FiscalYear Order By FiscalYear, ElementID";	

			try
			{
				dr = SqlAccess.ExecuteReader(ConfigurationManager.AppSettings.Get(0), CommandType.Text, sql);

				while (dr.Read())
				{
					if(dr["ElementID"].ToString() == "48755")	//column 2
						htColumn2[int.Parse(dr["FiscalYear"].ToString())] = Math.Round(double.Parse(dr["TotalValue"].ToString()) / 12000, 0);
					else if(dr["ElementID"].ToString() == "48026")	//column 3
						htColumn3[int.Parse(dr["FiscalYear"].ToString())] = Math.Round(double.Parse(dr["TotalValue"].ToString()) / 1000000, 1);
					else if(dr["ElementID"].ToString() == "48549")	//column 4
						htColumn4[int.Parse(dr["FiscalYear"].ToString())] = Math.Round(double.Parse(dr["TotalValue"].ToString()) / 1000000, 1);
					else if(dr["ElementID"].ToString() == "48711")	//column 5
						htColumn5[int.Parse(dr["FiscalYear"].ToString())] = Math.Round(double.Parse(dr["TotalValue"].ToString()) / 1000000, 1);
				}

				dr.Close();
			}
			catch//(Exception e)
			{
			}
		}

		//count first 5 reports rows
		private int CountReportRows(SAWorksheet sheet)
		{
			int startRow = 7;
			bool loop = true;
			string cellValue = "";
	
			while (loop)
			{
				cellValue = sheet.Cells[startRow++, 1].Value.ToString();
				if (cellValue.IndexOf("TOTAL") >= 0)
					loop = false;
			}
			
			return startRow - 1;
		}

		protected override void formatElementCol(int elementIndex, string formatString) {
			formatWholePage( 13, xlApp.Worksheets[1], formatString);
		}
	}
}