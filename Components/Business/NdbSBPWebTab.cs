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
	#region NDBSBPWEBTAB Summary
	/// <summary>
	/// Description: Implement CER 1744, School Breakfast Program
	///	Created By:  Xiuping Xu
	///	Created On:  06/16/2010
	///	Last Modified Date: 07/08/2010
	///	Version   :  1.0
	///	Revision  :  0.0			 
	/// </summary>
	#endregion 

	public class NdbSBPWEBTAB : SCReport 
	{
//		protected string[] timeArray;
//		int timeNumber;
//		string timeList;
//		int reportTimeYear;
//		int reportCYMonth;
//		string reportTimeType;
//		bool pre = true;

		//new definitions
		int KD8Row = 26, FY = 1989, previousFY = 0, reportColumns = 6;
        string [] reportArray = new string[7];		//hold all nine report names
		Hashtable htPrintArea = new Hashtable();	//hold all nine report rows/columns
		Hashtable htSBPAnnualPercentage = new Hashtable(); //hold SBP Annual Percentage
		string templatePath = "";	
		SAExcelApplication xla, xlaWhole;

		public NdbSBPWEBTAB() 
		{
			//save report names
			reportArray[0] = "KD8";			//KD8 report
			reportArray[1] = "SBMONTHLY";	//Misc. report 35
			reportArray[2] = "SBFYPART";	//Misc. report 8	
			reportArray[3] = "SBMEALS";		//Misc. report 9
			reportArray[4] = "SBCASH";		//Misc. report 10
			reportArray[5] = "SBLATEST";	//Misc. report 31
			reportArray[6] = "";			//Direct from Element CellValues

			//create SAExcelApplication objects
			xla = new SAExcelApplicationClass();	
			templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SBPWEBTAB.xlsx";
			xla.Open(templatePath, false);

			xlaWhole = new SAExcelApplicationClass();
			templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SBPWEBTAB.xlsx";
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
			htPrintArea[reportArray[0]] = Convert.ToString(previousFY - FY + KD8Row);
			htPrintArea[reportArray[1]] = "62";
			htPrintArea[reportArray[2]] = "65";
			htPrintArea[reportArray[3]] = "65";
			htPrintArea[reportArray[4]] = "65";
			htPrintArea[reportArray[5]] = "66";
			htPrintArea[reportArray[6]] = Convert.ToString(previousFY - FY + KD8Row);

			//Get SBP Annual Percentage
			if (htSBPAnnualPercentage.Count == 0)
				GetSBPAnnualPercentage();	

			//process first sheet, KD8 report
			for (int y = startFY; y <= previousFY; y++)
			{
				ReportName = reportArray[0];
				reportName = reportArray[0];
				NdbReport report = NdbReportFactory.GetNdbReport(reportName);
				report.DataBaseName = NdbConstant.DB_PRELOAD;
				report.LocationIn = "0,";
				report.TimeIn = y.ToString() + ",";									
				report.ReportName = reportName;
				report.NdbUser = NdbUser;

				xla = report.GenerateWorkBook();

				SAWorksheet sheet1 = xla.Worksheets[1];
				SAWorksheet sheetWhole = xlaWhole.Worksheets[1];

				//update tab name
				if (sheetWhole.Name == "KD8")
					sheetWhole.Name = "SBP Annual Summary FY69-" + previousFY.ToString().Substring(2);

				TransferData(sheet1, sheetWhole, reportName);
				KD8Row++;
				FY++;
			}
			
			//process 2nd to 7th sheet
			for (int i = 1; i < reportArray.Length; i++)	
			{
				if (i < reportArray.Length - 1)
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
				}
				else
					reportName = "";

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
            //CR 2518
            double d1 = 0.00;
            double d2 = 0.00;

            if (reportname != "")
			{
				row = int.Parse(htPrintArea[reportname].ToString());
	
				if (reportname == reportArray[1])
					reportColumns = 8;
				else
					reportColumns = 6;
			}

			if (reportname == "KD8")	//for first sheet report
			{
                //CR 2518
                if (FY > 2020)
                {
                    DestinationSheet.Cells[KD8Row, 1].Value = FY.ToString();
                    DestinationSheet.Cells[KD8Row, 1].Format = DestinationSheet.Cells[KD8Row - 1, 1].Format;

                    d1 = Math.Round(double.Parse(SourceSheet.Cells[35, 2].Value.ToString()) / 1000000, 2);
                    if (SourceSheet.Cells[35, 5].Value.ToString() != "--")
                        d2 = Math.Round(double.Parse(SourceSheet.Cells[35, 5].Value.ToString()) / 1000000, 2);
                    else
                        d2 = 0.0;
                    d = d1 + d2;
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD8Row, 2].Value = d;
                    DestinationSheet.Cells[KD8Row, 2].Format = DestinationSheet.Cells[KD8Row - 1, 2].Format;

                    d = Math.Round(double.Parse(SourceSheet.Cells[35, 3].Value.ToString()) / 1000000, 2);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD8Row, 3].Value = d;
                    DestinationSheet.Cells[KD8Row, 3].Format = DestinationSheet.Cells[KD8Row - 1, 3].Format;

                    d = Math.Round(double.Parse(SourceSheet.Cells[35, 4].Value.ToString()) / 1000000, 2);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD8Row, 4].Value = d;
                    DestinationSheet.Cells[KD8Row, 4].Format = DestinationSheet.Cells[KD8Row - 1, 4].Format;

                    d = Math.Round((double.Parse(SourceSheet.Cells[35, 6].Value.ToString())) / 1000000, 2);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD8Row, 5].Value = d;
                    DestinationSheet.Cells[KD8Row, 5].Format = DestinationSheet.Cells[KD8Row - 1, 5].Format;

                    d = Math.Round(double.Parse(SourceSheet.Cells[35, 11].Value.ToString()) / 1000000, 2);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD8Row, 6].Value = d;
                    DestinationSheet.Cells[KD8Row, 6].Format = DestinationSheet.Cells[KD8Row - 1, 6].Format;

                    DestinationSheet.Cells[KD8Row, 7].Value = htSBPAnnualPercentage[FY.ToString()].ToString();
                    DestinationSheet.Cells[KD8Row, 7].Format = DestinationSheet.Cells[KD8Row - 1, 7].Format;
                }
                else
                {
                    DestinationSheet.Cells[KD8Row, 1].Value = FY.ToString();
                    DestinationSheet.Cells[KD8Row, 1].Format = DestinationSheet.Cells[KD8Row - 1, 1].Format;

                    d = Math.Round(double.Parse(SourceSheet.Cells[35, 2].Value.ToString()) / 1000000, 2);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD8Row, 2].Value = d;
                    DestinationSheet.Cells[KD8Row, 2].Format = DestinationSheet.Cells[KD8Row - 1, 2].Format;

                    d = Math.Round(double.Parse(SourceSheet.Cells[35, 3].Value.ToString()) / 1000000, 2);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD8Row, 3].Value = d;
                    DestinationSheet.Cells[KD8Row, 3].Format = DestinationSheet.Cells[KD8Row - 1, 3].Format;

                    d = Math.Round(double.Parse(SourceSheet.Cells[35, 4].Value.ToString()) / 1000000, 2);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD8Row, 4].Value = d;
                    DestinationSheet.Cells[KD8Row, 4].Format = DestinationSheet.Cells[KD8Row - 1, 4].Format;

                    d = Math.Round((double.Parse(SourceSheet.Cells[35, 5].Value.ToString())) / 1000000, 2);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD8Row, 5].Value = d;
                    DestinationSheet.Cells[KD8Row, 5].Format = DestinationSheet.Cells[KD8Row - 1, 5].Format;

                    d = Math.Round(double.Parse(SourceSheet.Cells[35, 9].Value.ToString()) / 1000000, 2);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD8Row, 6].Value = d;
                    DestinationSheet.Cells[KD8Row, 6].Format = DestinationSheet.Cells[KD8Row - 1, 6].Format;

                    DestinationSheet.Cells[KD8Row, 7].Value = htSBPAnnualPercentage[FY.ToString()].ToString();
                    DestinationSheet.Cells[KD8Row, 7].Format = DestinationSheet.Cells[KD8Row - 1, 7].Format;
                }
				//put footnotes
				if (KD8Row == row)
				{
					for (int i = 1; i < 6; i++)
					{
						//DestinationSheet.Cells[KD8Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgMedium);
						//DestinationSheet.Cells[KD8Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgMedium);
                        DestinationSheet.Cells[KD8Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                        DestinationSheet.Cells[KD8Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
                        if (i == 5)
                        {
                            for (int j = 1; j < 8; j++)
                            {
                                //DestinationSheet.Cells[KD8Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgMedium);
                                DestinationSheet.Cells[KD8Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
                            }
                        }
                        DestinationSheet.Cells.MergeCells(KD8Row + i, 1, 1, 7);

					}
					

					//put footnotes
					
				    DestinationSheet.Cells[KD8Row + 2, 1].Value = "FY " + previousFY.ToString() + " data are preliminary; all data are subject to revision.";
					DestinationSheet.Cells[KD8Row + 2, 1].Format.Font.Bold = 1;
                    DestinationSheet.Cells[KD8Row + 2, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					DestinationSheet.Cells[KD8Row + 3, 1].Value = "1] Nine month average: October-May plus September.";
                    DestinationSheet.Cells[KD8Row + 3, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					DestinationSheet.Cells[KD8Row + 4, 1].Value = "2] Included with free participation.";
                    DestinationSheet.Cells[KD8Row + 4, 1].Style.HorizontalAlignment = Style.HAlign.Left;

                    //CR 2585
                    if (previousFY > 2020)
                    {
                        DestinationSheet.Cells[KD8Row + 5, 1].Value = "** In SY 2020-2021, many schools served meals through the Summer Food Service Program (SFSP) due to the COVID-19 waivers. The COVID-19 waiver which allowed schools to serve meals through the Seamless Summer Option (SSO) and report separately started in SY 2021-2022. FY 2021 - 2022 data includes meals served through the SSO. ";
                        DestinationSheet.Cells[KD8Row + 5, 1].Style.HorizontalAlignment = Style.HAlign.Left;
                        DestinationSheet.Cells[KD8Row + 5, 1].Style.WrapText = 1;
                        DestinationSheet.Cells.set_RowHeight(KD8Row + 5, 45.00);
                    }

                    DestinationSheet.Cells[2, 1].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM dd, yyyy") + ")";
				}
			}
			else if (reportname == "")	//process 7th report
			{
				DataSet ds = GetNSLPSBPSMPData();
				int currentFY = 0, offset = 0;
				double total1 = 0.0, total2 = 0.0;

				KD8Row = 27;

				DestinationSheet.Cells[2, 1].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM dd, yyyy") + ")";

				for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
				{
                    //if (offset == 0)
                    if (currentFY != int.Parse(ds.Tables[0].Rows[i][0].ToString()))
                    {
                       	total1 = 0.0; 
						total2 = 0.0;

						currentFY = int.Parse(ds.Tables[0].Rows[i][0].ToString());

						KD8Row++;
					}
					
					if (currentFY == int.Parse(ds.Tables[0].Rows[i][0].ToString()))
					{
						DestinationSheet.Cells[KD8Row, 1].Value = currentFY;
						DestinationSheet.Cells[KD8Row, 1].Format = DestinationSheet.Cells[27, 1].Format;

                        //if (ds.Tables[0].Rows[i][1].ToString() == "1723")
                        //{
                        //	total1 = total1 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                        //	DestinationSheet.Cells[KD8Row, 2].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                        //	DestinationSheet.Cells[KD8Row, 2].Format = DestinationSheet.Cells[27, 2].Format;
                        //}
                        //else if (ds.Tables[0].Rows[i][1].ToString() == "60005")
                        //{
                        //	total1 = total1 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                        //	DestinationSheet.Cells[KD8Row, 3].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                        //	DestinationSheet.Cells[KD8Row, 3].Format = DestinationSheet.Cells[27, 3].Format;
                        //}
                        //else if (ds.Tables[0].Rows[i][1].ToString() == "1704")
                        //{
                        //	total1 = total1 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                        //	DestinationSheet.Cells[KD8Row, 4].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                        //	DestinationSheet.Cells[KD8Row, 4].Format = DestinationSheet.Cells[27, 4].Format;
                        //}
                        //else if (ds.Tables[0].Rows[i][1].ToString() == "60003")
                        //{
                        //	total2 = total2 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                        //	DestinationSheet.Cells[KD8Row, 6].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                        //	DestinationSheet.Cells[KD8Row, 6].Format = DestinationSheet.Cells[27, 6].Format;
                        //}
                        //else if (ds.Tables[0].Rows[i][1].ToString() == "50003")
                        //{
                        //	total2 = total2 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                        //	DestinationSheet.Cells[KD8Row, 7].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                        //	DestinationSheet.Cells[KD8Row, 7].Format = DestinationSheet.Cells[27, 7].Format;
                        //}

                        if (ds.Tables[0].Rows[i][1].ToString() == "60062")
                        {
                            total1 = total1 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            DestinationSheet.Cells[KD8Row, 2].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            //DestinationSheet.Cells[KD8Row, 2].Format = DestinationSheet.Cells[27, 2].Format;
                        }
                        else if (ds.Tables[0].Rows[i][1].ToString() == "60076")
                        {
                            total1 = total1 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            DestinationSheet.Cells[KD8Row, 3].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            //DestinationSheet.Cells[KD8Row, 3].Format = DestinationSheet.Cells[27, 3].Format;
                        }
                        else if (ds.Tables[0].Rows[i][1].ToString() == "1704")
                        {
                            total1 = total1 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            DestinationSheet.Cells[KD8Row, 4].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            //DestinationSheet.Cells[KD8Row, 4].Format = DestinationSheet.Cells[27, 4].Format;
                        }
                        else if (ds.Tables[0].Rows[i][1].ToString() == "60003")
                        {
                            total2 = total2 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            DestinationSheet.Cells[KD8Row, 6].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            //DestinationSheet.Cells[KD8Row, 6].Format = DestinationSheet.Cells[27, 6].Format;
                        }
                        else if (ds.Tables[0].Rows[i][1].ToString() == "50003")
                        {
                            total2 = total2 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            DestinationSheet.Cells[KD8Row, 7].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            //DestinationSheet.Cells[KD8Row, 7].Format = DestinationSheet.Cells[27, 7].Format;
                        }
                    }
					
					//offset++;

					//if (offset % 5 == 0)
					//{
						//total1 column 5
						DestinationSheet.Cells[KD8Row, 5].Value = total1;
						DestinationSheet.Cells[KD8Row, 5].Format = DestinationSheet.Cells[27, 5].Format;

                    DestinationSheet.Cells[KD8Row, 2].Format = DestinationSheet.Cells[27, 2].Format;
                    DestinationSheet.Cells[KD8Row, 3].Format = DestinationSheet.Cells[27, 3].Format;
                    DestinationSheet.Cells[KD8Row, 4].Format = DestinationSheet.Cells[27, 4].Format;
                    DestinationSheet.Cells[KD8Row, 6].Format = DestinationSheet.Cells[27, 6].Format;
                    DestinationSheet.Cells[KD8Row, 7].Format = DestinationSheet.Cells[27, 7].Format;

                    //total2 column 8
                    DestinationSheet.Cells[KD8Row, 8].Value = total2;
						DestinationSheet.Cells[KD8Row, 8].Format = DestinationSheet.Cells[27, 8].Format;
			
						//total column 9
						DestinationSheet.Cells[KD8Row, 9].Value = total1 + total2;
						DestinationSheet.Cells[KD8Row, 9].Format = DestinationSheet.Cells[27, 9].Format;

					//	offset = 0;
					//}
				}

				//set sheet name
				DestinationSheet.Name = "NSLP SBP SMP Annual Sum FY69-" + previousFY.ToString().Substring(2, 2);

				//set footnotes
                for (int i = 1; i <= 7; i++)
                {
                    //DestinationSheet.Cells[KD8Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThick);
                    //DestinationSheet.Cells[KD8Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThick);
                    DestinationSheet.Cells[KD8Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                    DestinationSheet.Cells[KD8Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
                    if (i == 7)
                    {
                        for (int j = 1; j < 10; j++)
                        {
                            //DestinationSheet.Cells[KD8Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThick);   
                            DestinationSheet.Cells[KD8Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
                        }
                    }

                    DestinationSheet.Cells.MergeCells(KD8Row + i, 1, 1, 9);
                }
	
				
				DestinationSheet.Cells[KD8Row + 2, 1].Value = "FY " + previousFY.ToString() + " data are preliminary; all data are subject to revision. ";
				DestinationSheet.Cells[KD8Row + 2, 1].Format.Font.Bold = 1;
                DestinationSheet.Cells[KD8Row + 2, 1].Style.HorizontalAlignment = Style.HAlign.Left;

				
				DestinationSheet.Cells[KD8Row + 3, 1].Value = "1] Does not include payments for the Federal share of State administrative expenses.";
                DestinationSheet.Cells[KD8Row + 3, 1].Style.HorizontalAlignment = Style.HAlign.Left;

				
				DestinationSheet.Cells[KD8Row + 4, 1].Value = "2] Food distribution costs represent the value of food distributed during the fiscal year.";
                DestinationSheet.Cells[KD8Row + 4, 1].Style.HorizontalAlignment = Style.HAlign.Left;

				
				DestinationSheet.Cells[KD8Row + 5, 1].Value = "3] Excludes start-up costs.";
                DestinationSheet.Cells[KD8Row + 5, 1].Style.HorizontalAlignment = Style.HAlign.Left;

				
				DestinationSheet.Cells[KD8Row + 6, 1].Value = "4] Includes cash-in-lieu of commodities and Commodity Schools.";
                DestinationSheet.Cells[KD8Row + 6, 1].Style.HorizontalAlignment = Style.HAlign.Left;

                //CR 2585
                if (previousFY > 2020)
                {
                    DestinationSheet.Cells[KD8Row + 7, 1].Value = "** In SY 2020-2021, many schools served meals through the Summer Food Service Program (SFSP) due to the COVID-19 waivers. The COVID-19 waiver which allowed schools to serve meals through the Seamless Summer Option (SSO) and report separately started in SY 2021-2022. FY 2021 - 2022 data includes meals served through the SSO. All meals served through the SSO are eligible for reimbursement as free meals. ";
                    DestinationSheet.Cells[KD8Row + 7, 1].Style.HorizontalAlignment = Style.HAlign.Left;
                    DestinationSheet.Cells[KD8Row + 7, 1].Style.WrapText = 1;
                    DestinationSheet.Cells.set_RowHeight(KD8Row + 7, 56.00);
                }


            }
			else	//for second to 6th reports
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
                          
                            if (!((reportname == reportArray[1] && (j == 6 || j == 7)) || ((reportname == reportArray[5] && j == 5 && i > 5))))
                                DestinationSheet.Cells[i, j].Value = SourceSheet.Cells[i, j].Value;
                            DestinationSheet.Cells.set_RowHeight(i, SourceSheet.Cells.get_RowHeight(i));
                            if ((DestinationSheet.Cells[i, 2].Value.ToString().Equals("--") || DestinationSheet.Cells[i, 2].Value.ToString().Equals("0")) &&
                                (DestinationSheet.Cells[i, 3].Value.ToString().Equals("--") || DestinationSheet.Cells[i, 3].Value.ToString().Equals("0")) &&
                                (DestinationSheet.Cells[i, 4].Value.ToString().Equals("--") || DestinationSheet.Cells[i, 4].Value.ToString().Equals("0")) )
                                DestinationSheet.Cells.set_RowHeight(i, 0);
             			}

						//for SLMONTHLY
						if (reportname == "SBMONTHLY")
						{
							if(int.Parse(TimeIn.ToString().Substring(4, 2))==9)
							{
								DestinationSheet.Cells[64, 1].Value = "FY " + (previousFY-1).ToString() + "-" + (previousFY).ToString() + " data are preliminary; all data are subject to revision."; 
							}
							else 
							{
								DestinationSheet.Cells[64, 1].Value = "FY " + previousFY.ToString() + "-" + (previousFY + 1).ToString() + " data are preliminary; all data are subject to revision."; 
							}
							if (cellValue == "--")
								DestinationSheet.Cells.set_RowHeight(i, 0.00);
							else
								DestinationSheet.Cells.set_RowHeight(i, DestinationSheet.Cells.get_RowHeight(7));
						}
							
					}

                if ((reportname == "SBMONTHLY") && (previousFY < 2021))
                    DestinationSheet.Cells.set_RowHeight(65, 0.00);
                if ((reportname == "SBFYPART") && (previousFY < 2021))
                    DestinationSheet.Cells.set_RowHeight(70, 0.00);
                if ((reportname == "SBMEALS") && (previousFY < 2021))
                    DestinationSheet.Cells.set_RowHeight(67, 0.00);
                if ((reportname == "SBCASH") && (previousFY < 2021))
                    DestinationSheet.Cells.set_RowHeight(70, 0.00);
                if ((reportname == "SBLATEST") && (previousFY < 2021))
                    DestinationSheet.Cells.set_RowHeight(70, 0.00);
              
            }
		}

		//Get NSLP SBP SMP report data 
		private DataSet GetNSLPSBPSMPData()
		{
			DataSet ds = new DataSet();
			string sql = "";

			//sql = @"Select FiscalYear, ElementID, Sum(CellValue) TotalValue
			//		From S2.dbo.TMeasure Where ElementID In (1723, 60005, 1704, 60003, 50003) 
			//		And FiscalYear Between 1989 And " + int.Parse(previousFY.ToString()) + 
			//		" Group By ElementID, FiscalYear Order By FiscalYear";

            //CR
            sql = @"Select FiscalYear, ElementID, Sum(CellValue) TotalValue
					From S2.dbo.TMeasure Where ElementID In (60062, 60076, 1704, 60003, 50003) 
					And FiscalYear Between 1989 And " + int.Parse(previousFY.ToString()) +
                   " Group By ElementID, FiscalYear Order By FiscalYear";
            try
			{
				ds = SqlAccess.ExecuteDataset(ConfigurationManager.AppSettings.Get(0), CommandType.Text, sql);
			}
			catch //(Exception e)
			{
			}

			return ds;
		}

		//Get SBP Annual Percentage
		private void GetSBPAnnualPercentage()
		{
			SqlDataReader dr;
			string sql = "", FY = "";
			double e1 = 0.0, e2 = 0.0, e3 = 0.0;
			int offset = 0;

			//sql = @"Select FiscalYear, ElementID, Sum(Cellvalue) As TotalCellValue 
			//		From S2.dbo.TMeasure Where FiscalYear between 1989 And " + 
			//		int.Parse(previousFY.ToString()) + @" And ElementID IN 
			//		(1072,1073, 1074) Group By FiscalYear, ElementID 
			//		Order By FiscalYear, ElementID";

            sql = @"Select FiscalYear, ElementID, Sum(Cellvalue) As TotalCellValue 
					From S2.dbo.TMeasure Where FiscalYear between 1989 And " +
                    int.Parse(previousFY.ToString()) + @" And ElementID IN 
					(60072,1073, 60065) Group By FiscalYear, ElementID 
					Order By FiscalYear, ElementID";

            try
			{
				dr = SqlAccess.ExecuteReader(ConfigurationManager.AppSettings.Get(0), CommandType.Text, sql);

				while (dr.Read())
				{
					if (FY != dr["FiscalYear"].ToString())
					{
						FY = dr["FiscalYear"].ToString();
						e1 = 0.0;
						e2 = 0.0;
						e3 = 0.0;
					}

					//if (dr["ElementID"].ToString() == "1072")
					//	e1 = double.Parse(dr["TotalCellValue"].ToString()) / 1000000;
                    if (dr["ElementID"].ToString() == "60072")
                        e1 = double.Parse(dr["TotalCellValue"].ToString()) / 1000000;
                    else if (dr["ElementID"].ToString() == "1073")
						e2 = double.Parse(dr["TotalCellValue"].ToString()) / 1000000;
					//else if (dr["ElementID"].ToString() == "1074")
					//	e3 = double.Parse(dr["TotalCellValue"].ToString()) / 1000000;
                    else if (dr["ElementID"].ToString() == "60065")
                        e3 = double.Parse(dr["TotalCellValue"].ToString()) / 1000000;

                    if ((e1 != 0.0) && (e2 != 0.0) && (e3 != 0.0))
						htSBPAnnualPercentage[dr["FiscalYear"].ToString()] = Math.Round((e1 + e2) / e3 * 100, 1);

					offset ++;

					if (offset % 3 == 0)
					{
						offset = 0;
						FY = "";
					}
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