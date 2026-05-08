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
	#region NDBNSLPWEBTAB Summary
	/// <summary>
	/// Description: Implement CER 1744, National School Lunch Program
	///	
	///	Created On:  06/04/2010
	///	Last Modified Date: 06/25/2010
	///	Version   :  1.0
	///	Revision  :  0.0			 
	/// </summary>
	#endregion 

	public class NdbNSLPWEBTAB : SCReport 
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
        string [] reportArray = new string[8];		//hold all nine report names
		Hashtable htPrintArea = new Hashtable();	//hold all nine report rows/columns
		Hashtable htNSLPAnnualPercentage = new Hashtable(); //hold NSLP Annual Percentage
		string templatePath = "";	
		SAExcelApplication xla, xlaWhole;
        

		public NdbNSLPWEBTAB() 
		{
			//save report names
			reportArray[0] = "KD4";			//KD4 report
			reportArray[1] = "SLFYPART";	//Misc. report 1
			reportArray[2] = "SLMEALS";		//Misc. report 5	
			reportArray[3] = "SLCASH";		//Misc. report 6
			reportArray[4] = "SLCOMM";		//Misc. report 7
			reportArray[5] = "SLMONTHLY";	//Misc. report 36
			reportArray[6] = "SLLATEST";	//Misc. report 32
			reportArray[7] = "NSLPSBPSMP";  //Direct from Element CellValues


            
            //create SAExcelApplication objects
            xla = new SAExcelApplicationClass();
           templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/NSLPWEBTAB.xlsx";
           xla.Open(templatePath, false);

            xlaWhole = new SAExcelApplicationClass();
            templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/NSLPWEBTAB.xlsx";
            xlaWhole.Open(templatePath, false);
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			int startFY = FY;

			if(int.Parse(TimeIn.ToString().Substring(4, 2)) >=9)
				previousFY = int.Parse(TimeIn.ToString().Substring(0, 4));
			else
				previousFY = int.Parse(TimeIn.ToString().Substring(0, 4)) - 1;

			//set up individual report printing area rows 
			htPrintArea[reportArray[0]] = Convert.ToString(previousFY - FY + KD4Row);
			htPrintArea[reportArray[1]] = "65";
			htPrintArea[reportArray[2]] = "65";
			htPrintArea[reportArray[3]] = "65";
			htPrintArea[reportArray[4]] = "65";
			htPrintArea[reportArray[5]] = "63";
			htPrintArea[reportArray[6]] = "66";
			htPrintArea[reportArray[7]] = Convert.ToString(previousFY - FY + KD4Row);

			//Get NSLP Annual Percentage
			if (htNSLPAnnualPercentage.Count == 0)
				GetNSLPAnnualPercentage();	

			//process first sheet, KD4 report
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
				if (sheetWhole.Name == "KD4")
					sheetWhole.Name = "NSLP Annual Summary FY69-" + previousFY.ToString().Substring(2);

				TransferData(sheet1, sheetWhole, reportName);
				KD4Row++;
				FY++;
			}
			
			//process 2nd to 8th sheet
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
	
				if (reportname == reportArray[0])
					reportColumns = 7;
				else if (reportname == reportArray[5])
					reportColumns = 10;
				else
					reportColumns = 6;
			}

			if (reportname == "KD4")	//for first sheet report
			{
                //CR 2585
                if (FY > 2020)
                {
                    DestinationSheet.Cells[KD4Row, 1].Value = FY.ToString();
                    DestinationSheet.Cells[KD4Row, 1].Format = DestinationSheet.Cells[KD4Row - 1, 1].Format;

                    d1 = Math.Round(double.Parse(SourceSheet.Cells[35, 2].Value.ToString()) / 1000000, 1);
                    if (SourceSheet.Cells[35, 5].Value.ToString() != "--")
                        d2 = Math.Round(double.Parse(SourceSheet.Cells[35, 5].Value.ToString()) / 1000000, 1);
                    else
                        d2 = 0.0;
                    d = d1 + d2;
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD4Row, 2].Value = Convert.ToDouble(cellValue);
                    DestinationSheet.Cells[KD4Row, 2].Format = DestinationSheet.Cells[KD4Row - 1, 2].Format;

                    d = Math.Round(double.Parse(SourceSheet.Cells[35, 3].Value.ToString()) / 1000000, 1);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD4Row, 3].Value = Convert.ToDouble(cellValue);
                    DestinationSheet.Cells[KD4Row, 3].Format = DestinationSheet.Cells[KD4Row - 1, 3].Format;

                    d = Math.Round(double.Parse(SourceSheet.Cells[35, 4].Value.ToString()) / 1000000, 1);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD4Row, 4].Value = Convert.ToDouble(cellValue);
                    DestinationSheet.Cells[KD4Row, 4].Format = DestinationSheet.Cells[KD4Row - 1, 4].Format;

                    d = Math.Round((double.Parse(SourceSheet.Cells[35, 6].Value.ToString())) / 1000000, 1);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD4Row, 5].Value = Convert.ToDouble(cellValue);
                    DestinationSheet.Cells[KD4Row, 5].Format = DestinationSheet.Cells[KD4Row - 1, 5].Format;

                    d = Math.Round(double.Parse(SourceSheet.Cells[35, 11].Value.ToString()) / 1000000, 2);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD4Row, 6].Value = Convert.ToDouble(cellValue);
                    DestinationSheet.Cells[KD4Row, 6].Format = DestinationSheet.Cells[KD4Row - 1, 6].Format;
                    if (htNSLPAnnualPercentage[FY.ToString()] != null)
                        DestinationSheet.Cells[KD4Row, 7].Value = htNSLPAnnualPercentage[FY.ToString()].ToString();
                    DestinationSheet.Cells[KD4Row, 7].Format = DestinationSheet.Cells[KD4Row - 1, 7].Format;
                }
                else
                {
                    DestinationSheet.Cells[KD4Row, 1].Value = FY.ToString();
                    DestinationSheet.Cells[KD4Row, 1].Format = DestinationSheet.Cells[KD4Row - 1, 1].Format;

                    d = Math.Round(double.Parse(SourceSheet.Cells[35, 2].Value.ToString()) / 1000000, 1);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD4Row, 2].Value = Convert.ToDouble(cellValue);
                    DestinationSheet.Cells[KD4Row, 2].Format = DestinationSheet.Cells[KD4Row - 1, 2].Format;

                    d = Math.Round(double.Parse(SourceSheet.Cells[35, 3].Value.ToString()) / 1000000, 1);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD4Row, 3].Value = Convert.ToDouble(cellValue);
                    DestinationSheet.Cells[KD4Row, 3].Format = DestinationSheet.Cells[KD4Row - 1, 3].Format;

                    d = Math.Round(double.Parse(SourceSheet.Cells[35, 4].Value.ToString()) / 1000000, 1);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD4Row, 4].Value = Convert.ToDouble(cellValue);
                    DestinationSheet.Cells[KD4Row, 4].Format = DestinationSheet.Cells[KD4Row - 1, 4].Format;

                    d = Math.Round((double.Parse(SourceSheet.Cells[35, 5].Value.ToString())) / 1000000, 1);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD4Row, 5].Value = Convert.ToDouble(cellValue);
                    DestinationSheet.Cells[KD4Row, 5].Format = DestinationSheet.Cells[KD4Row - 1, 5].Format;

                    d = Math.Round(double.Parse(SourceSheet.Cells[35, 9].Value.ToString()) / 1000000, 2);
                    cellValue = d.ToString();
                    DestinationSheet.Cells[KD4Row, 6].Value = Convert.ToDouble(cellValue);
                    DestinationSheet.Cells[KD4Row, 6].Format = DestinationSheet.Cells[KD4Row - 1, 6].Format;
                    if (htNSLPAnnualPercentage[FY.ToString()] != null)
                        DestinationSheet.Cells[KD4Row, 7].Value = htNSLPAnnualPercentage[FY.ToString()].ToString();
                    DestinationSheet.Cells[KD4Row, 7].Format = DestinationSheet.Cells[KD4Row - 1, 7].Format;
                }
				//put footnotes
				if (KD4Row == row)
				{
					for (int i = 1; i < 6; i++)
					{
						
						//DestinationSheet.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgMedium);
      //                  DestinationSheet.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgMedium);
                        DestinationSheet.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                        DestinationSheet.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
                        //DestinationSheet.Cells[KD4Row+i,7].Format.set_BorderColor(SACellBorderIndex.sabpAll,System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Black));
                        if (i == 5)
                        {
                            for (int j = 1; j < 8; j++)
                            {
                                //DestinationSheet.Cells[KD4Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgMedium);
                                DestinationSheet.Cells[KD4Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);

                            }
                        }

                        DestinationSheet.Cells.MergeCells(KD4Row + i, 1, 1, 7); 
					}
					
					//put footnotes
					DestinationSheet.Cells[KD4Row + 1, 1].Value = " ";
					DestinationSheet.Cells[KD4Row + 2, 1].Value = "FY " + previousFY.ToString() + " data are preliminary; all data are subject to revision.";
                    DestinationSheet.Cells[KD4Row + 2, 1].Style.HorizontalAlignment = Style.HAlign.Left;
                    DestinationSheet.Cells[KD4Row + 2, 1].Format.Font.Bold = 1;

					DestinationSheet.Cells[KD4Row + 3, 1].Value = "Participation data are 9 month averages (summer months are excluded).";
                    DestinationSheet.Cells[KD4Row + 3, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					DestinationSheet.Cells[KD4Row + 4, 1].Value = "1] Included with free meals.";
                    DestinationSheet.Cells[KD4Row + 4, 1].Style.HorizontalAlignment = Style.HAlign.Left;

                    if (previousFY > 2020)
                    {
                        DestinationSheet.Cells[KD4Row + 5, 1].Value = "** In SY 2020-2021, many schools served meals through the Summer Food Service Program (SFSP) due to the COVID-19 waivers. The COVID-19 waiver which allowed schools to serve meals through the Seamless Summer Option (SSO) and report separately started in SY 2021-2022. FY 2021 - 2022 data includes meals served through the SSO.";
                        DestinationSheet.Cells[KD4Row + 5, 1].Style.HorizontalAlignment = Style.HAlign.Left;
                        DestinationSheet.Cells[KD4Row + 5, 1].Style.WrapText = 1;
                        DestinationSheet.Cells.set_RowHeight(KD4Row + 5, 56.00);
                    }

                    DestinationSheet.Cells[2, 1].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM dd, yyyy") + ")";
				}
			}
			else if (reportname == "")	//process 8th report
			{
				DataSet ds = GetNSLPSBPSMPData(); 			int currentFY = 0, offset = 0;
				double total1 = 0.0, total2 = 0.0;

				DestinationSheet.Cells[2, 1].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM dd, yyyy") + ")";

				KD4Row = 27;
              

				for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
				{
					//if (offset == 0)
                    if(currentFY!=int.Parse(ds.Tables[0].Rows[i][0].ToString()))
					{
						total1 = 0.0; 
						total2 = 0.0;

						currentFY = int.Parse(ds.Tables[0].Rows[i][0].ToString());

						KD4Row++;
					}
					
					if (currentFY == int.Parse(ds.Tables[0].Rows[i][0].ToString()))
					{
						DestinationSheet.Cells[KD4Row, 1].Value = currentFY;
						DestinationSheet.Cells[KD4Row, 1].Format = DestinationSheet.Cells[27, 1].Format;
                        

						//if (ds.Tables[0].Rows[i][1].ToString() == "1723")
						//{
						//	total1 = total1 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
						//	DestinationSheet.Cells[KD4Row, 2].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
						//	//DestinationSheet.Cells[KD4Row, 2].Format = DestinationSheet.Cells[27, 2].Format;
						//}
						//else if (ds.Tables[0].Rows[i][1].ToString() == "60005")
						//{
						//	total1 = total1 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
						//	DestinationSheet.Cells[KD4Row, 3].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
						//	//DestinationSheet.Cells[KD4Row, 3].Format = DestinationSheet.Cells[27, 3].Format;
						//}
						//else if (ds.Tables[0].Rows[i][1].ToString() == "1704")
						//{
						//	total1 = total1 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
						//	DestinationSheet.Cells[KD4Row, 4].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
						//	//DestinationSheet.Cells[KD4Row, 4].Format = DestinationSheet.Cells[27, 4].Format;
						//}
						//else if (ds.Tables[0].Rows[i][1].ToString() == "60003")
						//{
						//	total2 = total2 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
						//	DestinationSheet.Cells[KD4Row, 6].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
						//	//DestinationSheet.Cells[KD4Row, 6].Format = DestinationSheet.Cells[27, 6].Format;
						//}
						//else if (ds.Tables[0].Rows[i][1].ToString() == "50003")
						//{
						//	total2 = total2 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
						//	DestinationSheet.Cells[KD4Row, 7].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
						//	//DestinationSheet.Cells[KD4Row, 7].Format = DestinationSheet.Cells[27, 7].Format;
						//}
                        if (ds.Tables[0].Rows[i][1].ToString() == "60062")
                        {
                            total1 = total1 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            DestinationSheet.Cells[KD4Row, 2].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            //DestinationSheet.Cells[KD4Row, 2].Format = DestinationSheet.Cells[27, 2].Format;
                        }
                        //CR 2702
                        //else if (ds.Tables[0].Rows[i][1].ToString() == "60005")
                        //{
                        //    total1 = total1 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                        //    DestinationSheet.Cells[KD4Row, 3].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                        //    //DestinationSheet.Cells[KD4Row, 3].Format = DestinationSheet.Cells[27, 3].Format;
                        //}
                        else if (ds.Tables[0].Rows[i][1].ToString() == "60076")
                        {
                            total1 = total1 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            DestinationSheet.Cells[KD4Row, 3].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            //DestinationSheet.Cells[KD4Row, 3].Format = DestinationSheet.Cells[27, 3].Format;
                        }
                        else if (ds.Tables[0].Rows[i][1].ToString() == "1704")
                        {
                            total1 = total1 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            DestinationSheet.Cells[KD4Row, 4].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            //DestinationSheet.Cells[KD4Row, 4].Format = DestinationSheet.Cells[27, 4].Format;
                        }
                        else if (ds.Tables[0].Rows[i][1].ToString() == "60003")
                        {
                            total2 = total2 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            DestinationSheet.Cells[KD4Row, 6].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            //DestinationSheet.Cells[KD4Row, 6].Format = DestinationSheet.Cells[27, 6].Format;
                        }
                        else if (ds.Tables[0].Rows[i][1].ToString() == "50003")
                        {
                            total2 = total2 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            DestinationSheet.Cells[KD4Row, 7].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            //DestinationSheet.Cells[KD4Row, 7].Format = DestinationSheet.Cells[27, 7].Format;
                        }
                    }
					
					//offset++;

                    //if (offset % 5 == 0)
					//{
						//total1 column 5
						DestinationSheet.Cells[KD4Row, 5].Value = total1;
						DestinationSheet.Cells[KD4Row, 5].Format = DestinationSheet.Cells[27, 5].Format;
                        DestinationSheet.Cells[KD4Row, 2].Format = DestinationSheet.Cells[27, 2].Format;
                        DestinationSheet.Cells[KD4Row, 3].Format = DestinationSheet.Cells[27, 3].Format;
                        DestinationSheet.Cells[KD4Row, 4].Format = DestinationSheet.Cells[27, 4].Format;
                        DestinationSheet.Cells[KD4Row, 6].Format = DestinationSheet.Cells[27, 6].Format;
                        DestinationSheet.Cells[KD4Row, 7].Format = DestinationSheet.Cells[27, 7].Format;


						//total2 column 8
						DestinationSheet.Cells[KD4Row, 8].Value = total2;
						DestinationSheet.Cells[KD4Row, 8].Format = DestinationSheet.Cells[27, 8].Format;
			
						//total column 9
						DestinationSheet.Cells[KD4Row, 9].Value = total1 + total2;
						DestinationSheet.Cells[KD4Row, 9].Format = DestinationSheet.Cells[27, 9].Format;

						//offset = 0;
					//}
				}

				//set sheet name
				DestinationSheet.Name = "NSLP SBP SMP Annual Sum FY69-" + previousFY.ToString().Substring(2, 2);

				//set footnotes
                for (int i = 1; i <= 7; i++)
                {

                    //DestinationSheet.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThick);
                    //DestinationSheet.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThick);
                    DestinationSheet.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                    DestinationSheet.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);


                    if (i == 7)
                    {
                        for (int j = 1; j < 10; j++)
                        {
                            //DestinationSheet.Cells[KD4Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThick);
                            DestinationSheet.Cells[KD4Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);

                        }
                    }

                    DestinationSheet.Cells.MergeCells(KD4Row + i, 1, 1, 9);
                }
				
				DestinationSheet.Cells[KD4Row + 2, 1].Value = "FY " + previousFY.ToString() + " data are preliminary; all data are subject to revision. ";
                DestinationSheet.Cells[KD4Row + 2, 1].Style.HorizontalAlignment = Style.HAlign.Left;
				DestinationSheet.Cells[KD4Row + 2, 1].Format.Font.Bold = 1;


				DestinationSheet.Cells[KD4Row + 3, 1].Value = "1] Does not include payments for the Federal share of State administrative expenses.";				
                DestinationSheet.Cells[KD4Row + 3, 1].Style.HorizontalAlignment = Style.HAlign.Left;

				
				DestinationSheet.Cells[KD4Row + 4, 1].Value = "2] Food distribution costs represent the value of food distributed during the fiscal year.";
                DestinationSheet.Cells[KD4Row + 4, 1].Style.HorizontalAlignment = Style.HAlign.Left;

				DestinationSheet.Cells[KD4Row + 5, 1].Value = "3] Excludes start-up costs.";
                DestinationSheet.Cells[KD4Row + 5, 1].Style.HorizontalAlignment = Style.HAlign.Left;

				DestinationSheet.Cells[KD4Row + 6, 1].Value = "4] Includes cash-in-lieu of commodities and Commodity Schools.";
                DestinationSheet.Cells[KD4Row + 6, 1].Style.HorizontalAlignment = Style.HAlign.Left;

                if (previousFY > 2020)
                {
                    DestinationSheet.Cells[KD4Row + 7, 1].Value = "** In SY 2020-2021, many schools served meals through the Summer Food Service Program (SFSP) due to the COVID-19 waivers. The COVID-19 waiver which allowed schools to serve meals through the Seamless Summer Option (SSO) and report separately started in SY 2021-2022. FY 2021 - 2022 data includes meals served through the SSO. All meals served through the SSO are eligible for reimbursement as free meals. ";
                    DestinationSheet.Cells[KD4Row + 7, 1].Style.HorizontalAlignment = Style.HAlign.Left;
                    DestinationSheet.Cells[KD4Row + 7, 1].Style.WrapText = 1;
                    DestinationSheet.Cells.set_RowHeight(KD4Row + 7, 56.00);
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
                            if (!((reportname == reportArray[5] && (j == 4 || j == 5)) || ((reportname == reportArray[6] && j == 5 && i > 5))))
                                DestinationSheet.Cells[i, j].Value = SourceSheet.Cells[i, j].Value;							
							DestinationSheet.Cells.set_RowHeight(i, SourceSheet.Cells.get_RowHeight(i));
                            if ((DestinationSheet.Cells[i, 2].Value.ToString().Equals("--") || DestinationSheet.Cells[i, 2].Value.ToString().Equals("0") || DestinationSheet.Cells[i, 2].Value.ToString().Trim().Length==0) &&
                                (DestinationSheet.Cells[i, 3].Value.ToString().Equals("--") || DestinationSheet.Cells[i, 3].Value.ToString().Equals("0") || DestinationSheet.Cells[i, 3].Value.ToString().Trim().Length == 0) &&
                                (DestinationSheet.Cells[i, 4].Value.ToString().Equals("--") || DestinationSheet.Cells[i, 4].Value.ToString().Equals("0") ||DestinationSheet.Cells[i, 4].Value.ToString().Trim().Length==0))

                                DestinationSheet.Cells.set_RowHeight(i, 0);
						}

						//for SLMONTHLY
						if (reportname == "SLMONTHLY")
						{
							if (cellValue == "--")
								DestinationSheet.Cells.set_RowHeight(i, 0.00);
							else
								DestinationSheet.Cells.set_RowHeight(i, DestinationSheet.Cells.get_RowHeight(7));
                            DestinationSheet.Cells.set_RowHeight(4, 39);
                            if (i == row)
								DestinationSheet.Cells[i + 2, 1].Value = "FY " + previousFY.ToString() + "-" + (previousFY + 1).ToString() + " data are preliminary; all data are subject to revision.";
                           
                        }

                       

                    }

                if ((reportname == "SLFYPART") && (previousFY < 2021))
                    DestinationSheet.Cells.set_RowHeight(70, 0.00);
                if ((reportname == "SLMEALS") && (previousFY < 2021))
                    DestinationSheet.Cells.set_RowHeight(67, 0.00);
                if ((reportname == "SLCASH") && (previousFY < 2021))
                    DestinationSheet.Cells.set_RowHeight(71, 0.00);
                if ((reportname == "SLFYPART") && (previousFY < 2021))
                    DestinationSheet.Cells.set_RowHeight(70, 0.00);
                if ((reportname == "SLMONTHLY") && (previousFY < 2021))
                    DestinationSheet.Cells.set_RowHeight(66, 0.00);
                if ((reportname == "SLLATEST") && (previousFY < 2021))
                    DestinationSheet.Cells.set_RowHeight(69, 0.00);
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

            //CR 2702
            //       sql = @"Select FiscalYear, ElementID, Sum(CellValue) TotalValue
            //From S2.dbo.TMeasure Where ElementID In (60062, 60005, 1704, 60003, 50003) 
            //And FiscalYear Between 1989 And " + int.Parse(previousFY.ToString()) +
            //               " Group By ElementID, FiscalYear Order By FiscalYear";

            sql = @"Select FiscalYear, ElementID, Sum(CellValue) TotalValue
					From S2.dbo.TMeasure Where ElementID In (60062, 60076, 1704, 60003, 50003) 
					And FiscalYear Between 1989 And " + int.Parse(previousFY.ToString()) +
                    " Group By ElementID, FiscalYear Order By FiscalYear";

            try
			{
				ds = SqlAccess.ExecuteDataset(ConfigurationManager.AppSettings.Get(0), CommandType.Text, sql);
			}
			catch//(Exception e)
			{
			}

			return ds;
		}

		//Get NSLP Annual Percentage
		private void GetNSLPAnnualPercentage()
		{
			SqlDataReader dr;
			string sql = "", FY = "";
            double e1 = 0.0, e2 = 0.0, e3 = 0.0;
			int offset = 0;

            //sql = @"Select FiscalYear, ElementID, Sum(Cellvalue) As TotalCellValue 
            //		From S2.dbo.TMeasure Where FiscalYear between 1989 And " +
            //        int.Parse(previousFY.ToString()) + @" And ElementID IN 
            //		(1012, 1013, 1014) Group By FiscalYear, ElementID 
            //		Order By FiscalYear, ElementID";

            sql = @"Select FiscalYear, ElementID, Sum(Cellvalue) As TotalCellValue 
            From S2.dbo.TMeasure Where FiscalYear between 1989 And " +
                    int.Parse(previousFY.ToString()) + @" And ElementID IN 
            (60073, 1013, 60061) Group By FiscalYear, ElementID 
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

                    //if (dr["ElementID"].ToString() == "1012")
                    //	e1 = double.Parse(dr["TotalCellValue"].ToString()) / 1000000;
                    if (dr["ElementID"].ToString() == "60073")
                        e1 = double.Parse(dr["TotalCellValue"].ToString()) / 1000000;
                    else if (dr["ElementID"].ToString() == "1013")
						e2 = double.Parse(dr["TotalCellValue"].ToString()) / 1000000;
                    //else if (dr["ElementID"].ToString() == "1014")
                    //    e3 = double.Parse(dr["TotalCellValue"].ToString()) / 1000000;
                    else if (dr["ElementID"].ToString() == "60061")
                        e3 = double.Parse(dr["TotalCellValue"].ToString()) / 1000000;

                    if ((e1 != 0.0) && (e2 != 0.0) && (e3 != 0.0))
						htNSLPAnnualPercentage[dr["FiscalYear"].ToString()] = Math.Round((e1 + e2) / e3 * 100, 1);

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