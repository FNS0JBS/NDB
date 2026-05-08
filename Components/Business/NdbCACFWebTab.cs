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
	#region NDBCACFWEBTAB Summary
	/// <summary>
	/// Description: Implement CER 1744, CACF Program
	///	Created By:  Xiuping Xu
	///	Created On:  06/23/2010
	///	Last Modified Date: 06/23/2010
	///	Version   :  1.0
	///	Revision  :  0.0			 
	/// </summary>
	#endregion 

	public class NdbCACFWEBTAB : SCReport 
	{
//		protected string[] timeArray;
//		int timeNumber;
//		string timeList;
//		int reportTimeYear;
//		int reportCYMonth;
//		string reportTimeType;
//		bool pre = true;

		//new definitions
		int KD4Row = 26, FY = 1989, previousFY = 0, reportColumns = 6;
        string [] reportArray = new string[5];		//hold all nine report names
		Hashtable htPrintArea = new Hashtable();	//hold all nine report rows/columns
//		Hashtable htNSLPAnnualPercentage = new Hashtable(); //hold NSLP Annual Percentage
		Hashtable htColumn2 = new Hashtable(); //hold second column data
		Hashtable htColumn3 = new Hashtable(); //hold third column data
		Hashtable htColumn4 = new Hashtable(); //hold fourth column data
		Hashtable htColumn5 = new Hashtable(); //hold fifth column data
		Hashtable htColumn6 = new Hashtable(); //hold sixth column data
		Hashtable htColumn7 = new Hashtable(); //hold seventh column data
		Hashtable htColumn8 = new Hashtable(); //hold eighth column data

		string templatePath = "";	
		SAExcelApplication xla, xlaWhole;

		public NdbCACFWEBTAB() 
		{
			//save report names
			reportArray[0] = "KD4";			//KD4 report
			reportArray[1] = "CCMONTHLY";	//Misc. report 33
			reportArray[2] = "CCFYPART";	//Misc. report 12
			reportArray[3] = "CCMEALS";		//Misc. report 13
			reportArray[4] = "CCCASH";		//Misc. report 14

			//create SAExcelApplication objects
			xla = new SAExcelApplicationClass();	
			templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/CACFWEBTAB.xlsx";
			xla.Open(templatePath, false);

			xlaWhole = new SAExcelApplicationClass();
			templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/CACFWEBTAB.xlsx";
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
			htPrintArea[reportArray[1]] = "64";
			htPrintArea[reportArray[2]] = "65";
			htPrintArea[reportArray[3]] = "65";
			htPrintArea[reportArray[4]] = "65";

			//get first report data
			GetFirstReportData();

			//process first sheet report
			for (int y = startFY; y <= previousFY; y++)
			{
//				ReportName = reportArray[0];
//				reportName = reportArray[0];
//				NdbReport report = NdbReportFactory.GetNdbReport(reportName);
//				report.DataBaseName = NdbConstant.DB_PRELOAD;
//				report.LocationIn = "0,";
//				report.TimeIn = y.ToString() + ",";									
//				report.ReportName = reportName;
//				report.NdbUser = NdbUser;
//
//				xla = report.GenerateWorkBook();
//
//				SAWorksheet sheet1 = xla.Worksheets[1];
				SAWorksheet sheetWhole = xlaWhole.Worksheets[1];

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

				sheetWhole.Cells[KD4Row, 6].Value = htColumn6[y];
				sheetWhole.Cells[KD4Row, 6].Format = sheetWhole.Cells[25, 6].Format;

				sheetWhole.Cells[KD4Row, 7].Value = double.Parse(htColumn7[y].ToString()) / double.Parse(htColumn6[y].ToString()) * 100;
				sheetWhole.Cells[KD4Row, 7].Format = sheetWhole.Cells[25, 7].Format;

				sheetWhole.Cells[KD4Row, 8].Value = htColumn8[y];
				sheetWhole.Cells[KD4Row, 8].Format = sheetWhole.Cells[25, 8].Format;

				//update tab name
				if (y == previousFY)
				{
					sheetWhole.Name = "CACFP Part Mls $ AnnSum FY69-" + previousFY.ToString().Substring(2);
					
					sheetWhole.Cells[2, 1].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM dd, yyyy") + ")";
	
					//handle footnote
                    for (int i = 1; i <= 6; i++)
                    {
                        
                            sheetWhole.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgMedium);
                            sheetWhole.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgMedium);
                            if (i == 6)
                            {
                                for (int j = 1; j < 9; j++)
                                {
                                    sheetWhole.Cells[KD4Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgMedium);                                    
                                }
                            }
                        sheetWhole.Cells.MergeCells(KD4Row + i, 1, 1, 8);
                        
                    }
					
					sheetWhole.Cells[KD4Row + 1, 1].Value = "FT " + previousFY.ToString() + " data are preliminary; all data are subject to revision."; 
					sheetWhole.Cells[KD4Row + 1, 1].Format.Font.Bold = 1;
                    sheetWhole.Cells[KD4Row + 1, 1].Style.HorizontalAlignment = Style.HAlign.Left;	


					sheetWhole.Cells[KD4Row + 3, 1].Value = "RP = Reduced Price.";
                    sheetWhole.Cells[KD4Row + 3, 1].Style.HorizontalAlignment = Style.HAlign.Left;	
					

					sheetWhole.Cells[KD4Row + 4, 1].Value = "1. FY 1969-75 data are for the year-round component of the Special Food Service  Program."; 
					sheetWhole.Cells.set_RowHeight(KD4Row + 4, 30.00);
                    sheetWhole.Cells[KD4Row + 4, 1].Style.HorizontalAlignment = Style.HAlign.Left;	

					

					sheetWhole.Cells[KD4Row + 5, 1].Value = "2. Participation data represent average daily attendance with no adjustment for absenteeism. Data were collected monthly through FY 1982, and quarterly in subsequent years."; 
					sheetWhole.Cells.set_RowHeight(KD4Row + 5, 45.00);
                    sheetWhole.Cells[KD4Row + 5, 1].Style.HorizontalAlignment = Style.HAlign.Left;;
					sheetWhole.Cells[KD4Row + 5, 1].Style.WrapText = 1;

					sheetWhole.Cells[KD4Row + 6, 1].Value = "3. Total cost includes food service equipment assistance (eliminated after FY-1981) and sponsor administrative costs.  Audit and startup costs are included from FY-1988 onward."; 
					sheetWhole.Cells.set_RowHeight(KD4Row + 6, 45.00);
                    sheetWhole.Cells[KD4Row + 6, 1].Style.HorizontalAlignment = Style.HAlign.Left; ; 
                    sheetWhole.Cells[KD4Row + 6, 1].Style.WrapText = 1;

				}

				KD4Row++;
				FY++;
			}
			
			//process 2nd to 5th sheet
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
					reportColumns = 8;
				else if (reportname == reportArray[1])
					reportColumns = 10;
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
			else	//for second to 5th reports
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
                            if (!(reportname == reportArray[1] && j == 6))
                            {                                                                                       
							   DestinationSheet.Cells[i, j].Value = SourceSheet.Cells[i, j].Value;
							   DestinationSheet.Cells.set_RowHeight(i, SourceSheet.Cells.get_RowHeight(i));
                            }
						}

						//for CCMONTHLY
						if (reportname == "CCMONTHLY")
							if (cellValue == "--")
								DestinationSheet.Cells.set_RowHeight(i, 0.00);
							else
								DestinationSheet.Cells.set_RowHeight(i, DestinationSheet.Cells.get_RowHeight(7));
							
					}

				if(reportname == "CCMONTHLY")

				{
					if(int.Parse(TimeIn.ToString().Substring(4, 2))==9)
					{
						DestinationSheet.Cells[66, 1].Value = "FY " + (previousFY-1).ToString() + "-" + (previousFY).ToString() + " data are preliminary; all data are subject to revision."; 
					}
					else
					{
                       DestinationSheet.Cells[66, 1].Value = "FY " + previousFY.ToString() + "-" + (previousFY + 1).ToString() + " data are preliminary; all data are subject to revision.";   
					}
				}
			}
		}

		//Get NSLP SBP SMP report data
		private DataSet GetNSLPSBPSMPData()
		{
			DataSet ds = new DataSet();
			string sql = "";

			sql = @"Select FiscalYear, ElementID, Sum(CellValue) TotalValue
					From S2.dbo.TMeasure Where ElementID In (1723, 60005, 1704, 60003, 50003) 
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

		//Get first report data
		private void GetFirstReportData()
		{
			SqlDataReader dr;
			string sql = "";
			double d1 = 0.0, d2 = 0.0;

			sql = @"Select FiscalYear, ElementID, Sum(CellValue) As TotalValues 
					From S2.dbo.TMeasure Where FiscalYear Between 1989 And " + 
					int.Parse(previousFY.ToString()) + @" And ElementID 
					In (5713, 5737, 5705, 5710, 5711, 5714, 5715, 60012)
					Group By FiscalYear, ElementID Order By FiscalYear";

			try
			{
				dr = SqlAccess.ExecuteReader(ConfigurationManager.AppSettings.Get(0), CommandType.Text, sql);

				while (dr.Read())
				{
					if (dr["ElementID"].ToString() == "5713")	//column 2
						htColumn2[int.Parse(dr["FiscalYear"].ToString())] = double.Parse(dr["TotalValues"].ToString()) / 4000.00;
					else if (dr["ElementID"].ToString() == "5737")	//column 3
						htColumn3[int.Parse(dr["FiscalYear"].ToString())] = double.Parse(dr["TotalValues"].ToString()) / 1000000.00;
					else if (dr["ElementID"].ToString() == "5705")	//column 4
						htColumn4[int.Parse(dr["FiscalYear"].ToString())] = double.Parse(dr["TotalValues"].ToString()) / 1000000.00;
					else if (dr["ElementID"].ToString() == "5710")	//column 5
						htColumn5[int.Parse(dr["FiscalYear"].ToString())] = double.Parse(dr["TotalValues"].ToString()) / 1000000.00;
					else if (dr["ElementID"].ToString() == "5711")	//column 6
						htColumn6[int.Parse(dr["FiscalYear"].ToString())] = double.Parse(dr["TotalValues"].ToString()) / 1000000.00;
					else if ((dr["ElementID"].ToString() == "5714") || (dr["ElementID"].ToString() == "5715"))	//column 7
					{
						if (dr["ElementID"].ToString() == "5714")
							d1 = double.Parse(dr["TotalValues"].ToString()) / 1000000.00;
						else
							d2 = double.Parse(dr["TotalValues"].ToString()) / 1000000.00;;
						if(d1 != 0.0 && d2 != 0.0)
						{
							htColumn7[int.Parse(dr["FiscalYear"].ToString())] = d1 + d2;
							d1 = 0.0;
							d2 = 0.0;
						}
					}
					else if (dr["ElementID"].ToString() == "60012")	//column 8
						htColumn8[int.Parse(dr["FiscalYear"].ToString())] = double.Parse(dr["TotalValues"].ToString()) / 1000000.00;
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