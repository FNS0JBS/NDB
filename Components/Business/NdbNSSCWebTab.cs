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
	#region NDBNSSCWEBTAB Summary
	/// <summary>
	/// Description: Implement CER 1744, NSLP, SBP & SMP Program Costs
	///	Created By:  Xiuping Xu
	///	Created On:  06/21/2010
	///	Last Modified Date: 06/21/2010
	///	Version   :  1.0
	///	Revision  :  0.0			 
	/// </summary>
	#endregion 

	public class NdbNSSCWEBTAB : SCReport 
	{
//		protected string[] timeArray;
//		int timeNumber;
//		string timeList;
//		int reportTimeYear;
//		int reportCYMonth;
//		string reportTimeType;
//		bool pre = true;

		//new definitions
		int KD4Row = 27, FY = 1989, previousFY = 0;
        //reportColumns = 6;
        string [] reportArray = new string[1];		//hold all nine report names
		Hashtable htPrintArea = new Hashtable();	//hold all nine report rows/columns
		Hashtable htNSLPAnnualPercentage = new Hashtable(); //hold NSLP Annual Percentage
		string templatePath = "";	
		SAExcelApplication xla, xlaWhole;

		public NdbNSSCWEBTAB() 
		{
			//save report names
			reportArray[0] = "";		//Direct from Element CellValues

			//create SAExcelApplication objects
			xla = new SAExcelApplicationClass();	
			templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/NSSCWEBTAB.xlsx";
			xla.Open(templatePath, false);

			xlaWhole = new SAExcelApplicationClass();
			templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/NSSCWEBTAB.xlsx";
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

			//Get NSLP Annual Percentage
			if (htNSLPAnnualPercentage.Count == 0)
				GetNSLPAnnualPercentage();	
			
			//process 1st sheet
			for (int i = 1; i <= reportArray.Length; i++)	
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
				SAWorksheet sheetWhole = xlaWhole.Worksheets[1];

				TransferData(sheet1, sheetWhole, reportName);
			}

			return xlaWhole;
		}

		//transfer data into final reports sheet
		private void TransferData(SAWorksheet SourceSheet, SAWorksheet DestinationSheet,string reportname)
		{
			//string cellValue = "";
            //int row = 0;
			//double d = 0.00;

            //if (reportname != "")
            //{
            //    row = int.Parse(htPrintArea[reportname].ToString());
	
            //    if (reportname == reportArray[0])
            //        reportColumns = 7;
            //    else if (reportname == reportArray[5])
            //        reportColumns = 10;
            //    else
            //        reportColumns = 6;
            //}

			if (reportname == "")	//process 1st report
			{
				DataSet ds = GetNSLPSBPSMPData();
				int currentFY = 0, offset = 0;
				double total1 = 0.0, total2 = 0.0;

				KD4Row = 27;
				for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
				{
                    if (currentFY != int.Parse(ds.Tables[0].Rows[i][0].ToString()))
                    //if (offset == 0)  CR 2540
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

                        //CR 2702
						//if (ds.Tables[0].Rows[i][1].ToString() == "1723")
						//{
						//	total1 = total1 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
						//	DestinationSheet.Cells[KD4Row, 2].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
						//	//DestinationSheet.Cells[KD4Row, 2].Format = DestinationSheet.Cells[27, 2].Format; CR 2540
						//}
						//else if (ds.Tables[0].Rows[i][1].ToString() == "60005")
						//{
						//	total1 = total1 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
						//	DestinationSheet.Cells[KD4Row, 3].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
						//	//DestinationSheet.Cells[KD4Row, 3].Format = DestinationSheet.Cells[27, 3].Format;
						//}

                        if (ds.Tables[0].Rows[i][1].ToString() == "60062")
                        {
                            total1 = total1 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            DestinationSheet.Cells[KD4Row, 2].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
                            //DestinationSheet.Cells[KD4Row, 2].Format = DestinationSheet.Cells[27, 2].Format; CR 2540
                        }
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
					
                    //CR 2540
					//offset++;

					//if (offset % 5 == 0)
					//{
						//total1 column 5
						DestinationSheet.Cells[KD4Row, 5].Value = total1;
						DestinationSheet.Cells[KD4Row, 5].Format = DestinationSheet.Cells[27, 5].Format;

                        //CR 2540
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

					//	offset = 0; CR 2540
					//}
				}

				//set sheet name
				DestinationSheet.Name = "NSLP SBP SMP Annual Sum FY69-" + previousFY.ToString().Substring(2, 2);

				//set footnotes
                for (int i = 1; i <= 6; i++)
                {
                    DestinationSheet.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThick);
                    DestinationSheet.Cells[KD4Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThick);
                    if (i == 6)
                    {
                        for (int j = 1; j < 10; j++)
                        {
                            DestinationSheet.Cells[KD4Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThick);                         
                        }
                    }

                    DestinationSheet.Cells.MergeCells(KD4Row + i, 1, 1, 9);
                }
	
				
				DestinationSheet.Cells[KD4Row + 2, 1].Value = "FY " + previousFY.ToString() + " data are preliminary; all data are subject to revision. ";
				DestinationSheet.Cells[KD4Row + 2, 1].Format.Font.Bold = 1;
                DestinationSheet.Cells[KD4Row + 2, 1].Style.HorizontalAlignment = Style.HAlign.Left;

				DestinationSheet.Cells[KD4Row + 3, 1].Value = "1] Does not include payments for the Federal share of State administrative expenses.";
                DestinationSheet.Cells[KD4Row + 3, 1].Style.HorizontalAlignment = Style.HAlign.Left;

				DestinationSheet.Cells[KD4Row + 4, 1].Value = "2] Food distribution costs represent the value of food distributed during the fiscal year.";
                DestinationSheet.Cells[KD4Row + 4, 1].Style.HorizontalAlignment = Style.HAlign.Left;

				DestinationSheet.Cells[KD4Row + 5, 1].Value = "3] Excludes start-up costs.";
                DestinationSheet.Cells[KD4Row + 5, 1].Style.HorizontalAlignment = Style.HAlign.Left;

				DestinationSheet.Cells[KD4Row + 6, 1].Value = "4] Includes cash-in-lieu of commodities and Commodity Schools.";
                DestinationSheet.Cells[KD4Row + 6, 1].Style.HorizontalAlignment = Style.HAlign.Left;

				DestinationSheet.Cells[2, 1].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM dd, yyyy") + ")";

			}
		}

		//Get NSLP SBP SMP report data
		private DataSet GetNSLPSBPSMPData()
		{
			DataSet ds = new DataSet();
			string sql = "";

            //CR 2702
			//sql = @"Select FiscalYear, ElementID, Sum(CellValue) TotalValue
			//		From S2.dbo.TMeasure Where ElementID In (1723, 60005, 1704, 60003, 50003) 
			//		And FiscalYear Between 1989 And " + int.Parse(previousFY.ToString()) + 
			//		" Group By ElementID, FiscalYear Order By FiscalYear";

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

			sql = @"Select FiscalYear, ElementID, Sum(Cellvalue) As TotalCellValue 
					From S2.dbo.TMeasure Where FiscalYear between 1989 And " + 
					int.Parse(previousFY.ToString()) + @" And ElementID IN 
					(1012, 1013, 1014) Group By FiscalYear, ElementID 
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

					if (dr["ElementID"].ToString() == "1012")
						e1 = double.Parse(dr["TotalCellValue"].ToString()) / 1000000;
					else if (dr["ElementID"].ToString() == "1013")
						e2 = double.Parse(dr["TotalCellValue"].ToString()) / 1000000;
					else if (dr["ElementID"].ToString() == "1014")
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