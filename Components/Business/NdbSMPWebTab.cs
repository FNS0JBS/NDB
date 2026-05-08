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
	#region NDBSMPWEBTAB Summary
	/// <summary>
	/// Description: Implement CER 1744, Special Milk Program
	///	Created By:  Xiuping Xu
	///	Created On:  06/18/2010
	///	Last Modified Date: 06/21/2010
	///	Version   :  1.0
	///	Revision  :  0.0			 
	/// </summary>
	#endregion 

	public class NdbSMPWEBTAB : SCReport 
	{
//		protected string[] timeArray;
//		int timeNumber;
//		string timeList;
//		int reportTimeYear;
//		int reportCYMonth;
//		string reportTimeType;
//		bool pre = true;

		//new definitions
		int KD8Row = 27, FY = 1989, previousFY = 0, reportColumns = 6;
        string [] reportArray = new string[3];		//hold all nine report names
		Hashtable htPrintArea = new Hashtable();	//hold all nine report rows/columns
		Hashtable htSBPAnnualPercentage = new Hashtable();	//hold SBP Annual Percentage
		Hashtable htNumOfOutlets = new Hashtable();		//hold first report second column values
		Hashtable htHalfPintServed = new Hashtable();	//hold first report third column values
		Hashtable htFederalExpenditure = new Hashtable();	//hold first report fourth column values

		string templatePath = "";	
		SAExcelApplication xla, xlaWhole;
		DataSet dsSMP;

		public NdbSMPWEBTAB() 
		{
			//save report names
			reportArray[0] = "KD8";			//KD8 report
			reportArray[1] = "SMHPFY";		//Misc. report 11
			reportArray[2] = "";			//customized

			//create SAExcelApplication objects
			xla = new SAExcelApplicationClass();	
			templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SMPWEBTAB.xlsx";
			xla.Open(templatePath, false);

			xlaWhole = new SAExcelApplicationClass();
			templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SMPWEBTAB.xlsx";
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
			htPrintArea[reportArray[1]] = "65";
			htPrintArea[reportArray[2]] = "65";

			//prepare first report data
			GetFirstReportData();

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

				if(dsSMP == null)
					GetSMPData();

				xla = report.GenerateWorkBook();

				SAWorksheet sheet1 = xla.Worksheets[1];
				SAWorksheet sheetWhole = xlaWhole.Worksheets[1];

				//update tab name
				if (sheetWhole.Name == "KD8")
					sheetWhole.Name = "SBP Annual Summary FY69-" + previousFY.ToString().Substring(2);

				sheetWhole.Cells[KD8Row, 1].Value = y.ToString();
				sheetWhole.Cells[KD8Row, 1].Format = sheetWhole.Cells[25, 1].Format;	

				sheetWhole.Cells[KD8Row, 2].Value = Convert.ToDouble(htNumOfOutlets[y]);
				sheetWhole.Cells[KD8Row, 2].Format = sheetWhole.Cells[25, 2].Format;	

				sheetWhole.Cells[KD8Row, 3].Value = Convert.ToDouble(htHalfPintServed[y]);
				sheetWhole.Cells[KD8Row, 3].Format = sheetWhole.Cells[25, 3].Format;	

				sheetWhole.Cells[KD8Row, 4].Value = Convert.ToDouble(htFederalExpenditure[y]);
				sheetWhole.Cells[KD8Row, 4].Format = sheetWhole.Cells[25, 4].Format;	

				KD8Row++;
				FY++;

				//Put footnote
				if (y == previousFY)
				{
                    for (int i = 0; i < 5; i++)
                    {
                       sheetWhole.Cells[KD8Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgMedium);
                        sheetWhole.Cells[KD8Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgMedium);

                        if (i == 4)
                        {
                            for (int j = 1; j < 5; j++)
                            {
                                sheetWhole.Cells[KD8Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgMedium);                                

                            }
                        }
                        sheetWhole.Cells.MergeCells(KD8Row + i, 1, 1, 4);
                    }
				
					
					sheetWhole.Cells[KD8Row + 1, 1].Value = "FY " + previousFY.ToString() + " data are preliminary; all data are subject to revision.";
                    sheetWhole.Cells[KD8Row + 1, 1].Style.HorizontalAlignment = Style.HAlign.Left;					
					sheetWhole.Cells[KD8Row + 1, 1].Format.Font.Bold = 1;

					
					sheetWhole.Cells[KD8Row + 2, 1].Value = "1] Data through FY-1980 are for the peak month of activity. Data for FY 1981 onward are October for schools/child care institutions and July for summer camps. ";
                    sheetWhole.Cells[KD8Row + 2, 1].Style.HorizontalAlignment = Style.HAlign.Left;							
					sheetWhole.Cells[KD8Row + 2, 1].Format.Font.Bold = 1;
					sheetWhole.Cells.set_RowHeight(KD8Row + 2, 45.00);
                    sheetWhole.Cells[KD8Row + 2, 1].Style.WrapText = 1;

		
					sheetWhole.Cells[KD8Row + 3, 1].Value = "2] The Omnibus Budget Reconciliation Act of 1981 limited program participation to schools and institutions which do not participate in other Child Nutrition programs, effective in FY 1982.";
                    sheetWhole.Cells[KD8Row + 3, 1].Style.HorizontalAlignment = Style.HAlign.Left;		
					sheetWhole.Cells[KD8Row + 3, 1].Format.Font.Bold = 1;
					sheetWhole.Cells.set_RowHeight(KD8Row + 3, 45.00);
                    sheetWhole.Cells[KD8Row + 3, 1].Style.WrapText = 1;

					
					sheetWhole.Cells[KD8Row + 4, 1].Value = "3] P.L. 99-500 (1987, effective October 1988) permitted NSLP or SBP schools to offer milk to pre-kindergarten and kindergarten children attending half-day sessions who have no access to meal service programs.";
                    sheetWhole.Cells[KD8Row + 4, 1].Style.HorizontalAlignment = Style.HAlign.Left;		
					sheetWhole.Cells[KD8Row + 4, 1].Format.Font.Bold = 1;
					sheetWhole.Cells.set_RowHeight(KD8Row + 4, 60.00);
                    sheetWhole.Cells[KD8Row + 4, 1].Style.WrapText = 1;

					sheetWhole.Cells[2, 1].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM dd, yyyy") + ")";

					sheetWhole.Name = "SMP Annual Summary FY69-" + previousFY.ToString().Substring(2, 2);
				}
			}
	
			//process 2nd to 3rd sheet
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
				DestinationSheet.Cells[KD8Row, 1].Value = FY.ToString();
				DestinationSheet.Cells[KD8Row, 1].Format = DestinationSheet.Cells[KD8Row - 1, 1].Format;

				d = Math.Round(double.Parse(SourceSheet.Cells[35, 2].Value.ToString()) / 1000000, 2);	
				cellValue = d.ToString();
				DestinationSheet.Cells[KD8Row, 2].Value = cellValue;
				DestinationSheet.Cells[KD8Row, 2].Format = DestinationSheet.Cells[KD8Row - 1, 2].Format;

				d = Math.Round(double.Parse(SourceSheet.Cells[35, 3].Value.ToString()) / 1000000, 2);
				cellValue = d.ToString();
				DestinationSheet.Cells[KD8Row, 3].Value = cellValue;
				DestinationSheet.Cells[KD8Row, 3].Format = DestinationSheet.Cells[KD8Row - 1, 3].Format;

				d = Math.Round(double.Parse(SourceSheet.Cells[35, 4].Value.ToString()) / 1000000, 2);
				cellValue = d.ToString();
				DestinationSheet.Cells[KD8Row, 4].Value =cellValue;
				DestinationSheet.Cells[KD8Row, 4].Format = DestinationSheet.Cells[KD8Row - 1, 4].Format;

				d = Math.Round((double.Parse(SourceSheet.Cells[35, 5].Value.ToString())) / 1000000, 2);
				cellValue = d.ToString();
				DestinationSheet.Cells[KD8Row, 5].Value = cellValue;
				DestinationSheet.Cells[KD8Row, 5].Format = DestinationSheet.Cells[KD8Row - 1, 5].Format;
				
				d = Math.Round(double.Parse(SourceSheet.Cells[35, 9].Value.ToString()) / 1000000, 2);
				cellValue = d.ToString();
				DestinationSheet.Cells[KD8Row, 6].Value = cellValue;
				DestinationSheet.Cells[KD8Row, 6].Format = DestinationSheet.Cells[KD8Row - 1, 6].Format;

				DestinationSheet.Cells[KD8Row, 7].Format = DestinationSheet.Cells[KD8Row - 1, 7].Format;

				//put footnotes
				if (KD8Row == row)
				{
					for (int i = 1; i < 5; i++)
					{

					
						DestinationSheet.Cells[KD8Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgMedium);
						DestinationSheet.Cells[KD8Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgMedium);
                        if (i == 4)
                        {
                            for (int j = 1; j < 8; j++)
                            {
                                DestinationSheet.Cells[KD8Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgMedium);                               
                            }
                        }

                        DestinationSheet.Cells.MergeCells(KD8Row + i, 1, 1, 7);

					}
					

					//put footnotes
					
					DestinationSheet.Cells[KD8Row + 2, 1].Value = "FY " + previousFY.ToString() + " data are preliminary; all data are subject to revision.";
					DestinationSheet.Cells[KD8Row + 2, 1].Format.Font.Bold = 1;
                    DestinationSheet.Cells[KD8Row + 2, 1].Style.HorizontalAlignment = Style.HAlign.Left;


					DestinationSheet.Cells[KD8Row + 3, 1].Value = "Participation data are 9 month averages (summer months are excluded).";
                    DestinationSheet.Cells[KD8Row + 3, 1].Style.HorizontalAlignment = Style.HAlign.Left;

					DestinationSheet.Cells[KD8Row + 4, 1].Value = "1] Included with free meals.";
                    DestinationSheet.Cells[KD8Row + 4, 1].Style.HorizontalAlignment = Style.HAlign.Left;


					DestinationSheet.Cells[2, 1].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM dd, yyyy") + ")";
				}
			}
			else if (reportname == "")	//process 3rd report
			{
				DataSet ds = GetNSLPSBPSMPData();
				int currentFY = 0;
				double total1 = 0.0, total2 = 0.0;

				KD8Row = 27;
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

                        //CR 2702 
                        //if (ds.Tables[0].Rows[i][1].ToString() == "1723")
                        if (ds.Tables[0].Rows[i][1].ToString() == "60062")
                        {
							total1 = total1 + Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
							DestinationSheet.Cells[KD8Row, 2].Value = Double.Parse(ds.Tables[0].Rows[i][2].ToString()) / 1000000;
							//DestinationSheet.Cells[KD8Row, 2].Format = DestinationSheet.Cells[27, 2].Format;
						}
                        //CR 2702 else if (ds.Tables[0].Rows[i][1].ToString() == "60005")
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

					//if (currentFY==preFY+1)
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
                for (int i = 1; i <= 6; i++)
                {
                    DestinationSheet.Cells[KD8Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThick);
                    DestinationSheet.Cells[KD8Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThick);

                    if (i == 6)
                    {
                        for (int j = 1; j < 10; j++)
                        {
                            DestinationSheet.Cells[KD8Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThick);                            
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
			
				DestinationSheet.Cells[2, 1].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM dd, yyyy") + ")";
			}
			else	//for second reports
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
					}
			}
		}

		//Get SMP report data
		private void GetSMPData()
		{
			string sql = "";

			sql = @"Select FiscalYear, ElementID, Round(Sum(CellValue) / 1000000, 2) TotalValue
					From S2.dbo.TMeasure Where ElementID In (1703, 1704) 
					And FiscalYear Between 1989 And " + int.Parse(previousFY.ToString()) + 
					" Group By ElementID, FiscalYear Order By FiscalYear";	

			try
			{
				dsSMP = SqlAccess.ExecuteDataset(ConfigurationManager.AppSettings.Get(0), CommandType.Text, sql);
			}
			catch//(Exception e)
			{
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
            //	" Group By ElementID, FiscalYear Order By FiscalYear";	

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

		//Prepare first report data
		private void GetFirstReportData()
		{
			SqlDataReader dr;
			string sql = "";

			try
			{
				//prepare second columns values
				sql = @"Select FiscalYear, Round(Sum(CellValue) / 1000, 2) TotalValue
					From S2.dbo.TMeasure Where ElementID In (1705, 1265, 1258) 
					And FiscalYear Between 1989 And " + int.Parse(previousFY.ToString()) + 
					" Group By FiscalYear Order By FiscalYear";	

				dr= SqlAccess.ExecuteReader(ConfigurationManager.AppSettings.Get(0), CommandType.Text, sql);

				while (dr.Read())
					htNumOfOutlets[int.Parse(dr["FiscalYear"].ToString())] = dr["TotalValue"].ToString();

				dr.Close();

				//prepare third/fourth columns values
				sql = @"Select FiscalYear, ElementID, Round(Sum(CellValue) / 1000000, 2) TotalCellValue
					From S2.dbo.TMeasure Where ElementID In (1703, 1704) 
					And FiscalYear Between 1989 And " + int.Parse(previousFY.ToString()) + 
					" Group By FiscalYear, ElementID Order By FiscalYear, ElementID";	

				dr= SqlAccess.ExecuteReader(ConfigurationManager.AppSettings.Get(0), CommandType.Text, sql);

				while (dr.Read())
				{
					if(dr["ElementID"].ToString() == "1703")
						htHalfPintServed[int.Parse(dr["FiscalYear"].ToString())] = dr["TotalCellValue"].ToString();

					if(dr["ElementID"].ToString() == "1704")
						htFederalExpenditure[int.Parse(dr["FiscalYear"].ToString())] = dr["TotalCellValue"].ToString();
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