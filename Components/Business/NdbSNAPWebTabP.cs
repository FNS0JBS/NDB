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
	#region SNAPWEBTABP Summary
	/// <summary>
	/// Description: Implement CER 2494
	/// </summary>
	#endregion 

	public class NdbSNAPWEBTABP : SCReport 
	{
	

		//new definitions
		int KD2Row = 27, FY = 1989, previousFY = 0, reportColumns = 4; 
        string [] reportArray = new string[6];		//hold all seven report names
		Hashtable htPrintArea = new Hashtable();	//hold all seven report rows/columns
		Hashtable htGetMonth = new Hashtable();		//hold full 12 month names
		string templatePath = "";	
		SAExcelApplication xla, xlaWhole;
        int CY;
        int MaxArrayLenght;
        int PreviousMaxArraylength;

		public NdbSNAPWEBTABP() 
		{
			//save report names
			reportArray[0] = "KD2";			//KD2 report
			reportArray[1] = "FSMONTHLYP";	//Misc. report 34P
			reportArray[2] = "FSLATESTP";	//Misc. report 29P
			reportArray[3] = "FSLATEHHP";	//Misc. report 30P
            reportArray[4] = "PRNAPMonthly"; //PR NAP MOnthly report

            //month names reference
            htGetMonth["01"] = "January";
			htGetMonth["02"] = "February";
			htGetMonth["03"] = "March";
			htGetMonth["04"] = "April";
			htGetMonth["05"] = "May";
			htGetMonth["06"] = "June";
			htGetMonth["07"] = "July";
			htGetMonth["08"] = "August";
			htGetMonth["09"] = "September";
			htGetMonth["10"] = "October";
			htGetMonth["11"] = "November";
			htGetMonth["12"] = "December";

		
			
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			int startFY = FY;
			
			if(int.Parse(TimeIn.ToString().Substring(4, 2)) > 9)
                previousFY = int.Parse(TimeIn.ToString().Substring(0, 4));
			else
				previousFY = int.Parse(TimeIn.ToString().Substring(0, 4)) - 1;

            CY = previousFY + 1;
            //create SAExcelApplication objects
            xla = new SAExcelApplicationClass();

                templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAPWEBTABWithPRNAPP.xlsx";
                MaxArrayLenght = reportArray.Length ;
                PreviousMaxArraylength = MaxArrayLenght - 2;
            

            xla.Open(templatePath, false);

            xlaWhole = new SAExcelApplicationClass();
            
            xlaWhole.Open(templatePath, false);

            //set up individual report printing area rows 
            htPrintArea[reportArray[0]] = Convert.ToString(previousFY - FY + KD2Row);
			htPrintArea[reportArray[1]] = "62";	
			htPrintArea[reportArray[2]] = "67";
			htPrintArea[reportArray[3]] = "67";
			htPrintArea[reportArray[4]] = "35";
			
			

            //process first sheet, KD2 report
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
				if (sheetWhole.Name == "KD2")
					sheetWhole.Name = "Participation and Costs 69-" + previousFY.ToString().Substring(2);

				TransferData(sheet1, sheetWhole, reportName);
				KD2Row++;
				FY++;
			}
			
			//process 2nd to 4th sheet
			for (int i = 1; i < PreviousMaxArraylength; i++)	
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

				//set second sheet name
				if (ReportName == reportArray[1])
					sheetWhole.Name = "FY" + Convert.ToString(previousFY - 2) + " through " + htGetMonth[TimeIn.Substring(4, 2)] + " " + TimeIn.Substring(0, 4);

				TransferData(sheet1, sheetWhole, reportName);
			}
			
			//process the fifth report: Latest Avail. Month-Benefits
			SAWorksheet sheet10 = xlaWhole.Worksheets[5];

			sheet10.Name = "Latest Avail. Month-Benefits";
			
			int rowNumber = 7;

			try
			{
				using (SqlConnection cn = new SqlConnection(ConfigurationManager.AppSettings.Get("Ndb8.DataAccess.ConnectionString")))
				{
					using (SqlCommand cmd = new SqlCommand())
					{
						int year = 0, month = 0, pyear = int.Parse(TimeIn.ToString().Substring(0, 4)), pmonth = 0;

						year = int.Parse(TimeIn.ToString().Substring(0, 4)); 
						month = int.Parse(TimeIn.ToString().Substring(4, 2)); 

						string sql0 = "";

						if (month == 1)
                            sql0 = " Or (FiscalYear = " + year + " And (CalendarMonth = 12))) ";
						else
                            sql0 = " Or (FiscalYear = " + (month - 1 < 10? year : (year + 1)) + " And (CalendarMonth = " + (month - 1) + "))) ";

						cmd.Connection = cn;
						cmd.CommandText = @"
											Select Name, FiscalYear, CalendarMonth, Sum(CellValue) As Benefits
											From S2..TMeasure060 M, D2i..TState S
											Where M.StateId = S.StateID And ElementId = 60055
											And ((FiscalYear = " + (month < 10 ? year:(year + 1)) + " And CalendarMonth = " + month + 
                                            ") Or (FiscalYear = " + (month < 10 ? (year - 1):year) + " And CalendarMonth = " + month + ")" + 
											sql0 + " " +
											@"Group By Name, FiscalYear, CalendarMonth 
											Order By Name, FiscalYear, CalendarMonth
										   ";
						cn.Open();

						SqlDataReader dr = cmd.ExecuteReader(CommandBehavior.CloseConnection);

						string state0 = "", state = "", Fiscalyear = "", calendarMonth = "", benefit = "";
						double pySum = 0.0, pmSum = 0.0, cmSum = 0.0;

						//previous year/month
						if (int.Parse(TimeIn.ToString().Substring(4, 2)) == 1)
						{
							//pyear--;
							pmonth = 12;
						}
						else
						{
							pmonth = int.Parse(TimeIn.ToString().Substring(4, 2)) - 1;
                            if (pmonth > 9)
                                pyear++;
						}

						while (dr.Read())
						{
							state = dr.GetString(0);
							Fiscalyear = dr.GetInt16(1).ToString();
							calendarMonth = dr.GetValue(2).ToString();
							benefit = dr.GetValue(3).ToString();

							//match state in spreadsheet
							if (state0 != state)
							{
								if (state == "Virgin Islands")
								{
									//rowNumber++;
                                    rowNumber+=2;
								}
								else if (state == "Virginia")
								{
									//rowNumber-=2;
                                    rowNumber--;
								}
								else
									while ((state0 != "") && (rowNumber < 62))
									{
										if (sheet10.Cells[rowNumber, 1].Value.ToString().Trim() == state.Trim())
											break;
										else
											rowNumber++;
									}

								state0 = state;
							}

							//print previous year
                            if (((month < 10 ? (int.Parse(TimeIn.ToString().Substring(0, 4)) - 1):(int.Parse(TimeIn.ToString().Substring(0, 4)))) == int.Parse(Fiscalyear))
                                && (int.Parse(TimeIn.ToString().Substring(4, 2)) == int.Parse(calendarMonth)))
							{
								if (state == state0)  
								{
									sheet10.Cells[rowNumber, 2].Value = Convert.ToDouble(benefit); 
									pySum = pySum + double.Parse(benefit);
								}
							}

							//print previous month
							
                            if ((pyear == int.Parse(Fiscalyear)) && (pmonth == int.Parse(calendarMonth)))
							{
								if (state == state0) 
								{
                                    sheet10.Cells[rowNumber, 3].Value = Convert.ToDouble(benefit); 
									pmSum = pmSum + double.Parse(benefit);
								}
							}

							//print current month
                            if ((month < 10 ? int.Parse(TimeIn.ToString().Substring(0, 4)) : (int.Parse(TimeIn.ToString().Substring(0, 4)) + 1)) == int.Parse(Fiscalyear)
                                && (int.Parse(TimeIn.ToString().Substring(4, 2)) == int.Parse(calendarMonth)))
                            {
								if (state == state0)  
								{
                                    sheet10.Cells[rowNumber, 4].Value = Convert.ToDouble(benefit); 
									cmSum = cmSum + double.Parse(benefit);
                                    
								}
							}
						}

						//put total stuffs
						sheet10.Cells[67, 2].Value = pySum;
						sheet10.Cells[67, 3].Value = pmSum;
						sheet10.Cells[67, 4].Value = cmSum;
                       
						dr.Close();
					}
				}
				
                //skip the last state for hid
                rowNumber++;
		
				//hide unused rows
				while (rowNumber < 66)
				{
					sheet10.Cells.set_RowHeight(rowNumber, 0.0);
					rowNumber++;
				}
                sheet10.Cells[70, 1].Value = xlaWhole.Worksheets[4].Cells[70, 1].Value.ToString();
			}
			catch
			{
			}

            //process the sixth report: PEBT
            SAWorksheet sheet6 = xlaWhole.Worksheets[6];

            sheet6.Cells[4, 2].Value = htGetMonth[TimeIn.Substring(4, 2)] + " " + TimeIn.Substring(0, 4);
            sheet6.Cells[4, 5].Value = "FY " + CY + " through " + htGetMonth[TimeIn.Substring(4, 2)] + " " + TimeIn.Substring(0, 4);

            int rowNumber6 = 7;

            try
            {
                using (SqlConnection cn = new SqlConnection(ConfigurationManager.AppSettings.Get("Ndb8.DataAccess.ConnectionString")))
                {
                    using (SqlCommand cmd = new SqlCommand())
                    {
                        int year = 0, month = 0, FYmonth = 0, FY = 0, countm = 0;

                        year = int.Parse(TimeIn.ToString().Substring(0, 4));
                        month = int.Parse(TimeIn.ToString().Substring(4, 2));

                        if (month < 10)
                        {
                            FY = year;
                            FYmonth = month + 3;
                        }
                        else
                        {
                            FY = year + 1;
                            FYmonth = month - 9;
                        }

                        cmd.Connection = cn;
                        cmd.CommandText = @"
											Select Name, ElementId, Sum(CellValue) As Benefits
											From S2..TMeasure M, D2i..TState S
											Where M.StateId = S.StateID And ElementId in (30755, 30756, 60054)
											And FiscalYear = " + FY + " And CalendarMonth = " + month +
                                            @"Group By Name, FiscalYear, CalendarMonth, ElementId
											Order By Name, ElementId
										   ";
                        cn.Open();

                        SqlDataReader dr = cmd.ExecuteReader(CommandBehavior.CloseConnection);

                        string state0 = "", state = "", benefit = "";
                        double pySum6 = 0.0, pmSum6 = 0.0, cmSum6 = 0.0;

                        while (dr.Read())
                        {
                            state = dr.GetString(0);
                            int eId = dr.GetInt32(1);

                            benefit = dr.GetValue(2).ToString();

                            //match state in spreadsheet
                            if (state0 != state)
                            {
                                if (state == "Virgin Islands")
                                {
                                    //rowNumber++;
                                    rowNumber6 = 57;
                                }
                                else if (state == "Virginia")
                                {
                                    //rowNumber-=2;
                                    rowNumber6 = 56;
                                }
                                else
                                    while ((state0 != "") && (rowNumber6 < 62))
                                    {
                                        if (sheet6.Cells[rowNumber6, 1].Value.ToString().Trim() == state.Trim())
                                        {
                                            break;
                                        }
                                        else
                                            rowNumber6++;
                                    }

                                state0 = state;
                            }


                            if (state == state0)
                            {

                                if (eId == 30755)
                                {
                                    sheet6.Cells[rowNumber6, 2].Value = Convert.ToDouble(benefit);
                                    pySum6 = pySum6 + double.Parse(benefit);
                                }
                                if (eId == 30756)
                                {
                                    sheet6.Cells[rowNumber6, 3].Value = Convert.ToDouble(benefit);
                                    pmSum6 = pmSum6 + double.Parse(benefit);
                                }
                                if (eId == 60054)
                                {
                                    sheet6.Cells[rowNumber6, 4].Value = Convert.ToDouble(benefit);
                                    cmSum6 = cmSum6 + double.Parse(benefit);
                                }
                                //rowNumber++;
                            }

                        }

                        //put total stuffs
                        sheet6.Cells[62, 2].Value = pySum6;
                        sheet6.Cells[62, 3].Value = pmSum6;
                        sheet6.Cells[62, 4].Value = cmSum6;

                        dr.Close();

                        //Right 1 colums CR 2513
                        int rowNumber62 = 7;
                        cmd.Connection = cn;
                        cmd.CommandText = @"
                        Select Name, ElementId, Sum(CellValue) As Benefits
                        From S2..TMeasure M, D2i..TState S
                        Where M.StateId = S.StateID And ElementId in (60054)
                        And FiscalYear = " + FY + " And Fiscalmonth between 1 and " + FYmonth +
                                            @"Group By Name, FiscalYear, ElementId
                        Order By Name, ElementId
                          ";
                        cn.Open();

                        SqlDataReader dr2 = cmd.ExecuteReader(CommandBehavior.CloseConnection);

                        string state0t = "Alabama", statet = "", benefitt = "";
                        double cmSum6t = 0.0;

                        if (FY == 2020)
                            countm = FYmonth - 5;
                        else
                            countm = FYmonth;


                        while (dr2.Read())
                        {
                            statet = dr2.GetString(0);
                            int eId2 = dr2.GetInt32(1);
                            benefitt = dr2.GetValue(2).ToString();

                            //match state in spreadsheet
                            if (state0t != statet)
                            {
                                if (statet == "Virgin Islands")
                                {
                                    //rowNumber++;
                                    rowNumber62 = 57;
                                }
                                else if (statet == "Virginia")
                                {
                                    //rowNumber-=2;
                                    rowNumber62 = 56;
                                }
                                else
                                    while ((state0t != "") && (rowNumber62 < 62))
                                    {
                                        if (sheet6.Cells[rowNumber62, 1].Value.ToString().Trim() == statet.Trim())
                                            break;
                                        else
                                            rowNumber62++;
                                    }

                                state0t = statet;
                            }

                            if (statet == state0t)
                            {

                                //if (eId2 == 30755)
                                //{
                                //    sheet6.Cells[rowNumber62, 5].Value = Convert.ToDouble(benefitt) / countm;
                                //    pySum6t = pySum6t + double.Parse(benefitt) / countm;
                                //}
                                //if (eId2 == 30756)
                                //{
                                //    sheet6.Cells[rowNumber62, 6].Value = Convert.ToDouble(benefitt) / countm;
                                //    pmSum6t = pmSum6t + double.Parse(benefitt) / countm;
                                //}
                                if (eId2 == 60054)
                                {
                                    sheet6.Cells[rowNumber62, 5].Value = Convert.ToDouble(benefitt);
                                    cmSum6t = cmSum6t + double.Parse(benefitt);
                                }

                            }

                        }

                        //put total stuffs
                        //sheet6.Cells[62, 5].Value = pySum6t;
                        //sheet6.Cells[62, 6].Value = pmSum6t;
                        sheet6.Cells[62, 5].Value = cmSum6t;

                        dr2.Close();
                    }
                }


            }
            catch
            {
            }

            //The 7th tab for PR-NAP monthly report

            string ReportName_PR = reportArray[4];
                string reportName_PR = reportArray[4];
                NdbReport report_PR = NdbReportFactory.GetNdbReport(reportName_PR);
                report_PR.DataBaseName = NdbConstant.DB_PRELOAD;
                report_PR.ReportName = reportName_PR;
                report_PR.NdbUser = NdbUser;
                reportTime = TimeIn.ToString();
                report_PR.TimeIn = TimeIn.ToString();

                xla = report_PR.GenerateWorkBook();

                SAWorksheet sheet1_PR = xla.Worksheets[1];
                SAWorksheet sheetWhole_PR = xlaWhole.Worksheets[7];

                TransferData(sheet1_PR, sheetWhole_PR, reportName_PR);
          
            return xlaWhole;
		}

		//transfer data into final reports sheet
		private void TransferData(SAWorksheet SourceSheet, SAWorksheet DestinationSheet,string reportname)
		{
			string cellValue = "";
			int row = 0;
			double d = 0.00;

			row = int.Parse(htPrintArea[reportname].ToString());
            int maxRow = 0;

            if(reportname==reportArray[4])
            {
                string[] time = TimeIn.Split(new Char[] { ',' });
                maxRow = getMaxShowedRow(time[0]);
            }

			if (reportname == "KD2")	//for first sheet report
			{
				DestinationSheet.Cells[KD2Row, 1].Value = FY.ToString();
				DestinationSheet.Cells[KD2Row, 1].Format = DestinationSheet.Cells[KD2Row - 1, 1].Format;

				d = double.Parse(SourceSheet.Cells[34, 3].Value.ToString()) / 1000;	
				cellValue = d.ToString();
				DestinationSheet.Cells[KD2Row, 2].Value = d;
				DestinationSheet.Cells[KD2Row, 2].Format = DestinationSheet.Cells[KD2Row - 1, 2].Format;

				d = Math.Round(double.Parse(SourceSheet.Cells[34, 4].Value.ToString()), 2);
				cellValue = d.ToString();
				DestinationSheet.Cells[KD2Row, 3].Value = d;
				DestinationSheet.Cells[KD2Row, 3].Format = DestinationSheet.Cells[KD2Row - 1, 3].Format;

				d = Math.Round(double.Parse(SourceSheet.Cells[34, 5].Value.ToString()) / 1000000, 2);
				cellValue = d.ToString();
				DestinationSheet.Cells[KD2Row, 4].Value = d;
				DestinationSheet.Cells[KD2Row, 4].Format = DestinationSheet.Cells[KD2Row - 1, 4].Format;

                if (SourceSheet.Cells[34, 7].Value.ToString() == "--")
                {
                    d = Math.Round((double.Parse(SourceSheet.Cells[34, 6].Value.ToString()) +  double.Parse(SourceSheet.Cells[34, 8].Value.ToString()) + double.Parse(SourceSheet.Cells[34, 9].Value.ToString())) / 1000000, 2);
                }
                else
                 
                {
                    d = Math.Round((double.Parse(SourceSheet.Cells[34, 6].Value.ToString()) + double.Parse(SourceSheet.Cells[34, 7].Value.ToString()) + double.Parse(SourceSheet.Cells[34, 8].Value.ToString()) + double.Parse(SourceSheet.Cells[34, 9].Value.ToString())) / 1000000, 2);
                }
				cellValue = d.ToString();
				DestinationSheet.Cells[KD2Row, 5].Value = d;
				DestinationSheet.Cells[KD2Row, 5].Format = DestinationSheet.Cells[KD2Row - 1, 5].Format;
				
				d = Math.Round(double.Parse(SourceSheet.Cells[34, 10].Value.ToString()) / 1000000, 2);
				cellValue = d.ToString();
				DestinationSheet.Cells[KD2Row, 6].Value = d;
				DestinationSheet.Cells[KD2Row, 6].Format = DestinationSheet.Cells[KD2Row - 1, 6].Format;

				//put footnotes
				if (KD2Row == row)
				{
                    for (int i = 1; i <= 8; i++)
                    {
                        DestinationSheet.Cells[KD2Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
                        DestinationSheet.Cells[KD2Row + i, 1].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
                        if (i == 8)
                        {
                            for (int j = 1; j < 7; j++)
                            {
                                DestinationSheet.Cells[KD2Row + i, j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
                            }
                        }

                        DestinationSheet.Cells.MergeCells(KD2Row + i, 1, 1, 6);
                    }
					
					DestinationSheet.Cells[KD2Row + 1, 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft; 
					DestinationSheet.Cells[KD2Row + 1, 1].Format.Font.Bold = 1;
					DestinationSheet.Cells[KD2Row + 3, 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					DestinationSheet.Cells[KD2Row + 3, 1].Format.Font.Bold = 1;
					DestinationSheet.Cells[KD2Row + 5, 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					DestinationSheet.Cells[KD2Row + 5, 1].Format.VerticalAlignment = SACellVerticalAlignment.savaJustify;
					DestinationSheet.Cells[KD2Row + 5, 1].Format.Font.Bold = 1;
					DestinationSheet.Cells[KD2Row + 7, 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					DestinationSheet.Cells[KD2Row + 7, 1].Format.VerticalAlignment = SACellVerticalAlignment.savaJustify;
					DestinationSheet.Cells[KD2Row + 7, 1].Format.Font.Bold = 1;

                    //DestinationSheet.Cells[KD2Row + 9, 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
                    //DestinationSheet.Cells[KD2Row + 9, 1].Format.VerticalAlignment = SACellVerticalAlignment.savaJustify;
                    //DestinationSheet.Cells[KD2Row + 9, 1].Format.Font.Bold = 1;
                    //put footnotes
                    //DestinationSheet.Cells[KD2Row + 1, 1].Value = "FY " + previousFY.ToString() + " data are preliminary; all data are subject to revision.";
                    DestinationSheet.Cells[KD2Row + 1, 1].Value = "All data are subject to revision.";
					DestinationSheet.Cells[KD2Row + 3, 1].Value = "1] Represents average monthly benefits per person.";
                    DestinationSheet.Cells[KD2Row + 5, 1].Value = "2] Includes the Federal share of State administrative expenses, Nutrition Education, and Employment and Training programs. Also includes other Federal costs (e.g., Benefit and Retailer Redemption and Monitoring, Payment Accuracy, EBT Systems, Program Evaluation and Modernization, Program Access, Health and Nutrition Pilot Projects).";
                   // DestinationSheet.Cells[KD2Row + 5, 1].Format.BackgroundColor = DestinationSheet.Cells[208, 1].Format.BackgroundColor;
                    //DestinationSheet.Cells[208, 1].Format.BackgroundColor = DestinationSheet.Cells[KD2Row + 3, 1].Format.BackgroundColor;
                    
					DestinationSheet.Cells[KD2Row + 7, 1].Value = "3] Puerto Rico initiated Food Stamp operations during FY 1975 and participated through June of FY 1982. A separate Nutrition Assistance Grant began in July 1982.";

                   
                        //DestinationSheet.Cells[KD2Row + 9, 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
                        //DestinationSheet.Cells[KD2Row + 9, 1].Format.VerticalAlignment = SACellVerticalAlignment.savaJustify;
                        //DestinationSheet.Cells[KD2Row + 9, 1].Format.Font.Bold = 1;
                        //DestinationSheet.Cells[KD2Row + 9, 1].Value = "4] FNS’s preliminary data also shows that some States are incorrectly combining PEBT and SNAP participation and issuance in their monthly reporting to the Agency.  FNS is currently working with its State partners to clarify reporting guidance for PEBT to correct these reporting issues.  This will include requiring States to revise prior month reporting to correct errors as appropriate.";
                        //DestinationSheet.Cells.set_RowHeight(KD2Row + 9, 65.00);
                   
                    
                    //set line height
                    DestinationSheet.Cells.set_RowHeight(KD2Row + 1, 15.00);
					DestinationSheet.Cells.set_RowHeight(KD2Row + 3, 15.00);
					DestinationSheet.Cells.set_RowHeight(KD2Row + 5, 65.00);
					DestinationSheet.Cells.set_RowHeight(KD2Row + 7, 30.00);

					//DestinationSheet.Cells.MergeCells(KD2Row + 8, 1, 1, 6);

					DestinationSheet.Cells[2, 1].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM dd, yyyy") + ")";
				}
			}
			else	//for second to nineth reports
			{
                if (reportname == reportArray[2] || reportname == reportArray[3])
                {
                    reportColumns = 4;
                    for (int i = 1; i <= 6; i++)
                        for (int j = 5; j <= 6; j++)
                        {
                            try
                            {
                                cellValue = SourceSheet.Cells[i, j].Value.ToString();
                            }
                            catch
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
                else
                    reportColumns = 6;
                for (int i = 1; i <= row; i++)
                    for (int j = 1; j <= reportColumns; j++)
                    {
                        if ((reportname == reportArray[4]) && i > maxRow)
                        {
                            DestinationSheet.Cells.set_RowHeight(i, 0);
                        }
                        else
                        {
                            try
                            {
                                cellValue = SourceSheet.Cells[i, j].Value.ToString();
                            }
                            catch
                            {
                                cellValue = "";
                            }

                            if (cellValue != "")
                            {
                                DestinationSheet.Cells[i, j].Value = SourceSheet.Cells[i, j].Value;
                                DestinationSheet.Cells.set_RowHeight(i, SourceSheet.Cells.get_RowHeight(i));
                                if (reportname != reportArray[4])
                                {
                                    if ((DestinationSheet.Cells[i, 2].Value.ToString().Equals("--") || DestinationSheet.Cells[i, 2].Value.ToString().Equals("0")) &&
                                            (DestinationSheet.Cells[i, 3].Value.ToString().Equals("--") || DestinationSheet.Cells[i, 3].Value.ToString().Equals("0")) &&
                                            (DestinationSheet.Cells[i, 4].Value.ToString().Equals("--") || DestinationSheet.Cells[i, 4].Value.ToString().Equals("0")))
                                        DestinationSheet.Cells.set_RowHeight(i, 0);
                                }
                                
                            }
                        }
                    }

				//For reports' footnotes
				if (reportname == reportArray[1])
				{
					for (int i = 51; i <= 62; i++)
						if (DestinationSheet.Cells[i, 2].Value.ToString() != "--")
							DestinationSheet.Cells.set_RowHeight(i, 15.00);
						else
							DestinationSheet.Cells.set_RowHeight(i, 0.00);

					if(int.Parse(TimeIn.ToString().Substring(4, 2)) == 9)
					{
						
						//CR 2196
                        DestinationSheet.Cells[64, 1].Value = "FY " + Convert.ToString(previousFY) + " data are preliminary; all data are subject to revision; data may include disaster assistance.";
					}
					else 
					{
						
                        DestinationSheet.Cells[64, 1].Value = "FY " + Convert.ToString(previousFY + 1) + " data are preliminary; all data are subject to revision; data may include disaster assistance.";
					}
				
				}
				
                
                else if(reportname==reportArray[4])
                {
                    DestinationSheet.Cells.set_RowHeight(36, 15.00);
                    DestinationSheet.Cells[36, 1].Value = "All data are subject to revision; data may include disaster assistance.";
                }
			}
		}

		protected override void formatElementCol(int elementIndex, string formatString) {
			formatWholePage( 13, xlApp.Worksheets[1], formatString);
		}

        protected int getMaxShowedRow(string time)
        {
            int iRow = 0;
            int month = Convert.ToInt32(time.Substring(4, 2));
            switch (month)
            {
                case 10:
                    iRow= 23;
                    break;
                case 11:
                    iRow= 24;
                    break;
                case 12:
                    iRow= 25;
                    break;
                case 1:
                    iRow= 26;
                    break;
                case 2:
                    iRow= 27;
                    break;
                case 3:
                    iRow = 28;
                    break;
                case 4:
                    iRow = 29;
                    break;
                case 5:
                    iRow = 30;
                    break;
                case 6:
                    iRow = 31;
                    break;
                case 7:
                    iRow = 32;
                    break;
                case 8:
                    iRow = 33;
                    break;
                case 9:
                    iRow = 34;
                    break;
            }
            return iRow;
        }
	}
}