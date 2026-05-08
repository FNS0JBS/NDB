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
	#region NDBSMRYWEBTAB Summary
	/// <summary>
	/// Description: Implement CER 1760, Summary
	///	Created By:  Xiuping Xu
	///	Created On:  07/23/2010
	///	Last Modified Date: 08/06/2010
	///	Version   :  1.0
	///	Revision  :  0.7			 
	/// </summary>
	#endregion 

	public class NdbSMRYWEBTAB : SCReport 
	{
//		protected string[] timeArray;
//		int timeNumber;
//		string timeList;
//		int reportTimeYear;
//		int reportCYMonth;
//		string reportTimeType;
//		bool pre = true;

		//new definitions
		int previousFY = 0;
        string [] reportArray = new string[3];		//hold all three report names
		Hashtable htMonth = new Hashtable();	//hold all months mapping
		bool summer = false;	//set it to true if the selected month equals 7 or 8 
		string templatePath = "";	
		SAExcelApplication xla, xlaWhole;


		public NdbSMRYWEBTAB() 
		{
			//save report names
			reportArray[0] = "ADC";		//ADC report
			reportArray[1] = "SF1";		//SF1 report
			reportArray[2] = "KD30";	//KD30 report

			#region months mapping
			//month mapping
			htMonth["01"] = "January";
			htMonth["02"] = "February";
			htMonth["03"] = "March";
			htMonth["04"] = "April";
			htMonth["05"] = "May";
			htMonth["06"] = "June";
			htMonth["07"] = "July";
			htMonth["08"] = "August";
			htMonth["09"] = "September";
			htMonth["10"] = "October";
			htMonth["11"] = "November";
			htMonth["12"] = "December";
			#endregion
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			if ((TimeIn.ToString().Substring(4, 2) == "07") || (TimeIn.ToString().Substring(4, 2) == "08"))	
				summer = true;
			else
				summer = false;

			//create SAExcelApplication objects
			xla = new SAExcelApplicationClass();	
			if (summer)
				templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SMY2WEBTAB.xlsx";
			else
				templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SMRYWEBTAB.xlsx";
			xla.Open(templatePath, false);

			xlaWhole = new SAExcelApplicationClass();
			if (summer)
				templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SMY2WEBTAB.xlsx";
			else
				templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SMRYWEBTAB.xlsx";
			xlaWhole.Open(templatePath, false);

			if(int.Parse(TimeIn.ToString().Substring(4, 2)) >= 9)
				previousFY = int.Parse(TimeIn.ToString().Substring(0, 4));
			else
				previousFY = int.Parse(TimeIn.ToString().Substring(0, 4)) - 1;

			for (int i = 1; i <= reportArray.Length; i++)	
			{
				ReportName = reportArray[i - 1];
				reportName = reportArray[i - 1];
				NdbReport report = NdbReportFactory.GetNdbReport(reportName);
				report.DataBaseName = NdbConstant.DB_PRELOAD;
				report.ReportName = reportName;
				report.LocationIn = "0";
				report.NdbUser = NdbUser;

				if (i == 1)
				{
					reportTime = previousFY.ToString();
					report.TimeIn = previousFY.ToString();
				}
				else if (i == 2)
				{
					reportTime = TimeIn.ToString();
					report.TimeIn = TimeIn.ToString();
				}
				else if (i == 3)
				{
					reportTime = TimeIn.ToString().Substring(0, 4);
					if (int.Parse(TimeIn.ToString().Substring(4, 2)) > 9)
						reportTime = Convert.ToString((int.Parse(reportTime) + 1));
					report.TimeIn = reportTime;
				}

				xla = report.GenerateWorkBook();

				SAWorksheet sheet1 = xla.Worksheets[1];
				SAWorksheet sheetWhole = xlaWhole.Worksheets[i];
			
				TransferData(sheet1, sheetWhole, reportName);
			}
			
			return xlaWhole;
		}

		//processing reports sheet
		private void TransferData(SAWorksheet SourceSheet, SAWorksheet DestinationSheet, string reportname)
		{
			DestinationSheet.Cells[2, 1].Value = "(Data as of " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MMMM dd, yyyy") + ")";

			if (reportname == reportArray[0])
				GenerateFirstReport(SourceSheet, DestinationSheet);
			else if (reportname == reportArray[1])
				GenerateSecondReport(SourceSheet, DestinationSheet);
			else
				GenerateThirdReport(SourceSheet, DestinationSheet);
		}
		
		//Generate First Report
		private void GenerateFirstReport(SAWorksheet SourceSheet, SAWorksheet DestinationSheet)
		{
			int row = 0;
			string s = "";
			double d1 = 0.0, d2 = 0.0;

			//row 3, FYs
			for (int j = 2; j <= 6; j++)
			{
				s = SourceSheet.Cells[4, j * 2].Value.ToString();
				DestinationSheet.Cells[3, j].Value = s;
			}
				
			//row 6
			GenerateCell(SourceSheet, DestinationSheet, 7, 6, 1000, 2, 6, 0, 2);
				
			//row 7
			GenerateCell(SourceSheet, DestinationSheet, 9, 7, 1000, 2, 6, 0, 2);
			
			//row 8
			GenerateCell(SourceSheet, DestinationSheet, 10, 8, 1000000, 2, 6, 0, 2);
			
			//row 9
			GenerateCell(SourceSheet, DestinationSheet, 11, 9, 1, 2, 6, 2, 2);
				
			//row 10
			GenerateCell(SourceSheet, DestinationSheet, 12, 10, 1, 2, 6, 2, 2);

            //row 11
            GenerateCell(SourceSheet, DestinationSheet, 17, 11, 1000000, 2, 6, 0, 2);

            //row 13
            GenerateCell(SourceSheet, DestinationSheet, GetSF3RowByTitle(SourceSheet, "Puerto Rico Grant"), 13, 1000000, 2, 6, 0, 2);

            //row 16
            GenerateCell(SourceSheet, DestinationSheet, 22, 16, 1000, 2, 6, 0, 2);

            //row 17
            GenerateCell(SourceSheet, DestinationSheet, 23, 17, 1000000, 2, 6, 0, 2);

            //row 18
            GenerateCell(SourceSheet, DestinationSheet, 27, 18, 0.01, 2, 6, 2, 2);

            //row 19
            GenerateCell(SourceSheet, DestinationSheet, 28, 19, 0.01, 2, 6, 2, 2);

            //row 20
            GenerateCell(SourceSheet, DestinationSheet, 30, 20, 1000000, 2, 6, 0, 2);

            //row 21
            GenerateCell(SourceSheet, DestinationSheet, 31, 21, 1000000, 2, 6, 0, 2);

            //row 22
            GenerateCell(SourceSheet, DestinationSheet, 32, 22, 1000000, 2, 6, 0, 2);

            //row 23
            GenerateCell(SourceSheet, DestinationSheet, 33, 23, 1000000, 2, 6, 0, 2);

            //row 26
            GenerateCell(SourceSheet, DestinationSheet, 38, 26, 1000, 2, 6, 0, 2);

            //row 27
            GenerateCell(SourceSheet, DestinationSheet, 39, 27, 1000000, 2, 6, 0, 2);

            //row 28
            for (int j = 2; j <= 6; j++)
            {
                row = 43;
                s = SourceSheet.Cells[row, j * 2].Value.ToString();
                if (s != "--")
                    d1 = Math.Round(double.Parse(s) * 100, 2);
                else
                    d1 = 0.0;
                row = 44;
                s = SourceSheet.Cells[row, j * 2].Value.ToString();
                if (s != "--")
                    d2 = Math.Round(double.Parse(s) * 100, 2);
                else
                    d2 = 0.0;
                d1 = d1 + d2;
                if (d1 != 0.0)
                    DestinationSheet.Cells[28, j].Value = d1;
                else
                    DestinationSheet.Cells[28, j].Value = "--";
            }

            //row 29
            GenerateCell(SourceSheet, DestinationSheet, 46, 29, 1000000, 2, 6, 0, 2);

            //row 32
            GenerateCell(SourceSheet, DestinationSheet, 49, 32, 1000000, 2, 6, 0, 2);

            //row 33
            GenerateCell(SourceSheet, DestinationSheet, 52, 33, 1000000, 2, 6, 0, 2);

            //row 36
            GenerateCell(SourceSheet, DestinationSheet, 57, 36, 1000, 2, 6, 0, 2);

            //row 37
            GenerateCell(SourceSheet, DestinationSheet, 58, 37, 1000000, 2, 6, 0, 2);

            //row 38
            GenerateCell(SourceSheet, DestinationSheet, 59, 38, 1000000, 2, 6, 0, 2);

            //row 39
            GenerateCell(SourceSheet, DestinationSheet, 60, 39, 1000000, 2, 6, 0, 2);

            //row 40
            GenerateCell(SourceSheet, DestinationSheet, 61, 40, 1000000, 2, 6, 0, 2);

            //row 41
            for (int j = 2; j <= 6; j++)
            {
                row = 62;
                s = SourceSheet.Cells[row, j * 2].Value.ToString();
                if (s != "--")
                    d1 = Math.Round(double.Parse(s) * 100, 2);
                else
                    d1 = 0.0;
                row = 63;
                s = SourceSheet.Cells[row, j * 2].Value.ToString();
                if (s != "--")
                    d2 = Math.Round(double.Parse(s) * 100, 2);
                else
                    d2 = 0.0;
                d1 = d1 + d2;
                if (d1 != 0.0)
                    DestinationSheet.Cells[41, j].Value = d1;
                else
                    DestinationSheet.Cells[41, j].Value = "--";
            }

            //row 42
            GenerateCell(SourceSheet, DestinationSheet, 65, 42, 1000000, 2, 6, 0, 2);

            //row 43
            GenerateCell(SourceSheet, DestinationSheet, 66, 43, 1000000, 2, 6, 0, 2);

            //row 44
            GenerateCell(SourceSheet, DestinationSheet, 68, 44, 1000000, 2, 6, 0, 2);

            //row 47
            GenerateCell(SourceSheet, DestinationSheet, 73, 47, 1000, 2, 6, 0, 2);

            //row 48
            GenerateCell(SourceSheet, DestinationSheet, 74, 48, 1000000, 2, 6, 0, 2);

            //row 49
            GenerateCell(SourceSheet, DestinationSheet, 80, 49, 1000000, 2, 6, 0, 2);

            //row 51
            GenerateCell(SourceSheet, DestinationSheet, 83, 51, 1000000, 2, 6, 0, 2);

            //row 54
            GenerateCell(SourceSheet, DestinationSheet, 88, 54, 1000, 2, 6, 0, 2);

            //row 55
            GenerateCell(SourceSheet, DestinationSheet, 92, 55, 1000000, 2, 6, 0, 2);

            //row 56
            GenerateCell(SourceSheet, DestinationSheet, 95, 56, 1, 2, 6, 2, 2);

            //row 57
            GenerateCell(SourceSheet, DestinationSheet, 94, 57, 1000000, 2, 6, 0, 2);

            //row 60
            GenerateCell(SourceSheet, DestinationSheet, 98, 60, 1000, 2, 6, 0, 2);

            //row 61
            GenerateCell(SourceSheet, DestinationSheet, 102, 61, 1000000, 2, 6, 0, 2);

            //row 64
            GenerateCell(SourceSheet, DestinationSheet, 105, 64, 1000, 2, 6, 0, 2);

            //row 65
            GenerateCell(SourceSheet, DestinationSheet, 110, 65, 1000000, 2, 6, 0, 2);

            //row 68
            row = 113;	//GetSF3RowByTitle(SourceSheet, "Percent Free (%)");
            for (int j = 2; j <= 6; j++)
            {
                s = SourceSheet.Cells[row, j * 2].Value.ToString();
                if (s != "--")
                {
                    d1 = Math.Round(double.Parse(s) / 1000000, 1);
                    DestinationSheet.Cells[68, j].Value = d1;
                }
                else
                {
                    DestinationSheet.Cells[68, j].Value = "NA";
                }
            }

            //row 69
            GenerateCell(SourceSheet, DestinationSheet, 114, 69, 1000000, 2, 6, 1, 2);

            //row 72
            GenerateCell(SourceSheet, DestinationSheet, 118, 72, 1000000, 2, 6, 1, 2);

            //row 73
            GenerateCell(SourceSheet, DestinationSheet, 119, 73, 1000000, 2, 6, 1, 2);

            //row 74
            GenerateCell(SourceSheet, DestinationSheet, 121, 74, 1000000, 2, 6, 1, 2);

            //row 77
            row = 127;	//GetSF3owByTitle(SourceSheet, "Percent Free (%)");
            for (int j = 2; j <= 6; j++)
            {
                s = SourceSheet.Cells[row, j * 2].Value.ToString();
                if (s != "--")
                {
                    d1 = Math.Round(double.Parse(s) / 1000000, 3);
                    DestinationSheet.Cells[77, j].Value = d1;
                }
                else
                    DestinationSheet.Cells[77, j].Value = 0;
            }

            //row 78
            row = 125;	//GetSF3RowByTitle(SourceSheet, "Percent Free (%)");
			
			for (int j = 2; j <= 6; j++)
			{
				s = SourceSheet.Cells[row, j * 2].Value.ToString();
				if (s != "--")
				{
					d1 = Math.Round(double.Parse(s) / 1000000, 3);
					DestinationSheet.Cells[78, j].Value = d1;
				}
				else
					DestinationSheet.Cells[78, j].Value = 0;
			}
			
			//set footnotes
			DestinationSheet.Cells[81, 1].Value = "FY " + previousFY.ToString() + " data are preliminary and all data are subject to revision.";
		}

		//Generate Second Report
		private void GenerateSecondReport(SAWorksheet SourceSheet, SAWorksheet DestinationSheet)
		{
			int row = 0;
			string s = "", s1 = "";
			double d1 = 0.0, d2 = 0.0;

			//row 3, 4, FY/Month
			s = SourceSheet.Cells[4, 6].Value.ToString();
			s1 = TimeIn.ToString().Substring(0, 6);
			DateTime dt = new DateTime(int.Parse(s1.Substring(0, 4)), int.Parse(s1.Substring(4, 2)), 1);
			dt = dt.AddMonths(-1);
			s1 = dt.ToString("yyyyMM");

			DestinationSheet.Cells[3, 2].Value = htMonth[TimeIn.ToString().Substring(4, 2)];
			DestinationSheet.Cells[4, 2].Value = int.Parse(s.Substring(s.IndexOf(" ") + 1)) - 1;

			DestinationSheet.Cells[3, 3].Value = htMonth[s1.Substring(4, 2)];
			DestinationSheet.Cells[4, 3].Value = s1.Substring(0, 4);

			DestinationSheet.Cells[3, 4].Value = htMonth[TimeIn.ToString().Substring(4, 2)];
			DestinationSheet.Cells[4, 4].Value = s.Substring(s.IndexOf(" ") + 1);

			//Row 8
			GenerateCell(SourceSheet, DestinationSheet, 7, 8, 1000, 1, 3, 0, 1);

			//Row 9
			GenerateCell(SourceSheet, DestinationSheet, 8, 9, 1000, 1, 3, 0, 1);

			//Row 10
			GenerateCell(SourceSheet, DestinationSheet, 9, 10, 1000000, 1, 3, 0, 1);

			//Row 11
			GenerateCell(SourceSheet, DestinationSheet, 10, 11, 1, 1, 3, 2, 1);

			//Row 12
			GenerateCell(SourceSheet, DestinationSheet, 11, 12, 1000000, 1, 3, 0, 1);

			if (!summer)
			{
				//Row 15
				GenerateCell(SourceSheet, DestinationSheet, 14, 15, 1000, 1, 3, 0, 1);

				//Row 16
				for (int j = 1; j <= 3; j++)
				{
					row = 15;
					s = SourceSheet.Cells[row, j * 2].Value.ToString();
					if (s != "--")
						d1 = Math.Round(double.Parse(s) / 1000, 0);
					else
						d1 = 0.0;
					row = 16;
					s = SourceSheet.Cells[row, j * 2].Value.ToString();
					if (s != "--")
						d2 = Math.Round(double.Parse(s) / 1000, 0);
					else
						d2 = 0.0;
					d1 = d1 + d2;
					if (d1 != 0.0)
						DestinationSheet.Cells[16, j + 1].Value = d1;
					else
						DestinationSheet.Cells[16, j + 1].Value = "--";
				}

				//Row 17
				GenerateCell(SourceSheet, DestinationSheet, 17, 17, 1000000, 1, 3, 1, 1);

				//Row 18
				GenerateCell(SourceSheet, DestinationSheet, 18, 18, 0.01, 1, 3, 2, 1);

				//Row 19
				GenerateCell(SourceSheet, DestinationSheet, 19, 19, 0.01, 1, 3, 2, 1);

				//Row 20
				GenerateCell(SourceSheet, DestinationSheet, 20, 20, 1000000, 1, 3, 0, 1);

				//Row 23
				row = 23;	
				for (int j = 1; j <= 3; j++)
				{
					s = SourceSheet.Cells[row, j * 2].Value.ToString();
					if (s != "--")
						d1 = Math.Round(double.Parse(s) / 1000, 0);
					else
						d1 = 0.0;
					if (d1 != 0.00)
						DestinationSheet.Cells[23, j + 1].Value = d1;
					else
						DestinationSheet.Cells[23, j + 1].Value = "--";
				}
				GenerateCell(SourceSheet, DestinationSheet, 23, 23, 1000, 1, 3, 0, 1);

				//Row 24
				GenerateCell(SourceSheet, DestinationSheet, 24, 24, 1000000, 1, 3, 1, 1);

				//Row 25
				for (int j = 1; j <= 3; j++)
				{
					row = 25;
					s = SourceSheet.Cells[row, j * 2].Value.ToString();
					if (s != "--")
						d1 = Math.Round(double.Parse(s) * 100, 2);
					else
						d1 = 0.0;
					row = 26;
					s = SourceSheet.Cells[row, j * 2].Value.ToString();
					if (s != "--")
						d2 = Math.Round(double.Parse(s) * 100, 2);
					else
						d2 = 0.0;
					d1 = d1 + d2;
					if (d1 != 0.0)
						DestinationSheet.Cells[25, j + 1].Value = d1;
					else
						DestinationSheet.Cells[25, j + 1].Value = "--";
				}

				//Row 26
				GenerateCell(SourceSheet, DestinationSheet, 27, 26, 1000000, 1, 3, 1, 1);

				//Row 29
				GenerateCell(SourceSheet, DestinationSheet, 30, 29, 1000000, 1, 3, 1, 1);

				//Row 30
				GenerateCell(SourceSheet, DestinationSheet, 31, 30, 1000000, 1, 3, 1, 1);

				//Row 31
				GenerateCell(SourceSheet, DestinationSheet, 32, 31, 1000000, 1, 3, 1, 1);

				//Row 32
				GenerateCell(SourceSheet, DestinationSheet, 33, 32, 1000000, 1, 3, 1, 1);

				//Row 33
				for (int j = 1; j <= 3; j++)
				{
					row = 34;
					s = SourceSheet.Cells[row, j * 2].Value.ToString();
					if (s != "--")
						d1 = Math.Round(double.Parse(s) * 100, 2);
					else
						d1 = 0.0;
					row = 35;
					s = SourceSheet.Cells[row, j * 2].Value.ToString();
					if (s != "--")
						d2 = Math.Round(double.Parse(s) * 100, 2);
					else
						d2 = 0.0;
					d1 = d1 + d2;
					if (d1 != 0.0)
						DestinationSheet.Cells[33, j + 1].Value = d1;
					else
						DestinationSheet.Cells[33, j + 1].Value = "--";
				}

				//Row 34
				GenerateCell(SourceSheet, DestinationSheet, 36, 34, 1000000, 1, 3, 1, 1);

				//Row 37
				GenerateCell(SourceSheet, DestinationSheet, 39, 37, 1000, 1, 3, 1, 1);

				//Row 38
				GenerateCell(SourceSheet, DestinationSheet, 40, 38, 1000000, 1, 3, 1, 1);

				//Row 39
				GenerateCell(SourceSheet, DestinationSheet, 41, 39, 1, 1, 3, 2, 1);

				//Row 40
				GenerateCell(SourceSheet, DestinationSheet, 42, 40, 1000000, 1, 3, 1, 1);

				//Row 43
				GenerateCell(SourceSheet, DestinationSheet, 53, 43, 1000000, 1, 3, 1, 1);

				//Row 44
				GenerateCell(SourceSheet, DestinationSheet, 54, 44, 1000000, 1, 3, 1, 1);

				//Row 45
				GenerateCell(SourceSheet, DestinationSheet, 55, 45, 1000000, 1, 3, 1, 1);

				//Set footnote
				s = DestinationSheet.Cells[46, 1].Value.ToString();
				s = s.Replace("DATE2", DestinationSheet.Cells[3, 3].Value.ToString() + " " + DestinationSheet.Cells[4, 3].Value.ToString());
				s = s.Replace("DATE1", DestinationSheet.Cells[3, 4].Value.ToString() + " " + DestinationSheet.Cells[4, 4].Value.ToString());
				DestinationSheet.Cells[46, 1].Value = s;
			}
			else	//summer
			{
				//Row 15
				GenerateCell(SourceSheet, DestinationSheet, 14, 15, 1000000, 1, 3, 1, 1);

				//Row 16
				GenerateCell(SourceSheet, DestinationSheet, 15, 16, 1000000, 1, 3, 1, 1);

				//Row 17
				GenerateCell(SourceSheet, DestinationSheet, 16, 17, 1000000, 1, 3, 1, 1);
				
				//Row 18
				GenerateCell(SourceSheet, DestinationSheet, 17, 18, 1000000, 1, 3, 1, 1);

				//Row 19
				for (int j = 1; j <= 3; j++)
				{
					row = 18;
					s = SourceSheet.Cells[row, j * 2].Value.ToString();
					if (s != "--")
						d1 = Math.Round(double.Parse(s) * 100, 2);
					else
						d1 = 0.0;
					row = 19;
					s = SourceSheet.Cells[row, j * 2].Value.ToString();
					if (s != "--")
						d2 = Math.Round(double.Parse(s) * 100, 2);
					else
						d2 = 0.0;
					d1 = d1 + d2;
					if (d1 != 0.0)
						DestinationSheet.Cells[19, j + 1].Value = d1.ToString();
					else
						DestinationSheet.Cells[19, j + 1].Value = "--";
				}

				//Row 20
				GenerateCell(SourceSheet, DestinationSheet, 20, 20, 1000000, 1, 3, 1, 1);

				//Row 23
				GenerateCell(SourceSheet, DestinationSheet, 23, 23, 1000000, 1, 3, 0, 1);

				//Row 24
				GenerateCell(SourceSheet, DestinationSheet, 24, 24, 1000000, 1, 3, 0, 1);

				//Row 27
				GenerateCell(SourceSheet, DestinationSheet, 27, 27, 1000, 1, 3, 0, 1);

				//Row 28
				GenerateCell(SourceSheet, DestinationSheet, 28, 28, 1000000, 1, 3, 0, 1);

				//Row 29
				GenerateCell(SourceSheet, DestinationSheet, 29, 29, 1, 1, 3, 2, 1);
				
				//Row 30
				GenerateCell(SourceSheet, DestinationSheet, 30, 30, 1000000, 1, 3, 0, 1);
				
				//Row 33
				GenerateCell(SourceSheet, DestinationSheet, 41, 33, 1000000, 1, 3, 0, 1);

				//Row 34
				GenerateCell(SourceSheet, DestinationSheet, 42, 34, 1000000, 1, 3, 0, 1);				

				//Row 35
				GenerateCell(SourceSheet, DestinationSheet, 43, 35, 1000000, 1, 3, 0, 1);
				
				//Set footnote
				s = DestinationSheet.Cells[36, 1].Value.ToString();
				s = s.Replace("DATE2", DestinationSheet.Cells[3, 3].Value.ToString() + " " + DestinationSheet.Cells[4, 3].Value.ToString());
				s = s.Replace("DATE1", DestinationSheet.Cells[3, 4].Value.ToString() + " " + DestinationSheet.Cells[4, 4].Value.ToString());
				DestinationSheet.Cells[36, 1].Value = s;
			}
		}

		//Generate Third Report
		private void GenerateThirdReport(SAWorksheet SourceSheet, SAWorksheet DestinationSheet)
		{
			string s = "";
           
           DestinationSheet.Cells[6,1].Value = SourceSheet.Cells[6,1].Value;
           

			for (int i = 6; i <= 35; i++)
				for (int j = 2; j <= 12; j++)
				{
					try
					{
						s = SourceSheet.Cells[i, j].Value.ToString();
					}
					catch //(Exception e)
					{
						s = "";
					}
                    DestinationSheet.Cells[i, j].Value = s;
                    if (!s.Equals("")&&!s.Equals("--"))
                        DestinationSheet.Cells[i, j].Value = Convert.ToDecimal(s);
				}

            int displayTimeNumber;
            displayTimeNumber=Convert.ToInt32(TimeIn.ToString().Substring(4,2));
            	
            if(displayTimeNumber<=9) 
            {
                displayTimeNumber = displayTimeNumber + 3;
            }
            else 
            {
                displayTimeNumber = displayTimeNumber - 9;
            }
            DestinationSheet.Cells[20, 1].Value = "Total " + displayTimeNumber.ToString() + " Months";
			s = DestinationSheet.Cells[2, 1].Value.ToString();
			s = htMonth[TimeIn.ToString().Substring(4, 2)] + " " + TimeIn.ToString().Substring(0, 4) + " " + s;
			DestinationSheet.Cells[2, 1].Value = s;
		}

		//Generate a cell for destination worksheet
		private void GenerateCell(SAWorksheet SourceSheet, SAWorksheet DestinationSheet, int row, int showrow, double precision, int start, int end, int round, int offset)
		{
			string s = "";
			double d = 0.0;

			for (int j = start; j <= end; j++)
			{
				try
				{
					if (offset == 2)
					{
						s = SourceSheet.Cells[row, j * offset].Value.ToString();
						d = Math.Round(double.Parse(s) / precision, round);
					}
					else if (offset == 1)
					{
						s = SourceSheet.Cells[row, j * 2].Value.ToString();
						d = Math.Round(double.Parse(s) / precision, round);
					}
				}
				catch //(Exception e)
				{
					d = 0.0;
				}
				finally
				{
					if (offset == 2)
						DestinationSheet.Cells[showrow, j].Value = d;
					else if (offset == 1)
						DestinationSheet.Cells[showrow, j + 1].Value = d;
				}
			}

		}

		//SF3 report Row finder
		private int GetSF3RowByTitle(SAWorksheet SF3Sheet, string Title)
		{
			int retval = 0, row = 6;
			bool loop = true;
			string s = "";

			while (loop && (s != "Grand Total ($)"))
			{
				try
				{
					s = SF3Sheet.Cells[row, 1].Value.ToString().Trim();
					if (s.StartsWith(Title))
					{
						retval = row;
						loop = false;
					}

					if (SF3Sheet.Cells[row, 1].Value.ToString().StartsWith("Grand Total ($)"))
						loop = false;
				}
				catch //(Exception e)
				{	
					s = "";
				}

				row++;
			}

			return retval;
		}

		protected override void formatElementCol(int elementIndex, string formatString) 
		{
			formatWholePage( 13, xlApp.Worksheets[1], formatString);
		}
	}
}