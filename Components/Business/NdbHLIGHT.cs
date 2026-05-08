/* Hightlights Report
 * JB - 07-07-2008
 * */
using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

using System.Web.UI.WebControls;

namespace Ndb8.Business 
{

	public class NdbHLIGHT : SCReport 
	{
		int DataColumnNumber = 6;
		string timeList;
		protected string[] timeArray;
		protected string[] timeArray2;
		string timeforquarter;
		string byear;
		string eyear;

		private new void init()
		{
			LocationIn = "0";
			//base.init();
			reportName = ReportName;
			string timeStr;
			string timeStr2;
			string datenow = System.DateTime.Today.Date.ToString("yyyyMMdd");
			int mn = Convert.ToInt32(datenow.Substring(4,4));
			if(400< mn && mn<630)
			{
				timeStr = datenow.Substring(0,4)+ "Q2";
				timeStr2 = datenow.Substring(0,4)+ "Q1-2";
				timeforquarter = " through the 2nd Quarter";
				eyear = datenow.Substring(0,4);
			}
			else if(630< mn && mn<930)
			{
				timeStr = datenow.Substring(0,4)+ "Q3";
				timeStr2 = datenow.Substring(0,4)+ "Q1-3";
				timeforquarter = " through the 3nd Quarter";
				eyear = datenow.Substring(0,4);
			}
			else if(930< mn && mn<1231||mn < 131)
			{
				timeStr = datenow.Substring(0,4);
				timeStr2 = timeStr;
				timeforquarter = "";
				eyear = datenow.Substring(0,4);
			}
			else
			{
				timeStr = (Convert.ToInt32(datenow.Substring(0,4))).ToString()+ "Q1";
				eyear = (Convert.ToInt32(datenow.Substring(0,4))).ToString();
				timeStr2 = timeStr;
				timeforquarter = " in the 1st Quarter";
			}
			byear = (Convert.ToInt32(eyear)-5).ToString();
			reportLocationId = LocationIn.Replace(",","");
			
			reportLocationName = Ndb8.Business.KDReport.getLocationName(reportLocationId);
			
			string reportHeader = timeStr;
			string reportHeader2 = timeStr2;
			int reportYear = Convert.ToInt32(reportHeader.Substring(0,4));

			timeArray = new string[DataColumnNumber];
			timeArray2 = new string[DataColumnNumber];
			timeList = "";
			for(int i=0;i<DataColumnNumber;i++)
			{
				timeArray[i] = reportHeader.Replace(reportYear.ToString(), (reportYear-5+i).ToString());
				timeArray2[i] = reportHeader2.Replace(reportYear.ToString(), (reportYear-5+i).ToString());
				timeList += timeArray[i] + "," ;
			}

			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
			
		}
		
		public NdbHLIGHT() 
		{
			this.ReportName = "HLIGHT";
			
		}

		private string GetReportData(string ElementList)
		{
			
			NdbQuery ndbQuery = new NdbQuery("Public", ElementList, timeList, this.LocationIn);
			StringBuilder sql = new StringBuilder( ndbQuery.GenerateSqlAccumulate() + @"

				SELECT ISNULL(A.NAME, ISNULL(ST.NAME,ISNULL(R.NAME, 'US'))) NAME, N.Id 
					$SELECTCOLUMN$
				FROM @MeasureTime M 
						RIGHT JOIN FSplitLocation('$LOCATIONSTRING$') N ON M.LocationId = N.LocationId
						LEFT OUTER JOIN TAGENCY A ON CAST(N.LOCATIONID AS VARCHAR(10)) = CAST(A.AGENCYID AS VARCHAR(10))
						LEFT OUTER JOIN TSTATE ST ON CAST(N.LOCATIONID AS VARCHAR(10)) = CAST(ST.STATEID AS VARCHAR(10))
						LEFT OUTER JOIN TREGION R ON CAST(N.LOCATIONID AS VARCHAR(10)) = CAST(R.REGIONID AS VARCHAR(10))
				GROUP BY M.ELEMENTID, N.Id, A.NAME, ST.NAME, R.NAME
				ORDER BY N.Id
			");

			sql.Replace("$LOCATIONSTRING$", this.LocationIn);
			sql.Replace("$SELECTCOLUMN$", GetSelectString());
			
			return sql.ToString();
		}

		private string GetSelectString()
		{
			string s= "";
			for(int i=0;i<DataColumnNumber;i++)
			{
				s += ", CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN TimeId = '" + timeArray[i] +"' THEN CellValue  ELSE NULL END)) IS NULL THEN '--' ";
				s += "  ELSE CONVERT(varchar(100),SUM(CASE WHEN TimeId = '" + timeArray[i] +"' THEN CellValue  ELSE NULL END)) END [C" + timeArray[i]+"]";
				s += ", CASE WHEN SUM(CASE WHEN (TimeId = '"+timeArray[i]+"') THEN IsUserEstimate ELSE NULL END) > 0 THEN 'b' ";
				s +=	 " WHEN SUM(CASE WHEN (TimeId = '"+timeArray[i]+"') THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE NULL END [E"+timeArray[i]+"]";
			}

			return s;
		}



		public override SAExcelApplication GenerateWorkBook() 
		{
			init();
			object[,] header = new Object[1,DataColumnNumber];
			for(int i=0;i<DataColumnNumber;i++)
				header[0,i] = (timeArray[i].Length ==4)? "FY "+timeArray[i]:timeArray2[i];
			object[,] header2 = new Object[1,DataColumnNumber];
			for(int i=0;i<DataColumnNumber;i++)
				header2[0,i] = "FY "+timeArray[i].Substring(0,4);

			DataSet dataSR1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetReportData("30706"));
			DataSet dataSR2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetReportData("1717"));
			DataSet dataSR3 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetReportData("1740"));
			DataSet dataSR4 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetReportData("1713"));
			DataSet dataSR5 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetReportData("1743"));
			DataSet dataSR6 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetReportData("1014"));
			DataSet dataSR7 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetReportData("1074"));
			DataSet dataSR8 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetReportData("5710"));
			DataSet dataSR9 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetReportData("48755"));
			reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/HLIGHT.xlsx";
			xlw.Open(reportTemplatePath);

			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			xlw.set_DataSource("header", 65000, header);
			xlw.set_DataSource("header2", 65000, header2);
			xlw.set_DataSource("dataSR1", 65000, dataSR1);
			xlw.set_DataSource("dataSR2", 65000, dataSR2);
			xlw.set_DataSource("dataSR3", 65000, dataSR3);
			xlw.set_DataSource("dataSR4", 65000, dataSR4);
			xlw.set_DataSource("dataSR5", 65000, dataSR5);
			xlw.set_DataSource("dataSR6", 65000, dataSR6);
			xlw.set_DataSource("dataSR7", 65000, dataSR7);
			xlw.set_DataSource("dataSR8", 65000, dataSR8);
			xlw.set_DataSource("dataSR9", 65000, dataSR9);
			//xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);

			//SetFooter();
			//SoftArtisans.ExcelWriter.SACells cells = xlApp.Worksheets[tabIndex].Cells;

			xlApp.Worksheets["SNAP"].Cells[3,1].Value = getElementDescription("30706");
			xlApp.Worksheets["NSLP"].Cells[3,1].Value = getElementDescription("1014");
			xlApp.Worksheets["SBP"].Cells[3,1].Value = getElementDescription("1074");
			xlApp.Worksheets["CACFP"].Cells[3,1].Value = getElementDescription("5710");
			xlApp.Worksheets["WIC"].Cells[3,1].Value = getElementDescription("48755");
			
			//FSP Chart
			//IChart Chart = xlApp.Worksheets["SNAP"].Charts.Add(ASXChartType.saxlsColumnChart,3, 10, 0, 29, 7);
            Anchor anch = xlApp.Worksheets["SNAP"].worksheet.CreateAnchor(9, 0, 10, 10);
            Chart chrt = xlApp.Worksheets["SNAP"].worksheet.Charts.CreateChart(ChartType.Column.Clustered3D, anch);
            //Chart.ChartArea.X = 100;
            //Chart.ShowLegend = 0;
            //Chart.AutoScale = 0;
            //chrt.ChartArea.X = 100;
            Legend lgnd = chrt.Legend;
            lgnd.Visible = true;
            lgnd.Location = Legend.LegendLocation.Bottom;
            chrt.Title.Text = "Average SNAP Participation" + timeforquarter + ", FY" + byear + "-" + "FY"+ eyear;
            chrt.Title.Font.Bold = true;
            SoftArtisans.OfficeWriter.ExcelWriter.Style stylb = xlApp.Worksheets["SNAP"].worksheet.Workbook.CreateStyle();
            SoftArtisans.OfficeWriter.ExcelWriter.Font TitleFont = stylb.Font;
            TitleFont.Name = "Arial";
            TitleFont.Bold = true;
            TitleFont.Size = 10;
            //SAFont TitleFont = xlApp.CreateFont();
            //TitleFont.Name = "Arial";
            //TitleFont.Bold = 1;
            //TitleFont.Size = 10;
            ////--- Set the title font for the chart
            //Chart.Title.TextFont = TitleFont;
            chrt.Title.Font = TitleFont;

            //Chart.CategoryAxis.Title.Text = "Fiscal Year";
            chrt.CategoryAxis.Title.Text = "Fiscal Year";
            //Chart.ValueAxis.Title.Text = "Persons";
            chrt.ValueAxis.Title.Text = "Persons";
            //Chart.ValueAxis.Title.TextRotationAngle = 90;
            chrt.ValueAxis.Title.TextRotationAngle = 90;

            //SAFont AxisTitleFont = xlApp.CreateFont();
            //AxisTitleFont.Name = "Arial";
            //AxisTitleFont.Bold = 1;
            //AxisTitleFont.Size = 9;
            //Chart.CategoryAxis.Title.TextFont = AxisTitleFont;
            //Chart.ValueAxis.Title.TextFont = AxisTitleFont;
            SoftArtisans.OfficeWriter.ExcelWriter.Style styl = xlApp.Worksheets["SNAP"].worksheet.Workbook.CreateStyle();
            SoftArtisans.OfficeWriter.ExcelWriter.Font AxisTitleFont = styl.Font;
            AxisTitleFont.Name = "Arial";
            AxisTitleFont.Bold = true;
            AxisTitleFont.Size = 9;
            chrt.CategoryAxis.Title.Font = AxisTitleFont;
            chrt.ValueAxis.Title.Font = AxisTitleFont;

            //Chart.SeriesCollection.Add("B5:G5", null, 0);
            //Chart.SeriesCollection.CategoryData = "B4:G4";
            //SAFont AxisFont = xlApp.CreateFont();
            //AxisFont.Name = "Arial";
            //AxisFont.Size = 9;
            //Chart.CategoryAxis.LabelFont = AxisFont;
            //Chart.ValueAxis.LabelFont = AxisFont;
            SeriesCollection sc = chrt.SeriesCollection;
            sc.CategoryData = "B4:G4";
            Series s = sc.CreateSeries("B5:G5");
            s.ShowLegendEntry = false;
            SoftArtisans.OfficeWriter.ExcelWriter.Style stylc = xlApp.Worksheets["SNAP"].worksheet.Workbook.CreateStyle();
            SoftArtisans.OfficeWriter.ExcelWriter.Font AxisFont = stylc.Font;
            AxisFont.Name = "Arial";
            AxisFont.Bold = false;
            AxisFont.Size = 9;
            chrt.CategoryAxis.LabelFont = AxisFont;
            chrt.ValueAxis.LabelFont = AxisFont;
            
            //SC Chart
            //IChart Chart2 = xlApp.Worksheets["SC"].Charts.Add(ASXChartType.saxlsLineChart,3, 10, 0, 29, 7);
            Anchor SCanch = xlApp.Worksheets["SC"].worksheet.CreateAnchor(9, 0, 10, 10);
            Chart SCchrt = xlApp.Worksheets["SC"].worksheet.Charts.CreateChart(ChartType.Line.StandardLine, SCanch);
            //Chart2.ChartArea.X = 100;
            ////Chart.ShowLegend = 0;
            //Chart2.AutoScale = 0;

            //Chart2.Title.Text = "Enrollments in NSLP and SBP, FY" + byear + "-" + "FY"+ eyear;
            //Chart2.Title.TextFont = TitleFont;
            SCchrt.Title.Text = "Enrollments in NSLP and SBP, FY" + byear + "-" + "FY"+ eyear;
            SCchrt.Title.Font = TitleFont;
			
            //Chart2.CategoryAxis.Title.Text = "Fiscal Year";
            //Chart2.ValueAxis.Title.Text = "Number of Students";
            //Chart2.ValueAxis.Title.TextRotationAngle = 90;
            //Chart2.CategoryAxis.Title.TextFont = AxisTitleFont;
            //Chart2.ValueAxis.Title.TextFont = AxisTitleFont;
            SCchrt.CategoryAxis.Title.Text = "Fiscal Year";
            SCchrt.ValueAxis.Title.Text = "Number of Students";
            SCchrt.ValueAxis.Title.TextRotationAngle = 90;
            SCchrt.CategoryAxis.Title.Font = AxisTitleFont;
            SCchrt.ValueAxis.Title.Font = AxisTitleFont;
			
            //Chart2.SeriesCollection.Add("SC!B5:G6", null, 0);
            ////Chart2.SeriesCollection.Add("SC!B6:G6", null, 0);
            //Chart2.SeriesCollection[1].Name = "NSLP";
            //Chart2.SeriesCollection[2].Name= "SBP";
            SeriesCollection SCsc = SCchrt.SeriesCollection;
            SCsc.CategoryData = "B4:G4";
            Series SCs1 = SCsc.CreateSeries("B5:G5");
            Series SCs2 = SCsc.CreateSeries("B6:G6");
            SCchrt.CategoryAxis.LabelFont = AxisFont;
            SCchrt.ValueAxis.LabelFont = AxisFont;
            SCs1.Name = "NSLP";
            SCs2.Name = "SBP";
			
            //Chart2.SeriesCollection.CategoryData = "SC!B4:G4";
            //Chart2.CategoryAxis.LabelFont = AxisFont;
            //Chart2.ValueAxis.LabelFont = AxisFont;

            //Chart2.ValueAxis.MinValue = 35000000;
            SCchrt.ValueAxis.MinValue = 35000000;

            //IChart Chart3 = xlApp.Worksheets["PAR"].Charts.Add(ASXChartType.saxlsColumnChart, 3, 10, 0, 29, 7);
            //Chart3.ChartArea.X = 100;
            ////Chart3.ShowLegend = 0;
            //Chart3.AutoScale = 0;
            Anchor anch3 = xlApp.Worksheets["PAR"].worksheet.CreateAnchor(9, 0, 10, 10);
            Chart chrt3 = xlApp.Worksheets["PAR"].worksheet.Charts.CreateChart(ChartType.Column.Clustered3D, anch3);

            //Chart3.Title.Text = "Participation in NSLP and SBP" + timeforquarter + ", FY" + byear + "-" + "FY"+ eyear;
            //Chart3.Title.TextFont = TitleFont;
            chrt3.Title.Text = "Participation in NSLP and SBP" + timeforquarter + ", FY" + byear + "-" + "FY" + eyear;
            chrt3.Title.Font = TitleFont;
			
            //Chart3.CategoryAxis.Title.Text = "Fiscal Year";
            //Chart3.ValueAxis.Title.Text = "Number of Students";
            //Chart3.ValueAxis.Title.TextRotationAngle = 90;
            //Chart3.CategoryAxis.Title.TextFont = AxisTitleFont;
            //Chart3.ValueAxis.Title.TextFont = AxisTitleFont;
            chrt3.CategoryAxis.Title.Text = "Fiscal Year";
            chrt3.ValueAxis.Title.Text = "Number of Students";
            chrt3.ValueAxis.Title.TextRotationAngle = 90;
            chrt3.CategoryAxis.Title.Font = AxisTitleFont;
            chrt3.ValueAxis.Title.Font = AxisTitleFont;
            chrt3.CategoryAxis.LabelFont = AxisFont;
            chrt3.ValueAxis.LabelFont = AxisFont;
            //Chart3.SeriesCollection.Add("PAR!B5:G6", null, 0);
				
            //Chart3.SeriesCollection.CategoryData = "PAR!B4:G4";
            //Chart3.SeriesCollection[1].Name = "US-NSLP";
            //Chart3.SeriesCollection[2].Name= "US-SBP";
            //Chart3.CategoryAxis.LabelFont = AxisFont;
            //Chart3.ValueAxis.LabelFont = AxisFont;
            SeriesCollection sc3 = chrt3.SeriesCollection;
            sc3.CategoryData = "B4:G4";
            sc3.CreateSeries("B5:G5");
            sc3.CreateSeries("B6:G6");
            chrt3.CategoryAxis.LabelFont = AxisFont;
            chrt3.ValueAxis.LabelFont = AxisFont;
            chrt3.SeriesCollection[0].Name = "US-NSLP";
            chrt3.SeriesCollection[1].Name = "US-SBP";

            ////NSLP Chart
            //IChart Chart4 = xlApp.Worksheets["NSLP"].Charts.Add(ASXChartType.saxlsColumnChart, 3, 10, 0, 29, 7);
            //Chart4.ChartArea.X = 100;
            //Chart4.ShowLegend = 0;
            //Chart4.AutoScale = 0;
            Anchor anch4 = xlApp.Worksheets["NSLP"].worksheet.CreateAnchor(9, 0, 10, 10);
            Chart chrt4 = xlApp.Worksheets["NSLP"].worksheet.Charts.CreateChart(ChartType.Column.Clustered3D, anch4);

            //Chart4.Title.Text = "Total Lunches Served in NSLP" + timeforquarter + ", FY" + byear + "-" + "FY"+ eyear;
            //Chart4.Title.TextFont = TitleFont;
            chrt4.Title.Text = "Total Lunches Served in NSLP" + timeforquarter + ", FY" + byear + "-" + "FY" + eyear;
            chrt4.Title.Font = TitleFont;
           
            //Chart4.CategoryAxis.Title.Text = "Fiscal Year";
            //Chart4.ValueAxis.Title.Text = "Number of Lunches";
            //Chart4.ValueAxis.Title.TextRotationAngle = 90;
            //Chart4.CategoryAxis.Title.TextFont = AxisTitleFont;
            //Chart4.ValueAxis.Title.TextFont = AxisTitleFont;
            chrt4.CategoryAxis.Title.Text = "Fiscal Year";
            chrt4.ValueAxis.Title.Text = "Number of Lunches";
            chrt4.ValueAxis.Title.TextRotationAngle = 90;
            chrt4.CategoryAxis.Title.Font = AxisTitleFont;
            chrt4.ValueAxis.Title.Font = AxisTitleFont;
			
            //Chart4.SeriesCollection.Add("NSLP!B5:G6", null, 0);
				
            //Chart4.SeriesCollection.CategoryData = "NSLP!B4:G4";
			
            //Chart4.CategoryAxis.LabelFont = AxisFont;
            //Chart4.ValueAxis.LabelFont = AxisFont;
            SeriesCollection sc4 = chrt4.SeriesCollection;
            sc4.CategoryData = "B4:G4";
            sc4.CreateSeries("B5:G5");
           
            chrt4.CategoryAxis.LabelFont = AxisFont;
            chrt4.ValueAxis.LabelFont = AxisFont;
            chrt4.SeriesCollection[0].ShowLegendEntry = false;
            
            ////SBP Chart
            //IChart Chart5 = xlApp.Worksheets["SBP"].Charts.Add(ASXChartType.saxlsColumnChart, 3, 10, 0, 29, 7);
            //Chart5.ChartArea.X = 100;
            //Chart5.ShowLegend = 0;
            //Chart5.AutoScale = 0;
            Anchor anch5 = xlApp.Worksheets["SBP"].worksheet.CreateAnchor(9, 0, 10, 10);
            Chart chrt5 = xlApp.Worksheets["SBP"].worksheet.Charts.CreateChart(ChartType.Column.Clustered3D, anch5);

            //Chart5.Title.Text = "Total Breakfasts Served in SBP" + timeforquarter + ", FY" + byear + "-" + "FY"+ eyear;
            //Chart5.Title.TextFont = TitleFont;
            chrt5.Title.Text = "Total Breakfasts Served in SBP" + timeforquarter + ", FY" + byear + "-" + "FY" + eyear;
            chrt5.Title.Font = TitleFont;
			
            //Chart5.CategoryAxis.Title.Text = "Fiscal Year";
            //Chart5.ValueAxis.Title.Text = "Number of Breakfasts";
            //Chart5.ValueAxis.Title.TextRotationAngle = 90;
            //Chart5.CategoryAxis.Title.TextFont = AxisTitleFont;
            //Chart5.ValueAxis.Title.TextFont = AxisTitleFont;
            chrt5.CategoryAxis.Title.Text = "Fiscal Year";
            chrt5.ValueAxis.Title.Text = "Number of Breakfasts";
            chrt5.ValueAxis.Title.TextRotationAngle = 90;
            chrt5.CategoryAxis.Title.Font = AxisTitleFont;
            chrt5.ValueAxis.Title.Font = AxisTitleFont;
			
            //Chart5.SeriesCollection.Add("SBP!B5:G6", null, 0);
				
            //Chart5.SeriesCollection.CategoryData = "SBP!B4:G4";
			
            //Chart5.CategoryAxis.LabelFont = AxisFont;
            //Chart5.ValueAxis.LabelFont = AxisFont;
            SeriesCollection sc5 = chrt5.SeriesCollection;
            sc5.CategoryData = "B4:G4";
            sc5.CreateSeries("B5:G5");

            chrt5.CategoryAxis.LabelFont = AxisFont;
            chrt5.ValueAxis.LabelFont = AxisFont;
            chrt5.SeriesCollection[0].ShowLegendEntry = false;


            ////CACFP Chart
            //IChart Chart6 = xlApp.Worksheets["CACFP"].Charts.Add(ASXChartType.saxlsColumnChart, 3, 10, 0, 29, 7);
            //Chart6.ChartArea.X = 100;
            //Chart6.ShowLegend = 0;
            //Chart6.AutoScale = 0;
            Anchor anch6 = xlApp.Worksheets["CACFP"].worksheet.CreateAnchor(9, 0, 10, 10);
            Chart chrt6 = xlApp.Worksheets["CACFP"].worksheet.Charts.CreateChart(ChartType.Column.Clustered3D, anch6);

            //Chart6.Title.Text = "CACFP Adult Total Meals Served" + timeforquarter + ", FY" + byear + "-" + "FY"+ eyear;
            //Chart6.Title.TextFont = TitleFont;
            chrt6.Title.Text = "CACFP Adult Total Meals Served" + timeforquarter + ", FY" + byear + "-" + "FY" + eyear;
            chrt6.Title.Font = TitleFont;
			
            //Chart6.CategoryAxis.Title.Text = "Fiscal Year";
            //Chart6.ValueAxis.Title.Text = "Number of Meals";
            //Chart6.ValueAxis.Title.TextRotationAngle = 90;
            //Chart6.CategoryAxis.Title.TextFont = AxisTitleFont;
            //Chart6.ValueAxis.Title.TextFont = AxisTitleFont;
            chrt6.CategoryAxis.Title.Text = "Fiscal Year";
            chrt6.ValueAxis.Title.Text = "Number of Meals";
            chrt6.ValueAxis.Title.TextRotationAngle = 90;
            chrt6.CategoryAxis.Title.Font = AxisTitleFont;
            chrt6.ValueAxis.Title.Font = AxisTitleFont;
			
            //Chart6.SeriesCollection.Add("CACFP!B5:G6", null, 0);
				
            //Chart6.SeriesCollection.CategoryData = "CACFP!B4:G4";
			
            //Chart6.CategoryAxis.LabelFont = AxisFont;
            //Chart6.ValueAxis.LabelFont = AxisFont;
            SeriesCollection sc6 = chrt6.SeriesCollection;
            sc6.CategoryData = "B4:G4";
            sc6.CreateSeries("B5:G5");

            chrt6.CategoryAxis.LabelFont = AxisFont;
            chrt6.ValueAxis.LabelFont = AxisFont;
            chrt6.SeriesCollection[0].ShowLegendEntry = false;
			
            ////WIC Chart
            //IChart Chart7 = xlApp.Worksheets["WIC"].Charts.Add(ASXChartType.saxlsColumnChart, 3, 10, 0, 29, 7);
            //Chart7.ChartArea.X = 100;
            //Chart7.ShowLegend = 0;
            //Chart7.AutoScale = 0;
            Anchor anch7 = xlApp.Worksheets["WIC"].worksheet.CreateAnchor(9, 0, 10, 10);
            Chart chrt7 = xlApp.Worksheets["WIC"].worksheet.Charts.CreateChart(ChartType.Column.Clustered3D, anch7);

            //Chart7.Title.Text = "Average WIC Participation" + timeforquarter + ", FY" + byear + "-" + "FY"+ eyear;
            //Chart7.Title.TextFont = TitleFont;
            chrt7.Title.Text = "Average WIC Participation" + timeforquarter + ", FY" + byear + "-" + "FY" + eyear;
            chrt7.Title.Font = TitleFont;
			
            //Chart7.CategoryAxis.Title.Text = "Fiscal Year";
            //Chart7.ValueAxis.Title.Text = "Number of Participants";
            //Chart7.ValueAxis.Title.TextRotationAngle = 90;
            //Chart7.CategoryAxis.Title.TextFont = AxisTitleFont;
            //Chart7.ValueAxis.Title.TextFont = AxisTitleFont;
            chrt7.CategoryAxis.Title.Text = "Fiscal Year";
            chrt7.ValueAxis.Title.Text = "Number of Participants";
            chrt7.ValueAxis.Title.TextRotationAngle = 90;
            chrt7.CategoryAxis.Title.Font = AxisTitleFont;
            chrt7.ValueAxis.Title.Font = AxisTitleFont;
			
            //Chart7.SeriesCollection.Add("WIC!B5:G6", null, 0);
				
            //Chart7.SeriesCollection.CategoryData = "WIC!B4:G4";
			
            //Chart7.CategoryAxis.LabelFont = AxisFont;
            //Chart7.ValueAxis.LabelFont = AxisFont;
            SeriesCollection sc7 = chrt7.SeriesCollection;
            sc7.CategoryData = "B4:G4";
            sc7.CreateSeries("B5:G5");

            chrt7.CategoryAxis.LabelFont = AxisFont;
            chrt7.ValueAxis.LabelFont = AxisFont;
            chrt7.SeriesCollection[0].ShowLegendEntry = false;
				
			//formatDecimalElements();
			return xlApp;
		}


		protected override void formatElementCol(int elementIndex, string formatString) 
		{ 
			formatWholePage( 13, xlApp.Worksheets[1], formatString);
		}

		protected override void GetTimeList() 
		{
			
//			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
//			string reportHeader = timeStr;
//			int reportYear = Convert.ToInt32(reportHeader.Substring(0,4));
//
//			timeArray = new string[DataColumnNumber];
//			timeList = "";
//			for(int i=0;i<DataColumnNumber;i++)
//			{
//				timeArray[i] = reportHeader.Replace(reportYear.ToString(), (reportYear-5+i).ToString());
//				timeList += timeArray[i] + "," ;
//			}
//
//			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}

		protected override void GetLocationList() 
		{
//			//this.LocationList = "0";
//			string[] locationIn = this.LocationIn.Split(new Char[] {','});
//			this.LocationList = locationIn[0].ToString();
		}

//		

	}
}