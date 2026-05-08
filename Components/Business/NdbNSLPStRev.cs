using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Diagnostics;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;


namespace Ndb8.Business {

	#region Class NdbNSLPStRev Summary
	/// <summary>
	/// Summary description CER 1528
	/// Requirement  : Automate the NDB report for NSLP State Revenue Matching Requirements
	/// Modified By  : Xiuping
	/// Modified Date: 02/24/2009
	/// Description  : Automate the NDB report for NSLP State Revenue Matching Requirements
	/// </summary>
	#endregion	

	public class NdbNSLPStRev : NdbReport 
	{
		string ReportTitle = "NSLP State Revenue Matching Requirements, SY "; 
        string SelectedYear = "";
        int CurrentRow = 6, CurrentColumn = 5;

		public NdbNSLPStRev() 
		{
			this.ReportName = "NSLPStRev";
		}

		public override SAExcelApplication GenerateWorkBook() {

			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
            SelectedYear = timeStr;
            string strSQL = "";

			ReportTitle = ReportTitle + timeStr + " - SY " + Convert.ToString(Convert.ToInt32(timeStr) + 2);

            xlApp = new SAExcelApplication();
            xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/NSLPStRev.xlsx", false);

            //retrieve data
            string cn = NdbConfiguration.ConnectionString;

            strSQL = @"
                        Select FiscalYear, TRegion.Name As RegionName, TRegion.RegionId, TState.Name As StateName, StateId, CellValue,
                        (Select RequiredMatchAmount From TStateRevenueMatch Where SchoolYear = " + (Convert.ToInt16(timeStr) - 2) + 
                        @"And StateId = TState.StateId) As NextYearAmount,
                        (Select RequiredMatchAmount From TStateRevenueMatch Where SchoolYear = " + (Convert.ToInt16(timeStr) - 1) + 
                        @"And StateId = TState.StateId) As NextNextYearAmount,   
                        (Select Round(RevenueFactor, 6) From TStateRevenueMatch Where StateId = TState.StateId And SchoolYear = " +
                        (Convert.ToInt16(timeStr) - 3) + @") As CurrentFactor,
                        (Select Round(RevenueFactor, 6) From TStateRevenueMatch Where StateId = TState.StateId And SchoolYear = " +
                        (Convert.ToInt16(timeStr) - 2) + @") As NextYearFactor,
                        (Select Round(RevenueFactor, 6) From TStateRevenueMatch Where StateId = TState.StateId And SchoolYear = " +
                        (Convert.ToInt16(timeStr) - 1) + @") As NextNextYearFactor
                        From TRegion, TState, TControlValue
                        Where TRegion.RegionId = TState.RegionId And TState.StateId = Convert(int, left(TControlValue.AgencyId, 2))
                        And Fiscalyear = " + timeStr + @" Order By TRegion.RegionId, TState.Name
                      ";
            
            DataSet ds = SqlAccess.ExecuteDataset(cn, CommandType.Text, strSQL);

            ShowStateData(ds);

            return xlApp;
		}

        protected void ShowStateData(DataSet ds)
        {
            //set report Title
            SAWorksheet sheet = xlApp.Worksheets[1];

			sheet.Cells[1, 1].Value = ReportTitle;

            sheet.Cells[3, 5].Value = "SY " + SelectedYear + " Factor";
            sheet.Cells[3, 6].Value = "SY " + SelectedYear + " Required Match";
            sheet.Cells[3, 7].Value = "SY " + Convert.ToString((Convert.ToInt16(SelectedYear) + 1)) + " Factor";
            sheet.Cells[3, 8].Value = "SY " + Convert.ToString((Convert.ToInt16(SelectedYear) + 1)) + " Required Match";
            sheet.Cells[3, 9].Value = "SY " + Convert.ToString((Convert.ToInt16(SelectedYear) + 2)) + " Factor";
            sheet.Cells[3,10].Value = "SY " + Convert.ToString((Convert.ToInt16(SelectedYear) + 2)) + " Required Match";

            //fill out cells with data
            foreach (DataRow row in ds.Tables[0].Rows)
            {
                if (sheet.Cells[CurrentRow, 1].Value.ToString()=="" )
                    CurrentRow += 2;

                sheet.Cells[CurrentRow, CurrentColumn].Value = row["CurrentFactor"];
                sheet.Cells[CurrentRow, CurrentColumn + 1 ].Value = row["CellValue"];
                sheet.Cells[CurrentRow, CurrentColumn + 2].Value = row["NextYearFactor"];
                sheet.Cells[CurrentRow, CurrentColumn + 3].Value = row["NextYearAmount"];
                sheet.Cells[CurrentRow, CurrentColumn + 4].Value = row["NextNextYearFactor"];
                sheet.Cells[CurrentRow++, CurrentColumn + 5].Value = row["NextNextYearAmount"];
            }

            //set date
            sheet.Cells[75, 1].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
        }

		protected override void GetTimeList() 
		{
		}

		protected override void GetLocationList() 
        {
		}
	}
}