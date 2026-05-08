using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Diagnostics;


namespace Ndb8.Business 
{

	public class NdbEBTOutFile: NdbReport 
	{
		protected string[] timeArray;
		private string sqlTime, sqlLocation, CYMonthStart, CYMonthEnd;
		new int FiscalYear;
		int reportYear,Cymonth,timeStrYear;
		SAWorksheet sheet;
				
		public NdbEBTOutFile() 
		{
			this.ReportName = "NdbEBTOutFile";
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			Debug.WriteLine(DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss"));
						
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));
         			
			if (timeStr.Length == 4)
			{
				string cutoff = lookup.GetReportCutOffTime("EBTOutFile", NdbConstant.DB_ANALYSIS).ToString();
				int cutoffYear = Convert.ToInt32(cutoff.Substring(0,4));
				int cutoffMonth = Convert.ToInt32(cutoff.Substring(4));
				int cutoffFY = cutoffYear;
				if (cutoffMonth >= 10) cutoffFY++;

				reportYear = timeStrYear;

				if (reportYear == cutoffFY)
				{
					/*
					 * If the report year is the current fiscal year,
					 * then run report up to the current cutoff month.
					 */
					CYMonthStart = (reportYear-1) + "10";
					CYMonthEnd = cutoff;
					FiscalYear = cutoffFY;
					DateTime dt = new DateTime(cutoffYear, cutoffMonth, 1);
				}
				else
				{
					/*
					 * If the report year is prior to the current fiscal year,
					 * then run report for all 12 months.
					 */
					FiscalYear = reportYear;
					CYMonthStart = (reportYear-1) + "10";
					CYMonthEnd = reportYear + "09";
					
				}
				

				/*FiscalYear = Convert.ToInt32(timeStr);
				CYMonthStart = (FiscalYear-1) + "10";
				//CYMonthEnd = Convert.ToString((FiscalYear*100) + DateTimeConversion.UTCConversion.ConvertUTCToEST().Month);
				if (FiscalYear == DateTimeConversion.UTCConversion.ConvertUTCToEST().Year)
				{
					if (DateTimeConversion.UTCConversion.ConvertUTCToEST().Month < 10)
						CYMonthEnd = Convert.ToString((FiscalYear*100) + DateTimeConversion.UTCConversion.ConvertUTCToEST().Month);
							else if (DateTimeConversion.UTCConversion.ConvertUTCToEST().Month == 10) CYMonthEnd = Convert.ToString((FiscalYear*100) + 09);//DateTimeConversion.UTCConversion.ConvertUTCToEST().Month);
					else if (DateTimeConversion.UTCConversion.ConvertUTCToEST().Month > 10) CYMonthEnd = Convert.ToString(((FiscalYear+1)*100) + DateTimeConversion.UTCConversion.ConvertUTCToEST().Month);
				}
				else CYMonthEnd = Convert.ToString(FiscalYear) + "09";*/
				sqlTime = "FISCALYEAR = " +  FiscalYear + " and " + "CYMONTH BETWEEN '" + CYMonthStart + "' AND '" + CYMonthEnd + "'";

			}
			else if (timeStr.Length == 6)
			{
				if ((Convert.ToInt32(timeStr.Substring(4,2))) > 9)
				{
					
					FiscalYear = Convert.ToInt32(timeStr.Substring(0,4)) + 1;
					Cymonth = Convert.ToInt32(timeStr);
					sqlTime = "FISCALYEAR = " +  FiscalYear + " and CYMONTH = " + Cymonth;
					
				}
				else
				{					
					FiscalYear = Convert.ToInt32(timeStr.Substring(0,4));
					Cymonth = Convert.ToInt32(timeStr);
					sqlTime = "FISCALYEAR = " +  FiscalYear + " and CYMONTH = " + Cymonth;
				}
								
			}

					
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/EBTOutFile.xlsx", false);

			
			//This is the location
			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			if (Convert.ToInt32(locationStr) > 0) 
			{		
				//State
				string StateId = locationStr;
				sqlLocation = " StateId = " + StateId;
				BindData(sqlTime, sqlLocation,FiscalYear,timeStr);
			} 
			
			if (Convert.ToInt32(locationStr) < 0) 
			{			
				//Region 
		        string RegionId = locationStr;
				sqlLocation = " Regionid = " + RegionId;
				BindData(sqlTime, sqlLocation, FiscalYear,timeStr);
			}
			   //US
			if (Convert.ToInt32(locationStr) == 0) 
            {
				sqlLocation = " Regionid in (-8,-7,-6,-5,-4,-3,-2)";
				BindData(sqlTime, sqlLocation,FiscalYear,timeStr);
			}
						
			return xlApp;
		}
		       
		private void BindData(string sqlTime, string sqlLocation, int FiscalYear, string timeStr)
		{
			//Sql,1st col - stateid, 2nd col - month and cellvalue - 46 line 8 element 32020:
			string sql46 = "Select New1.Shortname, New1.monthname, New1.cymonth,New2.regionid,New2.stateid," + 
				"Case when New2.Cellvalue is Null then 0 else New2.Cellvalue End Cellvalue46, " + 
                "New2.issystemestimate, New2.isuserestimate from " + 
"(Select T2.Shortname,T1.monthname,T1.cymonth,T2.regionid,T2.Stateid,T2.name,T1.fiscalmonth from " + 
"(select upper(left(datename(month,description),3)) monthname,fiscalmonth,cymonth from tcymonth " + 
"where " + sqlTime +  
") T1 " + 
"cross join " + 
"(SELECT Shortname,regionid,name,stateid FROM TSTATE WHERE " + sqlLocation + "  and stateid not in (3,43,75) " + 
") T2 " + 
") New1 " + 
"left join " + 
"(" + 
"Select sum(cellvalue) Cellvalue,cymonth,stateid,regionid,fiscalmonth,elementid,issystemestimate,isuserestimate " + 
"from $DB$.dbo.TMeasure032 " + 
"where elementid=32020 and programid = 'fsp.ebto1.eb' and " + sqlTime +  
" Group by cymonth,stateid,regionid,fiscalmonth,elementid,issystemestimate,isuserestimate " + 
") " + 
"New2 " + 
"on New1.cymonth=New2.cymonth and New1.stateid=New2.stateid and New1.regionid = New2.regionid and New1.fiscalmonth = New2.fiscalmonth " + 
"order by New1.regionid,New1.stateid,New1.cymonth";

			sql46 = sql46.Replace("$DB$",SqlAccess.SqlDB_Analysis);
					  
			//DataSet:
			DataSet data46 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql46);
            DataTable dtData46 = data46.Tables[0];

//Sql for retriving data for 388 latest data : second preceding if not preceding else current month
//if 30003 then 30003 else if 30002 then 30002 else 30001
 string sql388 = 
"Select New1.cymonth,New2.regionid,New2.stateid,case when New2.Cellvalue is Null then 0 else New2.Cellvalue End Cellvalue388 " + 
",New2.issystemestimate, New2.isuserestimate from " + 
"(" + 
"Select T2.Shortname,T1.monthname,T1.cymonth,T2.regionid,T2.Stateid,T2.name,T1.fiscalmonth from " + 
"(Select upper(left(datename(month,description),3)) monthname,fiscalmonth,cymonth from TCymonth " + 
"Where " + sqlTime + 
") T1 " + 
"Cross join " + 
"(SELECT Shortname,regionid,name,stateid FROM TSTATE WHERE " + sqlLocation + "  and stateid not in (3,43,75)" + 
") T2 " + 
") New1 left join " + 
"(" + 
"SELECT elementid,AgencyId,Regionid,stateid,Cymonth,Programid,issystemestimate,isuserestimate,Cellvalue From $DB$.dbo.TMeasure030 " + 
"WHERE ElementId = 30003 AND FISCALYEAR > 1987 and " + sqlTime + " and " + 
sqlLocation + " and programid = 'fsp.ebto1.eb' and IsSystemestimate = 0 and IsUserEstimate = 0" + 
" UNION ALL " + 
"SELECT elementid,AgencyId,Regionid,stateid,Cymonth,Programid,issystemestimate,isuserestimate,Cellvalue From " + 
"$DB$.dbo.TMeasure030 AS T1 WHERE T1.ElementId = 30002 AND FiscalYear > 1987 and " + sqlTime + 
	" and " + sqlLocation + " and programid = 'fsp.ebto1.eb' and " + 
"T1.IsSystemestimate = 0 and T1.IsUserEstimate = 0 " + 
"AND NOT EXISTS " + 
"(SELECT elementid,AgencyId,Regionid,stateid,Cymonth,Programid, " + 
"issystemestimate,isuserestimate,Cellvalue FROM $DB$.dbo.TMeasure030 AS T2 " + 
	"WHERE T2.ElementId = 30003 AND T2.FISCALYEAR > 1987 " + 
"AND T1.AgencyId = T2.AgencyId AND T1.CYMonth = T2.CYMonth AND T1.ProgramId = T2.ProgramId and T2.IsSystemestimate = 0 " + 
"and T2.IsUserEstimate = 0) " + 
"UNION ALL " + 
"SELECT elementid,AgencyId,Regionid,stateid,Cymonth,Programid,issystemestimate,isuserestimate, " + 
"Cellvalue From $DB$.dbo.TMeasure030 AS T1 WHERE T1.ElementId = 30001 AND FiscalYear > 1987 " + 
" and " + sqlTime + " and " + sqlLocation + " and programid = 'fsp.ebto1.eb' and " + 
	"T1.IsSystemestimate = 0 and T1.IsUserEstimate = 0 " + 
"AND NOT EXISTS " + 
"(SELECT elementid,AgencyId,Regionid,stateid,Cymonth,Programid," + 
"issystemestimate,isuserestimate,Cellvalue FROM $DB$.dbo.TMeasure030 AS T2 " + 
	"WHERE (T2.ElementId = 30003 OR T2.ElementId = 30002) " + 
"AND T2.FISCALYEAR > 1987 AND T1.AgencyId = T2.AgencyId AND T1.CYMonth = T2.CYMonth AND T1.ProgramId = T2.ProgramId " + 
"and T2.IsSystemestimate = 0 and T2.IsUserEstimate = 0 )" + 
"UNION ALL " + 
"SELECT elementid,AgencyId,Regionid,stateid,Cymonth,Programid, " + 
"issystemestimate,isuserestimate, " + 
	"Case when issystemestimate = 1 then 0 when isuserestimate = 1 then 0 else Cellvalue end Cellvalue " + 
"From $DB$.dbo.TMeasure030 AS T4 WHERE  T4.elementid = 30001 and FiscalYear > 1987 and " + 
	sqlTime + " and " + sqlLocation + " and programid = 'fsp.ebto1.eb' " + 
"AND NOT EXISTS " + 
"(SELECT elementid,AgencyId,Regionid,stateid,Cymonth,Programid,issystemestimate,isuserestimate,Cellvalue " + 
"FROM $DB$.dbo.TMeasure030 AS T2 WHERE (T2.ElementId = 30003 OR T2.ElementId = 30002 OR T2.ELEMENTID = 30001)AND " + 
"T2.FISCALYEAR > 1987 AND T4.AgencyId = T2.AgencyId AND T4.CYMonth = T2.CYMonth AND T4.ProgramId = T2.ProgramId " + 
"and T2.IsSystemestimate = 0 and T2.IsUserEstimate = 0 )" + 
") New2 " + 
"on New1.cymonth=New2.cymonth and New1.stateid=New2.stateid and New1.regionid = New2.regionid " + 
"order by New1.regionid,New1.stateid,New1.cymonth";

			sql388 = sql388.Replace("$DB$",SqlAccess.SqlDB_Analysis);
					  
			//DataSet:
			DataSet data388 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql388);
			DataTable dtData388 = data388.Tables[0];

			//Displaying the data in the sheet:
			if ((dtData46.Rows.Count > 0) || (dtData388.Rows.Count > 0))
			{
				sheet = createOneSheet();
				sheet.Name = "FY " + Convert.ToString(FiscalYear);
				for (int i=0;i<dtData46.Rows.Count;i++)
				{	
						sheet.Cells[i+1,1].Value = dtData46.Rows[i]["Shortname"];
						sheet.Cells[i+1,2].Value = dtData46.Rows[i]["monthname"];
						sheet.Cells[i+1,3].Value = dtData46.Rows[i]["Cellvalue46"];
				}
				for (int i=0;i<dtData388.Rows.Count;i++)
				{sheet.Cells[i+1,4].Value = dtData388.Rows[i]["Cellvalue388"];
				}
			}
						
			
		}

		private SAWorksheet createOneSheet() 
		{
			SAWorksheet sheet = xlApp.Worksheets[1];
			SetFooter(sheet);
			return sheet; 
		}

		public void SetFooter(SAWorksheet sheet) 
		{
			sheet.PageSetup.HeaderMargin = 0.25;
			sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only. Not Authorized for Release.";
			sheet.PageSetup.RightHeader = "FY " + Convert.ToString(FiscalYear);
			sheet.PageSetup.LeftFooter = "&8Source: National Data Bank (NDB), USDA/Food and Nutrition Service";
			sheet.PageSetup.RightFooter = "&8Page &P of &N";
						
		}
	
		protected override void GetTimeList() 
		{			
		}

		protected override void GetLocationList() 
		{			
		}

	}
}

