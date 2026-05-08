
using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business 
{

	public class NdbSS6 : NdbSS
	{
		public NdbSS6()
		{
			this.reportId = "SS6";
		}
		

		public override void setDataSource()
		{
			string sql, sql2;
			bool convertSQLToCurrentMonth = false;
			if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
				NdbUser.ShowAnalysisToCurrentMonth())
				convertSQLToCurrentMonth = true;

			DataSet dsTable = new DataSet();
			//dsTable= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetAnnualMonthData(0, true));
			sql = GetAnnualMonthData(0, true);
			if (convertSQLToCurrentMonth)
				sql = ConvertSQLToCurrentMonth(sql);
            //To make SS6 to be consistent with other reports: for PTD and EB, FY value should be the latest value available, e.g. if Q4 is missing, use Q3 if Q3 has value
            sql = sql.Replace(@"GROUP BY M.ElementId, M.ProgramGroupType, M.ProgramGroup,M.ProgramId,  M.LocationId, M.LookupId, M.FiscalYear
						) M2 ON M2.ElementId = M.ElementId", 
                            @"GROUP BY M.ElementId, M.ProgramGroupType, M.ProgramGroup,M.ProgramId,  M.LocationId, M.LookupId, M.FiscalYear, M.AgencyId
                        ) M2 ON M2.AgencyId=M.AgencyId AND M2.ElementId = M.ElementId");
            sql = sql.Replace(@"SELECT M.ElementId, M.LocationId, M.ProgramGroupType, M.ProgramGroup, M.LookupId, M.FiscalYear, MIN(M.FiscalMonth) MinFiscalMonth, MAX(M.FiscalMonth) MaxFiscalMonth 
						FROM @MeasureLocation M
						WHERE M.AggregateMethod IN ('BB', 'EB', 'PTD','MB')",
                        @"SELECT M.ElementId, M.LocationId, M.ProgramGroupType, M.ProgramGroup, M.LookupId, M.AgencyId, M.FiscalYear, MIN(M.FiscalMonth) MinFiscalMonth, MAX(M.FiscalMonth) MaxFiscalMonth 
						FROM @MeasureLocation M
						WHERE M.AggregateMethod IN ('BB', 'EB', 'PTD','MB')");
			dsTable= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			addDataSource(dsTable);

			DataSet dsTable2 = new DataSet();
			//dsTable2= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetAnnualMonthData(0, false));
			sql = GetAnnualMonthData(0, false);
			if (convertSQLToCurrentMonth)
				sql = ConvertSQLToCurrentMonth(sql);
			dsTable2= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
            //CR 2186
            sql2 = GetAnnualMonthDataUS(0, this.TimeIn);
            if (convertSQLToCurrentMonth)
                sql2 = ConvertSQLToCurrentMonth(sql2);
            if (SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql2).Tables[0].Rows.Count!=0)
             dsTable2.Tables[0].Rows[0][26] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql2).Tables[0].Rows[0][26];

			addDataSource(dsTable2);

		
			xlw.set_DataSource("TIME",10,"Printed: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString());
			xlw.set_DataSource("TITLE", 10, lookup.displayElement(this.ElementList));

			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

			setYearColumn();
			return;
		}


		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			int year = Convert.ToInt32(timeIn[0]);
			this.TimeList = lookup.GetMonth(year) + year.ToString();
			timeIn = this.TimeList.Split(new Char[] {','});
			this.TimeArray = new int[13];
			for (int i = 0; i<12; i++)
				this.TimeArray[i] =Convert.ToInt32(timeIn[i]);
			this.TimeArray[12] = year;

		}

		protected override void formatElementCol(int elementIndex, string formatString){
			formatWholePage( 26, xlApp.Worksheets[1], formatString);
		}


		private string ConvertSQLToCurrentMonth(string sql)
		{
			Ndb8.Business.Lookup lookup = new Lookup();
			int CYMonthEnd = lookup.GetNdbCutOffTime(NdbConstant.DB_ANALYSIS);
			int CYMonthCurrent = lookup.IncrementCYMonthByOne(CYMonthEnd);
			string oldValue = "(M.CYMonth <= " + CYMonthEnd.ToString() + " AND E.Is366A = 0)";
			string newValue = "(M.CYMonth <= " + CYMonthCurrent.ToString() + " AND E.Is366A = 0)";
			return sql.Replace(oldValue, newValue);
		}
	}
}