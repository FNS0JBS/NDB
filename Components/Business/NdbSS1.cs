
using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business 
{

	public class NdbSS1 : NdbSS
	{

		public NdbSS1()
		{
			this.reportId = "SS1";
		}



		public override void setDataSource()
		{
			DataSet[] dsTable = new DataSet[47];    //CR 2243
           
			string sql, sql2;

			bool convertSQLToCurrentMonth = false;
			if (this.reportId.Equals("SS1") &&
				(DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
				NdbUser.ShowAnalysisToCurrentMonth())
				convertSQLToCurrentMonth = true;

			for ( int i = -8 ; i <= -1; i++)
			{
//				if (this.reportId.Equals("SS1"))
//					dsTable[i+8] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetAnnualMonthData(i, true));
//				else
//					dsTable[i+8] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetAnnualMonthData(i, true, true));
				if (this.reportId.Equals("SS1"))
				{
					sql = GetAnnualMonthData(i, true);
					if (convertSQLToCurrentMonth)
						sql = ConvertSQLToCurrentMonth(sql);

					dsTable[i+8] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                    
				}
				else
					dsTable[i+8] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetAnnualMonthData(i, true, true));
					
				addDataSource(dsTable[i+8]);
               
			}

			for ( int i = -8 ; i <= -1; i++)
			{
//				dsTable[i+16] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetAnnualMonthData(i, false));
				sql = GetAnnualMonthData(i, false);
				if (convertSQLToCurrentMonth)
					sql = ConvertSQLToCurrentMonth(sql);
				dsTable[i+16] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                
				addDataSource(dsTable[i+16]);
                
			}	

//			dsTable[16] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetAnnualMonthData(0, false));
			sql = GetAnnualMonthData(0, false);
			if (convertSQLToCurrentMonth)
				sql = ConvertSQLToCurrentMonth(sql);
			dsTable[16] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

            //CR 2186
            sql2 = GetAnnualMonthDataUS(0, this.TimeIn);
            if (convertSQLToCurrentMonth)
                sql2 = ConvertSQLToCurrentMonth(sql2);
            if (SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql2).Tables[0].Rows.Count>0)
                dsTable[16].Tables[0].Rows[0][26] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql2).Tables[0].Rows[0][26];

			addDataSource(dsTable[16]);

            //CR 2243
            addYearArray2(this.TimeIn.Substring(0,4));
            

            for (int i = -8; i <= -1; i++)
            {
                if (this.reportId.Equals("SS1"))
                    dsTable[i + 25] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, getTrend(i, true));
                else
                    dsTable[i + 25] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, getTrend(i, true, true));

                addDataSource(dsTable[i + 25]);
            }

            for (int i = -8; i <= -1; i++)
            {
                dsTable[i + 32] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, getTrend(i, false));
                addDataSource(dsTable[i + 32]);
            }	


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

       

		protected override void formatElementCol(int elementIndex, string formatString) {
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

	public class NdbSS1w : NdbSS1 {
		public NdbSS1w() {
			this.reportId = "SS1w";
		}

	}
}