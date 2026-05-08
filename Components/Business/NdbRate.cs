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
	/// <summary>
	/// Summary description for FSP17.
	/// </summary>
	public class NdbRate: NdbReport 
	{
		protected int cyYear;
		protected int stateId;
		
		public NdbRate()
		{
		}


		public override SAExcelApplication GenerateWorkBook() 
		{
			xlw.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/Rate.xlsx");

			string con = NdbConfiguration.ConnectionString;
			DataSet dsTable = SqlAccess.ExecuteDataset(con, CommandType.Text, GetRate(cyYear, stateId));
			addDataSource(xlw, dsTable);
			xlw.set_DataSource("FY", 1,"Program Year " + cyYear.ToString());
			xlw.set_DataSource ("TM", 1,"Generated: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString());
			xlw.set_DataSource ("ST",1,dsTable.Tables[0].Rows[0].ItemArray.GetValue(0).ToString());

			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);

			mergeCells();
			return xlApp;
		}

	
		private string GetRate(int cyYear, int stateId) 
		{
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
			stateId = Convert.ToInt32(locationIn[0].ToString());

			StringBuilder sql = new StringBuilder(@"
				SELECT R.Name, RC.Description CategoryDescription,
					RI.RateItemId, 
					RI.Description RateItemDescription, 
					SUM(CASE WHEN R.CalendarMonth= 10 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 11 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 12 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 1 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 2 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 3 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 4 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 5 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 6 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 7 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 8 THEN R.Value ELSE NULL END),
					SUM(CASE WHEN R.CalendarMonth= 9 THEN R.Value ELSE NULL END)
				FROM TRateItem RI INNER JOIN TRateCategory RC ON RC.RateCategoryId = RI.RateCategoryId 
					LEFT JOIN 
					( SELECT DISTINCT R.RateItemId, T.CYMonth, T.CalendarMonth, R.Value, S.Name
					FROM TRate R
						INNER JOIN TRateGroup RG ON RG.RateGroupId = R.RateGroupId
						INNER JOIN TRateGroup_State RGS ON RGS.RateGroupId = RG.RateGroupId
							INNER JOIN TState S ON RGS.StateId = S.StateId AND S.StateId = $STATE$
						INNER JOIN TCYMonth T ON T.CYMonth BETWEEN R.CYMonthStart AND R.CYMonthEnd AND T.FiscalYear = $YEAR$ AND T.CYMonth BETWEEN RGS.CYMonthStart AND RGS.CYMonthEnd
					) R ON RI.RateItemId = R.RateItemId
				GROUP BY R.Name , RC.Description ,RI.RateItemId, RI.Description 
				ORDER BY RI.RateItemId ");


			sql.Replace("$STATE$", stateId.ToString());
			sql.Replace("$YEAR$", cyYear.ToString());

			return sql.ToString();
		}


		private void addDataSource ( SAExcelTemplateDotNet xlw, DataSet ds)
		{
			object[,] empData = new Object[1, 45];
			for ( int i = 0; i < 45; i++)
				empData[0,i] = " ";
				
			if ( ds.Tables[0].Rows.Count < 1 )
				xlw.set_DataSource("",10, empData);
			else
				xlw.set_DataSource("", 65000, ds);
		}

		private void mergeCells(){

			SAWorksheet sheet = xlApp.Worksheets[1];
			string tmp= "";
			int count = 0;
			
			for ( int i= 3; i<200; i++)
			{
				string testStr= sheet.Cells[i,1].Value.ToString();
				if(testStr.Equals("USDA/FNS Rate Table"))
					break;
				if(testStr.Equals(tmp))
					count = count+1;
				else
				{
					for (int ii=i-1; ii > i-count;ii--)
						sheet.Cells[ii,1].ClearContents();
					if (count >0) sheet.Cells.MergeCells(i-count,1,count,1);

//					for(int j=1; j<=15; j++)
//						sheet.Cells[i,j].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop,SABorderLineStyle.sadgThick);
					tmp=testStr;
					count = 1;
				}
			
			}
		}


		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			int cm = Convert.ToInt32(timeIn[0]);
			cyYear = cm;
		}


		protected override  void GetLocationList()
		{
		;
		}


	}
}
