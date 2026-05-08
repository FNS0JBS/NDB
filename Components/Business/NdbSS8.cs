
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
	public class NdbSS8 : NdbSS
	{
		public NdbSS8()
		{
			this.reportId = "SS8";
		}


		public override void setDataSource()
		{
			DataSet dsTable = new DataSet();
			dsTable = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, getTrend(0,true));
			addDataSource(dsTable);

			DataSet dsTable2 = new DataSet();
			dsTable2 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, getTrend(0,false));
			addDataSource(dsTable2);

			xlw.set_DataSource("TIME",10,"Printed: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString());
			xlw.set_DataSource("TITLE", 10, lookup.displayElement(this.ElementList));

			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

			setTrendColumn();
			return;
		}


		protected override void GetTimeList() 
		{
			string timeStr;

			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			timeStr = timeIn[0];

			if ( timeStr.IndexOf("Q") > 0)
				addQuarterArray(timeStr);
			else 
				if (Convert.ToInt32(timeStr) > 9999 )
				addMonthArray(timeStr);
			else
				addYearArray(timeStr);

			return;
		}

		protected override void formatElementCol(int elementIndex, string formatString){
			formatWholePage( 13, xlApp.Worksheets[1], formatString);
		}



	}
}
