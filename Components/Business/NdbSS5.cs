
using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {
	public class NdbSS5 : NdbSS {
		public NdbSS5() {
			this.reportId = "SS5";
		}

		public override void setDataSource() {
			DataSet[] dsTable = new DataSet[17];
			for ( int i = -8 ; i <= -1; i++) {
				dsTable[i+8] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, getTrend(i,true));
				addDataSource(dsTable[i+8]);
			}

			for ( int i = -8 ; i <= -1; i++) {
				dsTable[i+16] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, getTrend(i,false));
				addDataSource(dsTable[i+16]);
			}	

			dsTable[16] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, getTrend(0, false));
			addDataSource(dsTable[16]);


			xlw.set_DataSource("TIME",10,"Printed: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString());
			xlw.set_DataSource("TITLE", 10, lookup.displayElement(this.ElementList));

			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

			setTrendColumn();
			return;
		}


		protected override void GetTimeList() {
			string timeStr;

			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			timeStr = timeIn[0];

			if ( timeStr.IndexOf("Q") > 0)
				addContinuousQuarterArray(timeStr);
			else 
				if (Convert.ToInt32(timeStr) > 9999 )
				addContinuousMonthArray(timeStr);
			else
				addYearArray(timeStr);

			return;
		}

		protected override void formatElementCol(int elementIndex, string formatString){
			formatDecimalColumn( 2, xlApp.Worksheets[1], formatString);
			formatDecimalColumn( 4, xlApp.Worksheets[1], formatString);
			formatDecimalColumn( 7, xlApp.Worksheets[1], formatString);
			formatDecimalColumn( 10, xlApp.Worksheets[1], formatString);
			formatDecimalColumn( 13, xlApp.Worksheets[1], formatString);
			formatDecimalColumn( 16, xlApp.Worksheets[1], formatString);
		}


	}
}
