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
	/// Summary description for NdbSS2w.
	/// </summary>
	public class NdbSS2w : NdbSS2
	{
		public NdbSS2w() {
			this.reportId = "SS2w";
		}

		public override void openTemplate()
		{			
				GenerateTemplateSS2w(true);//created this new method in SS report.
		}

		public override void setDataSource() {

			DataSet[] dsTable = new DataSet[17];
			for ( int i = -8 ; i <= -1; i++)
			{
				dsTable[(8+i)*2] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDynamicElements(i, true, true));
				addDataSource(dsTable[(8+i)*2]);
				dsTable[1+(8+i)*2] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDynamicElements(i, false));
				addDataSource(dsTable[1+(8+i)*2]);
			}

			dsTable[16] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDynamicElements(0, false));
			addDataSource(dsTable[16]);


			xlw.set_DataSource("TIME",10,"Printed: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString());
			xlw.set_DataSource("TITLE", 10, getTimeDescription(this.TimeList));

			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));
			setElementsColumn();
			return;
		}
	}
}
