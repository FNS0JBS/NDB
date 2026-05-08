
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
	public class NdbSS4 : NdbSS
	{
		
		public NdbSS4()
		{
			this.reportId = "SS4";
		}

		public override void outputReport()
		{
			xlApp = xlw.Process("out.xlsx", SAProcessMethod.saProcessOpenForScripting, 0);
			SAWorksheet sheet = xlApp.Worksheets[1];
			sheet.Cells[1,1].Value = xlApp.Worksheets[1].Cells[1,1].Value.ToString().Replace("$DATABASENAME$",lookup.GetDatabaseDisplayText(DataBaseName));

			sheet.PageSetup.RightFooter = "&6Generated: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString();
			//xlw.set_DataSource("TITLE", 10, lookup.displayElement(this.ElementList));
			MarkRatio(sheet);
			formatDecimalElements();
		}
	

		private void MarkRatio(SAWorksheet sheet)
		{

			double ratio= Convert.ToDouble(this.Ratio);
			double negRatio = 0 - ratio;

			int ind=5;
			string strIndex= ""; 
			do 
			{
				markOneCell(sheet, ind, 2, 4, ratio, negRatio);
				for (int i = 4; i <= 13; i= i+3)
					markOneCell(sheet, ind, i, i+3, ratio, negRatio);
					
				strIndex = sheet.Cells[ind,1].Value.ToString(); 		
				ind++;
			} while ( !strIndex.Equals("U.S. Summary"));
		}


		private void markOneCell(SAWorksheet sheet, int row, int col1, int col2, double ratio, double negRatio)
		{
			double tt1, tt2, tmp;

			try
			{
				tt1 = Convert.ToDouble(sheet.Cells[row,col2].Value.ToString());
			}catch{ tt1 = 0;}

			try
			{
				tt2 = Convert.ToDouble(sheet.Cells[row,col1].Value.ToString());
				tmp = (tt1-tt2)*100/tt2;
			}
			catch
			{
				tt2 = 0;
				tmp = 0;
			}


			if ( (tmp > ratio) ||(tmp < negRatio))
				sheet.Cells[row,col2+2].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.AliceBlue);
		}


		public override void setDataSource()
		{
			DataSet[] dsTable = new DataSet[17];
			for ( int i = -8 ; i <= -1; i++)
			{
				dsTable[i+8] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, getTrend(i,true));
				addDataSource(dsTable[i+8]);
			}
			for ( int i = -8 ; i <= -1; i++)
			{
				dsTable[i+16] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, getTrend(i, false));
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
			formatDecimalColumn( 2, xlApp.Worksheets[1], formatString);
			formatDecimalColumn( 4, xlApp.Worksheets[1], formatString);
			formatDecimalColumn( 7, xlApp.Worksheets[1], formatString);
			formatDecimalColumn( 10, xlApp.Worksheets[1], formatString);
			formatDecimalColumn( 13, xlApp.Worksheets[1], formatString);
			formatDecimalColumn( 16, xlApp.Worksheets[1], formatString);
		}



	}
}
