
using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {
	/// <summary>
	/// Summary description for FSP17.
	/// </summary>
	public class NdbSS7 : NdbSS {
		public NdbSS7() {
			this.reportId = "SS7";
		}


		public override void openTemplate() {
			GenerateTemplateSS2w(false);//Modified due to the change in SS2 which affected SSreport.
			return;
		}


		public override void setDataSource() {
			DataSet dsTable = new DataSet();
			dsTable= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDynamicElements(0, true));
			addDataSource(dsTable);

			DataSet dsTable2 = new DataSet();
			dsTable2= SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDynamicElements(0, false));
			addDataSource(dsTable2);

			xlw.set_DataSource("TIME",10,"Printed: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString());
			xlw.set_DataSource("TITLE", 10, getTimeDescription(this.TimeList));

			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

			setElementsColumn();
			return;
		}

		public override void outputReport() 
		{
			xlApp = xlw.Process("out.xlsx", SAProcessMethod.saProcessOpenForScripting, 0);
			SAWorksheet sheet = xlApp.Worksheets[1];
			sheet.Cells[1,1].Value = sheet.Cells[1,1].Value.ToString().Replace("$DATABASENAME$",lookup.GetDatabaseDisplayText(DataBaseName));
			sheet.PageSetup.RightFooter = "&6Generated: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString();

			//Adjust the height of the 4th row to display column headings completely
			SARange rangeData = sheet.Cells.get_Rows(4, 1);
			rangeData.AutofitHeight();
			//Set the width of first column so names of States are displayed completely
			rangeData = sheet.Cells.get_Columns(1, 1);
			//*** ExcelWriter's AutofitWidth() method overestimates width and doesn't quite work
			//rangeData.AutofitWidth();   
			rangeData.ColumnWidth = 38;

			int printAreaLastCol = (((this.elementCount-1)*2)+1 < 9) ? 9 : ((this.elementCount-1)*2)+1;
			SAPageSetup pageSetup = sheet.PageSetup;
			pageSetup.PrintArea = sheet.Cells.get_Range(1, 1, 80, printAreaLastCol);
            //pageSetup.PrintArea = sheet.Cells.get_Columns(1, printAreaLastCol);

			formatDecimalElements();
		}

		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			this.TimeList = timeIn[0];
		}

		protected override void formatElementCol(int elementIndex, string formatString){
			formatDecimalColumn( elementColStart+2*elementIndex, xlApp.Worksheets[1], formatString);
		}

		
	}
}