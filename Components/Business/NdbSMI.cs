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
	public class NdbSMI: NdbReport {
		protected int cyMonth;
		
		public NdbSMI() {
		}


		public override SAExcelApplication GenerateWorkBook() {
			xlw.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SMI.xlsx");

			string con = NdbConfiguration.ConnectionString;
			DataSet[] dsTable = new DataSet[8];
			for ( int i = -8 ; i <= -1; i++) {
				dsTable[i+8] = SqlAccess.ExecuteDataset(con, CommandType.Text, GetData(cyMonth, i));
				addDataSource(xlw,dsTable[i+8]);  
			}

			putHeader();

			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);

			xlApp.Worksheets[1].PageSetup.RightFooter = "&6Generated: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString();

			return xlApp;
		}

	
		private string GetData(int cyMonth, int regionId) {

			StringBuilder sql = new StringBuilder(@"
					SELECT ST.StateId,ST.Name, 
						SUM(CASE WHEN FC.FormId = '10' AND FC.RowNumber='6T' AND FC.ColumnNumber='B' THEN CellValue ELSE 0 END)           [SBP All Free Breakfast],
						SUM(CASE WHEN FC.FormId = '10' AND FC.RowNumber='6T' AND FC.ColumnNumber='C' THEN CellValue ELSE 0 END)           [SBP All Red Price Breakfast],
						SUM(CASE WHEN FC.FormId = '10' AND FC.RowNumber='5aT' AND FC.ColumnNumber='B' THEN CellValue ELSE 0 END)          [NSLP Free Lunches],
						SUM(CASE WHEN FC.FormId = '10' AND FC.RowNumber='5aT' AND FC.ColumnNumber='C' THEN CellValue ELSE 0 END)          [NSLP Red Price Lunches],
						SUM(CASE WHEN FC.FormId = '10' AND FC.RowNumber='5cT' AND FC.ColumnNumber='B' THEN CellValue ELSE 0 END)          [NSLP Free Snacks #],
						SUM(CASE WHEN FC.FormId = '10' AND FC.RowNumber='5cT' AND FC.ColumnNumber='C' THEN CellValue ELSE 0 END)          [NSLP Red Price Snacks#],
						SUM(CASE WHEN FC.FormId = '418' AND FC.RowNumber='19' AND FC.ColumnNumber IN ('A','B') THEN CellValue ELSE 0 END) [SFSP Total Meals]
					FROM TRegion R INNER JOIN TState ST ON R.RegionId = ST.RegionId
						LEFT OUTER JOIN 
							( SELECT SubmissionId, A.StateId 
							FROM TSubmission S INNER JOIN TAgency A ON S.AgencyId = A.AgencyId
							WHERE S.FormId IN ('10', '418') AND ForCYMonth = $CYMONTH$ AND SubmissionTypeId = '30D' AND Revision = 0 AND StatusId = 'P'
							) S ON ST.StateId = S.StateId
						LEFT OUTER JOIN 
							(SELECT * FROM TSubmissionData10 
							UNION ALL 
							SELECT * FROM TSubmissionData418
							) SD ON S.SubmissionId = SD.SubmissionId
						LEFT OUTER JOIN TFormCell FC ON SD.FormCellId= FC.FormCellId AND FC.RowNumber IN ('5aT', '5cT', '6T', '19') AND FC.ColumnNumber IN ('A', 'B','C')
					WHERE R.RegionId = $REGION$ AND ST.StateId  <= 85
					GROUP BY ST.StateId,ST.Name
					ORDER BY ST.Name
		 ");


			sql.Replace("$CYMONTH$", cyMonth.ToString());
			sql.Replace("$REGION$", regionId.ToString());

			return sql.ToString();
		}


		private void putHeader() {
			int iMonth = cyMonth % 100;
			string sMonth = (new DateTime(1900,iMonth,1)).ToString("MMM").ToUpper();
			xlw.set_DataSource("reportTime",1,sMonth + " " + (cyMonth/100).ToString());
			xlw.set_DataSource("sDATE",1,"Date:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString());
			xlw.set_DataSource("sTIME",1,"Time:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString());
		}


		private void addDataSource ( SAExcelTemplateDotNet xlw, DataSet ds) {
			object[,] empData = new Object[1, 45];
			for ( int i = 0; i < 45; i++)
				empData[0,i] = " ";
				
			if ( ds.Tables[0].Rows.Count < 1 )
				xlw.set_DataSource("",10, empData);
			else
				xlw.set_DataSource("", 65000, ds);
		}


		protected override void GetTimeList() {
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			int cm = Convert.ToInt32(timeIn[0]);
			cyMonth = cm;
		}


		protected override  void GetLocationList() {
			;
		}


	}
}
