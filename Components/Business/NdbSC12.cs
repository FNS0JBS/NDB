using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbSC12 : SCReport {

		int DataColumnNumber = 6;
		string timeList;
		protected string[] timeArray;

        //CR 2212
        NdbSC4 sc4 = new NdbSC4();
        bool SpecialHandle;

		public NdbSC12() {
			this.ReportName = "SC12";
		}


		private string GetReportData(){
			
			NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.ElementList, timeList, this.LocationIn);
            ndbQuery.IsSC4 = true;  //CR 2186
			StringBuilder sql = new StringBuilder( ndbQuery.GenerateSqlAccumulate() + @"

				SELECT ISNULL(A.NAME, ISNULL(ST.NAME,ISNULL(R.NAME, 'US'))) NAME, N.Id 
					$SELECTCOLUMN$
				FROM @MeasureTime M 
						RIGHT JOIN FSplitLocation('$LOCATIONSTRING$') N ON M.LocationId = N.LocationId
						LEFT OUTER JOIN TAGENCY A ON CAST(N.LOCATIONID AS VARCHAR(10)) = CAST(A.AGENCYID AS VARCHAR(10))
						LEFT OUTER JOIN TSTATE ST ON CAST(N.LOCATIONID AS VARCHAR(10)) = CAST(ST.STATEID AS VARCHAR(10))
						LEFT OUTER JOIN TREGION R ON CAST(N.LOCATIONID AS VARCHAR(10)) = CAST(R.REGIONID AS VARCHAR(10))
				GROUP BY M.ELEMENTID, N.Id, A.NAME, ST.NAME, R.NAME
				ORDER BY N.Id
			");

			sql.Replace("$LOCATIONSTRING$", this.LocationIn);
			sql.Replace("$SELECTCOLUMN$", GetSelectString());
			return sql.ToString();
		}


		private string GetSelectString(){
			string s= "";

            //CR2212
            SpecialHandle = sc4.CheckElementIdsForSH(this.ElementList);

			for(int i=0;i<DataColumnNumber;i++){
				//s += ", CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN TimeId = '" + timeArray[i] +"' THEN CellValue  ELSE NULL END)) IS NULL THEN '--' ";

                //CR 2212
                s += ", CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN TimeId = '" + timeArray[i] + "' THEN CellValue  ELSE NULL END)) IS NULL THEN " + (SpecialHandle ? sc4.GetSubQuery(this.ReportName, timeArray[0], timeArray[i], LocationIn, this.ElementList, this.DataBaseName) : "'--'") + " ";

				s += "  ELSE CONVERT(varchar(100),SUM(CASE WHEN TimeId = '" + timeArray[i] +"' THEN CellValue  ELSE NULL END)) END [C" + timeArray[i]+"]";
				s += ", CASE WHEN SUM(CASE WHEN (TimeId = '"+timeArray[i]+"') THEN IsUserEstimate ELSE NULL END) > 0 THEN 'b' ";
				s +=	 " WHEN SUM(CASE WHEN (TimeId = '"+timeArray[i]+"') THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE NULL END [E"+timeArray[i]+"]";
			}

			return s;
		}

		public override SAExcelApplication GenerateWorkBook() {

			object[,] header = new Object[1,DataColumnNumber];
			for(int i=0;i<DataColumnNumber;i++)
				header[0,i] = (timeArray[i].Length ==4)? "FY "+timeArray[i]:timeArray[i];

			DataSet dataSR1 = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetReportData());

			reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/"+this.ReportName +".xlsx";
			xlw.Open(reportTemplatePath);

			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			xlw.set_DataSource("header", 65000, header);
			xlw.set_DataSource("dataSR1", 65000, dataSR1);
			//xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);

			SetFooter();
			SACells cells = xlApp.Worksheets[tabIndex].Cells;
			cells[3,1].Value = getElementDescription(this.ElementList.ToUpper());
			formatDecimalElements();
			return xlApp;
		}



		protected override void formatElementCol(int elementIndex, string formatString) { 
			formatWholePage( 13, xlApp.Worksheets[1], formatString);
		}


		protected override void GetTimeList() {
			
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			string reportHeader = timeStr;
			int reportYear = Convert.ToInt32(reportHeader.Substring(0,4));

			timeArray = new string[DataColumnNumber];
			timeList = "";
			for(int i=0;i<DataColumnNumber;i++){
				timeArray[i] = reportHeader.Replace(reportYear.ToString(), (reportYear-5+i).ToString());
				timeList += timeArray[i] + "," ;
			}

			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}


		protected override void GetLocationList() {
			//this.LocationList = "0";
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}
	}
}