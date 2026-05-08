using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbSC9 : SCReport {
		protected string[] timeArray;
		int timeNumber;
		string timeList;

        //CR 2212
        NdbSC4 sc4 = new NdbSC4();
        bool SpecialHandle;

		public NdbSC9(string _reportName,string _reportTime,string _elementList):base(_reportName,_reportTime,"0",_elementList){
			int CYMonth = Int32.Parse(reportTime);
			DateTime cm = new DateTime(CYMonth/100,CYMonth%100,1);
			DateTime pm = cm.AddMonths(-1);
			DateTime pcm = cm.AddMonths(-12);
			string pfy;
			if (CYMonth%100>9) pfy = (CYMonth/100).ToString();
			else pfy = (CYMonth/100-1).ToString();

			timeNumber = 4;
			timeList = "";
			timeArray = new string[timeNumber];
			timeArray[0] = (pcm.Year*100+pcm.Month).ToString();
			timeArray[1] = (pm.Year*100+pm.Month).ToString();
			timeArray[2] = (cm.Year*100+cm.Month).ToString();
			timeArray[3] = pfy;
			for(int i=0;i<timeNumber;i++){
				timeList += timeArray[i] + ",";
			}
			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}

		private new void init(){
			LocationIn = "0";
			base.init();
			int CYMonth = Int32.Parse(reportTime);
			DateTime cm = new DateTime(CYMonth/100,CYMonth%100,1);
			DateTime pm = cm.AddMonths(-1);
			DateTime pcm = cm.AddMonths(-12);
			string pfy;
			if (CYMonth%100>9) pfy = (CYMonth/100).ToString();
			else pfy = (CYMonth/100-1).ToString();

			timeNumber = 4;
			timeList = "";
			timeArray = new string[timeNumber];
			timeArray[0] = (pcm.Year*100+pcm.Month).ToString();
			timeArray[1] = (pm.Year*100+pm.Month).ToString();
			timeArray[2] = (cm.Year*100+cm.Month).ToString();
			timeArray[3] = pfy;
			for(int i=0;i<timeNumber;i++){
				timeList += timeArray[i] + ",";
			}
			timeList = timeList.Remove(timeList.LastIndexOf(","),1);

            //CR 2212
            SpecialHandle = sc4.CheckElementIdsForSH(this.ElementList);
		}
		public NdbSC9() {
		}

        /**CR 1727 Need to seperate FY column from the original big query. 
         * Since currently FY value should allow values from different months/quarters from different agency for State and above level total, per the fix in CR 2186 and CR 2243
        * However, for SC1 and SC1s and SC9, when the timelist also includes the same month for previous Fiscal year, 
        * such value will also be added to FY total for the previous FY. 
        * The query can not differentiate if such different months are from different agencies(which should be included) or just the value for Month in Previous FY (which shouldn't be included)
        * So we should seperate the FY column value in a different query
        */
        private DataSet getReportDataFY(string locationType)
        {
            // sql statement template
            string sqlStatementTemplate = @"
				SELECT NN.LocationId, 
					$COLUMNLIST$
				FROM (
				SELECT * FROM @MeasureTime
				) MM RIGHT JOIN (
				SELECT * FROM FSplitLocationString('$LOCATION$')
				) NN ON MM.LocationId = NN.LocationId
				GROUP BY NN.LocationId
			";
            // build column list sub-sql statement
            string sqlColumn = "";

            //Only do for Previous FY
            for (int i = 3; i < timeNumber; i++)
            {
                //sqlColumn += "SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END) T"+timeArray[i]+", ";
                //sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' ";

                //CR 2212
                sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '" + timeArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN " + (SpecialHandle ? sc4.GetSubQuery(this.ReportName, timeArray[0], timeArray[i], LocationIn, this.ElementList, this.DataBaseName) : "'--'") + " ";

                sqlColumn += "	   ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '" + timeArray[i] + "') THEN MM.CellValue ELSE NULL END)) END T" + timeArray[i] + ", ";
                sqlColumn += "CASE WHEN SUM(CASE WHEN (MM.TimeId = '" + timeArray[i] + "') THEN MM.IsUserEstimate ELSE NULL END) > 0 THEN 'b' ";
                sqlColumn += " WHEN SUM(CASE WHEN (MM.TimeId = '" + timeArray[i] + "') THEN MM.IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE NULL END [EFT" + timeArray[i] + "],";
            }
            sqlColumn = sqlColumn.EndsWith(",") ? sqlColumn.Substring(0, sqlColumn.Length - 1) : sqlColumn;
            sqlStatement = sqlStatementTemplate.Replace("$ELEMENTLIST$", this.elementList);
            sqlStatement = sqlStatement.Replace("$TIMELIST$", timeArray[3]);
            sqlStatement = sqlStatement.Replace("$COLUMNLIST$", sqlColumn);
            string locationList = "";
            if (locationType == "REGION")
            {
                string regionList = "";
                string sqlRegionList = "SELECT DISTINCT RegionId FROM TRegion ORDER BY RegionId ASC";
                DataSet regionListDS = executeSQLDataSet(sqlRegionList);
                foreach (DataRow row in regionListDS.Tables[0].Rows)
                {
                    regionList += row["RegionId"] + ",";
                }
                locationList = regionList.Remove(regionList.LastIndexOf(","), 1);
            }
            else
            {
                locationList = "0";
            }
            sqlStatement = sqlStatement.Replace("$LOCATION$", locationList);
            if (locationType == "REGION")
            {
                sqlStatement = "SELECT R.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TRegion R ON D.LocationId = R.RegionId ORDER BY 1";
            }
            else
            {
                sqlStatement = "SELECT 'U. S.' Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D";
            }
            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, timeArray[3], locationList);
            ndbQuery.IsSC4 = true; //CR 2186
            if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
                (NdbUser.ShowAnalysisToCurrentMonth()))
            {
                Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
                sqlStatement = lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + sqlStatement;
            }
            else
                sqlStatement = ndbQuery.Sql + sqlStatement;
            return executeSQLDataSet(sqlStatement);
        }


        private DataSet getReportData(string locationType){
			// sql statement template
			string sqlStatementTemplate = @"
				SELECT NN.LocationId, 
					$COLUMNLIST$
				FROM (
				SELECT * FROM @MeasureTime
				) MM RIGHT JOIN (
				SELECT * FROM FSplitLocationString('$LOCATION$')
				) NN ON MM.LocationId = NN.LocationId
				GROUP BY NN.LocationId
			";
			// build column list sub-sql statement
			string sqlColumn = "";

			for(int i=0;i<timeNumber;i++){
				//sqlColumn += "SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END) T"+timeArray[i]+", ";
				//sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' ";

                //CR 2212
                sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '" + timeArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN " + (SpecialHandle ? sc4.GetSubQuery(this.ReportName, timeArray[0], timeArray[i], LocationIn, this.ElementList, this.DataBaseName) : "'--'") + " ";

				sqlColumn += "	   ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END)) END T"+timeArray[i]+", ";
				sqlColumn += "CASE WHEN SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.IsUserEstimate ELSE NULL END) > 0 THEN 'b' ";
				sqlColumn +=	 " WHEN SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE NULL END [EFT"+timeArray[i]+"],";
			}
			sqlColumn = sqlColumn.EndsWith(",")?sqlColumn.Substring(0,sqlColumn.Length-1):sqlColumn;
			sqlStatement = sqlStatementTemplate.Replace("$ELEMENTLIST$",this.elementList);
			sqlStatement = sqlStatement.Replace("$TIMELIST$",timeList);
			sqlStatement = sqlStatement.Replace("$COLUMNLIST$",sqlColumn);
			string locationList = "";
			if(locationType == "REGION"){
				string regionList = "";
				string sqlRegionList = "SELECT DISTINCT RegionId FROM TRegion ORDER BY RegionId ASC";
				DataSet regionListDS = executeSQLDataSet(sqlRegionList);
				foreach ( DataRow row in regionListDS.Tables[0].Rows){
					regionList += row["RegionId"] +",";
				}
				locationList = regionList.Remove(regionList.LastIndexOf(","),1);
			}
			else{
				locationList = "0";
			}
			sqlStatement = sqlStatement.Replace("$LOCATION$",locationList);
			if(locationType == "REGION"){
				sqlStatement = "SELECT R.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TRegion R ON D.LocationId = R.RegionId ORDER BY 1";
			}
			else{
				sqlStatement = "SELECT 'U. S.' Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D";
			}
			NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, this.timeList, locationList);
            ndbQuery.IsSC4 = true; //CR 2186
			if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
				(NdbUser.ShowAnalysisToCurrentMonth()))
			{
				Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
				sqlStatement = lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + sqlStatement;
			}
			else
				sqlStatement = ndbQuery.Sql + sqlStatement;
			return executeSQLDataSet(sqlStatement);
		}

		public override SAExcelApplication GenerateWorkBook() {
			init();
			DataSet dataR1 = getReportData("REGION");
			DataSet dataR0 = getReportData("US");

            //CR 1727 to fix the issue similar as the issue for SC1 and SC1s; the issue is related to CR 2186 and CR 2243
            DataSet dataR1FY = getReportDataFY("REGION");
            DataSet dataR0FY = getReportDataFY("US");

            reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/"+this.reportName+".xlsx";
			xlw.Open(reportTemplatePath);

			// set column header info
			object[,] header = new Object[1,timeNumber+1];
			header[0,0] = new DateTime(Int32.Parse(timeArray[0].Substring(0,4)),Int32.Parse(timeArray[0].Substring(4,2)),1).ToString("MMM yyyy");
			header[0,1] = new DateTime(Int32.Parse(timeArray[1].Substring(0,4)),Int32.Parse(timeArray[1].Substring(4,2)),1).ToString("MMM yyyy");
			header[0,2] = new DateTime(Int32.Parse(timeArray[2].Substring(0,4)),Int32.Parse(timeArray[2].Substring(4,2)),1).ToString("MMM yyyy");
			header[0,3] = "FY " + timeArray[3];
			header[0,4] = "% Change " + header[0,0].ToString() +" - " + header[0,2].ToString();
			xlw.set_DataSource("header", 65000, header);
			xlw.set_DataSource("dataR1", 65000, dataR1);
			xlw.set_DataSource("dataR0", 65000, dataR0);

            xlw.set_DataSource("dataR1FY", 65000, dataR1FY);
            xlw.set_DataSource("dataR0FY", 65000, dataR0FY);

            xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

			// convert to application
			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);
			// edit footer
			SetFooter();
			// post formatting
			SACells cells = xlApp.Worksheets[tabIndex].Cells;
			// format the report element name
			//cells[3,1].Value = cells[3,1].Value.ToString().Replace("$ElementName$",this.elementList).ToUpper();
			cells[3,1].Value = getElementDescription(this.elementList.ToUpper());
			
			formatDecimalElements();
			return xlApp;
		}


		protected override void formatElementCol(int elementIndex, string formatString) {
			formatWholePage( 8, xlApp.Worksheets[1], formatString);
		}
	}
}