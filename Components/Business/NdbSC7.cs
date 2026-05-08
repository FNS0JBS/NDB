using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbSC7 : SCReport {
		protected string[] timeArray;
		int timeNumber;
		string timeList;
		int reportTimeYear;
		int reportCYMonth;
		string reportTimeType;

        //CR 2212
        NdbSC4 sc4 = new NdbSC4();
        bool SpecialHandle;

		public NdbSC7(string _reportName,string _reportTime,string _elementList):base(_reportName,_reportTime,"0",_elementList){
			if(reportTime.Length == 4) {
				reportTimeYear = Int32.Parse(reportTime);
				reportCYMonth = reportTimeYear;
				reportTimeType = "Y";
			}
			else if(reportTime.ToUpper().IndexOf("Q")>0) {
				reportTimeType = "Q";
				reportTimeYear = Int32.Parse(reportTime.Substring(0,4));
				int reportTimeQuarter = Int32.Parse(reportTime.Substring(5,1));
				switch(reportTimeQuarter) {
					case 1:
						reportCYMonth = (reportTimeYear-1) * 100 + 12;
						break;
					case 2:
						reportCYMonth = reportTimeYear * 100 + 3;
						break;
					case 3:
						reportCYMonth = reportTimeYear * 100 + 6;
						break;
					case 4:
						reportCYMonth = reportTimeYear * 100 + 9;
						break;
				}
			}
			else {
				reportTimeType = "M";
				reportTimeYear = Int32.Parse(reportTime.Substring(0,4));
				reportCYMonth = Int32.Parse(reportTime);
			}

			timeNumber = 6;
			timeList = "";
			timeArray = new string[timeNumber];
			for(int i=1;i<=timeNumber;i++){
				switch(reportTimeType) {
					case "Y":
						timeArray[i] = (reportCYMonth-timeNumber+i+1).ToString();
						break;
					case "Q":
						timeArray[i] = (Int32.Parse(reportTime.Substring(0,4))-timeNumber+i+1).ToString()+reportTime.Substring(4,2);
						break;
					case "M":
						timeArray[i] = ((reportCYMonth/100-timeNumber+i+1)*100+reportCYMonth%100).ToString();
						break;
				}
				timeList += timeArray[i] + ",";
			}
			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}

		private new void init(){
			LocationIn = "0";
			base.init();
			if(reportTime.Length == 4) {
				reportTimeYear = Int32.Parse(reportTime);
				reportCYMonth = reportTimeYear;
				reportTimeType = "Y";
			}
			else if(reportTime.ToUpper().IndexOf("Q")>0) {
				reportTimeType = "Q";
				reportTimeYear = Int32.Parse(reportTime.Substring(0,4));
				int reportTimeQuarter = Int32.Parse(reportTime.Substring(5,1));
				switch(reportTimeQuarter) {
					case 1:
						reportCYMonth = (reportTimeYear-1) * 100 + 12;
						break;
					case 2:
						reportCYMonth = reportTimeYear * 100 + 3;
						break;
					case 3:
						reportCYMonth = reportTimeYear * 100 + 6;
						break;
					case 4:
						reportCYMonth = reportTimeYear * 100 + 9;
						break;
				}
			}
			else {
				reportTimeType = "M";
				reportTimeYear = Int32.Parse(reportTime.Substring(0,4));
				reportCYMonth = Int32.Parse(reportTime);
			}

			timeNumber = 6;
			timeList = "";
			timeArray = new string[timeNumber];
			for(int i=0;i<timeNumber;i++){
				switch(reportTimeType) {
					case "Y":
						timeArray[i] = (reportCYMonth-timeNumber+i+1).ToString();
						break;
					case "Q":
						timeArray[i] = (Int32.Parse(reportTime.Substring(0,4))-timeNumber+i+1).ToString()+reportTime.Substring(4,2);
						break;
					case "M":
						timeArray[i] = ((reportCYMonth/100-timeNumber+i+1)*100+reportCYMonth%100).ToString();
						break;
				}
				timeList += timeArray[i] + ",";
			}
			timeList = timeList.Remove(timeList.LastIndexOf(","),1);

            //CR 2212
            SpecialHandle = sc4.CheckElementIdsForSH(this.ElementList);
		}
		public NdbSC7() {
		}

		private DataSet getReportData(string locationType,int location){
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
                
                //CR 2122
                sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '" + timeArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN " + (SpecialHandle ? sc4.GetSubQuery(this.ReportName, timeArray[i], timeArray[i], "", this.elementList, this.DataBaseName) : "'--'") + " ";

				sqlColumn += "	   ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END)) END T"+timeArray[i]+", ";
				sqlColumn += "CASE WHEN SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.IsUserEstimate ELSE NULL END) > 0 THEN 'b' ";
				sqlColumn +=	 " WHEN SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE NULL END [EFT"+timeArray[i]+"],";
			}
			sqlColumn = sqlColumn.EndsWith(",")?sqlColumn.Substring(0,sqlColumn.Length-1):sqlColumn;
			sqlStatement = sqlStatementTemplate.Replace("$ELEMENTLIST$",this.elementList);
			sqlStatement = sqlStatement.Replace("$TIMELIST$",timeList);
			sqlStatement = sqlStatement.Replace("$COLUMNLIST$",sqlColumn);
			string locationList = "";
			if(locationType == "STATE"){
				string stateList = "";
				string sqlStateList = "SELECT * FROM TState S INNER JOIN TRegion R ON S.RegionId = R.RegionId WHERE R.RegionId = " + location.ToString();
				DataSet stateListDS = executeSQLDataSet(sqlStateList);
				foreach ( DataRow row in stateListDS.Tables[0].Rows){
					stateList += row["StateId"] +",";
				}
				stateList = stateList.Remove(stateList.LastIndexOf(","),1);
				locationList = stateList;
			}
			else if(locationType == "DOD"){
				string stateList = "80,81,82,85";
				locationList = stateList;
			}
			else{
				locationList = location.ToString();
			}
			sqlStatement = sqlStatement.Replace("$LOCATION$",locationList);
			if(locationType == "STATE" || locationType == "DOD"){
				sqlStatement = "SELECT S.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TState S ON D.LocationId = S.StateId ORDER BY 1";
			}
			else if(locationType == "REGION"){
				sqlStatement = "SELECT R.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TRegion R ON D.LocationId = R.RegionId";
			}
			else{
				sqlStatement = "SELECT 'U. S.' Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D";
			}
            
			NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, this.timeList, locationList);
            ndbQuery.IsSC4 = true;  //CR 2186
            ndbQuery.IsSC5 = false;  //CR 2230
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
			DataSet dataSR1 = getReportData("STATE",-8);
			DataSet dataR1 = getReportData("REGION",-8);
			DataSet dataSR2 = getReportData("STATE",-7);
			DataSet dataR2 = getReportData("REGION",-7);
			DataSet dataSR3 = getReportData("STATE",-6);
			DataSet dataR3 = getReportData("REGION",-6);
			DataSet dataSR4 = getReportData("STATE",-5);
			DataSet dataR4 = getReportData("REGION",-5);
			DataSet dataSR5 = getReportData("STATE",-4);
			DataSet dataR5 = getReportData("REGION",-4);
			DataSet dataSR6 = getReportData("STATE",-3);
			DataSet dataR6 = getReportData("REGION",-3);
			DataSet dataSR7 = getReportData("STATE",-2);
			DataSet dataR7 = getReportData("REGION",-2);
			DataSet dataSR8 = getReportData("DOD",-1);
			DataSet dataR8 = getReportData("REGION",-1);
			DataSet dataR0 = getReportData("US",0);

			reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/"+this.reportName+".xlsx";
			xlw.Open(reportTemplatePath);

			// set column header info
			object[,] header = new Object[1,timeNumber];
			for(int i=0;i<timeNumber;i++) {
				switch(reportTimeType) {
					case "Y":
						header[0,i] = "FY "+timeArray[i];
						break;
					case "Q":
						//header[0,i] = (Int32.Parse(reportTime.Substring(0,4))-timeNumber+i+1).ToString() + " "  + reportTime.Substring(4,2).ToUpper();
						header[0,i] = timeArray[i].ToUpper();
						break;
					case "M":
						header[0,i] = new DateTime(Int32.Parse(reportTime.Substring(0,4))-timeNumber+i+1,Int32.Parse(reportTime.Substring(4,2)),1).ToString("MMM yyyy");
						break;
				}
			}
			xlw.set_DataSource("header", 65000, header);

			xlw.set_DataSource("dataSR1", 65000, dataSR1);
			xlw.set_DataSource("dataSR2", 65000, dataSR2);
			xlw.set_DataSource("dataSR3", 65000, dataSR3);
			xlw.set_DataSource("dataSR4", 65000, dataSR4);
			xlw.set_DataSource("dataSR5", 65000, dataSR5);
			xlw.set_DataSource("dataSR6", 65000, dataSR6);
			xlw.set_DataSource("dataSR7", 65000, dataSR7);
			xlw.set_DataSource("dataSR8", 65000, dataSR8);
			xlw.set_DataSource("dataR1", 65000, dataR1);
			xlw.set_DataSource("dataR2", 65000, dataR2);
			xlw.set_DataSource("dataR3", 65000, dataR3);
			xlw.set_DataSource("dataR4", 65000, dataR4);
			xlw.set_DataSource("dataR5", 65000, dataR5);
			xlw.set_DataSource("dataR6", 65000, dataR6);
			xlw.set_DataSource("dataR7", 65000, dataR7);
			xlw.set_DataSource("dataR8", 65000, dataR8);
			xlw.set_DataSource("dataR0", 65000, dataR0);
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
			formatWholePage( 13, xlApp.Worksheets[1], formatString);
		}
	}
}