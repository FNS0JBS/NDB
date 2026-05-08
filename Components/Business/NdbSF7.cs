using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business{
	public abstract class SFReport:NdbReport {
		#region data member 

		protected string reportName;
		protected string reportLocationId;
		protected string reportLocationName;
		protected string reportTime;
		protected string elementList;
		protected int elementNumber;
		protected string sqlStatement;
		protected string reportTemplatePath;
		protected string pageBase;
		protected static int tabIndex = 1;

		#endregion

		protected void init(){
			reportName = ReportName;
			reportTime = TimeIn.Replace(",","");
			reportLocationId = LocationIn.Replace(",","");
			elementList = ElementList;
			reportLocationName = Ndb8.Business.KDReport.getLocationName(reportLocationId);
		}
		public SFReport(){
		}
		public SFReport(string _reportName,string _reportTime,string _reportLocation, string _elementList){
			this.reportName = _reportName;
			this.reportTime = _reportTime;
			this.reportLocationId = _reportLocation;
			this.elementList = _elementList;
			this.reportLocationName = Ndb8.Business.KDReport.getLocationName(_reportLocation);
		}
		public static DataSet executeSQLDataSet(string _sqlStatement){
			SqlConnection conObj = new SqlConnection(Ndb8.Common.NdbConfiguration.ConnectionString);
			SqlCommand sqlCommand = new SqlCommand();
			sqlCommand.Connection = conObj;
			sqlCommand.CommandTimeout = 10000;
			sqlCommand.CommandType = CommandType.Text;
			sqlCommand.CommandText = SqlAccess.ConvertCommandText(conObj, _sqlStatement);
			SqlDataAdapter da = new SqlDataAdapter(sqlCommand);
			DataSet ds = new DataSet();
			da.Fill(ds);
			return ds;
		}
		override protected void GetTimeList(){
		}
		override protected void GetLocationList() {
		}
	}

	public class NdbSF7 : SFReport {
		protected string[] timeArray;
		int timeNumber;
		string timeList;
			
		public NdbSF7(string _reportName,string _reportTime,string _reportLocation, string _elementList):base(_reportName,_reportTime,_reportLocation,_elementList){
			timeNumber = 13;
			timeArray = new string[timeNumber];
			for(int i=10;i<=12;i++) timeArray[i-10]= (Int32.Parse(reportTime)*100 -100 + i).ToString();
			for(int i=1;i<=9;i++) timeArray[i+2]= (Int32.Parse(reportTime)*100 + i).ToString();
			timeArray[12] = reportTime;
			timeList = "";
			for(int i=0;i<timeNumber;i++) timeList += timeArray[i] + ",";
			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}

		private new void init(){
			//LocationIn = "0";
			base.init();
			timeNumber = 13;
			timeArray = new string[timeNumber];
			for(int i=10;i<=12;i++) timeArray[i-10]= (Int32.Parse(reportTime)*100 - 100 + i).ToString();
			for(int i=1;i<=9;i++) timeArray[i+2]= (Int32.Parse(reportTime)*100 + i).ToString();
			timeArray[12] = reportTime;
			timeList = "";
			for(int i=0;i<timeNumber;i++) timeList += timeArray[i] + ",";
			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}

		public NdbSF7() {
		}

		private DataSet getReportData(string measureType){
			// sql statement template
			string sqlStatementTemplate = @"
				SELECT $COLUMNLIST$
				FROM (
				SELECT * FROM @MeasureTime
				) MM RIGHT JOIN (
				SELECT * FROM FSplitElement('$ELEMENTLIST$')
				) NN ON MM.ElementId = NN.ElementId
				GROUP BY NN.ElementId
				ORDER BY NN.ElementId
			";
			// build column list sub-sql statement
			string sqlColumn = "";
			for(int i=0;i<timeNumber;i++){
				sqlColumn += "SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END) T"+timeArray[i]+", ";
				sqlColumn += "(CASE WHEN (SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN CAST(IsUserEstimate AS int) END ) > 0) THEN 'b' ELSE '' END)+(CASE WHEN (SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN CAST(IsSystemEstimate AS int) END ) > 0) THEN 'a' ELSE '' END) Est"+timeArray[i];
				//sqlColumn += "CASE WHEN (SUM(cast(IsUserEstimate AS int)) > 0 AND SUM(cast(IsSystemEstimate AS int)) > 0) THEN 'BE' WHEN (SUM(cast(IsUserEstimate AS int)) > 0) THEN 'B' WHEN (SUM(cast(IsSystemEstimate AS int)) > 0) THEN 'E' ELSE NULL END Est"+timeArray[i];
				if(i<timeNumber-1) sqlColumn += " ,";
			}
			
			if (measureType == "DOLLAR"){
				this.elementList = "50001,50003,50005,50013,50015,50017,50025,50027,50029,50037,50039,50041,50049,50051,50053,50061,50063,50065,50073,50075,50077,50085,50087,50089,50097,50099,50101,50109,50111,50113,50121,50123,50125,50133,50135,50137,50145,50147,50149,50157,50159,50161,50169,50171,50173,50181,50183,50185,50193,50195,50197,50205,50207,50209";
			}
			else{
				this.elementList = "50007,50009,50011,50019,50021,50023,50031,50033,50035,50043,50045,50047,50055,50057,50059,50067,50069,50071,50079,50081,50083,50091,50093,50095,50103,50105,50107,50115,50117,50119,50127,50129,50131,50139,50141,50143,50151,50153,50155,50163,50165,50167,50175,50177,50179,50187,50189,50191,50199,50201,50203,50211,50213,50215";
			}
			sqlStatement = sqlStatementTemplate.Replace("$ELEMENTLIST$",this.elementList);
			sqlStatement = sqlStatement.Replace("$TIMELIST$",timeList);
			sqlStatement = sqlStatement.Replace("$COLUMNLIST$",sqlColumn);
			sqlStatement = sqlStatement.Replace("$LOCATION$",this.LocationIn);

			NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, timeList, this.LocationIn);
			sqlStatement = ndbQuery.Sql + sqlStatement;
			return executeSQLDataSet(sqlStatement);
		}

		public override SAExcelApplication GenerateWorkBook() {
			init();
			DataSet dataDollar = getReportData("DOLLAR");
			DataSet dataPound = getReportData("POUND");

			reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/"+this.reportName+".xlsx";
			xlw.Open(reportTemplatePath);

			xlw.set_DataSource("dollarTitle", 1, "SF7 - PCIMS/WBSCM: DOLLARS ($), "+reportLocationName+", FY "+reportTime);
			xlw.set_DataSource("poundTitle", 1, "SF7 - PCIMS/WBSCM: POUNDS (#), "+reportLocationName+", FY "+reportTime);
			xlw.set_DataSource("topTitle", 1, "NATIONAL DATA BANK, VERSION 8.2 - "+DataBaseName);
			xlw.set_DataSource("dataDollar", 65000, dataDollar);
			//xlw.set_DataSource("dataDollar", 65000, dataDollar);

			// convert to application
			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

			xlApp = xlw.Process("out.xlsx", SAProcessMethod.saProcessOpenForScripting, 0);
			SAWorksheet sheet1 = xlApp.Worksheets[1];
			SAWorksheet sheet2 = xlApp.Worksheets[2];

			for (int rowIndex = 0;rowIndex < dataDollar.Tables[0].Rows.Count;rowIndex++){
				for(int colIndex = 0;colIndex <dataDollar.Tables[0].Columns.Count;colIndex++){
                    //string dollarValue = dataDollar.Tables[0].Rows[rowIndex][dataDollar.Tables[0].Columns[colIndex]].ToString();
                    //string poundValue = dataPound.Tables[0].Rows[rowIndex][dataPound.Tables[0].Columns[colIndex]].ToString();
                    //sheet1.Cells[4+rowIndex, 3+colIndex].Value = dollarValue;
                    //sheet2.Cells[4+rowIndex, 3+colIndex].Value = poundValue;
                    sheet1.Cells[4 + rowIndex, 3 + colIndex].Value = dataDollar.Tables[0].Rows[rowIndex][dataDollar.Tables[0].Columns[colIndex]];
                    sheet2.Cells[4 + rowIndex, 3 + colIndex].Value = dataPound.Tables[0].Rows[rowIndex][dataPound.Tables[0].Columns[colIndex]];
				}
			}

			// edit footer
			SetFooter();
			sheet2.PageSetup.LeftFooter = sheet1.PageSetup.LeftFooter;
			sheet2.PageSetup.CenterFooter = sheet1.PageSetup.CenterFooter;
			sheet2.PageSetup.RightFooter = sheet1.PageSetup.RightFooter;
			
			//System.Runtime.InteropServices.Marshal.ReleaseComObject(xlw);
			return xlApp;
		}
	}
}
