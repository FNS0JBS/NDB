/* NATIONAL SCHOOL LUNCH PROGRAM: CHILDREN PARTICIPATING
 * 04-25-2007
 * */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbSLLATEST : SCReport {
		protected string[] timeArray;
		int timeNumber;
		string timeList;
		bool pre = true;

		public NdbSLLATEST(string _reportName,string _reportTime,string _elementList):base(_reportName,_reportTime,"0",_elementList){
			int CYMonth = Int32.Parse(reportTime);
			DateTime cm = new DateTime(CYMonth/100,CYMonth%100,1);
			
			DateTime pm = cm.AddMonths(-1);
			DateTime pcm = cm.AddMonths(-12);

			timeNumber = 3;
			timeList = "";
			timeArray = new string[timeNumber];
			timeArray[0] = (pcm.Year*100+pcm.Month).ToString();
			timeArray[1] = (pm.Year*100+pm.Month).ToString();
			timeArray[2] = (cm.Year*100+cm.Month).ToString();
			for(int i=0;i<timeNumber;i++){
				timeList += timeArray[i] + ",";
			}
			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}

		private new void init(){
			LocationIn = "0";
			//base.init();
			
			reportTime = TimeIn.Replace(",","");
			reportName = ReportName;
			string datenow = System.DateTime.Today.Date.ToString("yyyyMMdd");
			int newyear = Convert.ToInt32(datenow.Substring(4,4));
			if(newyear > 0331&&newyear<1001)	//for preliminary
				pre = false;
			//elementList = "1713"; CR 2585
            elementList = "60060";

            int mn = Int32.Parse(reportTime.Substring(4,2));
			int yy = Int32.Parse(reportTime.Substring(0,4));
			/*if(mn<3)
			{
				mn = 12;
				yy = yy-1;
			}
			else if(mn<6)
				mn = 3;
			else if(mn<9)
				mn = 6;
			else if(mn<12)
				mn = 9;
			else
				mn = 12;*/
			int CYMonth = yy*100 + mn;

			DateTime cm = new DateTime(CYMonth/100,CYMonth%100,1);
			
			DateTime pm = cm.AddMonths(-1);
			DateTime pcm = cm.AddMonths(-12);

			timeNumber = 3;
			timeList = "";
			timeArray = new string[timeNumber];
			timeArray[0] = (pcm.Year*100+pcm.Month).ToString();
			timeArray[1] = (pm.Year*100+pm.Month).ToString();
			timeArray[2] = (cm.Year*100+cm.Month).ToString();
			for(int i=0;i<timeNumber;i++){
				timeList += timeArray[i] + ",";
			}
			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}
		public NdbSLLATEST() {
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
				sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' ";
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
				string sqlStateList = "SELECT * FROM TState S WHERE (RegionId <> -1) OR (RegionId = -1 AND StateId IN ('80','81','82','85'))";
				DataSet stateListDS = executeSQLDataSet(sqlStateList);
				foreach ( DataRow row in stateListDS.Tables[0].Rows){
					stateList += row["StateId"] +",";
				}
				locationList = stateList.Remove(stateList.LastIndexOf(","),1);
			}
			else{
				locationList = "0";
			}
			sqlStatement = sqlStatement.Replace("$LOCATION$",locationList);
			if(locationType == "STATE"){
				sqlStatement = "SELECT S.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TState S ON D.LocationId = S.StateId ORDER BY S.StateId";
			}
			else{
				sqlStatement = "SELECT 'U. S.' Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D";
			}
			NdbQuery ndbQuery = new NdbQuery("Preload", this.elementList, this.timeList, locationList);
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
			DataSet dataSR1 = getReportData("STATE");
			DataSet dataR0 = getReportData("US");
			
			int count = dataSR1.Tables[0].Rows.Count;

			reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/"+this.reportName+".xlsx";
			xlw.Open(reportTemplatePath);

			// set column header info
			object[,] header = new Object[1,timeNumber*3+2];
			header[0,0] = new DateTime(Int32.Parse(timeArray[0].Substring(0,4)),Int32.Parse(timeArray[0].Substring(4,2)),1).ToString("MMMM");
			header[0,1] = new DateTime(Int32.Parse(timeArray[1].Substring(0,4)),Int32.Parse(timeArray[1].Substring(4,2)),1).ToString("MMMM");
			header[0,2] = new DateTime(Int32.Parse(timeArray[2].Substring(0,4)),Int32.Parse(timeArray[2].Substring(4,2)),1).ToString("MMMM");
			header[0,3] = timeArray[0].Substring(0,4);
			header[0,4] = timeArray[1].Substring(0,4);
			header[0,5] = timeArray[2].Substring(0,4);
			header[0,6] = new DateTime(Int32.Parse(timeArray[2].Substring(0,4)),Int32.Parse(timeArray[2].Substring(4,2)),1).ToString("MMM yy")+" vs " + new DateTime(Int32.Parse(timeArray[0].Substring(0,4)),Int32.Parse(timeArray[0].Substring(4,2)),1).ToString("MMM yy");
			//header[0,4] = "% Change " + header[0,0].ToString() +" - " + header[0,2].ToString();
			xlw.set_DataSource("header", 65000, header);
			xlw.set_DataSource("dataSR1", 65000, dataSR1);
			xlw.set_DataSource("dataR0", 65000, dataR0);
			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

			// convert to application
			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);
			
			SAWorksheet sheet = xlApp.Worksheets[1];
			bool fo = true; //first DOD
			int[ ] A = new int [10]; //store DOD data
			int dodrow =0;
			string[] monthName = new string[] {"January","February","March", "April", "May", "June","July", "August", "September", "October","November","December"};
			sheet.Cells[2,1].Value = "( Data as of " + monthName[System.DateTime.Today.Month-1] +" " + System.DateTime.Today.Day.ToString()+ ", " + System.DateTime.Today.Year.ToString() + " )";
			if(!pre)
			{
				sheet.Cells[5,3].Value = null;
				sheet.Cells[5,4].Value = null;
			}

			for(int row = 6; row < count + 6; row ++) //start row 5
			{
				//eliminated no data row
				if((sheet.Cells[row,2].Value.ToString().Equals("--")||sheet.Cells[row,2].Value.ToString().Equals("0"))&&
					(sheet.Cells[row,3].Value.ToString().Equals("--")||sheet.Cells[row,3].Value.ToString().Equals("0"))&&
					(sheet.Cells[row,4].Value.ToString().Equals("--")||sheet.Cells[row,4].Value.ToString().Equals("0")))
	
					sheet.Cells.set_RowHeight(row,0);
				else //change '--' to 0
				{
					if(sheet.Cells[row,1].Value.ToString().Substring(0,3).Equals("DOD")&&fo) //DOD first row
					{
						sheet.Cells[row,1].Value = "Dept. of Defense";
						dodrow = row;
						fo = false;
						if(!sheet.Cells[row,2].Value.ToString().Equals("--"))
							A[0] = A[0] + Convert.ToInt32(sheet.Cells[row,2].Value);
						if(!sheet.Cells[row,3].Value.ToString().Equals("--"))
							A[1] = A[1] + Convert.ToInt32(sheet.Cells[row,3].Value);
						if(!sheet.Cells[row,4].Value.ToString().Equals("--"))
							A[2] = A[2] + Convert.ToInt32(sheet.Cells[row,4].Value);
						
					}
					else if(sheet.Cells[row,1].Value.ToString().Substring(0,3).Equals("DOD")) //DOD other row
					{
						if(!sheet.Cells[row,2].Value.ToString().Equals("--"))
							A[0] = A[0] + Convert.ToInt32(sheet.Cells[row,2].Value);
						if(!sheet.Cells[row,3].Value.ToString().Equals("--"))
							A[1] = A[1] + Convert.ToInt32(sheet.Cells[row,3].Value);
						if(!sheet.Cells[row,4].Value.ToString().Equals("--"))
							A[2] = A[2] + Convert.ToInt32(sheet.Cells[row,4].Value);
					
						sheet.Cells.set_RowHeight(row,0);
						sheet.Cells[row, 2].Value = "";
						sheet.Cells[row, 3].Value = "";
						sheet.Cells[row, 4].Value = "";
					

					}
					if(sheet.Cells[row,2].Value.ToString().Equals("--"))
						sheet.Cells[row,2].Value = 0;
					if(sheet.Cells[row,3].Value.ToString().Equals("--"))
						sheet.Cells[row,3].Value = 0;
					if(sheet.Cells[row,4].Value.ToString().Equals("--"))
						sheet.Cells[row,4].Value = 0;
					
				}
			}
			if(dodrow!=0)
			{
				sheet.Cells[dodrow,2].Value = A[0];	// rewrite DOD data
				sheet.Cells[dodrow,3].Value = A[1];
				sheet.Cells[dodrow,4].Value = A[2];
				
			}
		
			// edit footer
			SetFooter();
			// post formatting
			SACells cells = xlApp.Worksheets[tabIndex].Cells;
			// format the report element name
			//cells[3,1].Value = cells[3,1].Value.ToString().Replace("$ElementName$",this.elementList).ToUpper();
			//cells[3,1].Value = getElementDescription(this.elementList.ToUpper());
			
			formatDecimalElements();
			return xlApp;
		}


		protected override void formatElementCol(int elementIndex, string formatString) {
			formatWholePage( 6, xlApp.Worksheets[1], formatString);
		}
	}
}