/*	FOOD DISTRIBUTION PROGRAM ON INDIAN RESERVATIONS : PERSONS PARTICIPATING
 *  JB 02/10/2007
 */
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

	public class NdbIRPART : SCReport 
	{
		protected string[] timeArray;
		int timeNumber;
		string timeList;
		int reportTimeYear;
		int reportCYMonth;
		string reportTimeType;
		bool pre = true;


		public NdbIRPART(string _reportName,string _reportTime,string _elementList):base(_reportName,_reportTime,"0",_elementList)
		{
			if(reportTime.Length == 4) 
			{
				reportTimeYear = Int32.Parse(reportTime);
				reportCYMonth = reportTimeYear;
				reportTimeType = "Y";
			}
			

			timeNumber = 6;
			timeList = "";
			timeArray = new string[timeNumber];
			for(int i=1;i<=timeNumber;i++)
			{
				switch(reportTimeType) 
				{
					case "Y":
						timeArray[i] = (reportCYMonth-timeNumber+i+1).ToString();
						break;
					
				}
				timeList += timeArray[i] + ",";
			}
			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}

		private new void init()
		{
			LocationIn = "0";
			//base.init();
			reportName = ReportName;
			string datenow = System.DateTime.Today.Date.ToString("yyyyMMdd");
			int newyear = Convert.ToInt32(datenow.Substring(4,4));
			if(newyear > 1125)	//on November 26th show new year
                reportTime = datenow.Substring(0,4);
			else
				reportTime = (Convert.ToInt32(datenow.Substring(0,4))-1).ToString();

            //-----------------------------------
            //CER 2621
            if (TimeIn != "")
            {
                if (int.Parse(TimeIn.Substring(4, 2)) >= 9)
                    reportTime = (int.Parse(TimeIn.Substring(0, 4))).ToString();
                else
                    reportTime = (int.Parse(TimeIn.Substring(0, 4)) - 1).ToString();

                reportTimeYear = Int32.Parse(reportTime);
                reportCYMonth = reportTimeYear;
                reportTimeType = "Y";
            }
            //-----------------------------------

            if (newyear > 0331&&newyear<1001)	//for preliminary
				pre = false;
			reportLocationId = LocationIn.Replace(",","");
			elementList = "16003";
			reportLocationName = Ndb8.Business.KDReport.getLocationName(reportLocationId);
			if(reportTime.Length == 4) 
			{
				reportTimeYear = Int32.Parse(reportTime);
				reportCYMonth = reportTimeYear;
				reportTimeType = "Y";
			}
			
			timeNumber = 6;
			timeList = "";
			timeArray = new string[timeNumber];
			for(int i=0;i<timeNumber;i++)
			{
				switch(reportTimeType) 
				{
					case "Y":
						timeArray[i] = (reportCYMonth-timeNumber+i+1).ToString();
						break;
					
				}
				timeList += timeArray[i] + ",";
			}
			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}
		public NdbIRPART() 
		{
		}

		private DataSet getReportData(string locationType)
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
			for(int i=0;i<timeNumber;i++)
			{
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
			if(locationType == "STATE")
			{
				string stateList = "";
				string sqlStateList = "SELECT * FROM TState S WHERE (RegionId <> -1) OR (RegionId = -1 AND StateId IN ('80','81','82','85'))";
				DataSet stateListDS = executeSQLDataSet(sqlStateList);
				foreach ( DataRow row in stateListDS.Tables[0].Rows)
				{
					stateList += row["StateId"] +",";
				}
				locationList = stateList.Remove(stateList.LastIndexOf(","),1);
			}
			else
			{
				locationList = "0";
			}
			sqlStatement = sqlStatement.Replace("$LOCATION$",locationList);
			if(locationType == "STATE")
			{
				sqlStatement = "SELECT S.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TState S ON D.LocationId = S.StateId ORDER BY S.StateId";
			}
			else
			{
				sqlStatement = "SELECT 'U. S.' Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D";
			}
			NdbQuery ndbQuery = new NdbQuery("Preload", this.elementList, this.timeList, locationList);
			/*if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
				(NdbUser.ShowAnalysisToCurrentMonth()))
			{
				Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
				sqlStatement = lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + sqlStatement;
			}
			else*/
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
			object[,] header = new Object[1,timeNumber];
			for(int i=0;i<timeNumber;i++) {
				switch(reportTimeType) {
					case "Y":
						header[0,i] = "FY "+timeArray[i];
						break;
					
				}
			}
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
			sheet.Cells[2,1].Value = "(Data as of " + monthName[System.DateTime.Today.Month-1] +" " + System.DateTime.Today.Day.ToString()+ ", " + System.DateTime.Today.Year.ToString()+")";
			//sheet.Cells[3,1].Value = "State/Territory";

			for(int row = 5; row < count + 5; row ++) //start row 5
			{
				//eliminated no data row
				if((sheet.Cells[row,2].Value.ToString().Equals("--")||sheet.Cells[row,2].Value.ToString().Equals("0"))&&
					(sheet.Cells[row,3].Value.ToString().Equals("--")||sheet.Cells[row,3].Value.ToString().Equals("0"))&&
					(sheet.Cells[row,4].Value.ToString().Equals("--")||sheet.Cells[row,4].Value.ToString().Equals("0"))&&
					(sheet.Cells[row,5].Value.ToString().Equals("--")||sheet.Cells[row,5].Value.ToString().Equals("0"))&&
					(sheet.Cells[row,6].Value.ToString().Equals("--")||sheet.Cells[row,6].Value.ToString().Equals("0")))
				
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
						if(!sheet.Cells[row,5].Value.ToString().Equals("--"))
							A[3] = A[3] + Convert.ToInt32(sheet.Cells[row,5].Value);
						if(!sheet.Cells[row,6].Value.ToString().Equals("--"))
							A[4] = A[4] + Convert.ToInt32(sheet.Cells[row,6].Value);
					}
					else if(sheet.Cells[row,1].Value.ToString().Substring(0,3).Equals("DOD")) //DOD other row
					{
						if(!sheet.Cells[row,2].Value.ToString().Equals("--"))
							A[0] = A[0] + Convert.ToInt32(sheet.Cells[row,2].Value);
						if(!sheet.Cells[row,3].Value.ToString().Equals("--"))
							A[1] = A[1] + Convert.ToInt32(sheet.Cells[row,3].Value);
						if(!sheet.Cells[row,4].Value.ToString().Equals("--"))
							A[2] = A[2] + Convert.ToInt32(sheet.Cells[row,4].Value);
						if(!sheet.Cells[row,5].Value.ToString().Equals("--"))
							A[3] = A[3] + Convert.ToInt32(sheet.Cells[row,5].Value);
						if(!sheet.Cells[row,6].Value.ToString().Equals("--"))
							A[4] = A[4] + Convert.ToInt32(sheet.Cells[row,6].Value);
						sheet.Cells.set_RowHeight(row,0);
					}
					if(sheet.Cells[row,2].Value.ToString().Equals("--"))
						sheet.Cells[row,2].Value = 0;
					if(sheet.Cells[row,3].Value.ToString().Equals("--"))
						sheet.Cells[row,3].Value = 0;
					if(sheet.Cells[row,4].Value.ToString().Equals("--"))
						sheet.Cells[row,4].Value = 0;
					if(sheet.Cells[row,5].Value.ToString().Equals("--"))
						sheet.Cells[row,5].Value = 0;
					if(sheet.Cells[row,6].Value.ToString().Equals("--"))
						sheet.Cells[row,6].Value = 0;
				}
			}
			if(dodrow!=0)
			{
				sheet.Cells[dodrow,2].Value = A[0];	// rewrite DOD data
				sheet.Cells[dodrow,3].Value = A[1];
				sheet.Cells[dodrow,4].Value = A[2];
				sheet.Cells[dodrow,5].Value = A[3];
				sheet.Cells[dodrow,6].Value = A[4];
			}
			if(!pre)
				sheet.Cells[4,6].Value = null;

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
			formatWholePage( 13, xlApp.Worksheets[1], formatString);
		}

	}
}