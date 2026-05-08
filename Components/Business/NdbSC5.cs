using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbSC5 : SCReport {
		protected string[] timeArray;
		int timeNumber;
		string timeList;

        //CR 2212
        NdbSC4 sc4 = new NdbSC4();
        bool SpecialHandle;
        
		public NdbSC5(string _reportName,string _reportTime,string _elementList):base(_reportName,_reportTime,"0",_elementList){
			timeNumber = 13;
			timeArray = new string[timeNumber];
			for(int i=10;i<=12;i++) timeArray[i-10]= ((Int32.Parse(reportTime)-1)*100 + i).ToString();
			for(int i=1;i<=9;i++) timeArray[i+2]= (Int32.Parse(reportTime)*100 + i).ToString();
			timeArray[12] = reportTime;
			timeList = "";
			for(int i=0;i<timeNumber;i++) timeList += timeArray[i] + ",";
			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
		}

		private new void init(){
			LocationIn = "0";
			base.init();
			timeNumber = 13;
			timeArray = new string[timeNumber];
			for(int i=10;i<=12;i++) timeArray[i-10]= ((Int32.Parse(reportTime)-1)*100 + i).ToString();
			for(int i=1;i<=9;i++) timeArray[i+2]= (Int32.Parse(reportTime)*100 + i).ToString();
			timeArray[12] = reportTime;
			timeList = "";
			for(int i=0;i<timeNumber;i++) timeList += timeArray[i] + ",";
			timeList = timeList.Remove(timeList.LastIndexOf(","),1);

            //CR 2212 added
            SpecialHandle = sc4.CheckElementIdsForSH(this.ElementList);
		}
		public NdbSC5() {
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

            ////CR 2212
            //NdbSC4 sc4 = new NdbSC4();

			for(int i=0;i<timeNumber;i++){
				//sqlColumn += "SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END) T"+timeArray[i]+", " ;
                //sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '" + timeArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' ";
                
                //CR 2212
                //sqlColumn += "CASE when CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '" + timeArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN " + sc4.GetSubQuery(this.ReportName, reportTime, reportTime, LocationIn, this.elementList, this.DataBaseName) + " ";
                sqlColumn += "CASE when CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '" + timeArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN " + (SpecialHandle ? sc4.GetSubQuery(this.ReportName, timeArray[i], timeArray[i], LocationIn, this.elementList, this.DataBaseName) : "'--'")+ " ";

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
				locationList = stateList.Remove(stateList.LastIndexOf(","),1);
			}
			else if(locationType == "DOD"){
				locationList = "80,81,82,85";
			}
			else{
				locationList = location.ToString();
			}
			sqlStatement = sqlStatement.Replace("$LOCATION$",locationList);
			if(locationType == "STATE" || locationType == "DOD"){
				sqlStatement = "SELECT S.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TState S ON D.LocationId = S.StateId ORDER BY S.StateId";
			}
			else if(locationType == "REGION"){
				sqlStatement = "SELECT R.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TRegion R ON D.LocationId = R.RegionId";
			}
			else{
				sqlStatement = "SELECT 'U. S.' Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D";
			}
			NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, timeList, locationList);
            ndbQuery.IsSC4 = false; //CR 2186
            ndbQuery.IsSC5 = true; //CR 2230
			if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
				(NdbUser.ShowAnalysisToCurrentMonth()))
				sqlStatement = ConvertSQLToCurrentMonth(ndbQuery.Sql) + sqlStatement;
			else
				sqlStatement = ndbQuery.Sql + sqlStatement;
			return executeSQLDataSet(sqlStatement);
		}

        private DataSet getReportDataUS(string locationType, int location)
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
            for (int i = 0; i < timeNumber; i++)
            {
                //sqlColumn += "SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END) T"+timeArray[i]+", " ;
                sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '" + timeArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' ";
                sqlColumn += "	   ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '" + timeArray[i] + "') THEN MM.CellValue ELSE NULL END)) END T" + timeArray[i] + ", ";
                sqlColumn += "CASE WHEN SUM(CASE WHEN (MM.TimeId = '" + timeArray[i] + "') THEN MM.IsUserEstimate ELSE NULL END) > 0 THEN 'b' ";
                sqlColumn += " WHEN SUM(CASE WHEN (MM.TimeId = '" + timeArray[i] + "') THEN MM.IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE NULL END [EFT" + timeArray[i] + "],";
            }
            sqlColumn = sqlColumn.EndsWith(",") ? sqlColumn.Substring(0, sqlColumn.Length - 1) : sqlColumn;
            sqlStatement = sqlStatementTemplate.Replace("$ELEMENTLIST$", this.elementList);
            sqlStatement = sqlStatement.Replace("$TIMELIST$", timeList);
            sqlStatement = sqlStatement.Replace("$COLUMNLIST$", sqlColumn);
            string locationList = "";
            if (locationType == "STATE")
            {
                string stateList = "";
                string sqlStateList = "SELECT * FROM TState S INNER JOIN TRegion R ON S.RegionId = R.RegionId WHERE R.RegionId = " + location.ToString();
                DataSet stateListDS = executeSQLDataSet(sqlStateList);
                foreach (DataRow row in stateListDS.Tables[0].Rows)
                {
                    stateList += row["StateId"] + ",";
                }
                locationList = stateList.Remove(stateList.LastIndexOf(","), 1);
            }
            else if (locationType == "DOD")
            {
                locationList = "80,81,82,85";
            }
            else
            {
                locationList = location.ToString();
            }
            sqlStatement = sqlStatement.Replace("$LOCATION$", locationList);
            if (locationType == "STATE" || locationType == "DOD")
            {
                sqlStatement = "SELECT S.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TState S ON D.LocationId = S.StateId ORDER BY S.StateId";
            }
            else if (locationType == "REGION")
            {
                sqlStatement = "SELECT R.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TRegion R ON D.LocationId = R.RegionId";
            }
            else
            {
                sqlStatement = "SELECT 'U. S.' Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D";
            }
            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, reportTime, locationList);
            ndbQuery.IsSC4 = true;  //CR 2186
            if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
                (NdbUser.ShowAnalysisToCurrentMonth()))
                sqlStatement = ConvertSQLToCurrentMonth(ndbQuery.Sql) + sqlStatement;
            else
                sqlStatement = ndbQuery.Sql + sqlStatement;
            return executeSQLDataSet(sqlStatement);
        }

        //CR 2243
        private DataSet getReportDataS(string locationType, int location)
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
            string locationList = "";
            if (locationType == "STATE")
            {
                string stateList = "";
                string sqlStateList = "SELECT * FROM TState S INNER JOIN TRegion R ON S.RegionId = R.RegionId WHERE R.RegionId = " + location.ToString();
                DataSet stateListDS = executeSQLDataSet(sqlStateList);
                foreach (DataRow row in stateListDS.Tables[0].Rows)
                {
                    stateList += row["StateId"] + ",";
                }
                locationList = stateList.Remove(stateList.LastIndexOf(","), 1);
            }
            else if (locationType == "DOD")
            {
                locationList = "80,81,82,85";
            }
            else
            {
                locationList = location.ToString();
            }
            // build column list sub-sql statement
            string sqlColumn = "";
            for (int i = 0; i < 1; i++)
            {
                //				sqlColumn += "SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType IS NULL THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup IS NULL THEN ':' ELSE ':'+MM.ProgramGroup END = '"+elementArray[i]+"') THEN MM.CellValue ELSE NULL END) [C"+elementArray[i]+"], ";
                sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + this.elementList + "::') THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' ";
                sqlColumn += "	   ELSE CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + this.elementList + "::') THEN MM.CellValue ELSE NULL END)) END [C" + this.elementList + "::], ";
                sqlColumn += "CASE WHEN SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + this.elementList + "::') THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b' ";
                sqlColumn += " WHEN SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + this.elementList + "::') THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END [EFC" + this.elementList + "::],";
            }
            sqlColumn = sqlColumn.EndsWith(",") ? sqlColumn.Substring(0, sqlColumn.Length - 1) : sqlColumn;
            sqlStatement = sqlStatementTemplate.Replace("$ELEMENTLIST$", this.elementList);
            sqlStatement = sqlStatement.Replace("$TIMELIST$", this.reportTime.ToString());
            sqlStatement = sqlStatement.Replace("$COLUMNLIST$", sqlColumn);
            sqlStatement = sqlStatement.Replace("$LOCATION$", locationList);

            if (locationType == "STATE" || locationType == "DOD")
            {
                sqlStatement = "SELECT S.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TState S ON D.LocationId = S.StateId ORDER BY S.StateId";
            }
            else if (locationType == "REGION")
            {
                sqlStatement = "SELECT R.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TRegion R ON D.LocationId = R.RegionId";
            }
            else
            {
                sqlStatement = "SELECT 'U. S.' Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D";
            }
            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, this.reportTime.ToString(), locationList);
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
            //CR 2243
            DataSet dataSR1S = getReportDataS("STATE", -8);
            DataSet dataR1S = getReportDataS("REGION", -8);
            DataSet dataSR2S = getReportDataS("STATE", -7);
            DataSet dataR2S = getReportDataS("REGION", -7);
            DataSet dataSR3S = getReportDataS("STATE", -6);
            DataSet dataR3S = getReportDataS("REGION", -6);
            DataSet dataSR4S = getReportDataS("STATE", -5);
            DataSet dataR4S = getReportDataS("REGION", -5);
            DataSet dataSR5S = getReportDataS("STATE", -4);
            DataSet dataR5S = getReportDataS("REGION", -4);
            DataSet dataSR6S = getReportDataS("STATE", -3);
            DataSet dataR6S = getReportDataS("REGION", -3);
            DataSet dataSR7S = getReportDataS("STATE", -2);
            DataSet dataR7S = getReportDataS("REGION", -2);
            DataSet dataSR8S = getReportDataS("DOD", -1);
            DataSet dataR8S = getReportDataS("REGION", -1);

            dataR0.Tables[0].Rows[0][26] = getReportDataUS("US", 0).Tables[0].Rows[0][26];

			reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/"+this.reportName+".xlsx";
			xlw.Open(reportTemplatePath);

			// set column header info
			object[,] header = new Object[1,13];
			for(int i=10;i<=12;i++) header[0,i-10]= new DateTime(Int32.Parse(reportTime)-1,i,1).ToString("MMM yyyy");
			for(int i=1;i<=9;i++) header[0,i+2]= new DateTime(Int32.Parse(reportTime),i,1).ToString("MMM yyyy");
			header[0,12] = "FY " + reportTime;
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
            //CR 2243
            xlw.set_DataSource("dataSR1S", 65000, dataSR1S);
            xlw.set_DataSource("dataSR2S", 65000, dataSR2S);
            xlw.set_DataSource("dataSR3S", 65000, dataSR3S);
            xlw.set_DataSource("dataSR4S", 65000, dataSR4S);
            xlw.set_DataSource("dataSR5S", 65000, dataSR5S);
            xlw.set_DataSource("dataSR6S", 65000, dataSR6S);
            xlw.set_DataSource("dataSR7S", 65000, dataSR7S);
            xlw.set_DataSource("dataSR8S", 65000, dataSR8S);
            xlw.set_DataSource("dataR1S", 65000, dataR1S);
            xlw.set_DataSource("dataR2S", 65000, dataR2S);
            xlw.set_DataSource("dataR3S", 65000, dataR3S);
            xlw.set_DataSource("dataR4S", 65000, dataR4S);
            xlw.set_DataSource("dataR5S", 65000, dataR5S);
            xlw.set_DataSource("dataR6S", 65000, dataR6S);
            xlw.set_DataSource("dataR7S", 65000, dataR7S);
            xlw.set_DataSource("dataR8S", 65000, dataR8S);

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
			formatWholePage( 26, xlApp.Worksheets[1], formatString);
		}

		private string ConvertSQLToCurrentMonth(string sql)
		{
			Ndb8.Business.Lookup lookup = new Lookup();
			int CYMonthEnd = lookup.GetNdbCutOffTime(NdbConstant.DB_ANALYSIS);
			int CYMonthCurrent = lookup.IncrementCYMonthByOne(CYMonthEnd);
			string oldValue = "(M.CYMonth <= " + CYMonthEnd.ToString() + " AND E.Is366A = 0)";
			string newValue = "(M.CYMonth <= " + CYMonthCurrent.ToString() + " AND E.Is366A = 0)";
			return sql.Replace(oldValue, newValue);
		}
	}
}