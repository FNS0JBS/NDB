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

    public class NdbSC6 : SCReport
    {
        protected string[] timeArray;
        int timeNumber;
        string timeList;

        //CR 2212
        NdbSC4 sc4 = new NdbSC4();
        bool SpecialHandle;

        public NdbSC6(string _reportName, string _reportTime, string _elementList)
            : base(_reportName, _reportTime, "0", _elementList)
        {
            timeNumber = 13;
            timeArray = new string[timeNumber];
            for (int i = 10; i <= 12; i++) timeArray[i - 10] = ((Int32.Parse(reportTime) - 1) * 100 + i).ToString();
            for (int i = 1; i <= 9; i++) timeArray[i + 2] = (Int32.Parse(reportTime) * 100 + i).ToString();
            timeArray[12] = reportTime;
            timeList = "";
            for (int i = 0; i < timeNumber; i++) timeList += timeArray[i] + ",";
            timeList = timeList.Remove(timeList.LastIndexOf(","), 1);
        }

        private new void init()
        {
            LocationIn = "0";
            base.init();
            timeNumber = 13;
            timeArray = new string[timeNumber];
            for (int i = 10; i <= 12; i++) timeArray[i - 10] = ((Int32.Parse(reportTime) - 1) * 100 + i).ToString();
            for (int i = 1; i <= 9; i++) timeArray[i + 2] = (Int32.Parse(reportTime) * 100 + i).ToString();
            timeArray[12] = reportTime;
            timeList = "";
            for (int i = 0; i < timeNumber; i++) timeList += timeArray[i] + ",";
            timeList = timeList.Remove(timeList.LastIndexOf(","), 1);

            //CR 2212 added
            SpecialHandle = sc4.CheckElementIdsForSH(this.ElementList);
        }
        public NdbSC6()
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

            for (int i = 0; i < timeNumber; i++)
            {
                //sqlColumn += "SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END) T"+timeArray[i]+", " ;
                //sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '"+timeArray[i]+"') THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' ";
                
                //CR 2212
                sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '" + timeArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN " + (SpecialHandle ? sc4.GetSubQuery(this.ReportName, timeArray[i], timeArray[i], LocationIn, this.elementList, this.DataBaseName) : "'--'") + " ";

                //if ((i == 2) || (i == 5) || (i == 8) || (i == 11) || (i == 12))
                //    sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '" + timeArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN '" + sc4.CheckProgramByElementId(this.elementList) + "' ";
                //else
                //    sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = '" + timeArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' ";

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
                string sqlStateList = "SELECT * FROM TState S WHERE (RegionId <> -1) OR (RegionId = -1 AND StateId IN ('80','81','82','85'))";
                DataSet stateListDS = executeSQLDataSet(sqlStateList);
                foreach (DataRow row in stateListDS.Tables[0].Rows)
                {
                    stateList += row["StateId"] + ",";
                }
                stateList = stateList.Remove(stateList.LastIndexOf(","), 1);
                locationList = stateList;
            }
            else
            {
                locationList = "0";
            }
            sqlStatement = sqlStatement.Replace("$LOCATION$", locationList);
            if (locationType == "STATE")
            {
                sqlStatement = "SELECT S.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TState S ON D.LocationId = S.StateId ORDER BY S.StateId";
            }
            else
            {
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

        private DataSet getReportDataUS(string locationType)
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
                string sqlStateList = "SELECT * FROM TState S WHERE (RegionId <> -1) OR (RegionId = -1 AND StateId IN ('80','81','82','85'))";
                DataSet stateListDS = executeSQLDataSet(sqlStateList);
                foreach (DataRow row in stateListDS.Tables[0].Rows)
                {
                    stateList += row["StateId"] + ",";
                }
                stateList = stateList.Remove(stateList.LastIndexOf(","), 1);
                locationList = stateList;
            }
            else
            {
                locationList = "0";
            }
            sqlStatement = sqlStatement.Replace("$LOCATION$", locationList);
            if (locationType == "STATE")
            {
                sqlStatement = "SELECT S.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TState S ON D.LocationId = S.StateId ORDER BY S.StateId";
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

        private DataSet getReportDataF(string locationType)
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
            string locationList = "";
            if (locationType == "STATE")
            {
                locationList = "1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23,24,25,26,27,28,29,30,31,32,33,34,35,36,37,38,39,40,41,42,43,44,45,46,47,48,49,50,51,52,53,54,55,56,75,80,81,82,85";
            }
            else
            {
                locationList = "0";
            }
            string sqlColumn = "";
            //CR 2212
            NdbSC4 sc4 = new NdbSC4();
            for (int i = 0; i < 1; i++)
            {
                //sqlColumn += "SUM(CASE WHEN (MM.ElementId = '"+elementArray[i]+"') THEN MM.CellValue ELSE NULL END) C"+elementArray[i];
                //sqlColumn += "SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType IS NULL THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup IS NULL THEN ':' ELSE ':'+MM.ProgramGroup END = '"+elementArray[i]+"') THEN MM.CellValue ELSE NULL END) [C"+elementArray[i]+"], ";
                //sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + this.elementList + "::') THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' ";

                //CR 2122
                sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + this.elementList + "::') THEN MM.CellValue ELSE NULL END)) IS NULL THEN " + (SpecialHandle ? sc4.GetSubQuery(this.ReportName, timeArray[i], timeArray[i], LocationIn, this.elementList, this.DataBaseName) : "'--'") + " ";

                //if (i == 12)
                //    sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + this.elementList + "::') THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' ";
                //else
                //    sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + this.elementList + "::') THEN MM.CellValue ELSE NULL END)) IS NULL THEN '" + sc4.CheckProgramByElementId(this.elementList) + "' ";

                sqlColumn += "	   ELSE CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + this.elementList + "::') THEN MM.CellValue ELSE NULL END)) END [C" + this.elementList + "::], ";
                sqlColumn += "CASE WHEN SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + this.elementList + "::') THEN IsUserEstimate ELSE 0 END) > 0 THEN 'b' ";
                sqlColumn += " WHEN SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + this.elementList + "::') THEN IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END [EFC" + this.elementList + "::],";
            }
            sqlColumn = sqlColumn.EndsWith(",") ? sqlColumn.Substring(0, sqlColumn.Length - 1) : sqlColumn;
            sqlStatement = sqlStatementTemplate.Replace("$ELEMENTLIST$", this.elementList);
            sqlStatement = sqlStatement.Replace("$TIMELIST$", this.reportTime.ToString());
            sqlStatement = sqlStatement.Replace("$COLUMNLIST$", sqlColumn);
            sqlStatement = sqlStatement.Replace("$LOCATION$", locationList);
            if (locationType == "STATE")
            {
                sqlStatement = "SELECT S.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TState S ON D.LocationId = S.StateId \n ORDER BY S.StateId ";
            }
            else
            {
                sqlStatement = "SELECT 'US' Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D";
            }
            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, this.reportTime.ToString(), locationList);
            ndbQuery.IsSC4 = true;  //CR 2186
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

        public override SAExcelApplication GenerateWorkBook()
        {
            init();
            DataSet dataSR1 = getReportData("STATE");
            DataSet dataSR1F = getReportDataF("STATE");
            DataSet dataR0 = getReportData("US");
            dataR0.Tables[0].Rows[0][26] = getReportDataUS("US").Tables[0].Rows[0][26];
            reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this.reportName + ".xlsx";
            xlw.Open(reportTemplatePath);

            // set column header info
            object[,] header = new Object[1, 13];
            for (int i = 10; i <= 12; i++) header[0, i - 10] = new DateTime(Int32.Parse(reportTime) - 1, i, 1).ToString("MMM yyyy");
            for (int i = 1; i <= 9; i++) header[0, i + 2] = new DateTime(Int32.Parse(reportTime), i, 1).ToString("MMM yyyy");
            header[0, 12] = "FY " + reportTime;
            xlw.set_DataSource("header", 65000, header);

            xlw.set_DataSource("dataSR1", 65000, dataSR1);
            xlw.set_DataSource("dataSR1F", 65000, dataSR1F);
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
            cells[3, 1].Value = getElementDescription(this.elementList.ToUpper());

            formatDecimalElements();
            return xlApp;
        }


        protected override void formatElementCol(int elementIndex, string formatString)
        {
            formatWholePage(26, xlApp.Worksheets[1], formatString);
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