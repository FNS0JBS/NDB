using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Collections.Generic;

namespace Ndb8.Business {

    //CR 2699
    public class NdbDCPR : SCReport {
        protected string[] elementArray;

       
        NdbSC4 sc4 = new NdbSC4();
        bool SpecialHandle;

        string reportPFY;

        private new void init() {
            LocationIn = "0";
            base.init();
            this.elementList = "137021,146002,147001";
            

            this.elementArray = elementList.Split(new Char[] { ',' });
            this.elementNumber = this.elementArray.Length;
            for (int i = 0; i < this.elementNumber; i++) {
                this.elementArray[i].Trim();
                if (elementArray[i].IndexOf(':') < 0) elementArray[i] = elementArray[i] + "::";
            }


            reportPFY = (Convert.ToInt32(this.reportTime.ToString()) - 1).ToString();


           
            SpecialHandle = sc4.CheckElementIdsForSH(this.ElementList);
        }

        public NdbDCPR() {
        }

        public NdbDCPR(string _reportName, string _reportTime, string _elementList) : base(_reportName, _reportTime, "0", _elementList) {
            this.elementArray = _elementList.Split(new Char[] { ',' });
            this.elementNumber = this.elementArray.Length;
            for (int i = 0; i < this.elementNumber; i++) this.elementArray[i].Trim();
        }

        private DataSet getReportData(string locationType, int location) {
            // sql statement template
            string sqlStatementTemplate = @"
				SELECT NN.LocationId, 
					$COLUMNLIST$
				FROM (
				SELECT * FROM @MeasureTime
				) MM RIGHT JOIN (
				SELECT * FROM FSplitLocationString('$LOCATION$')
				) NN ON MM.LocationId = NN.LocationId
				GROUP BY NN.LocationId--, MM.ElementId
			";
            string locationList = "";
            if (locationType == "STATE") {
                string stateList = "";
                string sqlStateList = "SELECT * FROM TState S INNER JOIN TRegion R ON S.RegionId = R.RegionId WHERE R.RegionId = " + location.ToString();
                DataSet stateListDS = executeSQLDataSet(sqlStateList);
                foreach (DataRow row in stateListDS.Tables[0].Rows) {
                    stateList += row["StateId"] + ",";
                }
                locationList = stateList.Remove(stateList.LastIndexOf(","), 1);
            }
            
            else {
                locationList = location.ToString();
            }
            // build column list sub-sql statement
            string sqlColumn = "";

           
            for (int i = 0; i < elementNumber; i++) {
               
                sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + elementArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN " + (SpecialHandle ? sc4.GetSubQuery(this.ReportName, reportTime, reportTime, locationType == "REGION" || locationType == "US" ? location.ToString() : "", elementArray[i], this.DataBaseName) : "'--'") + " ";

                sqlColumn += "	   ELSE CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + elementArray[i] + "') THEN MM.CellValue ELSE NULL END)) END [C" + elementArray[i] + "], ";
                sqlColumn += "CASE WHEN SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + elementArray[i] + "') THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b' ";
                sqlColumn += " WHEN SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + elementArray[i] + "') THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END [EFC" + elementArray[i] + "],";
            }
            sqlColumn = sqlColumn.EndsWith(",") ? sqlColumn.Substring(0, sqlColumn.Length - 1) : sqlColumn;
            sqlStatement = sqlStatementTemplate.Replace("$ELEMENTLIST$", this.elementList);
            sqlStatement = sqlStatement.Replace("$TIMELIST$", this.reportTime.ToString());

            sqlStatement = sqlStatement.Replace("$COLUMNLIST$", sqlColumn);
            sqlStatement = sqlStatement.Replace("$LOCATION$", locationList);

            if (locationType == "STATE" || locationType == "DOD") {
                sqlStatement = "SELECT S.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TState S ON D.LocationId = S.StateId ORDER BY S.StateId";
            }
            else if (locationType == "REGION") {
                sqlStatement = "SELECT R.Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D INNER JOIN TRegion R ON D.LocationId = R.RegionId";
            }
            else {
                sqlStatement = "SELECT 'U. S.' Name, D.* FROM \n ( \n" + sqlStatement + "\n ) D";
            }

            NdbQuery ndbQuery = new NdbQuery("PRELOAD", this.elementList, this.reportTime.ToString(), locationList);

                      
            sqlStatement = ndbQuery.Sql + sqlStatement;
            return executeSQLDataSet(sqlStatement);
        }


        private DataSet getReportDataP(string locationType, int location)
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
				GROUP BY NN.LocationId--, MM.ElementId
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
            
            else
            {
                locationList = location.ToString();
            }
            // build column list sub-sql statement
            string sqlColumn = "";

           
            for (int i = 0; i < elementNumber; i++)
            {
               sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + elementArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN " + (SpecialHandle ? sc4.GetSubQuery(this.ReportName, reportTime, reportTime, locationType == "REGION" || locationType == "US" ? location.ToString() : "", elementArray[i], this.DataBaseName) : "'--'") + " ";

                sqlColumn += "	   ELSE CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + elementArray[i] + "') THEN MM.CellValue ELSE NULL END)) END [C" + elementArray[i] + "], ";
                sqlColumn += "CASE WHEN SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + elementArray[i] + "') THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b' ";
                sqlColumn += " WHEN SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + elementArray[i] + "') THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END [EFC" + elementArray[i] + "],";
            }
            sqlColumn = sqlColumn.EndsWith(",") ? sqlColumn.Substring(0, sqlColumn.Length - 1) : sqlColumn;
            sqlStatement = sqlStatementTemplate.Replace("$ELEMENTLIST$", this.elementList);
            sqlStatement = sqlStatement.Replace("$TIMELIST$", reportPFY);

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

            NdbQuery ndbQuery = new NdbQuery("PRELOAD", this.elementList, reportPFY, locationList);

                    
            sqlStatement = ndbQuery.Sql + sqlStatement;
            return executeSQLDataSet(sqlStatement);
        }
        public override SAExcelApplication GenerateWorkBook() {
            init();
            DataSet dataSR1 = getReportData("STATE", -8);
            DataSet dataR1 = getReportData("REGION", -8);
            DataSet dataSR2 = getReportData("STATE", -7);
            DataSet dataR2 = getReportData("REGION", -7);
            DataSet dataSR3 = getReportData("STATE", -6);
            DataSet dataR3 = getReportData("REGION", -6);
            DataSet dataSR4 = getReportData("STATE", -5);
            DataSet dataR4 = getReportData("REGION", -5);
            DataSet dataSR5 = getReportData("STATE", -4);
            DataSet dataR5 = getReportData("REGION", -4);
            DataSet dataSR6 = getReportData("STATE", -3);
            DataSet dataR6 = getReportData("REGION", -3);
            DataSet dataSR7 = getReportData("STATE", -2);
            DataSet dataR7 = getReportData("REGION", -2);
            //DataSet dataSR8 = getReportData("DOD", -1);
            //DataSet dataR8 = getReportData("REGION", -1);
            DataSet dataR0 = getReportData("US", 0);

            DataSet dataSR11= getReportDataP("STATE", -8); 
            DataSet dataR11= getReportDataP("REGION", -8);
            DataSet dataSR21= getReportDataP("STATE", -7);
            DataSet dataR21= getReportDataP("REGION", -7);
            DataSet dataSR31= getReportDataP("STATE", -6);
            DataSet dataR31= getReportDataP("REGION", -6);
            DataSet dataSR41= getReportDataP("STATE", -5);
            DataSet dataR41= getReportDataP("REGION", -5);
            DataSet dataSR51= getReportDataP("STATE", -4);
            DataSet dataR51= getReportDataP("REGION", -4);
            DataSet dataSR61= getReportDataP("STATE", -3);
            DataSet dataR61= getReportDataP("REGION", -3);
            DataSet dataSR71= getReportDataP("STATE", -2);
            DataSet dataR71= getReportDataP("REGION", -2);
            //DataSet dataSR81= getReportDataP("DOD", -1);
            //DataSet dataR81= getReportDataP("REGION", -1);
            DataSet dataR01= getReportDataP("US", 0);

          
            reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath("template/" + this.reportName + ".xlsx");
            xlw.Open(reportTemplatePath);

            xlw.set_DataSource("dataSR1", 65000, dataSR1);
            xlw.set_DataSource("dataSR2", 65000, dataSR2);
            xlw.set_DataSource("dataSR3", 65000, dataSR3);
            xlw.set_DataSource("dataSR4", 65000, dataSR4);
            xlw.set_DataSource("dataSR5", 65000, dataSR5);
            xlw.set_DataSource("dataSR6", 65000, dataSR6);
            xlw.set_DataSource("dataSR7", 65000, dataSR7);
            //xlw.set_DataSource("dataSR8", 65000, dataSR8);
            xlw.set_DataSource("dataR1", 65000, dataR1);
            xlw.set_DataSource("dataR2", 65000, dataR2);
            xlw.set_DataSource("dataR3", 65000, dataR3);
            xlw.set_DataSource("dataR4", 65000, dataR4);
            xlw.set_DataSource("dataR5", 65000, dataR5);
            xlw.set_DataSource("dataR6", 65000, dataR6);
            xlw.set_DataSource("dataR7", 65000, dataR7);
            //xlw.set_DataSource("dataR8", 65000, dataR8);
            xlw.set_DataSource("dataR0", 65000, dataR0);


            xlw.set_DataSource("dataSR11", 65000, dataSR11);
            xlw.set_DataSource("dataSR21", 65000, dataSR21);
            xlw.set_DataSource("dataSR31", 65000, dataSR31);
            xlw.set_DataSource("dataSR41", 65000, dataSR41);
            xlw.set_DataSource("dataSR51", 65000, dataSR51);
            xlw.set_DataSource("dataSR61", 65000, dataSR61);
            xlw.set_DataSource("dataSR71", 65000, dataSR71);
            //xlw.set_DataSource("dataSR81", 65000, dataSR81);
            xlw.set_DataSource("dataR11", 65000, dataR11);
            xlw.set_DataSource("dataR21", 65000, dataR21);
            xlw.set_DataSource("dataR31", 65000, dataR31);
            xlw.set_DataSource("dataR41", 65000, dataR41);
            xlw.set_DataSource("dataR51", 65000, dataR51);
            xlw.set_DataSource("dataR61", 65000, dataR61);
            xlw.set_DataSource("dataR71", 65000, dataR71);
            //xlw.set_DataSource("dataR81", 65000, dataR81);
            xlw.set_DataSource("dataR01", 65000, dataR01);

            reportTime = "School Year " + reportPFY + " - " + this.reportTime.ToString();
            xlw.set_DataSource("reportTime", 65000, reportTime);
            //get header column information
            //object[,] header = new Object[1, elementNumber];
            ////for (int i = 0; i < elementNumber; i++) header[0, i] = getElementDescription(elementArray[i]);
            //xlw.set_DataSource("header", 65000, header);
            xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
            xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

                  

            // convert to application
            xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);
            //System.Runtime.InteropServices.Marshal.ReleaseComObject(xlw);
            // edit footer
            SetFooter();
            // late formatting-- hard coded, need to be improved later on
            SACells cells = xlApp.Worksheets[tabIndex].Cells;
           

            formatDecimalElements();

            //CR 2398
            //only highlight states when user chose a "yearly" level timepoint. and all elements are from SNAP program.
            if (this.reportTime.Length == 4 && checkIfAllElementsInSNAP(this.elementList))
            {
                int rowOffset = 4;
                highlightStateWithIncompleteData(this.xlApp, this.elementList, -8, rowOffset, Convert.ToInt32(this.reportTime), this.DataBaseName);
                rowOffset = rowOffset + dataSR1.Tables[0].Rows.Count + 2;
                highlightStateWithIncompleteData(this.xlApp, this.elementList, -7, rowOffset, Convert.ToInt32(this.reportTime), this.DataBaseName);
                rowOffset = rowOffset + dataSR2.Tables[0].Rows.Count + 2;
                highlightStateWithIncompleteData(this.xlApp, this.elementList, -6, rowOffset, Convert.ToInt32(this.reportTime), this.DataBaseName);
                rowOffset = rowOffset + dataSR3.Tables[0].Rows.Count + 2;
                highlightStateWithIncompleteData(this.xlApp, this.elementList, -5, rowOffset, Convert.ToInt32(this.reportTime), this.DataBaseName);
                rowOffset = rowOffset + dataSR4.Tables[0].Rows.Count + 2;
                highlightStateWithIncompleteData(this.xlApp, this.elementList, -4, rowOffset, Convert.ToInt32(this.reportTime), this.DataBaseName);
                rowOffset = rowOffset + dataSR5.Tables[0].Rows.Count + 2;
                highlightStateWithIncompleteData(this.xlApp, this.elementList, -3, rowOffset, Convert.ToInt32(this.reportTime), this.DataBaseName);
                rowOffset = rowOffset + dataSR6.Tables[0].Rows.Count + 2;
                highlightStateWithIncompleteData(this.xlApp, this.elementList, -2, rowOffset, Convert.ToInt32(this.reportTime), this.DataBaseName);
                rowOffset = rowOffset + dataSR7.Tables[0].Rows.Count + 2;
                highlightStateWithIncompleteData(this.xlApp, this.elementList, -1, rowOffset, Convert.ToInt32(this.reportTime), this.DataBaseName);

            }

            return xlApp;
        }


        protected override void formatElementCol(int elementIndex, string formatString) {
            formatDecimalColumn(elementColStart + 2 * elementIndex, xlApp.Worksheets[1], formatString);
        }

       
        public static bool checkIfAllElementsInSNAP(string elementList)
        {
            //see if any selected element's partition not int that table. if not, meaning it is not SNAP programs.
            string query = @"select count(*) from (
        select distinct ElementPartition from FSplitElement('$ElementList$') except
        select distinct Partition from D2I..TProgram_FormCompleteSub) X";
            query = query.Replace("$ElementList$", elementList);
            //if result > 0 meaning some element's partition is not SNAP programs
            int result = (int)SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, query);

            return (result == 0);
        }

        public static void highlightStateWithIncompleteData(SAExcelApplication xlApp, string elementList, int regionId, int rowOffset, int fiscalYear, string database)
        {


            string query = @"
select F2.Id*2 as colNum, ST.RowNumber + @rowOffset as rowNum, ST.StateId, X.Completed from FSplitElement('$ElementList$') F2
cross join (select ROW_NUMBER() OVER(ORDER BY stateId ASC) AS RowNumber,* from TState where @regionId = 0 or regionId = @regionId) ST
left join 
(
select F1.Id,F1.ElementId,ElementPartition,FiscalYear,StateId,min($Completed$) as Completed
--select * 
from FSplitElement('$ElementList$') F1
left join D2I..TProgram P on (F1.ProgramGroupType = 'B' and P.BenefitId = F1.ProgramGroup) or (F1.ProgramGroupType = 'S' and P.ProgramId = F1.ProgramGroup)
left join D2I..TelementMultiProgram EP on EP.ElementId = F1.ElementId and (@timeId between EP.CYMonthStart and EP.CYMonthEnd) and (F1.ProgramGroup = '' or EP.ProgramId = P.ProgramId)
left join D2I..TProgram_FormCompleteSub S on (
(F1.ProgramGroupType = '' and F1.ElementPartition = S.Partition and (EP.programId is null or EP.programId = S.programId)) or
(F1.ProgramGroupType = 'B' and F1.ElementPartition = S.Partition and P.ProgramId = S.programId) or
(F1.ProgramGroupType = 'S' and F1.ElementPartition = S.Partition and P.ProgramId = S.programId)) and
S.fiscalYear = @fiscalYear
group by F1.Id,F1.ElementId,ElementPartition,FiscalYear,StateId
)X 
on X.Id = F2.Id and X.StateId = ST.StateId
where (@regionId = 0 or (@regionId != -1 and ST.RegionId = @regionId) or (@regionId = -1 and ST.StateId in (80,81,82,85))) and Completed = 0
order by ST.stateId";

            string db = database == NdbConstant.DB_ANALYSIS ? "S1" : database == NdbConstant.DB_PRELOAD ? "S2" : database == NdbConstant.DB_PUBLIC ? "S3" : database == NdbConstant.DB_YEAREND ? "S2" : database == NdbConstant.DB_GREENSHEETS ? "S4" : "S1";
            query = query.Replace("$Completed$", "IsCompletedIn" + db);

            query = query.Replace("$ElementList$", elementList);
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, query, new SqlParameter[]
            {
                new SqlParameter("regionId",regionId),
                new SqlParameter("rowOffset",rowOffset),
                new SqlParameter("fiscalYear",fiscalYear),
                new SqlParameter("timeId",(fiscalYear-1)*100+10)
            });

            if (ds == null || ds.Tables[0].Rows.Count == 0) return;

            List<int> stateRow = new List<int>();
            for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
            {
                DataRow dr = ds.Tables[0].Rows[i];
                int rowNum = Convert.ToInt32(dr["rowNum"]);
                int colNum = Convert.ToInt32(dr["colNum"]);
                SACell cell = xlApp.Worksheets[1].Cells[rowNum, colNum];   //SAWorksheets is 1-based. 
                //if (cell.Value.ToString() == "--") continue;//don't do anything if cell value is "--"
                cell.Style.Font.Color = MapperUtil.GetWin32Color(xlApp.wb.Palette.GetClosestColor(192, 0, 0));    //dark red
                cell.Style.Font.Bold = 1;
                //cell.Style.BackgroundColor = MapperUtil.GetWin32Color(xlApp.wb.Palette.GetClosestColor(255,255, 0));    //yellow

                //highlight state name.
                if (!stateRow.Contains(rowNum))
                {
                    stateRow.Add(rowNum);
                    xlApp.Worksheets[1].Cells[rowNum, 1].Style.Font.Color = MapperUtil.GetWin32Color(xlApp.wb.Palette.GetClosestColor(192, 0, 0));    //dark red
                    xlApp.Worksheets[1].Cells[rowNum, 1].Style.Font.Bold = 1;
                    //xlApp.Worksheets[1].Cells[rowNum, 1].Style.BackgroundColor = MapperUtil.GetWin32Color(xlApp.wb.Palette.GetClosestColor(255, 255, 0));    //yellow
                }
            }


        }
    }
}