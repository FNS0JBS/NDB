using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;


using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {
	
	public abstract class SCReport:NdbDecimalReport {
		#region data member 

		protected string reportId;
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
			elementList = ElementList.EndsWith(",") ? ElementList.Substring(0, ElementList.Length - 1) : ElementList;
			reportLocationName = Ndb8.Business.KDReport.getLocationName(reportLocationId);
		}
		public SCReport(){
		}
		public SCReport(string _reportName,string _reportTime,string _reportLocation, string _elementList){
			this.reportName = _reportName;
			this.reportTime = _reportTime;
			this.reportLocationId = _reportLocation;
			this.elementList = _elementList;
			this.reportLocationName = Ndb8.Business.KDReport.getLocationName(_reportLocation);
		}
		//CR 2270
        public static string getElementDescription(string elementItem){
			string elementDescription="";
			string sqlStatement = @"
				SELECT ED.Description+CASE WHEN PG.Description IS NULL THEN (CASE WHEN CG.Description IS NULL THEN '' ELSE ':'+ CG.Description END) ELSE ': '+PG.Description END AS Description
				FROM FSplitElement('$ELEMENTID$') E
				LEFT OUTER JOIN 
				(
				SELECT ProgramId AS ProgramGroup, B.Description+':'+CASE WHEN CHARINDEX('.', ProgramId )>0 AND CHARINDEX('.', ProgramId,5)>0 THEN SUBSTRING(ProgramId, CHARINDEX('.', ProgramId ) + 1, CHARINDEX('.', ProgramId,5)- CHARINDEX('.',ProgramId )-1) ELSE ' ' END AS Description FROM TProgram P
				INNER JOIN TBenefit B ON B.BenefitId = P.BenefitId 
				UNION
				SELECT BenefitId AS ProgramGroup, Description FROM TBenefit
				)
				PG ON PG.ProgramGroup = E.ProgramGroup
				
				LEFT OUTER JOIN
				(	
				--SELECT C.ChildID AS ProgramGroup, C.Description FROM TElement_Child EC
                --INNER JOIN TChild C ON C.ChildID = EC.ChildID
                --UNION
                --SELECT C.ChildId AS ProgramGroup, Description from TChild C

                 SELECT distinct L.LookUpId as ProgramGroup, L.Description, Left(PFFC.ElementId, 2) ElementGroup FROM TProgram_Form_FormCell PFFC INNER JOIN TFormCell FC on PFFC.FormCellId=FC.FormCellId and PFFC.ElementId IS NOT NULL
INNER JOIN TLookUp L on L.LookupTypeId=FC.LookupTypeId AND FC.FormId in ('292', '292a', '292b')  group by Left(PFFC.ElementId, 2), L.LookUpId, L.Description   


				)
				CG ON CG.ProgramGroup = E.ProgramGroup

				INNER JOIN 
				(
				SELECT ElementId, Description
				FROM (SELECT ElementId, dbo.fTrimElementDescription(Min(Description)) AS Description, Max(CYMonthStart) CYMonthStart From TElement_ElementCategory
				GROUP BY ElementId) MM
				) ED ON ED.ElementId = E.ElementId
			";
			sqlStatement = sqlStatement.Replace("$ELEMENTID$",elementItem);
			SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlStatement);
			while (reader.Read()) {
				elementDescription = reader["Description"].ToString();
			}
            reader.Close();
            return elementDescription;
		}
		public static DataSet executeSQLDataSet(string _sqlStatement){
			//			SqlConnection conObj = new SqlConnection(Ndb8.Common.NdbConfiguration.ConnectionString);
			//			SqlCommand sqlCommand = new SqlCommand();
			//			sqlCommand.Connection = conObj;
			//			sqlCommand.CommandTimeout = 10000;
			//			sqlCommand.CommandType = CommandType.Text;
			//			sqlCommand.CommandText = _sqlStatement;
			//			SqlDataAdapter da = new SqlDataAdapter(sqlCommand);
			//			DataSet ds = new DataSet();
			//			da.Fill(ds);
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, _sqlStatement);
			//return formatNullValue(ds);
			return ds;
		}
		override protected void GetTimeList(){
		}
		override protected void GetLocationList() {
		}
	}
	public class NdbSC2 : SCReport {
		protected string[] elementArray;
		protected string title;

		private new void init(){
			base.init();
			this.elementArray=elementList.Split(new Char[] {','});
			this.elementNumber = this.elementArray.Length;
			for(int i=0;i<this.elementNumber;i++) {
				this.elementArray[i].Trim();
				if(elementArray[i].IndexOf(':')<0) elementArray[i] = elementArray[i]+"::";
			}
		}
		public NdbSC2() {
			reportId = "SC2";
			title = "SC2 - UP TO 99 VARIABLES - MONTHLY/ANNUAL DATA";
		}

		public NdbSC2(string _reportName,string _reportTime,string _reportLocation, string _elementList):base(_reportName,_reportTime,_reportLocation,_elementList){
			this.elementArray=_elementList.Split(new Char[] {','});
			this.elementNumber = this.elementArray.Length;
			for(int i=0;i<this.elementNumber;i++) this.elementArray[i].Trim();
		}

		public override SAExcelApplication GenerateWorkBook() {
			init();
			// get year data set
			string timeList = "";
			int CYMonth = Int32.Parse(reportTime);
			/*Comment these lines to in order to use new source code 
			 * let start year from 1980
			 * Commented by SZheng 
			 */
 			//int timeNumber = CYMonth - 1989 + 1;
			//for(int i=0;i<timeNumber;i++){
			//	timeList += (i+1989).ToString();
			//	if(i<timeNumber-1) timeList += " ,";
			//}
			
           /*
			* Add the following new lines to let start year from 1980
			* Commented by Szheng 
			*/
			int baseYear = (CYMonth>=NdbConstant.DB_FIRSTYEAR)?NdbConstant.DB_FIRSTYEAR:NdbConstant.DB_EXTENDYEAR;
			int timeNumber = CYMonth - baseYear + 1;
			for(int i=0;i<timeNumber;i++)
			{
				timeList += (i+baseYear).ToString();
				if(i<timeNumber-1) timeList += " ,";
			}
			string sqlColumn = "";

            //CR 2212
            NdbSC4 sc4 = new NdbSC4();

            bool SpecialHandle = sc4.CheckElementIdsForSH(this.ElementList);
            
			for(int i=0;i<elementNumber;i++){
                //sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + elementArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' ";
                
                //CR 2212
                sqlColumn += "CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '" + elementArray[i] + "') THEN MM.CellValue ELSE NULL END)) IS NULL THEN " + (SpecialHandle ? sc4.GetSubQuery(this.ReportName, reportTime, reportTime, reportLocationId, elementArray[i], this.DataBaseName): "'--'") + " ";
				
                sqlColumn += "	   ELSE CONVERT(varchar(100),SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '"+elementArray[i]+"') THEN MM.CellValue ELSE NULL END)) END, ";
				sqlColumn += "CASE WHEN SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '"+elementArray[i]+"') THEN IsUserEstimate ELSE 0 END) > 0 THEN 'b' ";
				sqlColumn +=	 " WHEN SUM(CASE WHEN (Convert(varchar(100),MM.ElementId)+ CASE WHEN MM.ProgramGroupType = ' ' THEN ':' ELSE ':'+MM.ProgramGroupType END +CASE WHEN MM.ProgramGroup = ' ' THEN ':' ELSE ':'+MM.ProgramGroup END = '"+elementArray[i]+"') THEN IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,";
			}
			sqlColumn = sqlColumn.EndsWith(",")?sqlColumn.Substring(0,sqlColumn.Length-1):sqlColumn;
			string sqlStatementTemplate = @"
				SELECT NN.TimeString, 
					$COLUMNLIST$
				FROM (
				SELECT * FROM @MeasureTime
				) MM RIGHT JOIN (
				SELECT * FROM FSplitTime('$TIMELIST$')
				) NN ON MM.TimeId = NN.TimeString
				GROUP BY NN.TimeString
				ORDER BY NN.TimeString $ORDER$
			";
			/*
			 * CER 1190 - The following ElementIDs should be averaged and not summed:
			 *            53008, 53009, 53010, 53011, 53012
			 * sqlFYSummaryFilter is introduced to provide the fix for CER 1190.
			 */
			string sqlFYSummaryFilter = @"
				UPDATE @MeasureTime 
				SET CellValue = T2.CellValue 
				FROM ( SELECT AVG(CellValue) CellValue, FiscalYear, ElementId 
			           FROM @MeasureLocation 
			           WHERE (ElementId BETWEEN 53008 AND 53012) 
			           GROUP BY ElementId, FiscalYear) T2 INNER JOIN @MeasureTime T1 
				       ON T1.ElementId = T2.ElementId AND T1.FiscalYear = T2.FiscalYear
            ";
			NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.elementList, timeList, this.reportLocationId);
            ndbQuery.IsSC4 = true;  //CR 2186
            if ((this.reportId == "SC2") &&
                (DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
                (NdbUser.ShowAnalysisToCurrentMonth()))
                sqlStatement = ConvertSQLToCurrentMonth(ndbQuery.Sql) +
                               sqlFYSummaryFilter +
                               sqlStatementTemplate.Replace("$ELEMENTLIST$", this.elementList);
            else
            {
                if (this.reportLocationId.Length >= 7)
                {
                    //Sub-State/Agency Level, should go up
                    ndbQuery.IsSS6 = true;
                    sqlStatement = ndbQuery.Sql +
                                 sqlFYSummaryFilter +
                                 sqlStatementTemplate.Replace("$ELEMENTLIST$", this.elementList);
                }
                else
                sqlStatement = ndbQuery.Sql +
                                 sqlFYSummaryFilter +
                                 sqlStatementTemplate.Replace("$ELEMENTLIST$", this.elementList);
            }
			sqlStatement = sqlStatement.Replace("$LOCATION$",this.reportLocationId);
			sqlStatement = sqlStatement.Replace("$TIMELIST$",timeList);
			sqlStatement = sqlStatement.Replace("$COLUMNLIST$",sqlColumn);
			sqlStatement = sqlStatement.Replace("$ORDER$","DESC");

			DataSet yearDs = executeSQLDataSet(sqlStatement);

			// get first year data set
			timeList = "";
			for(int i=10;i<=12;i++) timeList += ((CYMonth-2)*100+i).ToString()+",";
			for(int i=1;i<=9;i++) {
				timeList += ((CYMonth-1)*100+i).ToString();
				if(i!=9) timeList += ",";
			}
			ndbQuery = new NdbQuery(DataBaseName, this.elementList, timeList, this.reportLocationId);
			sqlStatement = ndbQuery.Sql + sqlStatementTemplate.Replace("$ELEMENTLIST$",this.elementList);
			sqlStatement = sqlStatement.Replace("$LOCATION$",this.reportLocationId);
			sqlStatement = sqlStatement.Replace("$TIMELIST$",timeList);

            //CR 2212
            sqlColumn = sqlColumn.Replace("TM113.FiscalYear", "TM113.CYMonth");
            sqlColumn = sqlColumn.Replace("TM027.FiscalYear", "TM027.CYMonth");

			sqlStatement = sqlStatement.Replace("$COLUMNLIST$",sqlColumn);
			sqlStatement = sqlStatement.Replace("$ORDER$","ASC");
            
			DataSet firstYearDs = executeSQLDataSet(sqlStatement);

			// get second year data set
			timeList = "";
			for(int i=10;i<=12;i++) timeList += ((CYMonth-1)*100+i).ToString()+",";
			for(int i=1;i<=9;i++) {
				timeList += (CYMonth*100+i).ToString();
				if(i!=9) timeList += ",";
			}
			ndbQuery = new NdbQuery(DataBaseName, this.elementList, timeList, this.reportLocationId);
			if ((this.reportId == "SC2") &&
				(DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
				(NdbUser.ShowAnalysisToCurrentMonth()))
				sqlStatement = ConvertSQLToCurrentMonth(ndbQuery.Sql) + sqlStatementTemplate.Replace("$ELEMENTLIST$",this.elementList);
			else
				sqlStatement = ndbQuery.Sql + sqlStatementTemplate.Replace("$ELEMENTLIST$",this.elementList);
			sqlStatement = sqlStatement.Replace("$LOCATION$",this.reportLocationId);
			sqlStatement = sqlStatement.Replace("$TIMELIST$",timeList);
			sqlStatement = sqlStatement.Replace("$COLUMNLIST$",sqlColumn);
			sqlStatement = sqlStatement.Replace("$ORDER$","ASC");

			DataSet secondYearDs = executeSQLDataSet(sqlStatement);

			//SAExcelTemplateDotNet xlw = new SAExcelTemplateDotNet();
			reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SC2.xlsx";
			xlw.Open(reportTemplatePath);
			xlw.set_DataSource("yearData", 65000, yearDs);
			xlw.set_DataSource("firstYearData", 65000, firstYearDs);
			xlw.set_DataSource("secondYearData", 65000, secondYearDs);
			if ((title.IndexOf("SC2s") >= 0) && (Int64.Parse(this.reportLocationId) > 100))
			{
				/*
				 * If SC2s report and the location specified is an agency, then display the
				 * AgencyId followed by Agency name in the report header.
				 */
				xlw.set_DataSource("location", 65000, this.reportLocationId + " " + this.reportLocationName.ToUpper());
			}
			else
				xlw.set_DataSource("location", 65000, this.reportLocationName.ToUpper());
			xlw.set_DataSource("reportTime", 65000, CYMonth);
			xlw.set_DataSource("title",1, title);
			

			//get header column information
			object[,] header = new Object[1,elementNumber];
			for(int i=0;i<elementNumber;i++) header[0,i]= getElementDescription(elementArray[i]);
			//for(int i=0;i<elementNumber;i++) header[0,i]= elementArray[i];
			xlw.set_DataSource("header", 65000, header);
			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

			// convert to application
			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);
			//System.Runtime.InteropServices.Marshal.ReleaseComObject(xlw);
			// edit footer
			SetFooter();

			// late formatting-- hard coded, need to be improved later on
			SACells cells = xlApp.Worksheets[tabIndex].Cells;

			// add FY to year number
			for(int i=0;i<timeNumber;i++){
				cells[5+i,1].Value = "FY "+cells[5+i,1].Value.ToString();
			}
			cells[6+timeNumber,1].Value = "FY "+(CYMonth-1).ToString();
			cells[20+timeNumber,1].Value = "FY "+CYMonth.ToString();

			//format the date display text
			for(int i=0;i<12;i++){
				int displayCYMonth = Int32.Parse(cells[7+timeNumber+i,1].Value.ToString());
				cells[7+timeNumber+i,1].Value = new System.DateTime(displayCYMonth/100,displayCYMonth%100,1).ToString("MMM yyyy");
				displayCYMonth = Int32.Parse(cells[21+timeNumber+i,1].Value.ToString());
				cells[21+timeNumber+i,1].Value = new System.DateTime(displayCYMonth/100,displayCYMonth%100,1).ToString("MMM yyyy");
			}
			// Adjust column header row height
			int lastDataCol = (elementNumber * 2) + 1;
			SARange rangeData = xlApp.Worksheets[1].Cells.get_Range(4, 1, 4, lastDataCol);
			rangeData.AutofitHeight();

			// clean the unused columns
			SAStyle emptyStyle = xlApp.CreateStyle();
//			int startCol;// = elementNumber + 2;
//			if (elementNumber <=7) startCol = 16;
//			else if(elementNumber <= 15) startCol = 32;
//			else startCol = 48;
			int startCol, printAreaLastCol;
			if (elementNumber <= 7)
			{
				printAreaLastCol = 15;
				//startCol = (elementNumber * 2) + 2;
				startCol = 16;
			}
			else
			{
				printAreaLastCol = (elementNumber * 2) + 1;
				startCol = (elementNumber * 2) + 2;
			}

			for(int row=3;row<=48;row++)
			{
				for(int col=startCol;col<=199;col++)
				{
					cells[row,col].Style = emptyStyle;
				}
			}
			// set up the page for printing
			SAPageSetup pageSetup = xlApp.Worksheets[tabIndex].PageSetup;
			//pageSetup.FitToPagesTall = true;
			pageSetup.FitToPagesTall = 1;
//			if(elementNumber <=7)	{
//				pageSetup.FitToPagesWide = 1;
//				//pageSetup.PrintArea = cells.get_Range(1,1,33+timeNumber,15);
//			}
//			else if(elementNumber <= 15) {
//				pageSetup.FitToPagesWide = 2;
//				//pageSetup.PrintArea = cells.get_Range(1,1,33+timeNumber,31);
//			}
//			else {
//				pageSetup.FitToPagesWide = 3;
//				//pageSetup.PrintArea = cells.get_Range(1,1,33+timeNumber,47);
//			}
			pageSetup.FitToPagesWide = (elementNumber / 7);
			if ((elementNumber%7) > 0) pageSetup.FitToPagesWide = ((int)pageSetup.FitToPagesWide) + 1;
			pageSetup.PrintArea = cells.get_Range(1, 1, 35+timeNumber, printAreaLastCol);

			formatDecimalElements();

			return xlApp;
		}


		protected override void formatElementCol(int elementIndex, string formatString) {

			formatDecimalColumn( elementColStart+ 2*elementIndex, xlApp.Worksheets[1], formatString);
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
	public class NdbSC2S : NdbSC2 {
		public NdbSC2S(){
			reportId = "SC2s";
			title = "SC2s - UP TO 50 VARIABLES - MONTHLY/ANNUAL DATA";
		}
	}
}