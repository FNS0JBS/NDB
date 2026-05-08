/*
 * NdbSC1
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSC1.cs 2     6/04/13 3:11p Jshi $
 */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {
	/// <summary>
	/// Summary description for NdbSC1.
	/// </summary>
	public class NdbSC1 : SCReport {

		protected string title;

		public NdbSC1() {
			title = "SC1 - UP TO 99 VARIABLES - SELECT MONTH";
		}

        public string preFY = "";

        /**CR 1727 Need to seperate FY column from the original big query. 
         * Since currently FY value should allow values from different months/quarters from different agency for State and above level total, per the fix in CR 2186 and CR 2243
        * However, for SC1 and SC1s and SC9, when the timelist also includes the same month for previous Fiscal year, 
        * such value will also be added to FY total for the previous FY. 
        * The query can not differentiate if such different months are from different agencies(which should be included) or just the value for Month in Previous FY (which shouldn't be included)
        * So we should seperate the FY column value in a different query
        */
            private string GetFYSql()
        {
            //string timeList = this.TimeArray[3].ToString() + "," + this.TimeArray[1].ToString() + "," + this.TimeArray[0].ToString() + "," + this.TimeArray[2].ToString();
            NdbQuery ndbQuery = new NdbQuery(DataBaseName, ElementList, preFY, LocationIn);
            ndbQuery.IsSC4 = true;  //CR 2186

            if (Int64.Parse(this.LocationList) > 100)
            {
                // The location specified is an agency and it is for SC1s, to set SS6 to be true to fix the issue that FY total is not showing correctly when one quarter is missing
                if (title.IndexOf("SC1s") >= 0)
                {
                    ndbQuery.IsSS6 = true;
                }
            }

            string ndbQuerySQL;

            //CR 2212
            NdbSC4 sc4 = new NdbSC4();

            bool SpecialHandle = sc4.CheckElementIdsForSH(this.ElementList);

            string SubQuery0 = "'--'", SubQuery1 = "'--'", SubQuery2 = "'--'", SubQuery3 = "'--'";

            if (SpecialHandle)
            {
                //SubQuery0 = sc4.GetSubQuery(this.ReportName, this.TimeArray[0].ToString(), this.TimeArray[3].ToString(), LocationList, this.ElementList, this.DataBaseName);
                //SubQuery1 = sc4.GetSubQuery(this.ReportName, this.TimeArray[0].ToString(), this.TimeArray[1].ToString(), LocationList, this.ElementList, this.DataBaseName);
                //SubQuery2 = sc4.GetSubQuery(this.ReportName, this.TimeArray[0].ToString(), this.TimeArray[0].ToString(), LocationList, this.ElementList, this.DataBaseName);
                SubQuery3 = sc4.GetSubQuery(this.ReportName, this.TimeArray[0].ToString(), this.TimeArray[2].ToString(), LocationList, this.ElementList, this.DataBaseName);
            }

            if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
                (NdbUser.ShowAnalysisToCurrentMonth()))
            {
                Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
                ndbQuerySQL = lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql);
            }
            else
                ndbQuerySQL = ndbQuery.Sql;
            //CER 1532; MAbuamara; Added lines to support getting description from TChild table. 
            StringBuilder sql = new StringBuilder(ndbQuerySQL + @"
SELECT ED.Description+CASE WHEN PG.Description IS NULL THEN (CASE WHEN CG.Description IS NULL THEN '' ELSE ':'+ CG.Description END) ELSE ':'+PG.Description END,
	CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PFY$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN " + SubQuery3 + @"
	     ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PFY$) THEN MM.CellValue ELSE NULL END)) END,
	CASE WHEN SUM(CASE WHEN (MM.TimeId = $PFY$) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	     WHEN SUM(CASE WHEN (MM.TimeId = $PFY$) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
	NN.Id
FROM (
SELECT * FROM @MeasureTime
) MM RIGHT JOIN (
SELECT * FROM FSplitElement('$ELEMENTLIST$')
) NN ON MM.ElementId = NN.ElementId AND ISNULL(MM.ProgramGroupType,'') = ISNULL(NN.ProgramGroupType,'') AND ISNULL(MM.ProgramGroup,'') = ISNULL(NN.ProgramGroup,'')
LEFT OUTER JOIN 
(
	SELECT ProgramId AS ProgramGroup, B.Description+':'+CASE WHEN CHARINDEX('.', ProgramId )>0 AND CHARINDEX('.', ProgramId,5)>0 THEN SUBSTRING(ProgramId, CHARINDEX('.', ProgramId ) + 1, CHARINDEX('.', ProgramId,5)- CHARINDEX('.',ProgramId )-1) ELSE ' ' END AS Description FROM TProgram P
	INNER JOIN TBenefit B ON B.BenefitId = P.BenefitId 
	UNION
	SELECT BenefitId AS ProgramGroup, Description FROM TBenefit
)
PG ON PG.ProgramGroup = NN.ProgramGroup 

LEFT OUTER JOIN
(
		--SELECT C.ChildID AS ProgramGroup, C.Description FROM TElement_Child EC
--	INNER JOIN TChild C ON C.ChildID = EC.ChildID
--	UNION
--	SELECT C.ChildId AS ProgramGroup, Description from TChild C

    SELECT distinct L.LookUpId as ProgramGroup, L.Description, PFFC.ElementId/1000 ElementGroup FROM TProgram_Form_FormCell PFFC INNER JOIN TFormCell FC on PFFC.FormCellId=FC.FormCellId and PFFC.ElementId IS NOT NULL
INNER JOIN TLookUp L on L.LookupTypeId=FC.LookupTypeId AND FC.FormId in ('292', '292a', '292b')  group by PFFC.ElementId/1000, L.LookUpId, L.Description
)
CG ON CG.ProgramGroup = NN.ProgramGroup and CG.elementGroup=NN.elementid/1000


INNER JOIN 
(
	SELECT ElementId, Description
				FROM (SELECT ElementId, dbo.fTrimElementDescription(Min(Description)) AS Description, Max(CYMonthStart) CYMonthStart From TElement_ElementCategory
				GROUP BY ElementId) MM
) ED ON ED.ElementId = NN.ElementId
GROUP BY ED.Description,PG.Description,CG.Description, NN.Id, Ed.ElementId, NN.ProgramGroup 
ORDER BY NN.Id
			");
            //CR 2212 adding ", Ed.ElementId, NN.ProgramGroup" on group by secontion on the third line above.

            sql.Replace("$ELEMENTLIST$", this.ElementList);
            //sql.Replace("$LOCATION$", this.LocationList);
            //sql.Replace("$CM$", this.TimeArray[0].ToString());
            //sql.Replace("$PM$", this.TimeArray[1].ToString());
            sql.Replace("$PFY$", this.TimeArray[2].ToString());
            //sql.Replace("$PCM$", this.TimeArray[3].ToString());

            return sql.ToString();
        }

		private string GetSql() {

			//string timeList = this.TimeArray[3].ToString() + "," + this.TimeArray[1].ToString() + "," + this.TimeArray[0].ToString() + "," + this.TimeArray[2].ToString();
			NdbQuery ndbQuery = new NdbQuery(DataBaseName, ElementList, TimeList, LocationIn);
            ndbQuery.IsSC4 = true;  //CR 2186

            if (Int64.Parse(this.LocationList) > 100)
            {
                // The location specified is an agency and it is for SC1s, to set SS6 to be true to fix the issue that FY total is not showing correctly when one quarter is missing
                if (title.IndexOf("SC1s") >= 0)
                {
                    ndbQuery.IsSS6 = true;
                }
            }

                    string ndbQuerySQL;

            //CR 2212
            NdbSC4 sc4 = new NdbSC4();

            bool SpecialHandle = sc4.CheckElementIdsForSH(this.ElementList);

            string SubQuery0 = "'--'", SubQuery1 = "'--'", SubQuery2 = "'--'", SubQuery3 = "'--'";

            if (SpecialHandle)
            {
                SubQuery0 = sc4.GetSubQuery(this.ReportName, this.TimeArray[0].ToString(), this.TimeArray[3].ToString(), LocationList, this.ElementList, this.DataBaseName);
                SubQuery1 = sc4.GetSubQuery(this.ReportName, this.TimeArray[0].ToString(), this.TimeArray[1].ToString(), LocationList, this.ElementList, this.DataBaseName);
                SubQuery2 = sc4.GetSubQuery(this.ReportName, this.TimeArray[0].ToString(), this.TimeArray[0].ToString(), LocationList, this.ElementList, this.DataBaseName);
                SubQuery3 = sc4.GetSubQuery(this.ReportName, this.TimeArray[0].ToString(), this.TimeArray[2].ToString(), LocationList, this.ElementList, this.DataBaseName);
            }
 
            if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
				(NdbUser.ShowAnalysisToCurrentMonth()))
			{
				Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
				ndbQuerySQL = lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql);
			}
			else
				ndbQuerySQL = ndbQuery.Sql;
//CER 1532; MAbuamara; Added lines to support getting description from TChild table. 
			StringBuilder sql = new StringBuilder(ndbQuerySQL + @"
SELECT ED.Description+CASE WHEN PG.Description IS NULL THEN (CASE WHEN CG.Description IS NULL THEN '' ELSE ':'+ CG.Description END) ELSE ':'+PG.Description END,
	CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PCM$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN  " + SubQuery0 + @"
	     ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PCM$) THEN MM.CellValue ELSE NULL END)) END,
	CASE WHEN SUM(CASE WHEN (MM.TimeId = $PCM$) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	     WHEN SUM(CASE WHEN (MM.TimeId = $PCM$) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
	CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PM$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN " + SubQuery1 + @" 
	     ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PM$) THEN MM.CellValue ELSE NULL END)) END,
	CASE WHEN SUM(CASE WHEN (MM.TimeId = $PM$) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	     WHEN SUM(CASE WHEN (MM.TimeId = $PM$) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
	CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $CM$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN " + SubQuery2 + @"
	     ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $CM$) THEN MM.CellValue ELSE NULL END)) END,
	CASE WHEN SUM(CASE WHEN (MM.TimeId = $CM$) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	     WHEN SUM(CASE WHEN (MM.TimeId = $CM$) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
	CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PFY$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN " + SubQuery3 + @"
	     ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PFY$) THEN MM.CellValue ELSE NULL END)) END,
	CASE WHEN SUM(CASE WHEN (MM.TimeId = $PFY$) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	     WHEN SUM(CASE WHEN (MM.TimeId = $PFY$) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
	NN.Id
FROM (
SELECT * FROM @MeasureTime
) MM RIGHT JOIN (
SELECT * FROM FSplitElement('$ELEMENTLIST$')
) NN ON MM.ElementId = NN.ElementId AND ISNULL(MM.ProgramGroupType,'') = ISNULL(NN.ProgramGroupType,'') AND ISNULL(MM.ProgramGroup,'') = ISNULL(NN.ProgramGroup,'')
LEFT OUTER JOIN 
(
	SELECT ProgramId AS ProgramGroup, B.Description+':'+CASE WHEN CHARINDEX('.', ProgramId )>0 AND CHARINDEX('.', ProgramId,5)>0 THEN SUBSTRING(ProgramId, CHARINDEX('.', ProgramId ) + 1, CHARINDEX('.', ProgramId,5)- CHARINDEX('.',ProgramId )-1) ELSE ' ' END AS Description FROM TProgram P
	INNER JOIN TBenefit B ON B.BenefitId = P.BenefitId 
	UNION
	SELECT BenefitId AS ProgramGroup, Description FROM TBenefit
)
PG ON PG.ProgramGroup = NN.ProgramGroup 

LEFT OUTER JOIN
(
		--SELECT C.ChildID AS ProgramGroup, C.Description FROM TElement_Child EC
--	INNER JOIN TChild C ON C.ChildID = EC.ChildID
--	UNION
--	SELECT C.ChildId AS ProgramGroup, Description from TChild C

    SELECT distinct L.LookUpId as ProgramGroup, L.Description, PFFC.ElementId/1000 ElementGroup FROM TProgram_Form_FormCell PFFC INNER JOIN TFormCell FC on PFFC.FormCellId=FC.FormCellId and PFFC.ElementId IS NOT NULL
INNER JOIN TLookUp L on L.LookupTypeId=FC.LookupTypeId AND FC.FormId in ('292', '292a', '292b')  group by PFFC.ElementId/1000, L.LookUpId, L.Description
)
CG ON CG.ProgramGroup = NN.ProgramGroup and CG.elementGroup=NN.elementid/1000


INNER JOIN 
(
	SELECT ElementId, Description
				FROM (SELECT ElementId, dbo.fTrimElementDescription(Min(Description)) AS Description, Max(CYMonthStart) CYMonthStart From TElement_ElementCategory
				GROUP BY ElementId) MM
) ED ON ED.ElementId = NN.ElementId
GROUP BY ED.Description,PG.Description,CG.Description, NN.Id, Ed.ElementId, NN.ProgramGroup 
ORDER BY NN.Id
			");
            //CR 2212 adding ", Ed.ElementId, NN.ProgramGroup" on group by secontion on the third line above.

			sql.Replace("$ELEMENTLIST$", this.ElementList);
			//sql.Replace("$LOCATION$", this.LocationList);
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());

			return sql.ToString();

		}

		public override SAExcelApplication GenerateWorkBook() {

			/*
			StringBuilder sql = new StringBuilder(@"
				SELECT NN.ElementId, 
					SUM(CASE WHEN (MM.TimeId = $PCM$) THEN MM.CellValue ELSE NULL END), 
					SUM(CASE WHEN (MM.TimeId = $PM$) THEN MM.CellValue ELSE NULL END), 
					SUM(CASE WHEN (MM.TimeId = $CM$) THEN MM.CellValue ELSE NULL END), 
					SUM(CASE WHEN (MM.TimeId = $PFY$) THEN MM.CellValue ELSE NULL END)
				FROM (
				SELECT * FROM FMeasureProgram('$ELEMENTLIST$', '$PCM$,$PM$,$CM$,$PFY$', '$LOCATION$')
				) MM RIGHT JOIN (
				SELECT * FROM FSplitElement('$ELEMENTLIST$')
				) NN ON MM.ElementId = NN.ElementId
				GROUP BY NN.ElementId
			");

			sql.Replace("$ELEMENTLIST$", this.ElementList);
			sql.Replace("$LOCATION$", this.LocationList);
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			*/
			string sql = GetSql();
            String sqlFY = GetFYSql();

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
            DataSet dsFY = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlFY.ToString());

			xlw.Open(System.Web.HttpContext.Current.Request.MapPath("template/SC1.xlsx"));
			xlw.set_DataSource("data", 65000, ds);
            xlw.set_DataSource("dataFY", 65000, dsFY);

			if (Int64.Parse(this.LocationList)>100)
			{
				// The location specified is an agency
				if (title.IndexOf("SC1s") >= 0)
				{
					/*
					 * If SC1s report and the location specified is an agency, then display the
					 * AgencyId followed by Agency name in the report header.
					 */
					xlw.set_DataSource("location", 65000, this.LocationList + " " + lookup.GetName(this.LocationList));
				}
				else
					xlw.set_DataSource("location", 65000, lookup.GetName(this.LocationList));
			}
			else 
				xlw.set_DataSource("location", 65000, lookup.GetName(Int32.Parse(this.LocationList)));
			
			xlw.set_DataSource("reportTime", 65000, new DateTime(this.TimeArray[0]/100, this.TimeArray[0]%100, 1).ToString("MMM yyyy"));
			xlw.set_DataSource("title", 1, title);
			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));
			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			//return xlw;
			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);
			SetFooter();
			formatDecimalElements();
			return xlApp;

			/*
			sql = sql.Replace("$ELEMENTLIST$", this.ElementList);
			sql = sql.Replace("$LOCATION$", this.LocationList);
			sql = sql.Replace("$CM$", this.reportTime.ToString());
			int CYMonth = Int32.Parse(reportTime);
			DateTime cm = new DateTime(CYMonth/100,CYMonth%100,1);
			DateTime pm = cm.AddMonths(-1);
			DateTime pcm = cm.AddMonths(-12);
			string pfy;
			if (CYMonth%100>9) pfy = (CYMonth/100).ToString();
			else pfy = (CYMonth/100-1).ToString();
			sqlStatement = sqlStatement.Replace("$PCM$",pcm.ToString("yyyyMM"));
			sqlStatement = sqlStatement.Replace("$PM$",pm.ToString("yyyyMM"));
			sqlStatement = sqlStatement.Replace("$PFY$",pfy);

			DataSet ds = executeSQLDataSet(sqlStatement);

			//DataSet ds = DataAccess.DataAccess.ExecuteDataset(con, CommandType.Text, sqlStatement);

			SAExcelTemplateDotNet xlw = new SAExcelTemplateDotNet();
			reportTemplatePath = pageBase + "/template/"+this.reportName+".xls";
			xlw.Open(reportTemplatePath);
			//xlw.Worksheets[tabIndex].Name = this.reportName;
			xlw.set_DataSource("data", 65000, ds);
			//xlw.set_DataSource("location", 65000, Ndb8.report.getKDReport.KDReport.getLocationName(this.reportLocationId));
			xlw.set_DataSource("location", 65000, this.reportLocationName);
			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			xlw.set_DataSource("reportTime", 65000, new DateTime(CYMonth/100,CYMonth%100,1).ToString("MMM yyyy"));

			// convert to application
			SAExcelApplication xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);
			System.Runtime.InteropServices.Marshal.ReleaseComObject(xlw);
			// edit footer
			setFooter(xlApp);
			*/
			//return xlApp;
		}

		protected override void GetTimeList() {
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			//StringBuilder timeList = new StringBuilder();
			//return timeIn[0];
			int cm = Convert.ToInt32(timeIn[0]);
			int pm = lookup.GetCYMonth(cm, -1);
			int pfy = lookup.GetFiscalYear(cm) - 1;
			int pfym = lookup.GetCYMonth(cm, -12);
            preFY = pfy.ToString();
			this.TimeList = cm.ToString() + "," + pm.ToString() + "," + pfy.ToString() + "," + pfym.ToString();
			this.TimeArray = new int[4] {cm, pm, pfy, pfym};
		}

		protected override void GetLocationList() {
			//this.LocationList = "0";
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}


		protected override void formatElementCol(int elementIndex, string formatString) {
				for ( int i = elementColStart; i<=8; i++)
					xlApp.Worksheets[1].Cells[elementRowStart+elementIndex, i].Format.Number = formatString;
		}
	}

	public class NdbSC1S : NdbSC1 {
		public NdbSC1S() {
			title = "SC1s - UP TO 99 VARIABLES - SELECT MONTH";
		}
	}
}
