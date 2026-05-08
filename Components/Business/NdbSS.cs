using System;
using System.Data;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.Common;


namespace Ndb8.Business
{
    /// <summary>
    /// Summary description.
    /// </summary>
    public abstract class NdbSS : NdbDecimalReport
    {

        protected const int Y = 1;
        protected const int Q = 2;
        protected const int M = 0;

        new protected const int elementColStart = 2;
        new protected const int elementRowStart = 4;
        new protected const int maxCol = 100;
        new protected const int maxRow = 200;

        protected string reportId;
        protected int timeType;

        protected string[] elementArray;
        protected int elementCount;

        //new definitions
        //protected SAExcelApplication xlApp;

        //CR 2212 added
        NdbSC4 sc4 = new NdbSC4();
        bool SpecialHandle;

        public override SAExcelApplication GenerateWorkBook()
        {

            //			openTemplate();	
            //			setDataSource();
            //			outputReport();
            
            //CR 2212
            if(!(this.ElementList==null))
            SpecialHandle = sc4.CheckElementIdsForSH(this.ElementList);
            
            if ((System.Web.HttpContext.Current.Session["SS2RawData"] == null) || System.Web.HttpContext.Current.Session["SS2RawData"].ToString().Equals("false")) //Run normal report
            {
                openTemplate();
                setDataSource();
                outputReport();
            }
            else	//get SS2 Raw Data
            {
                setDataSource();
            }

            return xlApp;
        }

        abstract public void setDataSource();

        public virtual void openTemplate()
        {
            xlw.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this.reportId + ".xlsx");
        }


        public virtual void outputReport()
        {
            xlApp = xlw.Process("out.xlsx", SAProcessMethod.saProcessOpenForScripting, 0);
            SAWorksheet sheet = xlApp.Worksheets[1];
            sheet.Cells[1, 1].Value = xlApp.Worksheets[1].Cells[1, 1].Value.ToString().Replace("$DATABASENAME$", lookup.GetDatabaseDisplayText(DataBaseName));
            sheet.PageSetup.RightFooter = "&6Generated: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString();
            formatDecimalElements();
        }


        public void setTrendColumn()
        {

            string[] column = this.TimeList.Split(new Char[] { ',' });
            for (int i = 0; i < 6; i++)
                xlw.set_DataSource("COL" + (i + 1).ToString(), 1, getTimeDescription(column[i]));
        }


        public void setElementsColumn()
        {
            string[] column = this.ElementList.Split(new Char[] { ',' });
            for (int i = 0; i < (column.Length - 1); i++)
                xlw.set_DataSource("COL" + (i + 1).ToString(), 1, lookup.displayElement(column[i]));
            return;
        }


        public void setYearColumn()
        {

            for (int i = 1; i <= 13; i++)
                xlw.set_DataSource("COL" + i.ToString(), 1, getTimeDescription(this.TimeArray[i - 1].ToString()));

            //xlw.set_DataSource("COL13", 1,"FY "+ this.TimeArray[12]);
        }


        public void addDataSource(DataSet ds)
        {

            object[,] empData = new Object[1, 45];
            for (int i = 0; i < 45; i++)
                empData[0, i] = " ";

            if (ds.Tables[0].Rows.Count < 1)
                xlw.set_DataSource("", 10, empData);
            else
                xlw.set_DataSource("", 65000, ds);
        }


        public string GetDynamicElements(int regionId, bool detail)
        {
            return GetDynamicElements(regionId, detail, false);
        }


        //Newly created this method to allow selection of location by region or State.
        public string GetDynamicRS(bool detail)
        {
            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.ElementList, this.TimeList, this.LocationList);
            if (reportId != "SS1")
                ndbQuery.IsSC4 = true;
            else
                ndbQuery.IsSS1 = true; //CR 2243

            StringBuilder sql;
            StringBuilder sqlTemp = new StringBuilder();

            if (detail)
            {
                if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
                    (NdbUser.ShowAnalysisToCurrentMonth()))
                {
                    Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
                    sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.GenerateSqlSS()));
                }
                else if (reportId == "SS2F777SAE")      //CR2176
                {
                    Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
                    sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth77SAE(ndbQuery.GenerateSqlSS()));
                }
                else
                    sql = new StringBuilder(ndbQuery.GenerateSqlSS());
                /*
                sql.Append(@" 
                    SELECT TA.AgencyId + ' ' + LTRIM(ST.ShortName)+ (CASE WHEN (MM.ProgramId LIKE 'FSP.%'  AND LEN(MM.ProgramId) >= 8 ) THEN ' ' + SUBSTRING(MM.ProgramId, 5,3) WHEN (MM.ProgramId LIKE 'SNAP%' AND LEN(MM.ProgramId) >= 7 ) THEN ' ' + SUBSTRING(MM.ProgramId, 6, 2) ELSE '' END)+ ' ' +  LTRIM(TA.Name) Name");
                */
                sqlTemp.Append(@" 
                        SELECT TA.AgencyId + ' ' + LTRIM(ST.ShortName)+ (CASE WHEN (MM.ProgramId LIKE 'FSP.%'  AND LEN(MM.ProgramId) >= 8 ) THEN ' ' + SUBSTRING(MM.ProgramId, 5,3) WHEN (MM.ProgramId LIKE 'SNAP%' AND LEN(MM.ProgramId) >= 7 ) THEN ' ' + SUBSTRING(MM.ProgramId, 6, 2) ELSE '' END)+ ' ' +  LTRIM(TA.Name) Name");
            }
            else
            {
                if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
                    (NdbUser.ShowAnalysisToCurrentMonth()))
                {
                    Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
                    sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + @"
											SELECT MM.LocationId");
                }
                else if (reportId == "SS2F777SAE")      //CR 2176
                {
                    Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
                    sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth77SAE(ndbQuery.Sql) + @"
											SELECT MM.LocationId");
                }
                else
                    sql = new StringBuilder(ndbQuery.Sql + @"
											SELECT MM.LocationId");
            }

            sqlTemp.Append(@"$CASE$ ");


            sqlTemp.Append(@"FROM  @MeasureTime MM  ");

            if (detail)
                //				sql.Append ( @"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name,  MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY TA.AgencyId, ST.ShortName, MM.ProgramGroupType, MM.ProgramGroup");
                if (reportId == "SS2" || reportId == "SS2F777SAE")        //CR 2176
                    //sql.Append ( @"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name, MM.ProgramId ORDER BY TA.Name, TA.AgencyId, ST.ShortName");
                    sqlTemp.Append(@"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name, MM.ProgramId");
                else
                    sql.Append(@"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name, MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY TA.AgencyId, ST.ShortName, MM.ProgramGroupType, MM.ProgramGroup");
            else
                sqlTemp.Append(@"GROUP BY MM.LocationId");

            sql.Replace("$ELEMENTLIST$", this.ElementList);

            string[] tmpArray = this.ElementList.Split(new Char[] { ',' });
            StringBuilder tmpStr = new StringBuilder();
            string sqlFinal = " Select Name ";
            for (int i = 0; i <= (tmpArray.Length - 2); i++)
            {
                //tmpStr += ", " +buildElementCondition(tmpArray[i]) ;
                //tmpStr.Append(", " + buildElementCondition(tmpArray[i]));

                //CR 2212
                //tmpStr.Append(", " + buildElementCondition(true, tmpArray[i]));
                tmpStr.Append(", " + buildElementCondition(detail, tmpArray[i]));

                tmpStr.Replace("$ColumnValue$", "Column" + Convert.ToString(i * 2));
                tmpStr.Replace("$ColumnEstimate$", "Column" + Convert.ToString(i * 2 + 1));

                //sqlFinal = sqlFinal + "," + "Sum(Column" + Convert.ToString(i * 2) + ")" + "," + "Min(Column" + Convert.ToString(i * 2 + 1) + ")";

                //sqlFinal = sqlFinal + "," + "Case When Sum(Column" + Convert.ToString(i * 2) +
                //           ") Is Not Null Then Convert(Varchar(100), Sum(Column" + Convert.ToString(i * 2) +
                //           ")) Else " + sc4.GetSubQuery(this.ReportName, this.TimeList, this.TimeList, "", elementArray[i], this.DataBaseName) + " End " + ", Min(Column" + Convert.ToString(i * 2 + 1) + ")";

                //CR 2212 
                sqlFinal = sqlFinal + "," + "Case When Sum(Column" + Convert.ToString(i * 2) +
                           ") Is Not Null Then Convert(Varchar(100), Sum(Column" + Convert.ToString(i * 2) +
                           ")) Else " + (SpecialHandle ? sc4.GetSubQuery(this.ReportName, this.TimeList, this.TimeList, "", tmpArray[i], this.DataBaseName) : "'  '") + " End " + ", Min(Column" + Convert.ToString(i * 2 + 1) + ")";

            }


            //	tmpStr += buildElementCondition(tmpArray[tmpArray.Length-2]);
            sqlTemp.Replace("$CASE$", tmpStr.ToString());

            if (detail)
            {
                sqlFinal = sql.ToString() + sqlFinal + " From (" + sqlTemp.ToString() + " ) SS group by Name order by Name";

            }
            else
            {
                sqlFinal = sql.ToString() + sqlTemp.ToString();
            }
            return sqlFinal;
            //return sql.ToString();
        }


        //reorder is used for ss1w, ss2w, ss3w
        public string GetDynamicElements(int regionId, bool detail, bool reorder)
        {
            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.ElementList, this.TimeList, regionId.ToString());
            //CR 2186
            if (reportId != "SS1")
            {
                ndbQuery.IsSC4 = true;
                ndbQuery.IsSS1 = true;
            }
            StringBuilder sql;
            StringBuilder sqlTemp = new StringBuilder();

            if (detail)
            {
                if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
                    (NdbUser.ShowAnalysisToCurrentMonth()))
                {
                    Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
                    sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.GenerateSqlSS()));
                }
                else if (reportId == "SS2F777SAE")      //CR 2176
                {
                    Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
                    sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth77SAE(ndbQuery.GenerateSqlSS()));
                }
                else
                    sql = new StringBuilder(ndbQuery.GenerateSqlSS());
                if (reorder)
                    sqlTemp.Append(@" 
					SELECT TA.AgencyId + (CASE WHEN (MM.ProgramId LIKE 'FSP.%'  AND LEN(MM.ProgramId) >= 8 )THEN ' ' + SUBSTRING(MM.ProgramId, 5,3) WHEN (MM.ProgramId LIKE 'SNAP%' AND LEN(MM.ProgramId) >= 7 ) THEN ' ' + SUBSTRING(MM.ProgramId, 6, 2) ELSE '' END) + ' ' + CASE WHEN SUBSTRING(TA.AgencyId,3,2) = '99' THEN LTRIM(TA.Shortname) ELSE UPPER(TA.Name) END Name");
                else
                    sqlTemp.Append(@" 
					SELECT TA.AgencyId + ' ' + LTRIM(ST.ShortName)+ (CASE WHEN (MM.ProgramId LIKE 'FSP.%'  AND LEN(MM.ProgramId) >= 8 )THEN ' ' + SUBSTRING(MM.ProgramId, 5,3) WHEN (MM.ProgramId LIKE 'SNAP%' AND LEN(MM.ProgramId) >= 7 ) THEN ' ' + SUBSTRING(MM.ProgramId, 6, 2) ELSE '' END)+ ' ' +  LTRIM(TA.Name) Name");
            }
            else
            {
                if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
                    (NdbUser.ShowAnalysisToCurrentMonth()))
                {
                    Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
                    sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + @"
											SELECT MM.LocationId");
                }
                else if (reportId == "SS2F777SAE")      //CR 2176
                {
                    Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
                    sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth77SAE(ndbQuery.Sql) + @"
											SELECT MM.LocationId");
                }
                else
                    sql = new StringBuilder(ndbQuery.Sql + @"
											SELECT MM.LocationId");
            }

            sqlTemp.Append(@"$CASE$ ");

            if (reorder)
                sqlTemp.Append(@", Min(TA.OrderId) SortOrder ");
            sqlTemp.Append(@"
				FROM  @MeasureTime MM  ");

            if (detail)
                if (reorder)
                    //sqlTemp.Append ( @"INNER JOIN (SELECT T1.*, T2.OrderId FROM TAgency T1 LEFT JOIN TAgencyOrder T2 ON T1.AgencyId=T2.AgencyId ) TA ON MM.AgencyId = TA.AgencyId GROUP BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup");
                    //sqlTemp.Append(@"INNER JOIN (SELECT T1.*, case when T2.OrderId is null then 0  else T2.OrderID end  as orderID FROM TAgency T1 LEFT JOIN TAgencyOrder T2 ON T1.AgencyId=T2.AgencyId ) TA ON MM.AgencyId = TA.AgencyId GROUP BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId");
                    //CR 2701
                    sqlTemp.Append(@"INNER JOIN (SELECT T1.*, case when T2.OrderId is null then 0  else T2.OrderID end  as orderID FROM TAgency T1 LEFT JOIN TAgencyOrder T2 ON T1.AgencyId=T2.AgencyId and T2.ProgramId!='WIC' ) TA ON MM.AgencyId = TA.AgencyId GROUP BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId");
                else
                    if (reportId == "SS2" || reportId == "SS2F777SAE")      //CR 2176
                        //sql.Append ( @"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name,  MM.ProgramId ORDER BY TA.AgencyId, ST.ShortName");
                        sqlTemp.Append(@"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name,  MM.ProgramId");
                    else
                        //sql.Append ( @"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name,  MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY TA.AgencyId, ST.ShortName, MM.ProgramGroupType, MM.ProgramGroup");
                        sqlTemp.Append(@"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name,  MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ");
            else
                sqlTemp.Append(@"GROUP BY MM.LocationId");

            sql.Replace("$ELEMENTLIST$", this.ElementList);

            string[] tmpArray = this.ElementList.Split(new Char[] { ',' });
            StringBuilder tmpStr = new StringBuilder();
            string sqlFinal = " Select Name ";

            for (int i = 0; i <= (tmpArray.Length - 2); i++)
            {
                tmpStr.Append(", " + buildElementCondition(detail, tmpArray[i]));
                tmpStr.Replace("$ColumnValue$", "Column" + Convert.ToString(i * 2));
                tmpStr.Replace("$ColumnEstimate$", "Column" + Convert.ToString(i * 2 + 1));
                //sqlFinal=sqlFinal+ "," + "Sum(Column"+ Convert.ToString(i*2)+ ")" + ","+ "Min(Column"+ Convert.ToString(i*2+1)+")";

                //CR 2212
                string[] Elements = this.ElementList.Split(',');

                //sqlFinal = sqlFinal + "," + "Case When Sum(Column" + Convert.ToString(i * 2) +
                //           ") Is Not Null Then Convert(varchar(100), Sum(Column" + Convert.ToString(i * 2) + ")) Else " +
                //           //sc4.GetSubQuery(this.ReportName, this.TimeList, this.TimeList, !detail ? regionId.ToString() : "", Elements[i].Replace("::", ""), this.DataBaseName) +
                //           sc4.GetSubQuery(this.ReportName, this.TimeList, this.TimeList, "", Elements[i].Replace("::", ""), this.DataBaseName) +
                //           @" End, Case When Min(Column" + Convert.ToString(i * 2 + 1) +
                //           ") Is Not Null Then Convert(varchar(100), Min(Column" + Convert.ToString(i * 2 + 1) + ")) Else " +
                //           //sc4.GetSubQuery(this.ReportName, this.TimeList, this.TimeList, !detail ? regionId.ToString() : "", Elements[i].Replace("::", ""), this.DataBaseName) +
                //           sc4.GetSubQuery(this.ReportName, this.TimeList, this.TimeList, "", Elements[i].Replace("::", ""), this.DataBaseName) +
                //           " End ";

                sqlFinal = sqlFinal + "," + "Case When Sum(Column" + Convert.ToString(i * 2) +
                           ") Is Not Null Then Convert(varchar(100), Sum(Column" + Convert.ToString(i * 2) + ")) Else " +
                           (SpecialHandle ? sc4.GetSubQuery(this.ReportName, this.TimeList, this.TimeList, "", Elements[i].Replace("::", ""), this.DataBaseName) : "'  '") +
                           @" End, Case When Min(Column" + Convert.ToString(i * 2 + 1) +
                           ") Is Not Null Then Convert(varchar(100), Min(Column" + Convert.ToString(i * 2 + 1) + ")) Else " +
                           (SpecialHandle ? sc4.GetSubQuery(this.ReportName, this.TimeList, this.TimeList, "", Elements[i].Replace("::", ""), this.DataBaseName) : "'  '") +
                           " End ";
            }

            //	tmpStr += buildElementCondition(tmpArray[tmpArray.Length-2]);
            sqlTemp.Replace("$CASE$", tmpStr.ToString());
            if (detail)
            {
                if (reorder)
                {
                    sqlFinal = sql.ToString() + sqlFinal + " From (" + sqlTemp.ToString() + " ) SS group by Name order by min(SortOrder), Name";
                }
                else
                {
                    sqlFinal = sql.ToString() + sqlFinal + " From (" + sqlTemp.ToString() + " ) SS group by Name order by Name";
                }
            }
            else
            {
                sqlFinal = sql.ToString() + sqlTemp.ToString();
            }
            return sqlFinal;
            //return sql.ToString();
        }
        ///
        public string getTrend(int regionId, bool detail)
        {
            return getTrend(regionId, detail, false);
        }

        public string getTrend(int regionId, bool detail, bool reorder)
        {

            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.ElementList, this.TimeList, regionId.ToString());
            //CR 2186 and 2243
            //if (reportId != "SS1")
            ndbQuery.IsSC4 = true;

            if (reportId == "SS3" || reportId == "SS3w" || reportId == "SS4" || reportId == "SS5" || reportId == "SS8")
                ndbQuery.IsMQ = true;

            StringBuilder sql;
            ndbQuery.IsSS3 = (reportId == "SS3");				//CER 1633 SS3 only
            ndbQuery.IsTotal = (!detail && reportId == "SS3");		//CER 1633 total

            if (detail)
            {
                if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
                    (NdbUser.ShowAnalysisToCurrentMonth()))
                {
                    Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
                    sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.GenerateSqlSS()));
                }
                else
                    sql = new StringBuilder(ndbQuery.GenerateSqlSS());
                if (reorder)
                    sql.Append(@" 
					SELECT TA.AgencyId + (CASE WHEN (MM.ProgramId LIKE 'FSP.%'  AND LEN(MM.ProgramId) >= 8 )THEN ' ' + SUBSTRING(MM.ProgramId, 5,3) WHEN (MM.ProgramId LIKE 'SNAP%' AND LEN(MM.ProgramId) >= 7 ) THEN ' ' + SUBSTRING(MM.ProgramId, 6, 2) ELSE '' END) + ' ' + CASE WHEN SUBSTRING(TA.AgencyId,3,2) = '99' THEN LTRIM(TA.Shortname) ELSE UPPER(TA.Name) END Name");
                else
                    sql.Append(@" 
					SELECT TA.AgencyId + ' ' + LTRIM(ST.ShortName)+ (CASE WHEN (MM.ProgramId LIKE 'FSP.%' AND LEN(MM.ProgramId) >= 8) THEN ' ' + SUBSTRING(MM.ProgramId, 5,3) WHEN (MM.ProgramId LIKE 'SNAP%' AND LEN(MM.ProgramId) >= 7 ) THEN ' ' + SUBSTRING(MM.ProgramId, 6, 2) ELSE '' END)+ ' ' +  LTRIM(TA.Name) Name");
            }
            else
            {

                if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
                    (NdbUser.ShowAnalysisToCurrentMonth()))
                {
                    Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
                    sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + @"
											SELECT MM.LocationId");
                }
                else
                    sql = new StringBuilder(ndbQuery.Sql + @"
											SELECT MM.LocationId");
            }

            //CR 2212
            string[] timeSegment = TimeList.Split(',');

            for (int i = 1; i <= 6; i++)
            {
                //sql.Append(@", SUM(CASE WHEN $COMPARETIME" + i.ToString() + "$  THEN CellValue ELSE NULL END) ");

                //CR 2212
                if (detail)
                    sql.Append(@", CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN ($COMPARETIME" + i.ToString() +
                               @"$) THEN CellValue ELSE NULL END)) IS NULL THEN " +
                               (SpecialHandle ? sc4.GetSubQuery(this.ReportName, timeSegment[0].Replace(",", ""), timeSegment[i - 1].Replace(",", ""), "", ElementList, this.DataBaseName) : "'  '") +
                               @" ELSE CONVERT(varchar(100), SUM(CASE WHEN ($COMPARETIME" + i.ToString() + @"$ ) 
                               THEN CellValue ELSE NULL END)) END");
                else
                    sql.Append(@", CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN ($COMPARETIME" + i.ToString() +
                               @"$) THEN CellValue ELSE NULL END)) IS NULL THEN " +
                               (SpecialHandle ? sc4.GetSubQuery(this.ReportName, timeSegment[0].Replace(",", ""), timeSegment[i - 1].Replace(",", ""), (this.ReportName.Contains("SS1") || this.ReportName.Trim() == "SS5" || this.ReportName.Trim() == "SS4" || this.ReportName.Contains("SS3") || this.ReportName.Contains("SS8")) ? "100" : "", ElementList, this.DataBaseName) : "'  '") +
                               //(SpecialHandle ? sc4.GetSubQuery(this.ReportName, timeSegment[0].Replace(",", ""), timeSegment[i - 1].Replace(",", ""), (this.ReportName.Contains("SS1") || this.ReportName.Trim() == "SS5" || this.ReportName.Trim() == "SS4" || this.ReportName.Contains("SS3") || this.ReportName.Contains("SS8")) ? regionId.ToString() : "", ElementList, this.DataBaseName) : "'  '") +
                               @" ELSE CONVERT(varchar(100), SUM(CASE WHEN ($COMPARETIME" + i.ToString() + @"$ ) 
                               THEN CellValue ELSE NULL END)) END");
            }

            for (int i = 1; i <= 6; i++)
                sql.Append(@", CASE WHEN SUM(CASE WHEN $COMPARETIME" + i.ToString() + "$ THEN IsUserEstimate ELSE NULL END) > 0 THEN 'b' "
                    + @"	 WHEN SUM(CASE WHEN $COMPARETIME" + i.ToString() + "$ THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' "
                    + @"ELSE '' END");

            if (reorder)
                sql.Append(@", TA.OrderId SortOrder ");
            sql.Append(@"
				FROM  @MeasureTime MM  ");

            if (detail)
                if (reorder)
                    //sql.Append(@"INNER JOIN (SELECT T1.*, T2.OrderId FROM TAgency T1 LEFT JOIN TAgencyOrder T2 ON T1.AgencyId=T2.AgencyId ) TA ON MM.AgencyId = TA.AgencyId GROUP BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup");
                    
                    //CR 2701
                    sql.Append(@"INNER JOIN (SELECT T1.*, T2.OrderId FROM TAgency T1 LEFT JOIN TAgencyOrder T2 ON T1.AgencyId=T2.AgencyId and T2.ProgramId!='WIC') TA ON MM.AgencyId = TA.AgencyId GROUP BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup");
               
                else
                    if (reportId == "SS2")
                        sql.Append(@"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name, MM.ProgramId ORDER BY TA.AgencyId, ST.ShortName");
                    else
                        sql.Append(@"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name,  MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY TA.AgencyId, ST.ShortName, MM.ProgramGroupType, MM.ProgramGroup");
            else
                sql.Append(@"GROUP BY MM.LocationId");

            sql.Replace("$ELEMENTLIST$", this.ElementList);

            string[] tmpStr = this.TimeList.Split(new Char[] { ',' });
            if (this.timeType == Y)
                for (int i = 1; i <= 6; i++)
                    sql.Replace("$COMPARETIME" + i.ToString() + "$", "FiscalYear = " + tmpStr[i - 1]);
            else if (this.timeType == M)
                for (int i = 1; i <= 6; i++)
                    sql.Replace("$COMPARETIME" + i.ToString() + "$", "TimeId = " + tmpStr[i - 1]);
            else
                for (int i = 1; i <= 6; i++)
                {
                    string tmpString = "FiscalYear = " + tmpStr[i - 1].Substring(0, 4) + " AND FiscalQuarter = " + tmpStr[i - 1].Substring(5, 1);
                    sql.Replace("$COMPARETIME" + i.ToString() + "$", tmpString);
                }
            return sql.ToString();
        }


        public string GetAnnualMonthData(int regionId, bool detail)
        {
            return GetAnnualMonthData(regionId, detail, false);
        }

        public string GetAnnualMonthData(int regionId, bool detail, bool reorder)
        {
            StringBuilder locationList = new StringBuilder();

            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.ElementList, this.TimeList, regionId.ToString());
            if (detail)
            {
                ndbQuery.IsSC4 = true;
                ndbQuery.IsSS1 = false; //2243
            }
            ndbQuery.IsSC5 = true;  //2243
            ndbQuery.IsSS6 = (reportId == "SS6");

            StringBuilder sql;
            StringBuilder sqlEleNotInFormcell = new StringBuilder();
            if (detail)
            {
                if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
                    (NdbUser.ShowAnalysisToCurrentMonth()))
                {
                    Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
                    sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.GenerateSqlSS()));
                }
                else
                    sql = new StringBuilder(ndbQuery.GenerateSqlSS());
                if (reorder)
                {
                    sql.Append(@" 
					SELECT TA.AgencyId + (CASE WHEN (MM.ProgramId LIKE 'FSP.%' AND LEN(MM.ProgramId) >= 8 )THEN ' ' + SUBSTRING(MM.ProgramId, 5,3) WHEN (MM.ProgramId LIKE 'SNAP%' AND LEN(MM.ProgramId) >= 7 ) THEN ' ' + SUBSTRING(MM.ProgramId, 6, 2) ELSE '' END) + ' ' + CASE WHEN SUBSTRING(TA.AgencyId,3,2) = '99' THEN LTRIM(TA.Shortname) ELSE UPPER(TA.Name) END Name");
                    sqlEleNotInFormcell.Append(@" 
					SELECT TA.AgencyId + (CASE WHEN (MM.ProgramId LIKE 'FSP.%'  AND LEN(MM.ProgramId) >= 8 )THEN ' ' + SUBSTRING(MM.ProgramId, 5,3) WHEN (MM.ProgramId LIKE 'SNAP%' AND LEN(MM.ProgramId) >= 7 ) THEN ' ' + SUBSTRING(MM.ProgramId, 6, 2) ELSE '' END) + ' ' + CASE WHEN SUBSTRING(TA.AgencyId,3,2) = '99' THEN LTRIM(TA.Shortname) ELSE UPPER(TA.Name) END Name");
                }
                else
                {

                    sql.Append(@" 
					SELECT TA.AgencyId + ' ' + LTRIM(ST.ShortName)+  (CASE WHEN (MM.ProgramId LIKE 'FSP.%'  AND LEN(MM.ProgramId) >= 8 ) THEN ' ' + SUBSTRING(MM.ProgramId, 5,3) WHEN (MM.ProgramId LIKE 'SNAP%' AND LEN(MM.ProgramId) >= 7 ) THEN ' ' + SUBSTRING(MM.ProgramId, 6, 2) ELSE '' END)+ ' ' +  LTRIM(TA.Name) Name");


                    sqlEleNotInFormcell.Append(@" 
					SELECT TA.AgencyId + ' ' + LTRIM(ST.ShortName)+  (CASE WHEN (MM.ProgramId LIKE 'FSP.%'  AND LEN(MM.ProgramId) >= 8 )THEN ' ' + SUBSTRING(MM.ProgramId, 5,3) WHEN (MM.ProgramId LIKE 'SNAP%' AND LEN(MM.ProgramId) >= 7 ) THEN ' ' + SUBSTRING(MM.ProgramId, 6, 2) ELSE '' END)+ ' ' +  LTRIM(TA.Name) Name");
                }
            }
            else
            {
                if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
                    (NdbUser.ShowAnalysisToCurrentMonth()))
                {
                    Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
                    sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + @"
											SELECT MM.LocationId");
                }
                else
                    sql = new StringBuilder(ndbQuery.Sql + @"
											SELECT MM.LocationId");
            }


            for (int i = 1; i <= 12; i++)
            {
                //sql.Append(@", SUM(CASE WHEN (TimeId =  $CM" + i.ToString() + @"$ ) THEN CellValue ELSE NULL END)");
                
                //sqlEleNotInFormcell.Append(@", SUM(CASE WHEN (TimeId =  $CM" + i.ToString() + @"$ ) THEN CellValue ELSE NULL END)");

                //CR 2212
                string[] TimeSegment = TimeList.Split(',');

                sql.Append(@", CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (TimeId = $CM" + i.ToString() +
                           @"$ ) THEN MM.CellValue ELSE NULL END)) IS NULL THEN " +
                           (SpecialHandle ? sc4.GetSubQuery(this.ReportName, TimeSegment[0].ToString().Replace(",", ""), TimeSegment[i - 1].ToString().Replace(",", ""), detail ? "" : regionId.ToString(), this.ElementList, this.DataBaseName) : "'  '") +
                           @" ELSE CONVERT(varchar(100),SUM(CASE WHEN (TimeId = $CM" + i.ToString() +
                           @"$ ) THEN CellValue ELSE NULL END)) END");

                sqlEleNotInFormcell.Append(@", CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (TimeId = $CM" + i.ToString() +
                                           @"$ ) THEN MM.CellValue ELSE NULL END)) IS NULL THEN " +
                                           (SpecialHandle ? sc4.GetSubQuery(this.ReportName, TimeSegment[0].ToString().Replace(",", ""), TimeSegment[i - 1].ToString().Replace(",", ""), detail ? "" : regionId.ToString(), this.ElementList, this.DataBaseName) : "'  '") +
                                           @" ELSE CONVERT(varchar(100),SUM(CASE WHEN (TimeId = $CM" + i.ToString() +
                                           @"$ ) THEN CellValue ELSE NULL END)) END");

            }
            for (int i = 1; i <= 12; i++)
            {
                sql.Append(@", CASE WHEN SUM(CASE WHEN (TimeId =  $CM" + i.ToString() + @"$ ) THEN IsUserEstimate ELSE NULL END) > 0 THEN 'b' "
                    + @"	 WHEN SUM(CASE WHEN (TimeId =  $CM" + i.ToString() + @"$ ) THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' "
                    + @"ELSE '' END");
                sqlEleNotInFormcell.Append(@", CASE WHEN SUM(CASE WHEN (TimeId =  $CM" + i.ToString() + @"$ ) THEN IsUserEstimate ELSE NULL END) > 0 THEN 'b' "
                    + @"	 WHEN SUM(CASE WHEN (TimeId =  $CM" + i.ToString() + @"$ ) THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' "
                    + @"ELSE '' END");

            }
            if (reportId.Equals("SS6"))
            {

                sql.Append(@", CASE WHEN SUM(CASE WHEN (FiscalYear =  $CM13$ ) THEN IsUserEstimate ELSE NULL END) > 0 THEN 'b'   WHEN SUM(CASE WHEN (FiscalYear =  $CM13$ ) THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE '' END,  SUM(CASE WHEN (TimeId =  $CM13$ ) THEN CellValue ELSE NULL END) as cellValue ");
                sqlEleNotInFormcell.Append(@", CASE WHEN SUM(CASE WHEN (FiscalYear =  $CM13$ ) THEN IsUserEstimate ELSE NULL END) > 0 THEN 'b'   WHEN SUM(CASE WHEN (FiscalYear =  $CM13$ ) THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE '' END,  SUM(CASE WHEN (TimeId =  $CM13$ ) THEN CellValue ELSE NULL END) as cellValue ");

            }
            else
            {
                sql.Append(@", CASE WHEN SUM(CASE WHEN (FiscalYear =  $CM13$ ) THEN IsUserEstimate ELSE NULL END) > 0 THEN 'b'   WHEN SUM(CASE WHEN (FiscalYear =  $CM13$ ) THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE '' END,  SUM(CASE WHEN (TimeId =  $CM13$ ) THEN CellValue ELSE NULL END) ");
            }

            if (reorder)
                sql.Append(@", TA.OrderId SortOrder ");

            if (detail)
            {

                if (reportId.Equals("SS6"))
                {
                    sql.Append(@" from TAgency_Program_FormWhen TPF                   
                                 left outer join  @MeasureTime MM
                                  on MM.AgencyID=TPF.AgencyID ");
                    sqlEleNotInFormcell.Append(@"  FROM  @MeasureTime MM  ");
                }
                else
                {
                    sql.Append(@"  FROM  @MeasureTime MM  ");
                }
            }
            else
            {
                sql.Append(@"  FROM  @MeasureTime MM  ");
            }

            if (detail)
            {
                if (reorder)
                {
                    //sql.Append ( @"INNER JOIN (SELECT T1.*, T2.OrderId FROM TAgency T1 LEFT JOIN TAgencyOrder T2 ON T1.AgencyId=T2.AgencyId ) TA ON MM.AgencyId = TA.AgencyId GROUP BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup");
                    if (reportId.Equals("SS6"))
                    {
                        //Fix 777 SAE Column 2 issue for FY>2012, this branch may not be called at all, since SS6 does not need reorder 
                        //sql.Append(@"INNER JOIN (SELECT T1.*, T2.OrderId FROM TAgency T1 LEFT JOIN TAgencyOrder T2 ON T1.AgencyId=T2.AgencyId ) TA ON TPF.AgencyId = TA.AgencyId where TPF.Programid+TPF.Formid in (select ProgramID+Formid from TProgram_Form_FormCell TFF where TFF.elementid=$ELEMENTID$) and $CM12$ between TPF.CYMonthStart and TPF.CYMonthEnd  GROUP BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ");
                        sql.Append(@"INNER JOIN (SELECT T1.*, T2.OrderId FROM TAgency T1 LEFT JOIN TAgencyOrder T2 ON T1.AgencyId=T2.AgencyId ) TA ON TPF.AgencyId = TA.AgencyId where TPF.Programid+TPF.Formid in (select ProgramID+TFF.Formid from TProgram_Form_FormCell TFF inner join TFormCell TFC on TFF.formCellId =TFC.formcellId inner join TFormVersion TV on TFC.Version =TV.Version and TFC.FormId =TV.FormId where TFF.elementid=$ELEMENTID$ and $CM12$ between TV.CYMonthStart and TV.CYMonthEnd) and $CM12$ between TPF.CYMonthStart and TPF.CYMonthEnd  GROUP BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ");
                        sqlEleNotInFormcell.Append(@"INNER JOIN (SELECT T1.*, T2.OrderId FROM TAgency T1 LEFT JOIN TAgencyOrder T2 ON T1.AgencyId=T2.AgencyId) TA ON MM.AgencyId = TA.AgencyId  GROUP BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId Order by name");
                       
                    }
                    else
                    {   
                        //CR 2701
                        sql.Append(@"INNER JOIN (SELECT T1.*, T2.OrderId FROM TAgency T1 LEFT JOIN TAgencyOrder T2 ON T1.AgencyId=T2.AgencyId and T2.ProgramId!='WIC') TA ON MM.AgencyId = TA.AgencyId GROUP BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup");
                    }
                }
                else
                {
                    if (reportId == "SS2")
                    {
                        sql.Append(@"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name, MM.ProgramId ORDER BY TA.AgencyId, ST.ShortName");
                    }
                    else
                    {
                        if (reportId.Equals("SS6"))
                        {
                            //Fix 777 SAE Column 2 issue for FY>2012
                            //sql.Append(@"INNER JOIN TAgency TA ON TPF.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId where TPF.Programid+TPF.Formid in (select ProgramID+Formid from TProgram_Form_FormCell TFF where TFF.elementid=$ELEMENTID$) and $CM12$ between TPF.CYMonthStart and TPF.CYMonthEnd GROUP BY TA.AgencyId, ST.ShortName, TA.Name,  MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId");
                            sql.Append(@"INNER JOIN TAgency TA ON TPF.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId where TPF.Programid+TPF.Formid in (select ProgramID+TFF.Formid from TProgram_Form_FormCell TFF inner join TFormCell TFC on TFF.formCellId =TFC.formcellId inner join TFormVersion TV on TFC.Version =TV.Version and TFC.FormId =TV.FormId where TFF.elementid=$ELEMENTID$ and $CM12$ between TV.CYMonthStart and TV.CYMonthEnd) and $CM12$ between TPF.CYMonthStart and TPF.CYMonthEnd and TPF.ProgramId = MM.ProgramId GROUP BY TA.AgencyId, ST.ShortName, TA.Name,  MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId");
                            sqlEleNotInFormcell.Append(@"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name,  MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY Name");

                            sql.Append(" Union ");
                            sql.Append(sqlEleNotInFormcell);
                        }
                        else
                        {
                            sql.Append(@"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name,  MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY TA.AgencyId, ST.ShortName, MM.ProgramGroupType, MM.ProgramGroup");
                        }

                    }
                }
            }
            else
            {
                sql.Append(@"GROUP BY MM.LocationId");
            }

            sql.Replace("$ELEMENTLIST$", this.ElementList);
            //sql.Replace("$ELEMENTID$", this.ElementList.Split(new Char[] { ',' })[0]);
            string el = this.ElementList.Split(new Char[] { ',' })[0];
            sql.Replace("$ELEMENTID$", el.Split(new Char[] { ':' })[0]);

            for (int i = 1; i <= 13; i++)
            {
                string tmpStr = "$CM" + i.ToString() + "$";
                sql.Replace(tmpStr, this.TimeArray[i - 1].ToString());
            }

            return sql.ToString();
        }

        public string GetAnnualMonthDataUS(int regionId, string year)
        {
            StringBuilder locationList = new StringBuilder();

            NdbQuery ndbQuery = new NdbQuery(DataBaseName, this.ElementList, year, regionId.ToString());
            //CR 2186
            ndbQuery.IsSC4 = true;

            StringBuilder sql;
            StringBuilder sqlEleNotInFormcell = new StringBuilder();
            //            if (detail)
            //            {
            //                if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
            //                    (NdbUser.ShowAnalysisToCurrentMonth()))
            //                {
            //                    Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
            //                    sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.GenerateSqlSS()));
            //                }
            //                else
            //                    sql = new StringBuilder(ndbQuery.GenerateSqlSS());
            //                if (reorder)
            //                {
            //                    sql.Append(@" 
            //					SELECT TA.AgencyId + (CASE WHEN (MM.ProgramId LIKE 'FSP.%' AND LEN(MM.ProgramId) >= 8 )THEN ' ' + SUBSTRING(MM.ProgramId, 5,3) WHEN (MM.ProgramId LIKE 'SNAP%' AND LEN(MM.ProgramId) >= 7 ) THEN ' ' + SUBSTRING(MM.ProgramId, 6, 2) ELSE '' END) + ' ' + CASE WHEN SUBSTRING(TA.AgencyId,3,2) = '99' THEN LTRIM(TA.Shortname) ELSE UPPER(TA.Name) END Name");
            //                    sqlEleNotInFormcell.Append(@" 
            //					SELECT TA.AgencyId + (CASE WHEN (MM.ProgramId LIKE 'FSP.%'  AND LEN(MM.ProgramId) >= 8 )THEN ' ' + SUBSTRING(MM.ProgramId, 5,3) WHEN (MM.ProgramId LIKE 'SNAP%' AND LEN(MM.ProgramId) >= 7 ) THEN ' ' + SUBSTRING(MM.ProgramId, 6, 2) ELSE '' END) + ' ' + CASE WHEN SUBSTRING(TA.AgencyId,3,2) = '99' THEN LTRIM(TA.Shortname) ELSE UPPER(TA.Name) END Name");
            //                }
            //                else
            //                {

            //                    sql.Append(@" 
            //					SELECT TA.AgencyId + ' ' + LTRIM(ST.ShortName)+  (CASE WHEN (MM.ProgramId LIKE 'FSP.%'  AND LEN(MM.ProgramId) >= 8 ) THEN ' ' + SUBSTRING(MM.ProgramId, 5,3) WHEN (MM.ProgramId LIKE 'SNAP%' AND LEN(MM.ProgramId) >= 7 ) THEN ' ' + SUBSTRING(MM.ProgramId, 6, 2) ELSE '' END)+ ' ' +  LTRIM(TA.Name) Name");


            //                    sqlEleNotInFormcell.Append(@" 
            //					SELECT TA.AgencyId + ' ' + LTRIM(ST.ShortName)+  (CASE WHEN (MM.ProgramId LIKE 'FSP.%'  AND LEN(MM.ProgramId) >= 8 )THEN ' ' + SUBSTRING(MM.ProgramId, 5,3) WHEN (MM.ProgramId LIKE 'SNAP%' AND LEN(MM.ProgramId) >= 7 ) THEN ' ' + SUBSTRING(MM.ProgramId, 6, 2) ELSE '' END)+ ' ' +  LTRIM(TA.Name) Name");
            //                }
            //            }
            //            else
            //            {
            if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
                (NdbUser.ShowAnalysisToCurrentMonth()))
            {
                Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
                sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + @"
											SELECT MM.LocationId");
            }
            else
                sql = new StringBuilder(ndbQuery.Sql + @"
											SELECT MM.LocationId");
            //}


            for (int i = 1; i <= 12; i++)
            {
                sql.Append(@", SUM(CASE WHEN (TimeId =  $CM" + i.ToString() + @"$ ) THEN CellValue ELSE NULL END)");
                sqlEleNotInFormcell.Append(@", SUM(CASE WHEN (TimeId =  $CM" + i.ToString() + @"$ ) THEN CellValue ELSE NULL END)");

            }
            for (int i = 1; i <= 12; i++)
            {
                sql.Append(@", CASE WHEN SUM(CASE WHEN (TimeId =  $CM" + i.ToString() + @"$ ) THEN IsUserEstimate ELSE NULL END) > 0 THEN 'b' "
                    + @"	 WHEN SUM(CASE WHEN (TimeId =  $CM" + i.ToString() + @"$ ) THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' "
                    + @"ELSE '' END");
                sqlEleNotInFormcell.Append(@", CASE WHEN SUM(CASE WHEN (TimeId =  $CM" + i.ToString() + @"$ ) THEN IsUserEstimate ELSE NULL END) > 0 THEN 'b' "
                    + @"	 WHEN SUM(CASE WHEN (TimeId =  $CM" + i.ToString() + @"$ ) THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' "
                    + @"ELSE '' END");

            }
            if (reportId.Equals("SS6"))
            {

                sql.Append(@", CASE WHEN SUM(CASE WHEN (FiscalYear =  $CM13$ ) THEN IsUserEstimate ELSE NULL END) > 0 THEN 'b'   WHEN SUM(CASE WHEN (FiscalYear =  $CM13$ ) THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE '' END,  SUM(CASE WHEN (TimeId =  $CM13$ ) THEN CellValue ELSE NULL END) as cellValue ");
                sqlEleNotInFormcell.Append(@", CASE WHEN SUM(CASE WHEN (FiscalYear =  $CM13$ ) THEN IsUserEstimate ELSE NULL END) > 0 THEN 'b'   WHEN SUM(CASE WHEN (FiscalYear =  $CM13$ ) THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE '' END,  SUM(CASE WHEN (TimeId =  $CM13$ ) THEN CellValue ELSE NULL END) as cellValue ");

            }
            else
            {
                sql.Append(@", CASE WHEN SUM(CASE WHEN (FiscalYear =  $CM13$ ) THEN IsUserEstimate ELSE NULL END) > 0 THEN 'b'   WHEN SUM(CASE WHEN (FiscalYear =  $CM13$ ) THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE '' END,  SUM(CASE WHEN (TimeId =  $CM13$ ) THEN CellValue ELSE NULL END) ");
            }

            //if (reorder)
            //    sql.Append(@", TA.OrderId SortOrder ");

            //if (detail)
            //{

            //                if (reportId.Equals("SS6"))
            //                {
            //                    sql.Append(@" from TAgency_Program_FormWhen TPF                   
            //                                 left outer join  @MeasureTime MM
            //                                  on MM.AgencyID=TPF.AgencyID ");
            //                    sqlEleNotInFormcell.Append(@"  FROM  @MeasureTime MM  ");
            //                }
            //                else
            //                {
            //                    sql.Append(@"  FROM  @MeasureTime MM  ");
            //                }
            //            }
            //            else
            //            {
            sql.Append(@"  FROM  @MeasureTime MM  ");
            //}

            //if (detail)
            //{
            //    if (reorder)
            //    {
            //        //sql.Append ( @"INNER JOIN (SELECT T1.*, T2.OrderId FROM TAgency T1 LEFT JOIN TAgencyOrder T2 ON T1.AgencyId=T2.AgencyId ) TA ON MM.AgencyId = TA.AgencyId GROUP BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup");
            //        if (reportId.Equals("SS6"))
            //        {
            //            sql.Append(@"INNER JOIN (SELECT T1.*, T2.OrderId FROM TAgency T1 LEFT JOIN TAgencyOrder T2 ON T1.AgencyId=T2.AgencyId ) TA ON TPF.AgencyId = TA.AgencyId where TPF.Programid+TPF.Formid in (select ProgramID+Formid from TProgram_Form_FormCell TFF where TFF.elementid=$ELEMENTID$) and $CM12$ between TPF.CYMonthStart and TPF.CYMonthEnd  GROUP BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ");
            //            sqlEleNotInFormcell.Append(@"INNER JOIN (SELECT T1.*, T2.OrderId FROM TAgency T1 LEFT JOIN TAgencyOrder T2 ON T1.AgencyId=T2.AgencyId ) TA ON MM.AgencyId = TA.AgencyId  GROUP BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId Order by name");

            //        }
            //        else
            //        {
            //            sql.Append(@"INNER JOIN (SELECT T1.*, T2.OrderId FROM TAgency T1 LEFT JOIN TAgencyOrder T2 ON T1.AgencyId=T2.AgencyId ) TA ON MM.AgencyId = TA.AgencyId GROUP BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY TA.OrderId, TA.AgencyId, TA.Name, TA.Shortname, MM.ProgramGroupType, MM.ProgramGroup");
            //        }
            //    }
            //    else
            //    {
            //        if (reportId == "SS2")
            //        {
            //            sql.Append(@"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name, MM.ProgramId ORDER BY TA.AgencyId, ST.ShortName");
            //        }
            //        else
            //        {
            //            if (reportId.Equals("SS6"))
            //            {
            //                sql.Append(@"INNER JOIN TAgency TA ON TPF.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId where TPF.Programid+TPF.Formid in (select ProgramID+Formid from TProgram_Form_FormCell TFF where TFF.elementid=$ELEMENTID$) and $CM12$ between TPF.CYMonthStart and TPF.CYMonthEnd GROUP BY TA.AgencyId, ST.ShortName, TA.Name,  MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId");
            //                sqlEleNotInFormcell.Append(@"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name,  MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY Name");
            //                sql.Append(" Union ");
            //                sql.Append(sqlEleNotInFormcell);
            //            }
            //            else
            //            {
            //                sql.Append(@"INNER JOIN TAgency TA ON MM.AgencyId = TA.AgencyId INNER JOIN TState ST ON TA.StateId = ST.StateId GROUP BY TA.AgencyId, ST.ShortName, TA.Name,  MM.ProgramGroupType, MM.ProgramGroup, MM.ProgramId ORDER BY TA.AgencyId, ST.ShortName, MM.ProgramGroupType, MM.ProgramGroup");
            //            }

            //        }
            //    }
            //}
            //else
            //{
            sql.Append(@"GROUP BY MM.LocationId");
            //}

            sql.Replace("$ELEMENTLIST$", this.ElementList);
            sql.Replace("$ELEMENTID$", this.ElementList.Split(new Char[] { ',' })[0]);
            for (int i = 1; i <= 13; i++)
            {
                string tmpStr = "$CM" + i.ToString() + "$";
                sql.Replace(tmpStr, this.TimeArray[i - 1].ToString());
            }

            return sql.ToString();
        }

        private string buildElementCondition(bool Detail, string elementInput)
        {
            //StringBuilder tmpBuilder = new StringBuilder(@" SUM(CASE WHEN ( $CONDITION$ ) THEN CellValue ELSE NULL END) as $ColumnValue$, CASE WHEN SUM(CASE WHEN ($CONDITION$) THEN IsUserEstimate ELSE NULL END) > 0 THEN 'b' WHEN SUM(CASE WHEN ($CONDITION$) THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE '' END as $ColumnEstimate$");

            //CR 2212
            StringBuilder tmpBuilder;

            NdbSC4 sc4 = new NdbSC4();

            //SpecialHandle = sc4.CheckElementIdsForSH(this.ElementList);

            if (Detail)
                tmpBuilder = new StringBuilder(@" SUM(CASE WHEN ( $CONDITION$ ) THEN CellValue ELSE NULL END) as $ColumnValue$, CASE WHEN SUM(CASE WHEN ($CONDITION$) THEN IsUserEstimate ELSE NULL END) > 0 THEN 'b' WHEN SUM(CASE WHEN ($CONDITION$) THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE '' END as $ColumnEstimate$");
            else
//                tmpBuilder = new StringBuilder(@" Case When SUM(CASE WHEN ( $CONDITION$ ) THEN CellValue ELSE NULL END) 
//                                                            Is Not Null Then Convert(varchar(100), SUM(CASE WHEN ( $CONDITION$ ) THEN CellValue ELSE NULL END))
//                                                            Else '--' End as $ColumnValue$, CASE WHEN SUM(CASE WHEN ($CONDITION$) THEN IsUserEstimate ELSE NULL END) > 0 
//                                                            THEN 'b' WHEN SUM(CASE WHEN ($CONDITION$) THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE '' END as $ColumnEstimate$");
                tmpBuilder = new StringBuilder(@" Case When SUM(CASE WHEN ( $CONDITION$ ) THEN CellValue ELSE NULL END) 
                                                            Is Not Null Then Convert(varchar(100), SUM(CASE WHEN ( $CONDITION$ ) THEN CellValue ELSE NULL END))
                                                            Else " + (SpecialHandle ? sc4.GetSubQuery(this.ReportName, this.TimeList, this.TimeList, "", elementInput.Replace("::", ""), this.DataBaseName) : "'  '") +
                                               @" End as $ColumnValue$, CASE WHEN SUM(CASE WHEN ($CONDITION$) THEN IsUserEstimate ELSE NULL END) > 0 
                                                            THEN 'b' WHEN SUM(CASE WHEN ($CONDITION$) THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'a' ELSE '' END as $ColumnEstimate$");

            string tmpStr;

            string[] each = elementInput.Split(new Char[] { ':' });
            if (each.Length > 1)
                tmpStr = "MM.ElementId = " + each[0] + " AND MM.ProgramGroupType = '" + each[1] + "' AND MM.ProgramGroup= '" + each[2] + "'";
            else
                tmpStr = "MM.ElementId = " + each[0] + " AND (MM.ProgramGroupType IS NULL OR MM.ProgramGroupType= '') AND (MM.ProgramGroup IS NULL OR MM.ProgramGroup= '')";

            tmpBuilder.Replace("$CONDITION$", tmpStr);
            return tmpBuilder.ToString();
        }


        public void addContinuousQuarterArray(string timeStr)
        {
            this.timeType = Q;

            int year, quarter;
            string[] r1 = timeStr.Split(new char[] { 'Q' });
            year = Convert.ToInt32(r1[0]);
            quarter = Convert.ToInt32(r1[1]);
            string[] tmpStr = new string[6];

            for (int i = 6; i > 0; i--)
            {
                if (quarter <= 0)
                {
                    quarter = 4;
                    year = year - 1;
                }
                tmpStr[i - 1] = year.ToString() + "Q" + quarter.ToString();
                quarter = quarter - 1;
            }

            this.TimeList = tmpStr[0] + "," + tmpStr[1] + "," + tmpStr[2] + "," + tmpStr[3] + "," + tmpStr[4] + "," + tmpStr[5];
        }


        public void addContinuousMonthArray(string timeStr)
        {
            this.timeType = M;

            string[] tmpStr = new string[6];
            int cyMonth = Convert.ToInt32(timeStr);
            for (int i = 6; i > 0; i--)
            {
                if ((cyMonth % 100) == 0)
                    cyMonth = cyMonth - 100 + 12;
                tmpStr[i - 1] = cyMonth.ToString();
                cyMonth = cyMonth - 1;
            }

            this.TimeList = tmpStr[0] + "," + tmpStr[1] + "," + tmpStr[2] + "," + tmpStr[3] + "," + tmpStr[4] + "," + tmpStr[5];
        }


        public void addYearArray(string timeStr)
        {
            this.timeType = Y;

            string[] tmpStr = new string[6];
            int cyMonth = Convert.ToInt32(timeStr);
            for (int i = 6; i > 0; i--)
                tmpStr[i - 1] = (cyMonth + i - 6).ToString();

            this.TimeList = tmpStr[0] + "," + tmpStr[1] + "," + tmpStr[2] + "," + tmpStr[3] + "," + tmpStr[4] + "," + tmpStr[5];
        }

        //CR 2243
        public void addYearArray2(string timeStr)
        {
            this.timeType = Y;

            string[] tmpStr = new string[6];
            int cyMonth = Convert.ToInt32(timeStr);
            for (int i = 6; i > 0; i--)
                tmpStr[i - 1] = (cyMonth + i - 6).ToString();

            this.TimeList = tmpStr[5] + "," + tmpStr[5] + "," + tmpStr[5] + "," + tmpStr[5] + "," + tmpStr[5] + "," + tmpStr[5];
        }


        public void addQuarterArray(string timeStr)
        {
            this.timeType = Q;

            int year, quarter;
            string[] r1 = timeStr.Split(new char[] { 'Q' });
            year = Convert.ToInt32(r1[0]);
            quarter = Convert.ToInt32(r1[1]);
            string[] tmpStr = new string[6];

            for (int i = 6; i > 0; i--)
                tmpStr[i - 1] = (year + i - 6).ToString() + "Q" + quarter.ToString();

            this.TimeList = tmpStr[0] + "," + tmpStr[1] + "," + tmpStr[2] + "," + tmpStr[3] + "," + tmpStr[4] + "," + tmpStr[5];
        }


        public void addMonthArray(string timeStr)
        {
            this.timeType = M;

            string[] tmpStr = new string[6];
            int cyMonth = Convert.ToInt32(timeStr);
            for (int i = 6; i > 0; i--)
                tmpStr[i - 1] = (cyMonth + (i - 6) * 100).ToString();

            this.TimeList = tmpStr[0] + "," + tmpStr[1] + "," + tmpStr[2] + "," + tmpStr[3] + "," + tmpStr[4] + "," + tmpStr[5];
        }


        public string getTimeDescription(string timeStr)
        {
            timeStr = timeStr.Replace(",", "");
            if (timeStr.IndexOf("Q") > 0)
                return timeStr.Substring(0, 4) + " Qtr. " + timeStr.Substring(5, 1).ToString();

            if (timeStr.Length < 6)
                return "FY " + timeStr;

            return new DateTime(Convert.ToInt32(timeStr.Substring(0, 4)), Convert.ToInt32(timeStr.Substring(4, 2)), 1).ToString("MMM yyyy");
        }


        public void GenerateTemplate(bool byRegion)
        {

            this.elementArray = this.ElementList.Split(new Char[] { ',' });
            this.elementCount = this.elementArray.Length;
            string saveName;
            for (int i = 0; i < this.elementCount; i++) this.elementArray[i].Trim();
            int count = this.elementCount - 1;
            if (Int32.Parse(this.LocationList) == 0)
            {
                //				saveName = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this.reportId + "_" +count.ToString() +  ".xls";
                if (this.reportId == "SS2A")
                    saveName = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this.reportId.Replace("A", "") + "_" + count.ToString() + ".xlsx";
                else
                    saveName = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this.reportId + "_" + count.ToString() + ".xlsx";
            }
            else
                saveName = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this.reportId + "_RS" + "_" + count.ToString() + ".xlsx";
            try
            {
                xlw.Open(saveName);
            }
            catch
            {
                SAExcelApplicationDotNet xl = new SAExcelApplicationDotNet();
                string fileName;
                if (Int32.Parse(this.LocationList) == 0)
                {
                    //					fileName = this.reportId  + "_tmp.xls";
                    if (this.reportId == "SS2A")
                        fileName = this.reportId.Replace("A", "") + "_tmp.xlsx";
                    else
                        fileName = this.reportId + "_tmp.xlsx";
                }
                else
                    fileName = this.reportId + "_RS.xlsx";

                xl.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + fileName, false);
                SAWorksheet sheet = xl.Worksheets[1];

                for (int i = 1; i <= count; i++)
                {
                    StringBuilder sql = new StringBuilder(@"%%=$COL$IND$");
                    sql.Replace("$IND$", i.ToString());
                    sheet.Cells[4, (i - 1) * 2 + 2].Value = sql.ToString();
                    sheet.Cells.set_ColumnWidth((i - 1) * 2 + 3, 1.0);
                }

                SAStyle estimationStyle = xl.CreateStyle();
                //estimationStyle.Font.Subscript=1;
                //estimationStyle.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;

                if (byRegion == true)
                {
                    for (int j = 1; j <= 8; j++)
                    {
                        int row = 5 + (j - 1) * 2;
                        for (int i = 1; i <= count * 2 + 1; i++)
                        {
                            StringBuilder sql = new StringBuilder(@"%%=#$ROW$.#$COL$");
                            sql.Replace("$ROW$", (j * 2 - 1).ToString());
                            sql.Replace("$COL$", i.ToString());
                            sheet.Cells[row, i].Value = sql.ToString();

                            if (i >= 2)
                            {
                                StringBuilder RegionTmp = new StringBuilder(@"%%=#$ROW$.#$COL$");
                                RegionTmp.Replace("$ROW$", (j * 2).ToString());
                                RegionTmp.Replace("$COL$", i.ToString());
                                sheet.Cells[row + 1, i].Value = RegionTmp.ToString();
                            }

                            if ((i % 2) == 0)
                            {
                                sheet.Cells[row, i + 1].Format.Font.Superscript = 1;
                                sheet.Cells[row, i + 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
                                sheet.Cells[row + 1, i + 1].Format.Font.Superscript = 1;
                                sheet.Cells[row + 1, i + 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
                            }
                        }

                        //if ( !byRegion)
                        //	break;
                    }
                }
                else
                {
                    for (int j = 1; j < 2; j++)
                    {
                        int row = 5 + (j - 1) * 2;
                        for (int i = 1; i <= count * 2 + 1; i++)
                        {
                            StringBuilder sql = new StringBuilder(@"%%=#$ROW$.#$COL$");
                            sql.Replace("$ROW$", (j * 2 - 1).ToString());
                            sql.Replace("$COL$", i.ToString());
                            sheet.Cells[row, i].Value = sql.ToString();

                            if (i >= 2)
                            {
                                StringBuilder RegionTmp = new StringBuilder(@"%%=#$ROW$.#$COL$");
                                RegionTmp.Replace("$ROW$", (j * 2).ToString());
                                RegionTmp.Replace("$COL$", i.ToString());
                                sheet.Cells[row + 1, i].Value = RegionTmp.ToString();
                            }

                            if ((i % 2) == 0)
                            {
                                sheet.Cells[row, i + 1].Format.Font.Superscript = 1;
                                sheet.Cells[row, i + 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
                                sheet.Cells[row + 1, i + 1].Format.Font.Superscript = 1;
                                sheet.Cells[row + 1, i + 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
                            }
                        }

                        //if ( !byRegion)
                        //	break;
                    }
                }

                if (byRegion)
                    for (int i = 2; i <= count * 2 + 1; i++)
                    {
                        StringBuilder USTmp = new StringBuilder(@"%%=#17.#$COL$");
                        //StringBuilder tmp2 = new StringBuilder(@"=SUM(%CHAR%$%ROW%:%CHAR%%ROW%)");
                        USTmp.Replace("$COL$", i.ToString());
                        sheet.Cells[21, i].Value = USTmp.ToString();

                        if ((i % 2) == 0)
                        {
                            sheet.Cells[21, i + 1].Format.Font.Superscript = 1;
                            sheet.Cells[21, i + 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
                        }
                    }

                SAPageSetup pageSetup = sheet.PageSetup;
                if (byRegion)
                    pageSetup.PrintArea = sheet.Cells.get_Range(1, 1, 24, count * 2 + 1);
                else
                    pageSetup.PrintArea = sheet.Cells.get_Range(1, 1, 9, count * 2 + 1);


                xl.Save(saveName, SASaveMethod.saDefault, SAFileFormat.saFileFormatExcel2000);
                //System.Runtime.InteropServices.Marshal.ReleaseComObject(xl);
                xlw.Open(saveName);

            }

            return;

        }

        //added now for correcting ss2w or SS7 not to clash with ss2
        public void GenerateTemplateSS2w(bool byRegion)
        {

            this.elementArray = this.ElementList.Split(new Char[] { ',' });
            this.elementCount = this.elementArray.Length;
            for (int i = 0; i < this.elementCount; i++) this.elementArray[i].Trim();
            int count = this.elementCount - 1;

            string saveName = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + this.reportId + "_" + count.ToString() + ".xlsx";
            try
            {
                xlw.Open(saveName);
            }
            catch
            {
                SAExcelApplicationDotNet xl = new SAExcelApplicationDotNet();
                string fileName = this.reportId + "_tmp.xlsx";
                xl.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/" + fileName, false);
                SAWorksheet sheet = xl.Worksheets[1];

                for (int i = 1; i <= count; i++)
                {
                    StringBuilder sql = new StringBuilder(@"%%=$COL$IND$");
                    sql.Replace("$IND$", i.ToString());
                    sheet.Cells[4, (i - 1) * 2 + 2].Value = sql.ToString();
                    sheet.Cells.set_ColumnWidth((i - 1) * 2 + 3, 1.0);
                }

                SAStyle estimationStyle = xl.CreateStyle();
                //estimationStyle.Font.Subscript=1;
                //estimationStyle.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;


                for (int j = 1; j <= 8; j++)
                {
                    int row = 5 + (j - 1) * 2;
                    for (int i = 1; i <= count * 2 + 1; i++)
                    {
                        StringBuilder sql = new StringBuilder(@"%%=#$ROW$.#$COL$");
                        sql.Replace("$ROW$", (j * 2 - 1).ToString());
                        sql.Replace("$COL$", i.ToString());
                        sheet.Cells[row, i].Value = sql.ToString();

                        if (i >= 2)
                        {
                            StringBuilder RegionTmp = new StringBuilder(@"%%=#$ROW$.#$COL$");
                            RegionTmp.Replace("$ROW$", (j * 2).ToString());
                            RegionTmp.Replace("$COL$", i.ToString());
                            sheet.Cells[row + 1, i].Value = RegionTmp.ToString();
                        }

                        if ((i % 2) == 0)
                        {
                            sheet.Cells[row, i + 1].Format.Font.Superscript = 1;
                            sheet.Cells[row, i + 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
                            sheet.Cells[row + 1, i + 1].Format.Font.Superscript = 1;
                            sheet.Cells[row + 1, i + 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
                        }
                    }

                    if (!byRegion)
                        break;
                }

                if (byRegion)
                    for (int i = 2; i <= count * 2 + 1; i++)
                    {
                        StringBuilder USTmp = new StringBuilder(@"%%=#17.#$COL$");
                        //StringBuilder tmp2 = new StringBuilder(@"=SUM(%CHAR%$%ROW%:%CHAR%%ROW%)");
                        USTmp.Replace("$COL$", i.ToString());
                        sheet.Cells[21, i].Value = USTmp.ToString();

                        if ((i % 2) == 0)
                        {
                            sheet.Cells[21, i + 1].Format.Font.Superscript = 1;
                            sheet.Cells[21, i + 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
                        }
                    }

                SAPageSetup pageSetup = sheet.PageSetup;
                if (byRegion)
                    pageSetup.PrintArea = sheet.Cells.get_Range(1, 1, 24, count * 2 + 1);
                else
                    pageSetup.PrintArea = sheet.Cells.get_Range(1, 1, 9, count * 2 + 1);


                xl.Save(saveName, SASaveMethod.saDefault, SAFileFormat.saFileFormatExcel2000);
                //System.Runtime.InteropServices.Marshal.ReleaseComObject(xl);
                xlw.Open(saveName);

            }

            return;

        }


        protected override void GetLocationList()
        {
        }


    }
}
