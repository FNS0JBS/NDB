using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Diagnostics;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Configuration;

namespace Ndb8.Business
{

    public class NdbSNCT002R1 : NdbReport
    {
        protected string[] timeArray;
        protected string[] projectArray;
        int reportYear, monthCount;
        string CYMonthStart, CYMonthEnd, FYHeader;
        string reportDate, reportTime;
        ArrayList SAArray = new ArrayList();
        ArrayList ROArray = new ArrayList();
        ArrayList worksheetNameArray = new ArrayList();

        const int SQL_INDV_SA = 0;
        const int SQL_STATE_TOTAL = 1;
        const int SQL_REGION_US_TOTAL = 2;

        static Hashtable htDAToSoldTo = new Hashtable();

        public NdbSNCT002R1()
        {
            this.ReportName = "SNCT002R1";
        }

        public override SAExcelApplication GenerateWorkBook()
        {
            DataView dv;
            string sql, regionId, regionName, regionShortName, regionLabel, stateName, worksheetName = "";
            string emptyRegion = "", emptyState = "";
            int timeStrYear;

            sql = "SELECT RegionId, Name, Shortname from TRegion";
            DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
            DataTable dtRegion = dsRegion.Tables[0];

            string timeStr = this.TimeIn.Split(new Char[] { ',' })[0];
            timeStrYear = Convert.ToInt32(timeStr.Substring(0, 4));
            if (timeStr.Length == 4)
            {
                string cutoff = lookup.GetReportCutOffTime("SNCT002R1", NdbConstant.DB_ANALYSIS).ToString();
                int cutoffYear = Convert.ToInt32(cutoff.Substring(0, 4));
                int cutoffMonth = Convert.ToInt32(cutoff.Substring(4));
                int cutoffFY = cutoffYear;
                if (cutoffMonth >= 10) cutoffFY++;

                reportYear = timeStrYear;

                if (reportYear == cutoffFY)
                {
                    /*
                     * If the report year is the current fiscal year,
                     * then run report up to the current cutoff month.
                     */
                    CYMonthStart = (reportYear - 1) + "10";
                    CYMonthEnd = cutoff;
                    if (10 <= cutoffMonth)
                        monthCount = cutoffMonth - 9;
                    else
                        monthCount = cutoffMonth + 3;
                    DateTime dt = new DateTime(cutoffYear, cutoffMonth, 1);
                }
                else
                {
                    /*
                     * If the report year is prior to the current fiscal year,
                     * then run report for all 12 months.
                     */
                    CYMonthStart = (reportYear - 1) + "10";
                    CYMonthEnd = reportYear + "09";
                    monthCount = 12;
                }
            }
            else if (timeStr.Length == 6)
            {
                /*
                 * Exact fiscal year and month is selected.
                 */
                int month = Convert.ToInt32(timeStr.Substring(4, 2));
                if (10 <= month)
                {
                    reportYear = timeStrYear + 1;
                    CYMonthStart = timeStrYear + "10";
                    monthCount = month - 9;
                }
                else
                {
                    reportYear = timeStrYear;
                    CYMonthStart = (reportYear - 1) + "10";
                    monthCount = month + 3;
                }
                CYMonthEnd = timeStr;
            }
            FYHeader = "FISCAL YEAR " + reportYear.ToString();


            xlApp = new SAExcelApplication();
            xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNCT002R1.xlsx", false);

            reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
            reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");

            string locationStr = this.LocationIn.Split(new Char[] { ',' })[0];
            if (locationStr == "X")
            {
                /******************************************
                 * ALL - include States, Regions, and US
                 *****************************************/
                DataSet dsState, ds;
                emptyRegion = "Location:  ALL";
                emptyState = "";

                //
                // Loop through each region and individual states within region
                //
                for (int regionIndex = -8; regionIndex <= -2; regionIndex++)
                {
                    regionId = regionIndex.ToString();
                    sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
                    dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                    regionName = dsState.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
                    regionLabel = "Region:  " + regionName;
                    regionShortName = dsState.Tables[0].Rows[0][2].ToString();

                    ds = GetForm152Data(regionId, SQL_INDV_SA);
                    CategorizeAgencyId(ds);
                    bool showStateTotal = false;
                    for (int i = 0; i < SAArray.Count; i++)
                    {
                        worksheetName = GetStateAbbr(dsState, SAArray[i].ToString().Substring(0, 2));
                        ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
                        dv = ds.Tables[0].DefaultView;
                        BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_SA);

                        /*
                         * State Total
                         */
                        if (i < SAArray.Count - 1)
                        {
                            if (SAArray[i].ToString().Substring(0, 2) == SAArray[i + 1].ToString().Substring(0, 2))
                            {
                                /*
                                 * Next SA is also of the same state; multiple state SA's detected
                                 */
                                showStateTotal = true;
                            }
                            else if (showStateTotal)
                            {
                                /*
                                 * We've reached the last SA of a state that has multiple SA's.
                                 * Create state total worksheet
                                 */
                                worksheetName += " Total";
                                string stateId = SAArray[i].ToString().Substring(0, 2);
                                DataSet dsStateTotal = GetForm152Data(stateId, SQL_STATE_TOTAL);
                                DataView dvStateTotal = dsStateTotal.Tables[0].DefaultView;
                                BindData(regionLabel, worksheetName, reportDate, reportTime, dvStateTotal, SQL_STATE_TOTAL);
                                //------------------------------------------------------------------------------------------
                                dsStateTotal = GetForm152IsEstimateData(stateId);
                                if (dsStateTotal.Tables[0].Rows.Count > 0)
                                {
                                    SetEstimateForTotalWorksheet(dsStateTotal);
                                }

                                showStateTotal = false;
                            }
                        }
                        else if (showStateTotal)	//i == SAArray.Count - 1
                        {
                            /*
                             * We've reached the very last SA. 
                             * If this particular state has multiple SA's, then
                             * create state total worksheet
                             */
                            worksheetName += " Total";
                            string stateId = SAArray[i].ToString().Substring(0, 2);
                            DataSet dsStateTotal = GetForm152Data(stateId, SQL_STATE_TOTAL);
                            DataView dvStateTotal = dsStateTotal.Tables[0].DefaultView;
                            BindData(regionLabel, worksheetName, reportDate, reportTime, dvStateTotal, SQL_STATE_TOTAL);
                            //------------------------------------------------------------------------------------------
                            dsStateTotal = GetForm152IsEstimateData(stateId);
                            if (dsStateTotal.Tables[0].Rows.Count > 0)
                            {
                                SetEstimateForTotalWorksheet(dsStateTotal);
                            }

                            showStateTotal = false;
                        }
                    }

                    GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);
                }

                GenerateUSTotals(reportDate, reportTime);
            }
            else if (locationStr == "0")
            {
                /**********
                 * US
                 *********/
                emptyRegion = "National Totals";
                GenerateUSTotals(reportDate, reportTime);
            }
            else if (Convert.ToInt32(locationStr) < 0)
            {
                /**********
                 * Region
                 *********/
                regionId = locationStr;
                sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
                DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                regionName = dsState.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
                regionLabel = "Region:  " + regionName;
                emptyRegion = regionLabel;
                regionShortName = dsState.Tables[0].Rows[0][2].ToString();

                DataSet ds = GetForm152Data(locationStr, SQL_INDV_SA);
                CategorizeAgencyId(ds);
                bool showStateTotal = false;
                for (int i = 0; i < SAArray.Count; i++)
                {
                    worksheetName = GetStateAbbr(dsState, SAArray[i].ToString().Substring(0, 2));
                    ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
                    dv = ds.Tables[0].DefaultView;
                    BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_SA);

                    /*
                     * State Total
                     */
                    if (i < SAArray.Count - 1)
                    {
                        if (SAArray[i].ToString().Substring(0, 2) == SAArray[i + 1].ToString().Substring(0, 2))
                        {
                            /*
                             * Next SA is also of the same state; multiple state SA's detected
                             */
                            showStateTotal = true;
                        }
                        else if (showStateTotal)
                        {
                            /*
                             * We've reached the last SA of a state that has multiple SA's.
                             * Create state total worksheet
                             */
                            worksheetName += " Total";
                            string stateId = SAArray[i].ToString().Substring(0, 2);
                            DataSet dsStateTotal = GetForm152Data(stateId, SQL_STATE_TOTAL);
                            DataView dvStateTotal = dsStateTotal.Tables[0].DefaultView;
                            BindData(regionLabel, worksheetName, reportDate, reportTime, dvStateTotal, SQL_STATE_TOTAL);
                            //------------------------------------------------------------------------------------------
                            dsStateTotal = GetForm152IsEstimateData(stateId);
                            if (dsStateTotal.Tables[0].Rows.Count > 0)
                            {
                                SetEstimateForTotalWorksheet(dsStateTotal);
                            }

                            showStateTotal = false;
                        }
                    }
                    else if (showStateTotal)	//i == SAArray.Count - 1
                    {
                        /*
                         * We've reached the very last SA. 
                         * If this particular state has multiple SA's, then
                         * create state total worksheet
                         */
                        worksheetName += " Total";
                        string stateId = SAArray[i].ToString().Substring(0, 2);
                        DataSet dsStateTotal = GetForm152Data(stateId, SQL_STATE_TOTAL);
                        DataView dvStateTotal = dsStateTotal.Tables[0].DefaultView;
                        BindData(regionLabel, worksheetName, reportDate, reportTime, dvStateTotal, SQL_STATE_TOTAL);
                        //------------------------------------------------------------------------------------------
                        dsStateTotal = GetForm152IsEstimateData(stateId);
                        if (dsStateTotal.Tables[0].Rows.Count > 0)
                        {
                            SetEstimateForTotalWorksheet(dsStateTotal);
                        }

                        showStateTotal = false;
                    }
                }

                GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);

                GenerateUSTotals(reportDate, reportTime);
            }
            else if (Convert.ToInt32(locationStr) > 0)
            {
                /**********
                 * State
                 *********/
                sql = "SELECT R.RegionId, R.Name, R.Shortname, S.Name, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND S.StateId = " + locationStr;
                DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                regionId = dsState.Tables[0].Rows[0][0].ToString();
                regionName = dsState.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
                regionLabel = "Region:  " + regionName;
                emptyRegion = regionLabel;
                regionShortName = dsState.Tables[0].Rows[0][2].ToString();
                stateName = dsState.Tables[0].Rows[0][3].ToString();
                emptyState = "State:  " + stateName;
                worksheetName = dsState.Tables[0].Rows[0][4].ToString();

                DataSet ds = GetForm152Data(locationStr, SQL_INDV_SA);
                CategorizeAgencyId(ds);
                for (int i = 0; i < SAArray.Count; i++)
                {
                    ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
                    dv = ds.Tables[0].DefaultView;
                    BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_SA);
                }
                /*
                 * If a state has more than one SA/RO, then create worksheet for state total
                 */
                if (SAArray.Count > 1)
                {
                    worksheetName += " Total";
                    DataSet dsStateTotal = GetForm152Data(locationStr, SQL_STATE_TOTAL);
                    DataView dvStateTotal = dsStateTotal.Tables[0].DefaultView;
                    BindData(regionLabel, worksheetName, reportDate, reportTime, dvStateTotal, SQL_STATE_TOTAL);

                    dsStateTotal = GetForm152IsEstimateData(locationStr);
                    if (dsStateTotal.Tables[0].Rows.Count > 0)
                    {
                        SetEstimateForTotalWorksheet(dsStateTotal);
                    }
                }

                GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);

                GenerateUSTotals(reportDate, reportTime);
            }


            /*
             * Assign sequential numbers (1)...(n) to Excel worksheets having the location 
             * (i.e. region or state) name
             */
            int index = 0;
            for (int i = 0; i < worksheetNameArray.Count - 1; i++)
            {
                if (worksheetNameArray[i].ToString() == worksheetNameArray[i + 1].ToString())
                {
                    index++;
                    worksheetNameArray[i] += " (" + index.ToString() + ")";
                    if ((i + 1) == (worksheetNameArray.Count - 1))
                    {
                        index++;
                        worksheetNameArray[i + 1] += " (" + index.ToString() + ")";
                    }
                }
                else
                {
                    if ((i > 0) && (worksheetNameArray[i - 1].ToString().IndexOf(worksheetNameArray[i].ToString()) >= 0))
                    {
                        index++;
                        worksheetNameArray[i] += " (" + index.ToString() + ")";
                    }
                    index = 0;
                }
            }

            if (worksheetNameArray.Count == 0)
            {
                SAWorksheet sheet = xlApp.Worksheets[1];
                sheet.Cells[2, 1].Value = emptyRegion;
                sheet.Cells[3, 1].Value = emptyState;
                sheet.Cells[4, 1].Value = "";
                sheet.Cells[4, 4].Value = FYHeader;
                sheet.Cells[1, 11].Value = reportDate;
                sheet.Cells[2, 11].Value = reportTime;
                for (int row = 11; row <= 24; row++)
                    for (int col = 1; col <= 11; col++)
                    {
                        sheet.Cells[row, col].ClearContents();
                    }
                for (int col = 3; col <= 11; col++)
                {
                    sheet.Cells[25, col].ClearContents();
                }
                sheet.Cells[12, 1].Value = "  No data found for the selected criteria";
                sheet.Cells[12, 1].Format.Font.Bold = 1;
                sheet.Cells[12, 1].Format.WrapText = 0;

                sheet.PageSetup.HeaderMargin = 0.25;
                sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
                sheet.PageSetup.LeftFooter = FOOTER_LEFT;
                sheet.PageSetup.CenterFooter = FOOTER_CENTER;
                //sheet.PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
            }
            else
            {
                for (int i = 0; i < worksheetNameArray.Count; i++)
                {
                    SAWorksheet sheet = xlApp.Worksheets[i + 1];
                    sheet.Name = worksheetNameArray[i].ToString();
                    sheet.PageSetup.HeaderMargin = 0.25;
                    sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
                    sheet.PageSetup.LeftFooter = FOOTER_LEFT;
                    sheet.PageSetup.CenterFooter = FOOTER_CENTER;
                    //sheet.PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
                }
            }

            return xlApp;
        }


        private DataSet GetForm152Data(string location, int sqlType)
        {
            //			StringBuilder sql = new StringBuilder(@"
            //					SELECT $Columns$
            //					FROM $DB$..TMeasure16 M
            //					$InnerJoins$
            //					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
            //					AND M.ElementId IN (16003,16717,16714,16718,16715,16719,16716)
            //					AND M.AgencyId IN
            //						(SELECT APFW.AgencyId
            //						 FROM TAgency_Program_FormWhen APFW
            //						      INNER JOIN TAgency A 
            //										 ON APFW.AgencyId = A.AgencyId
            //										 AND APFW.FormId = '152'
            //										 AND APFW.ProgramId = 'FDPIR'
            //										 AND APFW.CYMonthStart <= $CYMonthEnd$
            //										 AND APFW.CYMonthEnd >= $CYMonthStart$
            //							  INNER JOIN TState S 
            //										 ON A.StateId = S.StateId
            //										 $LocationSQL$
            //						)
            //					$TotalGroupBy$
            //                    $OrderBy$
            //			");
            StringBuilder sql = new StringBuilder(@"
					SELECT $Columns$
					FROM $DB$..TMeasure016 M
					$InnerJoins$
					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
					AND M.ElementId IN (16003,16717,16714,16718,16715,16719,16716)
					AND M.AgencyId IN
						(SELECT DISTINCT S.AgencyId
						 FROM $DB$..TMeasure016 S
						 WHERE S.AgencyId <> '3092701'
                         AND S.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
						 AND S.ElementId IN (16003,16717,16714,16718,16715,16719,16716)
 						 $LocationSQL$
						)
					$TotalGroupBy$
                    $OrderBy$
			");


            if (location == "ALL")
            {
                switch (sqlType)
                {
                    case SQL_INDV_SA: sql.Replace("$Columns$", "M.AgencyId, S.Name, DA.DistributionAgencyId, A.Name, M.CYMonth, M.ElementId, M.CellValue, (M.IsSystemEstimate|M.IsUserEstimate) AS IsEstimate");
                        sql.Replace("$InnerJoins$", "INNER JOIN TAgency A ON M.AgencyId = A.AgencyId " +
                                                    "INNER JOIN TDistributionAgency DA ON M.AgencyId = DA.AgencyId AND DA.ProgramId = 'FDPIR' " +
                                                    "INNER JOIN TState S ON A.StateId = S.StateId");
                        sql.Replace("$LocationSQL$", "");
                        sql.Replace("$TotalGroupBy$", "");
                        sql.Replace("$OrderBy$", "ORDER BY M.AgencyId, M.CYMonth, M.ElementId");
                        break;
                    case SQL_REGION_US_TOTAL: sql.Replace("$Columns$", "M.CYMonth, M.ElementId, SUM(M.CellValue)");
                        sql.Replace("$InnerJoins$", "");
                        sql.Replace("$LocationSQL$", "");
                        sql.Replace("$TotalGroupBy$", "GROUP BY M.CYMonth, M.ElementId");
                        sql.Replace("$OrderBy$", "ORDER BY M.CYMonth, M.ElementId");
                        break;
                }
            }
            else if (Convert.ToInt32(location) < 0)	//Region
            {
                switch (sqlType)
                {
                    case SQL_INDV_SA: sql.Replace("$Columns$", "M.AgencyId, S.Name, DA.DistributionAgencyId, A.Name, M.CYMonth, M.ElementId, M.CellValue, (M.IsSystemEstimate|M.IsUserEstimate) AS IsEstimate");
                        sql.Replace("$InnerJoins$", "INNER JOIN TAgency A ON M.AgencyId = A.AgencyId " +
                                    "INNER JOIN TDistributionAgency DA ON M.AgencyId = DA.AgencyId AND DA.ProgramId = 'FDPIR' " +
                                    "INNER JOIN TState S ON A.StateId = S.StateId");
                        sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
                        sql.Replace("$TotalGroupBy$", "");
                        sql.Replace("$OrderBy$", "ORDER BY M.AgencyId, M.CYMonth, M.ElementId");
                        break;
                    case SQL_REGION_US_TOTAL:
                        sql.Replace("$Columns$", "M.CYMonth, M.ElementId, SUM(M.CellValue)");
                        sql.Replace("$InnerJoins$", "");
                        sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
                        sql.Replace("$TotalGroupBy$", "GROUP BY M.CYMonth, M.ElementId");
                        sql.Replace("$OrderBy$", "ORDER BY M.CYMonth, M.ElementId");
                        break;
                }
            }
            else	//State
            {
                switch (sqlType)
                {
                    case SQL_INDV_SA: sql.Replace("$Columns$", "M.AgencyId, S.Name, DA.DistributionAgencyId, A.Name, M.CYMonth, M.ElementId, M.CellValue, (M.IsSystemEstimate|M.IsUserEstimate) AS IsEstimate");
                        sql.Replace("$InnerJoins$", "INNER JOIN TAgency A ON M.AgencyId = A.AgencyId " +
                                                    "INNER JOIN TDistributionAgency DA ON M.AgencyId = DA.AgencyId AND DA.ProgramId = 'FDPIR' " +
                                                    "INNER JOIN TState S ON A.StateId = S.StateId");
                        sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
                        sql.Replace("$TotalGroupBy$", "");
                        sql.Replace("$OrderBy$", "ORDER BY M.AgencyId, M.CYMonth, M.ElementId");
                        break;
                    case SQL_STATE_TOTAL:
                        sql.Replace("$Columns$", "M.CYMonth, M.ElementId, SUM(M.CellValue)");
                        sql.Replace("$InnerJoins$", "");
                        sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
                        sql.Replace("$TotalGroupBy$", "GROUP BY M.CYMonth, M.ElementId");
                        sql.Replace("$OrderBy$", "ORDER BY M.CYMonth, M.ElementId");
                        break;
                }
            }
            sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
            sql.Replace("$CYMonthStart$", CYMonthStart);
            sql.Replace("$CYMonthEnd$", CYMonthEnd);

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
            return ds;
        }


        private DataSet GetForm152IsEstimateData(string location)
        {
            //			StringBuilder sql = new StringBuilder(@"
            //					SELECT DISTINCT M.CYMonth
            //					FROM $DB$..TMeasure16 M
            //					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
            //					AND M.ElementId IN (16003,16717,16714,16718,16715,16719,16716)
            //					AND M.AgencyId IN
            //						(SELECT APFW.AgencyId
            //						 FROM TAgency_Program_FormWhen APFW
            //						      INNER JOIN TAgency A 
            //										 ON APFW.AgencyId = A.AgencyId
            //										 AND APFW.FormId = '152'
            //										 AND APFW.ProgramId = 'FDPIR'
            //										 AND APFW.CYMonthStart <= $CYMonthEnd$
            //										 AND APFW.CYMonthEnd >= $CYMonthStart$
            //							  INNER JOIN TState S 
            //										 ON A.StateId = S.StateId
            //										 $LocationSQL$
            //						)
            //					AND ((M.IsSystemEstimate = 1) OR (M.IsUserEstimate = 1))
            //					ORDER BY M.CYMonth
            //			");
            StringBuilder sql = new StringBuilder(@"
					SELECT DISTINCT M.CYMonth
					FROM $DB$..TMeasure016 M
					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
					AND M.ElementId IN (16003,16717,16714,16718,16715,16719,16716)
					AND M.AgencyId IN
						(SELECT DISTINCT S.AgencyId
						 FROM $DB$..TMeasure016 S
						      WHERE S.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
							  AND S.ElementId IN (16003,16717,16714,16718,16715,16719,16716)
 							  $LocationSQL$
						)
					AND ((M.IsSystemEstimate = 1) OR (M.IsUserEstimate = 1))
					ORDER BY M.CYMonth
			");

            if (location == "ALL")
            {
                sql.Replace("$LocationSQL$", "");
            }
            else if (Convert.ToInt32(location) < 0)		//Region
            {
                sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
            }
            else	//State	
            {
                sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
            }
            sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
            sql.Replace("$CYMonthStart$", CYMonthStart);
            sql.Replace("$CYMonthEnd$", CYMonthEnd);

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
            return ds;
        }


        private void CategorizeAgencyId(DataSet ds)
        {
            DataTable dt = ds.Tables[0];
            string agencyId;

            SAArray.Clear();

            for (int i = 0; i < dt.Rows.Count; i++)
            {
                agencyId = dt.Rows[i][0].ToString().Trim();
                if (!SAArray.Contains(agencyId))
                    SAArray.Add(agencyId);
            }
        }


        private bool BindData(string region, string worksheetName,
                              string reportDate, string reportTime,
                              DataView dv, int sqlType)
        {
            SAWorksheet sheet;
            //string agencyId = " ", stateName = "", formCellId;
            string[] monthAbbrv = new string[] {"October","November","December","January","February","March",
												"April","May","June","July","August","September"};

            worksheetNameArray.Add(worksheetName);
            sheet = createOneSheet();


            // Report Header
            sheet.Cells[2, 1].Value = region;
            sheet.Cells[4, 4].Value = FYHeader;
            sheet.Cells[1, 11].Value = reportDate;
            sheet.Cells[2, 11].Value = reportTime;

            int colCYMonth = 0, colElementId = 0, colCellValue = 0;
            if (sqlType == SQL_INDV_SA)
            {
                foreach (DataRowView row in dv)
                {
                    sheet.Cells[3, 1].Value = "State:  " + row[1].ToString();
                    sheet.Cells[4, 1].Value = "Reporting Unit:";
                    //sheet.Cells[4,2].Value = row[2].ToString();		//Reporting Unit No.
                    sheet.Cells[4, 2].Value = GetSoldToCodeBYDAId(reportYear, row[2].ToString());
                    sheet.Cells[5, 2].Value = row[3].ToString();		//Agency Name
                    break;
                }

                colCYMonth = 4;
                colElementId = 5;
                colCellValue = 6;
            }
            else  //sqlType == SQL_STATE_TOTAL or SQL_REGION_US_TOTAL
            {
                if (sqlType == SQL_STATE_TOTAL)
                {
                    /*
                     * For State Total worksheet, copy state name from previous worksheet.
                     */
                    sheet.Cells[3, 1].Value = xlApp.Worksheets[worksheetNameArray.Count - 1].Cells[3, 1].Value.ToString();
                }

                //Hide the Reporting Unit field for state, regional or national total worksheet
                sheet.Cells[4, 1].Value = "";
                sheet.Cells[4, 2].Value = "";
                sheet.Cells[5, 2].Value = "";

                colCYMonth = 0;
                colElementId = 1;
                colCellValue = 2;
            }


            if (monthCount <= 6)
            {
                for (int i = 0; i < monthCount; i++)
                {
                    sheet.Cells[11 + i, 1].Value = monthAbbrv[i];
                }

                for (int row = 11 + monthCount; row <= 23; row++)
                    for (int col = 1; col <= 9; col++)
                        sheet.Cells[row, col].ClearContents();
            }
            else
            {
                for (int i = 0; i < 6; i++)
                {
                    sheet.Cells[11 + i, 1].Value = monthAbbrv[i];
                }
                for (int i = 6; i < monthCount; i++)
                {
                    sheet.Cells[12 + i, 1].Value = monthAbbrv[i];
                }

                for (int row = 12 + monthCount; row <= 23; row++)
                    for (int col = 1; col <= 9; col++)
                        sheet.Cells[row, col].ClearContents();
            }


            int month, rowOffset;
            double[] cumulativeTotal = new double[9];

            //preset to digit 0 on cell to fix format issue of new officeWriter
            for (int i = 11; i <= (monthCount > 6 ? monthCount + 11: monthCount + 10); i++) 
                for (int j = 3; j < 10; j++)
                    if (i != 17)
                        sheet.Cells[i, j].Value = Convert.ToDouble("0.00");
            
            foreach (DataRowView row in dv)
            {
                month = Convert.ToInt32(row[colCYMonth].ToString().Substring(4));
                if (month >= 10)
                    rowOffset = month - 10;
                else if (month <= 3)
                    rowOffset = month + 2;
                else
                    rowOffset = month + 3;

                /**************************************************
                 *	Column                 | ElementId(s)
                 *  -----------------------|---------------------
                 *	Actual Participation   | 16003
                 *  Entitlements lbs.      | 16717
                 *  Entitlements $         | 16714
                 *  Bonus        lbs.      | 16718
                 *  Bonus        $         | 16715
                 *  Free         lbs.      | 16719
                 *  Free         $         | 16716
                 **************************************************/

                //sheet.Cells[11 + rowOffset, 8].Value = Convert.ToDouble("0.00");
                //sheet.Cells[11 + rowOffset, 9].Value = Convert.ToDouble("0.00"); 

                switch (row[colElementId].ToString())
                {
                    case "16003": sheet.Cells[11 + rowOffset, 3].Value = Convert.ToInt64(row[colCellValue]);
                        cumulativeTotal[0] += Convert.ToInt64(row[colCellValue]);
                        break;
                    case "16717": sheet.Cells[11 + rowOffset, 4].Value = Convert.ToDouble(row[colCellValue]);
                        cumulativeTotal[1] += Convert.ToDouble(row[colCellValue]);
                        break;
                    case "16714": sheet.Cells[11 + rowOffset, 5].Value = Convert.ToDouble(row[colCellValue]);
                        cumulativeTotal[2] += Convert.ToDouble(row[colCellValue]);
                        break;
                    case "16718": sheet.Cells[11 + rowOffset, 6].Value = Convert.ToDouble(row[colCellValue]);
                        cumulativeTotal[3] += Convert.ToDouble(row[colCellValue]);
                        break;
                    case "16715": sheet.Cells[11 + rowOffset, 7].Value = Convert.ToDouble(row[colCellValue]);
                        cumulativeTotal[4] += Convert.ToDouble(row[colCellValue]);
                        break;
                    case "16719": sheet.Cells[11 + rowOffset, 8].Value = Convert.ToDouble(row[colCellValue]);
                        cumulativeTotal[5] += Convert.ToDouble(row[colCellValue]);
                        break;
                    case "16716": sheet.Cells[11 + rowOffset, 9].Value = Convert.ToDouble(row[colCellValue]);
                        cumulativeTotal[6] += Convert.ToDouble(row[colCellValue]);
                        break;
                }

                if ((sqlType == SQL_INDV_SA) &&
                    (Convert.ToBoolean(row[7])) &&
                    (sheet.Cells[11 + rowOffset, 2].Value.ToString() == ""))
                {
                    sheet.Cells[11 + rowOffset, 2].Value = "*";
                    sheet.Cells[25, 2].Value = "*";
                    sheet.Cells[27, 2].Value = "*";
                    sheet.Cells[32, 1].Value = "*  Estimated - prior month data used for one or more Indian Reservations";
                }
            }

            cumulativeTotal[7] = cumulativeTotal[1] +	//Entitlements Pounds
                                 cumulativeTotal[3] +	//Bonus Pounds
                                 cumulativeTotal[5];	//Free Pounds
            cumulativeTotal[8] = cumulativeTotal[2] +	//Entitlements Dollars
                                 cumulativeTotal[4] +	//Bonus Dollars
                                 cumulativeTotal[6];	//Free Dollars

            /*
             * Mon. AVG/Person 
             */
            sheet.Cells[27, 3].Value = cumulativeTotal[0] / monthCount;
            if (cumulativeTotal[0] == 0)
            {
                for (int i = 1; i <= 8; i++)
                    sheet.Cells[27, 3 + i].Value = 0;
            }
            else
            {
                for (int i = 1; i <= 8; i++)
                    sheet.Cells[27, 3 + i].Value = Convert.ToDouble(cumulativeTotal[i]) / Convert.ToDouble(cumulativeTotal[0]);
            }

            return true;
        }


        private void GenerateRegionTotals(string regionId, string regionName, string regionShortName,
                                          string reportDate, string reportTime)
        {
            DataSet ds = GetForm152Data(regionId, SQL_REGION_US_TOTAL);
            if (ds.Tables[0].Rows.Count > 0)
            {
                DataView dv = ds.Tables[0].DefaultView;
                string regionCaption = "REGION:  " + regionName;
                string worksheetName = regionShortName + " Total";
                BindData(regionCaption, worksheetName, reportDate, reportTime, dv, SQL_REGION_US_TOTAL);

                ds = GetForm152IsEstimateData(regionId);
                if (ds.Tables[0].Rows.Count > 0)
                {
                    SetEstimateForTotalWorksheet(ds);
                }
            }
        }


        private void GenerateUSTotals(string reportDate, string reportTime)
        {
            DataSet ds = GetForm152Data("ALL", SQL_REGION_US_TOTAL);
            DataView dv = ds.Tables[0].DefaultView;
            BindData("National Totals", "U.S. Total", reportDate, reportTime, dv, SQL_REGION_US_TOTAL);

            ds = GetForm152IsEstimateData("ALL");
            if (ds.Tables[0].Rows.Count > 0)
            {
                SetEstimateForTotalWorksheet(ds);
            }
        }


        private string GetRegionName(DataTable dtRegion, string regionId)
        {
            string RegionName = "";

            if (dtRegion.Rows.Count > 0)
            {
                for (int i = 0; i < dtRegion.Rows.Count; i++)
                {
                    if (dtRegion.Rows[i][0].ToString() == regionId)
                    {
                        RegionName = dtRegion.Rows[i][1].ToString();
                        break;
                    }
                }
            }

            return RegionName;
        }

        private string GetRegionShortName(DataTable dtRegion, string regionId)
        {
            string Name = "";

            if (dtRegion.Rows.Count > 0)
            {
                for (int i = 0; i < dtRegion.Rows.Count; i++)
                {
                    if (dtRegion.Rows[i][0].ToString() == regionId)
                    {
                        Name = dtRegion.Rows[i][2].ToString();
                        break;
                    }
                }
            }

            return Name;
        }


        private string GetStateAbbr(DataSet dsState, string stateId)
        {
            for (int i = 0; i < dsState.Tables[0].Rows.Count; i++)
            {
                if (Convert.ToInt32(dsState.Tables[0].Rows[i][3].ToString()) ==
                    Convert.ToInt32(stateId))
                {
                    return dsState.Tables[0].Rows[i][4].ToString();
                }
            }

            return "";
        }


        private bool IsDatasetNull(DataSet ds)
        {
            bool hasData = false;

            for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
            {
                //check the original CellValue column for NULL value
                if (ds.Tables[0].Rows[i][3] != DBNull.Value)
                {
                    hasData = true;
                    break;
                }
            }

            return !hasData;
        }

        private SAWorksheet createOneSheet()
        {

            if (worksheetNameArray.Count > 1)
                xlApp.Worksheets[worksheetNameArray.Count - 1].Copy();

            SAWorksheet sheet = xlApp.Worksheets[worksheetNameArray.Count];
            sheet.ShowGridlines = 0;

            /*
             * Re-initialize new worksheet
             */
            sheet.Cells[2, 1].Value = "";
            sheet.Cells[3, 1].Value = "";
            sheet.Cells[4, 1].Value = "";
            sheet.Cells[4, 2].Value = "";
            sheet.Cells[5, 2].Value = "";
            for (int row = 11; row <= 27; row++)
            {
                sheet.Cells[row, 2].Value = "";
            }
            for (int row = 11; row <= 16; row++)
                for (int col = 3; col <= 9; col++)
                {
                    sheet.Cells[row, col].Value = "0";

                }
            for (int row = 18; row <= 23; row++)
                for (int col = 3; col <= 9; col++)
                {
                    sheet.Cells[row, col].Value = "0";

                }
            for (int col = 3; col <= 11; col++)
            {
                sheet.Cells[27, col].Value = "0";
            }
            sheet.Cells[32, 1].Value = "";

            return sheet;
        }

        private void SetEstimateForTotalWorksheet(DataSet ds)
        {
            SAWorksheet sheet = xlApp.Worksheets[worksheetNameArray.Count];

            for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
            {
                switch (ds.Tables[0].Rows[i][0].ToString().Substring(4))
                {
                    case "10": sheet.Cells[11, 2].Value = "*"; break;
                    case "11": sheet.Cells[12, 2].Value = "*"; break;
                    case "12": sheet.Cells[13, 2].Value = "*"; break;
                    case "01": sheet.Cells[14, 2].Value = "*"; break;
                    case "02": sheet.Cells[15, 2].Value = "*"; break;
                    case "03": sheet.Cells[16, 2].Value = "*"; break;
                    case "04": sheet.Cells[18, 2].Value = "*"; break;
                    case "05": sheet.Cells[19, 2].Value = "*"; break;
                    case "06": sheet.Cells[20, 2].Value = "*"; break;
                    case "07": sheet.Cells[21, 2].Value = "*"; break;
                    case "08": sheet.Cells[22, 2].Value = "*"; break;
                    case "09": sheet.Cells[23, 2].Value = "*"; break;
                }
            }

            sheet.Cells[25, 2].Value = "*";
            sheet.Cells[27, 2].Value = "*";
            sheet.Cells[32, 1].Value = "*  Estimated";
        }


        protected override void GetTimeList()
        {
            //			
            //			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
            //			string reportHeader = timeStr;
            //			int reportYear = Convert.ToInt32(reportHeader.Substring(0,4));
            //
            //			timeArray = new string[DataColumnNumber];
            //			timeList = "";
            //			for(int i=0;i<DataColumnNumber;i++){
            //				timeArray[i] = reportHeader.Replace(reportYear.ToString(), (reportYear-5+i).ToString());
            //				timeList += timeArray[i] + "," ;
            //			}
            //
            //			timeList = timeList.Remove(timeList.LastIndexOf(","),1);
        }


        protected override void GetLocationList()
        {
            //			//this.LocationList = "0";
            //			string[] locationIn = this.LocationIn.Split(new Char[] {','});
            //			this.LocationList = locationIn[0].ToString();
        }

        /// <summary>
        /// Get SoldtoCode from DA code if reportYear is greater than FY2012,
        /// otherwise returns DA code
        /// </summary>
        /// <param name="reportYear"></param>
        /// <param name="DAId"></param>
        /// <returns>SoldToCode</returns>
        /// Notes: Update this method will affect a serise of methods, acrosee different classes, 
        ///        that call this method.
        internal string GetSoldToCodeBYDAId(int reportYear, string DAId)
        {
            string returnCode = "";

            if (reportYear < 2012)
                returnCode = DAId;
            else
            {
                if (htDAToSoldTo.ContainsKey(DAId))
                    returnCode = htDAToSoldTo[DAId].ToString();
                else
                {
                    using (SqlConnection cn = new SqlConnection(ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"].ToString()))
                    {
                        using (SqlCommand cmd = new SqlCommand())
                        {
                            cmd.Connection = cn;

                            cmd.CommandText = @"Select Distinct Name, DistributionAgencyId, Isnull(SoldToCode, '') As SoldToCode
                                                From TAgency A Join TDistributionAgency DA On A.AgencyId = DA.AgencyId
                                                Where DistributionAgencyId = '" + DAId + @"'";

                            cn.Open();

                            using (SqlDataReader dr = cmd.ExecuteReader())
                            {
                                if (dr.Read())
                                {
                                    returnCode = dr["SoldToCode"].ToString();
                                    if ((!htDAToSoldTo.ContainsKey(DAId)) && (dr["SoldToCode"].ToString() != ""))
                                        htDAToSoldTo.Add(DAId, returnCode);
                                }

                                dr.Close();
                            }
                        }
                    }
                }
            }

            return returnCode;
        }
    }
}