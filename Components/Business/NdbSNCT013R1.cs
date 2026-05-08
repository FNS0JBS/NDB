using System;
using System.Collections;
using System.Collections.Specialized;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Diagnostics;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business
{

    public class NdbSNCT013R1 : NdbReport
    {
        int reportYear, monthCount;
        string CYMonthStart, CYMonthEnd, FYHeader;
        string reportDate, reportTime;
        ArrayList monthArray = new ArrayList();
        ArrayList SAArray = new ArrayList();
        ArrayList SAIndexArray = new ArrayList();
        ArrayList DAArray = new ArrayList();
        ArrayList newStateArray = new ArrayList();
        ArrayList worksheetNameArray = new ArrayList();
        StringDictionary codeRow = new StringDictionary();
        DataTable dtCommGroupSAMonthly, dtCommGroupSATotal;
        DataTable dtCommGroupStateMonthly, dtCommGroupStateTotal;
        DataTable dtCommGroupRegionMonthly, dtCommGroupRegionTotal;
        DataTable dtCommGroupUSMonthly, dtCommGroupUSTotal;
        DataTable dtSAMonthly, dtSATotal;
        DataTable dtStateMonthly, dtStateTotal;
        DataTable dtRegionMonthly, dtRegionTotal;
        DataTable dtUSMonthly, dtUSTotal;
        int footnote4RowIndex = 0;
        bool showFootnote4;

        const int SQL_SA_MONTHLY = 0;
        const int SQL_SA_TOTAL = 1;
        const int SQL_STATE_MONTHLY = 2;
        const int SQL_STATE_TOTAL = 3;
        const int SQL_REGION_MONTHLY = 4;
        const int SQL_REGION_TOTAL = 5;
        const int SQL_US_MONTHLY = 6;
        const int SQL_US_TOTAL = 7;

        string[] monthName = new string[] {"October","November","December","January","February","March",
											"April","May","June","July","August","September"};

        //		System.DateTime dtBegin;

        public NdbSNCT013R1()
        {
            this.ReportName = "SNCT013R1";
        }

        public override SAExcelApplication GenerateWorkBook()
        {
            DataSet ds;
            DataView dv, dvTotal, dvCommodityGroup, dvStateCommodityGroup, dvState;
            string sql, regionId, regionName, regionShortName, regionLabel, stateName, stateAbbrev, worksheetName = "";
            string emptyRegion = "", emptyState = "";
            int timeStrYear;

            sql = "SELECT RegionId, Name, Shortname from TRegion";
            DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
            DataTable dtRegion = dsRegion.Tables[0];

            string timeStr = this.TimeIn.Split(new Char[] { ',' })[0];
            timeStrYear = Convert.ToInt32(timeStr.Substring(0, 4));
            if (timeStr.Length == 4)
            {
                string cutoff = lookup.GetReportCutOffTime("SNCT013R1", NdbConstant.DB_ANALYSIS).ToString();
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
                    {
                        monthCount = cutoffMonth - 9;

                        for (int i = 10; i <= cutoffMonth; i++)
                            monthArray.Add((reportYear - 1) + i.ToString());
                    }
                    else
                    {
                        monthCount = cutoffMonth + 3;

                        monthArray.Add((reportYear - 1) + "10");
                        monthArray.Add((reportYear - 1) + "11");
                        monthArray.Add((reportYear - 1) + "12");
                        for (int i = 1; i <= cutoffMonth; i++)
                            monthArray.Add(timeStrYear + "0" + i.ToString());
                    }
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

                    monthArray.Add((reportYear - 1) + "10");
                    monthArray.Add((reportYear - 1) + "11");
                    monthArray.Add((reportYear - 1) + "12");
                    for (int i = 1; i <= 9; i++)
                        monthArray.Add(timeStrYear + "0" + i.ToString());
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

                    for (int i = 10; i <= month; i++)
                        monthArray.Add(timeStrYear + i.ToString());
                }
                else
                {
                    reportYear = timeStrYear;
                    CYMonthStart = (reportYear - 1) + "10";
                    monthCount = month + 3;

                    monthArray.Add((reportYear - 1) + "10");
                    monthArray.Add((reportYear - 1) + "11");
                    monthArray.Add((reportYear - 1) + "12");
                    for (int i = 1; i <= month; i++)
                        monthArray.Add(timeStrYear + "0" + i.ToString());
                }
                CYMonthEnd = timeStr;
            }
            FYHeader = "FISCAL YEAR " + reportYear.ToString();


            xlApp = new SAExcelApplication();
            xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNCT013R1.xlsx", false);

            reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
            reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");

            string locationStr = this.LocationIn.Split(new Char[] { ',' })[0];

            sql = "EXEC POutputReportSNCT013R1 " +
                "@Database=" + SqlAccess.SqlDB_Analysis + ", " +
                "@LocationId=" + locationStr + ", " +
                "@FY=" + reportYear + ", " +
                "@CYMonthStart=" + CYMonthStart + ", " +
                "@CYMonthEnd=" + CYMonthEnd;
            ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

            if (locationStr == "X")
            {
                //				/******************************************
                //				 * ALL - include States, Regions, and US
                //				 *****************************************/
                //				DataSet dsState;
                //				emptyRegion = "Location:  ALL";
                //				emptyState = "";
                //
                //				//
                //				// Loop through each region and individual states within region
                //				//
                //				for (int regionIndex = -8; regionIndex <= -2; regionIndex++)
                //				{
                //					regionId = regionIndex.ToString();
                //					sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
                //					dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                //					regionName = dsState.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
                //					regionLabel = "Region:  " + regionName;
                //					regionShortName = dsState.Tables[0].Rows[0][2].ToString();
                //
                //					ds = GetForm152Data(regionId, SQL_STATE_MONTHLY);
                //					if (monthArray.Count > 1)
                //					{
                //						dsTotal = GetForm152Data(regionId, SQL_STATE_TOTAL);
                //					}
                //					CategorizeAgencyId(ds);
                //					for (int i = 0; i < SAArray.Count; i++)
                //					{
                //						for (int j = 0; j < monthArray.Count; j++)
                //						{
                //							ds.Tables[0].DefaultView.RowFilter = "(AgencyId = '" + SAArray[i].ToString() + "' AND " +
                //								" CYMonth = " + monthArray[j].ToString() +
                //								") OR " +
                //								"(AgencyId IS NULL AND " +
                //								monthArray[j].ToString() + " >= CYMonthStart AND " +
                //								monthArray[j].ToString() + " <= CYMonthEnd" +
                //								")";						   
                //							dv = ds.Tables[0].DefaultView;
                //							FYHeader = monthName[j].ToUpper() + " " + monthArray[j].ToString().Substring(0,4) + "  FISCAL YEAR " + reportYear.ToString();
                //							BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_STATE_MONTHLY, monthArray[j].ToString());
                //						}
                //					
                //						if (monthArray.Count > 1)
                //						{
                //							dsTotal.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
                //							dvTotal = dsTotal.Tables[0].DefaultView;
                //							FYHeader = "OCT - " + monthName[monthArray.Count-1].ToString().ToUpper().Substring(0,3) + " " + monthArray[monthArray.Count-1].ToString().Substring(0,4) + "  FISCAL YEAR " + reportYear.ToString();
                //							BindData(regionLabel, worksheetName, reportDate, reportTime, dvTotal, SQL_STATE_TOTAL, "");
                //						}
                //					}
                //
                //					GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);
                //				}
                //
                //				GenerateUSTotals(reportDate, reportTime);
            }
            else if (locationStr == "0")
            {
                /**********
                 * US
                 *********/
                emptyRegion = "National";

                dtCommGroupUSMonthly = ds.Tables[0];
                dtCommGroupUSTotal = ds.Tables[1];
                dtUSMonthly = ds.Tables[2];
                dtUSTotal = ds.Tables[3];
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

                //Debug.WriteLine(DateTimeConversion.UTCConversion.ConvertUTCToEST());
                //dtBegin = DateTimeConversion.UTCConversion.ConvertUTCToEST();

                dtCommGroupSAMonthly = ds.Tables[0];
                dtCommGroupSATotal = ds.Tables[1];
                dtCommGroupStateMonthly = ds.Tables[2];
                dtCommGroupStateTotal = ds.Tables[3];
                dtCommGroupRegionMonthly = ds.Tables[4];
                dtCommGroupRegionTotal = ds.Tables[5];
                dtSAMonthly = ds.Tables[6];
                dtSATotal = ds.Tables[7];
                dtStateMonthly = ds.Tables[8];
                dtStateTotal = ds.Tables[9];
                dtRegionMonthly = ds.Tables[10];
                dtRegionTotal = ds.Tables[11];
                if (dtCommGroupSAMonthly.Rows.Count > 0)
                {
                    CategorizeAgencyId(dtSAMonthly);
                    int seq = 1;
                    for (int i = 0; i < SAArray.Count; i++)
                    {
                        stateAbbrev = GetStateAbbr(dsState, SAArray[i].ToString().Substring(0, 2));
                        //string stateNameIndexed = stateAbbrev + "_" + DAArray[i];
                        string stateNameIndexed = stateAbbrev + "_" + (DAArray[i].ToString().Trim().Length == 0 ? seq++ : DAArray[i]);
                        for (int j = 0; j < monthArray.Count; j++)
                        {
                            dtCommGroupSAMonthly.DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "' AND " +
                                                                         "CYMonth = " + monthArray[j].ToString();
                            dvCommodityGroup = dtCommGroupSAMonthly.DefaultView;
                            //
                            dtSAMonthly.DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "' AND " +
                                                                "CYMonth = " + monthArray[j].ToString();
                            dv = dtSAMonthly.DefaultView;
                            //
                            FYHeader = monthName[j].ToUpper() + " " + monthArray[j].ToString().Substring(0, 4) + "  FISCAL YEAR " + reportYear.ToString();
                            worksheetName = stateNameIndexed + " (" + monthName[j].ToString().Substring(0, 3) + ")";
                            //using (NdbSNCT002R1 fc = new NdbSNCT002R1())
                            //{
                            //    worksheetName = stateAbbrev + "_" + fc.GetSoldToCodeBYDAId(reportYear, DAArray[i].ToString()) + " (" + monthName[j].ToString().Substring(0, 3) + ")";
                            //}
                            if ((dv.Count == 1) && (dv[0][0] == DBNull.Value))
                            {
                                string stateLabel = "State: " + dv[0][2].ToString() + " - " +
                                                    dv[0][4].ToString() + " " +
                                                    dv[0][3].ToString();
                                SetEmptySheet(worksheetName, regionLabel, stateLabel, reportDate, reportTime, SQL_SA_MONTHLY);
                            }
                            else
                            {
                                BindData(regionLabel, worksheetName, reportDate, reportTime, dvCommodityGroup, dv, SQL_SA_MONTHLY, monthArray[j].ToString());
                            }
                        }
                        if (monthArray.Count > 1)
                        {
                            dtCommGroupSATotal.DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
                            dvCommodityGroup = dtCommGroupSATotal.DefaultView;
                            //
                            dtSATotal.DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
                            dvTotal = dtSATotal.DefaultView;
                            //
                            FYHeader = "OCT - " + monthName[monthArray.Count - 1].ToString().ToUpper().Substring(0, 3) + " " + monthArray[monthArray.Count - 1].ToString().Substring(0, 4) + "  FISCAL YEAR " + reportYear.ToString();
                            //worksheetName = stateNameIndexed + " Total";
                            using (NdbSNCT002R1 fc = new NdbSNCT002R1())
                            {
                                //worksheetName = stateAbbrev + "_" + fc.GetSoldToCodeBYDAId(reportYear, DAArray[i].ToString()) + " Total";
                                //worksheetName = stateAbbrev + "_" + (fc.GetSoldToCodeBYDAId(reportYear, DAArray[i].ToString()).Trim().Length == 0 ? (seq++).ToString() : fc.GetSoldToCodeBYDAId(reportYear, DAArray[i].ToString())) + " Total";
                                worksheetName = stateAbbrev + "_" + (stateNameIndexed.Trim().Length < 4 ? (seq++).ToString() : stateNameIndexed.Trim().Substring(3)) + " Total";
                            }
                            if ((dvTotal.Count == 1) && (dvTotal[0][4] == DBNull.Value))
                            {
                                string stateLabel = "State: " + dvTotal[0][1].ToString() + " - " +
                                                    dvTotal[0][3].ToString() + " " +
                                                    dvTotal[0][2].ToString();
                                SetEmptySheet(worksheetName, regionLabel, stateLabel, reportDate, reportTime, SQL_SA_TOTAL);
                            }
                            else
                            {
                                BindData(regionLabel, worksheetName, reportDate, reportTime, dvCommodityGroup, dvTotal, SQL_SA_TOTAL, "");
                            }
                        }

                        /*
                         * State
                         */
                        if (Convert.ToBoolean(newStateArray[i]))
                        {
                            for (int k = 0; k < monthArray.Count; k++)
                            {
                                dtCommGroupStateMonthly.DefaultView.RowFilter = "StateId = " + SAArray[i].ToString().Substring(0, 2) + " AND " +
                                                                                "CYMonth = " + monthArray[k].ToString();
                                dvStateCommodityGroup = dtCommGroupStateMonthly.DefaultView;
                                //
                                dtStateMonthly.DefaultView.RowFilter = "StateId = " + SAArray[i].ToString().Substring(0, 2) + " AND " +
                                                                     "CYMonth = " + monthArray[k].ToString();
                                dvState = dtStateMonthly.DefaultView;
                                //
                                FYHeader = monthName[k].ToUpper() + " " + monthArray[k].ToString().Substring(0, 4) + "  FISCAL YEAR " + reportYear.ToString();
                                worksheetName = stateAbbrev + " (" + monthName[k].ToString().Substring(0, 3) + ")";
                                if ((dvState.Count == 1) && (dvState[0][0] == DBNull.Value))
                                {
                                    string stateLabel = "State: " + dvState[0][1].ToString();
                                    SetEmptySheet(worksheetName, regionLabel, stateLabel, reportDate, reportTime, SQL_STATE_MONTHLY);
                                }
                                else
                                {
                                    BindData(regionLabel, worksheetName, reportDate, reportTime, dvStateCommodityGroup, dvState, SQL_STATE_MONTHLY, monthArray[k].ToString());
                                }
                            }

                            if (monthArray.Count > 1)
                            {
                                dtCommGroupStateTotal.DefaultView.RowFilter = "StateId = " + SAArray[i].ToString().Substring(0, 2);
                                dvStateCommodityGroup = dtCommGroupStateTotal.DefaultView;
                                //
                                dtStateTotal.DefaultView.RowFilter = "StateId = " + SAArray[i].ToString().Substring(0, 2);
                                dvState = dtStateTotal.DefaultView;
                                //
                                FYHeader = "OCT - " + monthName[monthArray.Count - 1].ToString().ToUpper().Substring(0, 3) + " " + monthArray[monthArray.Count - 1].ToString().Substring(0, 4) + "  FISCAL YEAR " + reportYear.ToString();
                                worksheetName = stateAbbrev + " Total";
                                if ((dvState.Count == 1) && (dvState[0][1] == DBNull.Value))
                                {
                                    string stateLabel = "State: " + dvState[0][0].ToString();
                                    SetEmptySheet(worksheetName, regionLabel, stateLabel, reportDate, reportTime, SQL_STATE_TOTAL);
                                }
                                else
                                {
                                    BindData(regionLabel, worksheetName, reportDate, reportTime, dvStateCommodityGroup, dvState, SQL_STATE_TOTAL, "");
                                }
                            }
                        }
                    }
                }

                GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);

                //Debug.WriteLine(DateTimeConversion.UTCConversion.ConvertUTCToEST());

                //				GenerateUSTotals(reportDate, reportTime);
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
                stateAbbrev = dsState.Tables[0].Rows[0][4].ToString();

                dtCommGroupSAMonthly = ds.Tables[0];
                dtCommGroupSATotal = ds.Tables[1];
                dtCommGroupStateMonthly = ds.Tables[2];
                dtCommGroupStateTotal = ds.Tables[3];
                dtCommGroupRegionMonthly = ds.Tables[4];
                dtCommGroupRegionTotal = ds.Tables[5];
                dtSAMonthly = ds.Tables[6];
                dtSATotal = ds.Tables[7];
                dtStateMonthly = ds.Tables[8];
                dtStateTotal = ds.Tables[9];
                dtRegionMonthly = ds.Tables[10];
                dtRegionTotal = ds.Tables[11];

                /*
                 * Individual SA's
                 */
                if (dtCommGroupSAMonthly.Rows.Count > 0)
                {
                    CategorizeAgencyId(dtSAMonthly);
                    int seq = 1;
                    for (int i = 0; i < SAArray.Count; i++)
                    {
                        //string stateNameIndexed = stateAbbrev + "_" + DAArray[i];
                        string stateNameIndexed = stateAbbrev + "_" + (DAArray[i].ToString().Trim().Length == 0 ? seq++ : DAArray[i]);
                        for (int j = 0; j < monthArray.Count; j++)
                        {
                            dtCommGroupSAMonthly.DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "' AND " +
                                                                         "CYMonth = " + monthArray[j].ToString();
                            dvCommodityGroup = dtCommGroupSAMonthly.DefaultView;
                            //
                            dtSAMonthly.DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "' AND " +
                                                                "CYMonth = " + monthArray[j].ToString();
                            dv = dtSAMonthly.DefaultView;
                            //
                            FYHeader = monthName[j].ToUpper() + " " + monthArray[j].ToString().Substring(0, 4) + "  FISCAL YEAR " + reportYear.ToString();
                            worksheetName = stateNameIndexed + " (" + monthName[j].ToString().Substring(0, 3) + ")";
                            if ((dv.Count == 1) && (dv[0][0] == DBNull.Value))
                            {
                                string stateLabel = "State: " + dv[0][2].ToString() + " - " +
                                                                dv[0][4].ToString() + " " +
                                                                dv[0][3].ToString();
                                SetEmptySheet(worksheetName, regionLabel, stateLabel, reportDate, reportTime, SQL_SA_MONTHLY);
                            }
                            else
                            {
                                BindData(regionLabel, worksheetName, reportDate, reportTime, dvCommodityGroup, dv, SQL_SA_MONTHLY, monthArray[j].ToString());
                            }
                        }

                        if (monthArray.Count > 1)
                        {
                            dtCommGroupSATotal.DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
                            dvCommodityGroup = dtCommGroupSATotal.DefaultView;
                            //
                            dtSATotal.DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
                            dvTotal = dtSATotal.DefaultView;
                            //
                            FYHeader = "OCT - " + monthName[monthArray.Count - 1].ToString().ToUpper().Substring(0, 3) + " " + monthArray[monthArray.Count - 1].ToString().Substring(0, 4) + "  FISCAL YEAR " + reportYear.ToString();
                            worksheetName = stateNameIndexed + " Total";
                            if ((dvTotal.Count == 1) && (dvTotal[0][4] == DBNull.Value))
                            {
                                string stateLabel = "State: " + dvTotal[0][1].ToString() + " - " +
                                                                dvTotal[0][3].ToString() + " " +
                                                                dvTotal[0][2].ToString();
                                SetEmptySheet(worksheetName, regionLabel, stateLabel, reportDate, reportTime, SQL_SA_TOTAL);
                            }
                            else
                            {
                                BindData(regionLabel, worksheetName, reportDate, reportTime, dvCommodityGroup, dvTotal, SQL_SA_TOTAL, "");
                            }
                        }
                    }

                    /*
                     * State
                     */
                    if (SAArray.Count > 1)
                    {
                        for (int i = 0; i < monthArray.Count; i++)
                        {
                            dtCommGroupStateMonthly.DefaultView.RowFilter = "CYMonth = " + monthArray[i].ToString();
                            dvCommodityGroup = dtCommGroupStateMonthly.DefaultView;
                            //
                            dtStateMonthly.DefaultView.RowFilter = "CYMonth = " + monthArray[i].ToString();
                            dv = dtStateMonthly.DefaultView;
                            //
                            FYHeader = monthName[i].ToUpper() + " " + monthArray[i].ToString().Substring(0, 4) + "  FISCAL YEAR " + reportYear.ToString();
                            worksheetName = stateAbbrev + " (" + monthName[i].ToString().Substring(0, 3) + ")";
                            if ((dv.Count == 1) && (dv[0][0] == DBNull.Value))
                            {
                                string stateLabel = "State: " + dv[0][1].ToString();
                                SetEmptySheet(worksheetName, regionLabel, stateLabel, reportDate, reportTime, SQL_STATE_MONTHLY);
                            }
                            else
                            {
                                BindData(regionLabel, worksheetName, reportDate, reportTime, dvCommodityGroup, dv, SQL_STATE_MONTHLY, monthArray[i].ToString());
                            }

                        }

                        if (monthArray.Count > 1)
                        {
                            dvCommodityGroup = dtCommGroupStateTotal.DefaultView;
                            dvTotal = dtStateTotal.DefaultView;
                            FYHeader = "OCT - " + monthName[monthArray.Count - 1].ToString().ToUpper().Substring(0, 3) + " " + monthArray[monthArray.Count - 1].ToString().Substring(0, 4) + "  FISCAL YEAR " + reportYear.ToString();
                            worksheetName = stateAbbrev + " Total";
                            if ((dvTotal.Count == 1) && (dvTotal[0][1] == DBNull.Value))
                            {
                                string stateLabel = "State: " + dvTotal[0][0].ToString();
                                SetEmptySheet(worksheetName, regionLabel, stateLabel, reportDate, reportTime, SQL_STATE_TOTAL);
                            }
                            else
                            {
                                BindData(regionLabel, worksheetName, reportDate, reportTime, dvCommodityGroup, dvTotal, SQL_STATE_TOTAL, "");
                            }
                        }
                    }
                }

                GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);

                //				GenerateUSTotals(reportDate, reportTime);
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
                sheet.Cells[4, 4].Value = FYHeader;
                sheet.Cells[1, 11].Value = reportDate;
                sheet.Cells[2, 11].Value = reportTime;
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
                    sheet.PageSetup.SetPrintTitleRows(1, 10);
                }

                /*
                 * The last worksheet is the original, blank report template.  
                 * Hide this blank worksheet.
                 */
                //				xlApp.Worksheets[xlApp.Worksheets.Count].Cells[12,1].Value = dtBegin.ToString();
                xlApp.Worksheets[xlApp.Worksheets.Count].Cells[13, 1].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString();
                xlApp.Worksheets[xlApp.Worksheets.Count].Visible = 0;
            }

            return xlApp;
        }


        private void CategorizeAgencyId(DataTable dt)
        {
            string agencyId, distributionAgencyId;

            SAArray.Clear();

            /*
             * Loop through DataSet to pick out distinct AgencyId(s) and
             * store the distinct AgencyId(s) in SAArray.
             */
            for (int i = 0; i < dt.Rows.Count; i++)
            {
                agencyId = dt.Rows[i][3].ToString().Trim();
                distributionAgencyId = dt.Rows[i][6].ToString().Trim();
                if (agencyId != "")
                {
                    if (!SAArray.Contains(agencyId))
                    {
                        SAArray.Add(agencyId);
                        //DAArray.Add(distributionAgencyId);

                        using (NdbSNCT002R1 fc = new NdbSNCT002R1())
                        {
                            DAArray.Add(fc.GetSoldToCodeBYDAId(reportYear, distributionAgencyId));
                        }
                    }
                }
            }

            /*
             * Loop through SAArray and assign sequential number (1, 2, etc.) to
             * AgencyIDs that belong to the same state.   Such sequential indexing 
             * is used to construct unique worksheet names that will be shown in 
             * Excel workbook.
             */
            int index = 0;
            if (SAArray.Count == 1)
            {
                SAIndexArray.Add("");
                newStateArray.Add(true);
            }
            else
            {
                for (int i = 0; i < (SAArray.Count - 1); i++)
                {
                    if (SAArray[i].ToString().Substring(0, 2) == SAArray[i + 1].ToString().Substring(0, 2))
                    {
                        index++;
                        SAIndexArray.Add("_" + index.ToString());
                        newStateArray.Add(false);
                        if ((i + 1) == (SAArray.Count - 1))
                        {
                            index++;
                            SAIndexArray.Add("_" + index.ToString());
                            newStateArray.Add(true);
                        }
                    }
                    else
                    {
                        SAIndexArray.Add("");
                        newStateArray.Add(true);

                        if ((i + 1) == (SAArray.Count - 1))
                        {
                            SAIndexArray.Add("");
                            newStateArray.Add(true);
                        }

                        index = 0;
                    }
                }
            }
        }


        private void BindCommodity(SAWorksheet sheet, DataView dv, int sqlType, string CYMonth)
        {
            int rowIndex = 12;
            string formulaGrandTotal = "";

            string originalRowFilter = dv.RowFilter;

            codeRow.Clear();

            /*
             * Load Commodity Name and Code for groups under Bonus
             */
            if (originalRowFilter == "")
                dv.RowFilter = "EntitlementCategoryCode = 'B'";
            else
                dv.RowFilter = originalRowFilter + " AND EntitlementCategoryCode = 'B'";

            if (dv.Count > 0)
            {
                rowIndex = BindCommodityGroup(sheet, dv, "Bonus", rowIndex, sqlType);
                formulaGrandTotal = "$Col$" + rowIndex + ",";
                rowIndex += 2;
            }
            /*
             * Load Commodity Name and Code for groups under Entitlement
             */
            if (originalRowFilter == "")
                dv.RowFilter = "EntitlementCategoryCode = 'E'";
            else
                dv.RowFilter = originalRowFilter + " AND EntitlementCategoryCode = 'E'";
            if (dv.Count > 0)
            {
                rowIndex = BindCommodityGroup(sheet, dv, "Entitlement", rowIndex, sqlType);
                formulaGrandTotal += "$Col$" + rowIndex + ",";
                rowIndex += 2;
            }
            /*
             * Load Commodity Name and Code for groups under Free
             */
            if (originalRowFilter == "")
                dv.RowFilter = "EntitlementCategoryCode = 'F'";
            else
                dv.RowFilter = originalRowFilter + " AND EntitlementCategoryCode = 'F'";
            if (dv.Count > 0)
            {
                rowIndex = BindCommodityGroup(sheet, dv, "Free", rowIndex, sqlType);
                formulaGrandTotal += "$Col$" + rowIndex + ",";
                rowIndex += 2;
            }
            /*
             * Restore original RowFilter value for dv
             */
            dv.RowFilter = originalRowFilter;
            /*
             * Create the grand total row of Entitlement, Free, and Bonus.
             */
            if (formulaGrandTotal != "")
            {
                formulaGrandTotal = formulaGrandTotal.Substring(0, formulaGrandTotal.Length - 1);  // Remove trailing comma
                formulaGrandTotal = "=IF(SUM(" + formulaGrandTotal + ")<>0,SUM(" + formulaGrandTotal + "),\"\")";
                rowIndex = rowIndex + 2;
                sheet.Cells.MergeCells(rowIndex, 1, 1, 2);
                sheet.Cells[rowIndex, 1].Value = "Total";
                sheet.Cells[rowIndex, 1].Format.Font.Bold = 1;
                sheet.Cells[rowIndex, 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
                sheet.Cells[rowIndex, 4].Style.Number = 3;
                sheet.Cells[rowIndex, 4].Formula = formulaGrandTotal.Replace("$Col$", "D");
                sheet.Cells[rowIndex, 5].Style.Number = 3;
                sheet.Cells[rowIndex, 5].Formula = formulaGrandTotal.Replace("$Col$", "E");
                sheet.Cells[rowIndex, 6].Style.Number = 3;
                sheet.Cells[rowIndex, 6].Formula = formulaGrandTotal.Replace("$Col$", "F");
                sheet.Cells[rowIndex, 7].Style.Number = 3;
                sheet.Cells[rowIndex, 7].Formula = formulaGrandTotal.Replace("$Col$", "G");
                sheet.Cells[rowIndex, 12].Style.Number = 3;
                sheet.Cells[rowIndex, 12].Formula = formulaGrandTotal.Replace("$Col$", "L");
                for (int col = 1; col <= 11; col++)
                    sheet.Cells[rowIndex, col].Format.BackgroundColor = sheet.Cells[6, 1].Format.BackgroundColor;
            }
            /*
             * Footnote
             */
            rowIndex += 3;
            switch (sqlType)
            {
                case SQL_SA_TOTAL:
                case SQL_STATE_TOTAL:
                case SQL_REGION_TOTAL:
                case SQL_US_TOTAL: sheet.Cells[10, 9].Value = "2/";
                    sheet.Cells[10, 10].Value = "3/";
                    sheet.Cells[rowIndex, 1].Value = "1/   Y-T-D 10C divided by Y-T-D 9B";
                    sheet.Cells[++rowIndex, 1].Value = "2/   Y-T-D 10D divided by Y-T-D 9B";
                    sheet.Cells[++rowIndex, 1].Value = "3/   Y-T-D 11C divided by Y-T-D 9B";
                    break;
                default: sheet.Cells[rowIndex, 1].Value = "1/   Calculation performed on Y-T-D page only";
                    break;
            }
            footnote4RowIndex = rowIndex + 1;
        }

        private int BindCommodityGroup(SAWorksheet sheet, DataView dv, string commodityGroup, int rowIndex, int sqlType)
        {
            int prevGroupId = -1;
            string prevGroupName = "";
            int groupRowStart = rowIndex;
            ArrayList groupTotalRowArray = new ArrayList();
            string key;

            foreach (DataRowView dataRow in dv)
            {
                if ((prevGroupId == -1) ||
                    ((prevGroupId != -1) && (prevGroupId == Convert.ToInt32(dataRow[1]))))
                {
                    //Commodity Short Title
                    sheet.Cells[rowIndex, 1].Value = dataRow[4].ToString();
                    //Commodity Package Size
                    sheet.Cells[rowIndex, 2].Value = dataRow[5].ToString() + "/" +
                                                    dataRow[6].ToString();
                    //Commodity Code
                    sheet.Cells[rowIndex, 3].Value = dataRow[3].ToString();
                    sheet.Cells[rowIndex, 3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
                    sheet.Cells[rowIndex, 3].Format.Number = "49";
                    // Units Issued To Part. (10A)
                    sheet.Cells[rowIndex, 4].Style.Number = 3;
                    // Units of Food Loss (10D)
                    sheet.Cells[rowIndex, 5].Style.Number = 3;
                    // Units Issued for Nut. Ed. (10C)
                    sheet.Cells[rowIndex, 6].Style.Number = 3;
                    // Units of Gains/Losses Bookkeeping (11C)
                    sheet.Cells[rowIndex, 7].Style.Number = 3;
                    // % Used for Nut. Ed. (Y-T-D)
                    // % Food Loss (Y-T-D)
                    // % Gains/Losses Bookkeeping
                    // Conversion Pounds per Unit
                    sheet.Cells[rowIndex, 11].Format.Number = "0.0000";


                    key = dataRow[0].ToString() + dataRow[1].ToString() + dataRow[3].ToString();
                    codeRow[key] = rowIndex.ToString();
                    prevGroupId = Convert.ToInt32(dataRow[1]);
                    prevGroupName = Convert.ToString(dataRow[2]).Trim();
                    rowIndex++;
                }
                else
                {
                    /*
                     * Current row in DataView starts a new commodity group.
                     * Create a "Group Total" row for the previous commodity group.
                     */
                    sheet.Cells.MergeCells(rowIndex, 1, 1, 2);
                    sheet.Cells[rowIndex, 1].Value = "Group Total:  " + prevGroupName;
                    sheet.Cells[rowIndex, 1].Format.Font.Bold = 1;
                    sheet.Cells[rowIndex, 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
                    sheet.Cells[rowIndex, 4].Style.Number = 3;
                    sheet.Cells[rowIndex, 4].Formula = "=IF(SUM(D" + groupRowStart + ":D" + (rowIndex - 1) + ")<>0,SUM(D" + groupRowStart + ":D" + (rowIndex - 1) + "),\"\")";
                    sheet.Cells[rowIndex, 5].Style.Number = 3;
                    sheet.Cells[rowIndex, 5].Formula = "=IF(SUM(E" + groupRowStart + ":E" + (rowIndex - 1) + ")<>0,SUM(E" + groupRowStart + ":E" + (rowIndex - 1) + "),\"\")";
                    sheet.Cells[rowIndex, 6].Style.Number = 3;
                    sheet.Cells[rowIndex, 6].Formula = "=IF(SUM(F" + groupRowStart + ":F" + (rowIndex - 1) + ")<>0,SUM(F" + groupRowStart + ":F" + (rowIndex - 1) + "),\"\")";
                    sheet.Cells[rowIndex, 7].Style.Number = 3;
                    sheet.Cells[rowIndex, 7].Formula = "=IF(SUM(G" + groupRowStart + ":G" + (rowIndex - 1) + ")<>0,SUM(G" + groupRowStart + ":G" + (rowIndex - 1) + "),\"\")";
                    sheet.Cells[rowIndex, 12].Style.Number = 3;
                    sheet.Cells[rowIndex, 12].Formula = "=IF(SUM(L" + groupRowStart + ":L" + (rowIndex - 1) + ")<>0,SUM(L" + groupRowStart + ":L" + (rowIndex - 1) + "),\"\")";
                    for (int col = 1; col <= 11; col++)
                        sheet.Cells[rowIndex, col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgDotted);
                    if ((sqlType == SQL_SA_TOTAL) || (sqlType == SQL_STATE_TOTAL) ||
                        (sqlType == SQL_REGION_TOTAL) || (sqlType == SQL_US_TOTAL))
                    {
                        sheet.Cells[rowIndex, 8].Format.Number = "0.00";
                        sheet.Cells[rowIndex, 8].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                        sheet.Cells[rowIndex, 8].Formula = "=IF(AND((F" + rowIndex + "<>\"\"),(L" + rowIndex + "<>\"\")),ABS((F" + rowIndex + "/L" + rowIndex + ")*100),IF(L" + rowIndex + "=\"\",\"N/A\",\"\"))";
                        sheet.Cells[rowIndex, 9].Format.Number = "0.00";
                        sheet.Cells[rowIndex, 9].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                        sheet.Cells[rowIndex, 9].Formula = "=IF(AND((E" + rowIndex + "<>\"\"),(L" + rowIndex + "<>\"\")),ABS((E" + rowIndex + "/L" + rowIndex + ")*100),IF(L" + rowIndex + "=\"\",\"N/A\",\"\"))";
                        sheet.Cells[rowIndex, 10].Format.Number = "0.00";
                        sheet.Cells[rowIndex, 10].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                        sheet.Cells[rowIndex, 10].Formula = "=IF(AND((G" + rowIndex + "<>\"\"),(L" + rowIndex + "<>\"\")),ABS((G" + rowIndex + "/L" + rowIndex + ")*100),IF(L" + rowIndex + "=\"\",\"N/A\",\"\"))";
                    }
                    prevGroupId = Convert.ToInt32(dataRow[1]);
                    prevGroupName = Convert.ToString(dataRow[2]).Trim();
                    groupTotalRowArray.Add(rowIndex);
                    rowIndex = rowIndex + 2;
                    /*
                     * Write the current row in DataView, which starts a new commodity group.
                     */
                    groupRowStart = rowIndex;
                    sheet.Cells[rowIndex, 1].Value = dataRow[4].ToString();
                    sheet.Cells[rowIndex, 2].Value = dataRow[5].ToString() + "/" +
                                                    dataRow[6].ToString();
                    sheet.Cells[rowIndex, 3].Value = dataRow[3].ToString();
                    sheet.Cells[rowIndex, 3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
                    sheet.Cells[rowIndex, 3].Format.Number = "49";
                    sheet.Cells[rowIndex, 11].Format.Number = "0.0000";

                    prevGroupId = Convert.ToInt32(dataRow[1]);
                    prevGroupName = Convert.ToString(dataRow[2]).Trim();
                    key = dataRow[0].ToString() + dataRow[1].ToString() + dataRow[3].ToString();
                    codeRow[key] = rowIndex.ToString();
                    rowIndex++;
                }
            }

            /*
             * At the end of the DataView; create the last Group Total row.
             */
            sheet.Cells.MergeCells(rowIndex, 1, 1, 2);
            sheet.Cells[rowIndex, 1].Value = "Group Total:  " + prevGroupName;
            sheet.Cells[rowIndex, 1].Format.Font.Bold = 1;
            sheet.Cells[rowIndex, 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
            sheet.Cells[rowIndex, 4].Style.Number = 3;
            sheet.Cells[rowIndex, 4].Formula = "=IF(SUM(D" + groupRowStart + ":D" + (rowIndex - 1) + ")<>0,SUM(D" + groupRowStart + ":D" + (rowIndex - 1) + "),\"\")";
            sheet.Cells[rowIndex, 5].Style.Number = 3;
            sheet.Cells[rowIndex, 5].Formula = "=IF(SUM(E" + groupRowStart + ":E" + (rowIndex - 1) + ")<>0,SUM(E" + groupRowStart + ":E" + (rowIndex - 1) + "),\"\")";
            sheet.Cells[rowIndex, 6].Style.Number = 3;
            sheet.Cells[rowIndex, 6].Formula = "=IF(SUM(F" + groupRowStart + ":F" + (rowIndex - 1) + ")<>0,SUM(F" + groupRowStart + ":F" + (rowIndex - 1) + "),\"\")";
            sheet.Cells[rowIndex, 7].Style.Number = 3;
            sheet.Cells[rowIndex, 7].Formula = "=IF(SUM(G" + groupRowStart + ":G" + (rowIndex - 1) + ")<>0,SUM(G" + groupRowStart + ":G" + (rowIndex - 1) + "),\"\")";
            sheet.Cells[rowIndex, 12].Style.Number = 3;
            sheet.Cells[rowIndex, 12].Formula = "=IF(SUM(L" + groupRowStart + ":L" + (rowIndex - 1) + ")<>0,SUM(L" + groupRowStart + ":L" + (rowIndex - 1) + "),\"\")";
            for (int col = 1; col <= 11; col++)
                sheet.Cells[rowIndex, col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgDotted);
            if ((sqlType == SQL_SA_TOTAL) || (sqlType == SQL_STATE_TOTAL) ||
                (sqlType == SQL_REGION_TOTAL) || (sqlType == SQL_US_TOTAL))
            {
                sheet.Cells[rowIndex, 8].Format.Number = "0.00";
                sheet.Cells[rowIndex, 8].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                sheet.Cells[rowIndex, 8].Formula = "=IF(AND((F" + rowIndex + "<>\"\"),(L" + rowIndex + "<>\"\")),ABS((F" + rowIndex + "/L" + rowIndex + ")*100),IF(L" + rowIndex + "=\"\",\"N/A\",\"\"))";
                sheet.Cells[rowIndex, 9].Format.Number = "0.00";
                sheet.Cells[rowIndex, 9].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                sheet.Cells[rowIndex, 9].Formula = "=IF(AND((E" + rowIndex + "<>\"\"),(L" + rowIndex + "<>\"\")),ABS((E" + rowIndex + "/L" + rowIndex + ")*100),IF(L" + rowIndex + "=\"\",\"N/A\",\"\"))";
                sheet.Cells[rowIndex, 10].Format.Number = "0.00";
                sheet.Cells[rowIndex, 10].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                sheet.Cells[rowIndex, 10].Formula = "=IF(AND((G" + rowIndex + "<>\"\"),(L" + rowIndex + "<>\"\")),ABS((G" + rowIndex + "/L" + rowIndex + ")*100),IF(L" + rowIndex + "=\"\",\"N/A\",\"\"))";
            }
            groupTotalRowArray.Add(rowIndex);

            /*
             * Create the Excel SUM() formula that calculates the sum total for Entitlement,
             * Free, or Bonus.
             */
            string formulaEFBTotal = "";
            for (int i = 0; i < groupTotalRowArray.Count; i++)
                formulaEFBTotal += "$Col$" + groupTotalRowArray[i].ToString() + ",";
            formulaEFBTotal = "=IF(SUM(" + formulaEFBTotal.Substring(0, formulaEFBTotal.Length - 1) + ")<>0,SUM(" + formulaEFBTotal.Substring(0, formulaEFBTotal.Length - 1) + "),\"\")";

            /*
             * Create the total row for Entitlement, Free, or Bonus.
             */
            rowIndex = rowIndex + 2;
            sheet.Cells.MergeCells(rowIndex, 1, 1, 2);
            sheet.Cells[rowIndex, 1].Value = commodityGroup + " Total";
            sheet.Cells[rowIndex, 1].Format.Font.Bold = 1;
            sheet.Cells[rowIndex, 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
            sheet.Cells[rowIndex, 3].Style.Number = 3;
            sheet.Cells[rowIndex, 3].Formula = formulaEFBTotal.Replace("$Col$", "C");
            sheet.Cells[rowIndex, 4].Style.Number = 3;
            sheet.Cells[rowIndex, 4].Formula = formulaEFBTotal.Replace("$Col$", "D");
            sheet.Cells[rowIndex, 5].Style.Number = 3;
            sheet.Cells[rowIndex, 5].Formula = formulaEFBTotal.Replace("$Col$", "E");
            sheet.Cells[rowIndex, 6].Style.Number = 3;
            sheet.Cells[rowIndex, 6].Formula = formulaEFBTotal.Replace("$Col$", "F");
            sheet.Cells[rowIndex, 7].Style.Number = 3;
            sheet.Cells[rowIndex, 7].Formula = formulaEFBTotal.Replace("$Col$", "G");
            sheet.Cells[rowIndex, 12].Style.Number = 3;
            sheet.Cells[rowIndex, 12].Formula = formulaEFBTotal.Replace("$Col$", "L");
            for (int col = 1; col <= 11; col++)
                sheet.Cells[rowIndex, col].Format.BackgroundColor = sheet.Cells[6, 1].Format.BackgroundColor;

            return rowIndex;
        }


        private bool BindData(string region, string worksheetName, string reportDate, string reportTime,
                              DataView dvCommodityGroup, DataView dv, int sqlType, string CYMonth)
        {
            SAWorksheet sheet;

            worksheetNameArray.Add(worksheetName);
            sheet = createOneSheet();

            BindCommodity(sheet, dvCommodityGroup, sqlType, CYMonth);

            // Report Header
            sheet.Cells[2, 1].Value = region;
            sheet.Cells[4, 4].Value = FYHeader;
            sheet.Cells[1, 11].Value = reportDate;
            sheet.Cells[2, 11].Value = reportTime;

            int colEntitlementCategoryCode = 0, colFoodGroupId = 0, colCommodityCode = 0;
            int colPoundPerUnit = 0, colElementId = 0, colValue = 0;// colCYMonth = 0, 
            if (sqlType == SQL_SA_MONTHLY)
            {
                DataRowView row = dv[0];
                //sheet.Cells[3,1].Value = "State:  " + row[4].ToString() + " - " + row[6].ToString() + " " + row[5].ToString();	
                using (NdbSNCT002R1 fc = new NdbSNCT002R1())
                {
                    sheet.Cells[3, 1].Value = "State:  " + row[4].ToString() + " - " + fc.GetSoldToCodeBYDAId(reportYear, row[6].ToString()) + " " + row[5].ToString();
                }

                colEntitlementCategoryCode = 0;
                colFoodGroupId = 1;
                colCommodityCode = 2;
                //				colCYMonth = 7;
                colElementId = 8;
                colValue = 9;
                colPoundPerUnit = 10;
            }
            else if (sqlType == SQL_SA_TOTAL)
            {
                DataRowView row = dv[0];
                //sheet.Cells[3,1].Value = "State:  " + row[1].ToString() + " - " + row[3].ToString() + " " + row[2].ToString();	
                using (NdbSNCT002R1 fc = new NdbSNCT002R1())
                {
                    sheet.Cells[3, 1].Value = "State:  " + row[1].ToString() + " - " + fc.GetSoldToCodeBYDAId(reportYear, row[3].ToString()) + " " + row[2].ToString();
                }

                colElementId = 4;
                colEntitlementCategoryCode = 5;
                colFoodGroupId = 6;
                colCommodityCode = 7;
                colValue = 8;
                colPoundPerUnit = 9;
            }
            else if (sqlType == SQL_STATE_MONTHLY)
            {
                DataRowView row = dv[0];
                sheet.Cells[3, 1].Value = "State:  " + row[3].ToString();

                colEntitlementCategoryCode = 0;
                colFoodGroupId = 1;
                colCommodityCode = 2;
                //				colCYMonth = 4;
                colElementId = 5;
                colValue = 6;
                colPoundPerUnit = 7;
            }
            else if (sqlType == SQL_STATE_TOTAL)
            {
                DataRowView row = dv[0];
                sheet.Cells[3, 1].Value = "State:  " + row[0].ToString();

                colElementId = 1;
                colEntitlementCategoryCode = 2;
                colFoodGroupId = 3;
                colCommodityCode = 4;
                colValue = 5;
                colPoundPerUnit = 6;
            }
            else if ((sqlType == SQL_REGION_MONTHLY) ||
                     (sqlType == SQL_US_MONTHLY))
            {
                sheet.Cells[3, 1].Value = "";

                //				colCYMonth = 0;
                colElementId = 1;
                colEntitlementCategoryCode = 2;
                colFoodGroupId = 3;
                colCommodityCode = 4;
                colValue = 5;
                colPoundPerUnit = 6;
            }
            else if ((sqlType == SQL_REGION_TOTAL) ||
                     (sqlType == SQL_US_TOTAL))
            {
                sheet.Cells[3, 1].Value = "";

                colElementId = 0;
                colEntitlementCategoryCode = 1;
                colFoodGroupId = 2;
                colCommodityCode = 3;
                colValue = 4;
                colPoundPerUnit = 5;
            }
            else
            {
                //Hide the Reporting Unit field for Regional or National Total worksheet
                sheet.Cells[4, 1].Value = "";
                sheet.Cells[4, 2].Value = "";
                sheet.Cells[5, 2].Value = "";

                //				colCYMonth = 0;
                colElementId = 1;
                colValue = 2;
            }


            showFootnote4 = true;
            foreach (DataRowView dataRow in dv)
            {
                string key = dataRow[colEntitlementCategoryCode].ToString() +
                             dataRow[colFoodGroupId].ToString() +
                             dataRow[colCommodityCode].ToString();
                if (codeRow.ContainsKey(key))
                {
                    int row = Convert.ToInt32(codeRow[key]);
                    sheet.Cells[row, 11].Value = Convert.ToDouble(dataRow[colPoundPerUnit]);
                    switch (dataRow[colElementId].ToString())
                    {
                        /*
                         * ElementId dictates the column in which data should appear in the worksheet.
                         * CommodityId, as stored in the codeRow StringDictionary object, is 
                         * translated into the row number in which data should appear.
                         */
                        case "16008": sheet.Cells[row, 4].Value = Convert.ToInt64(dataRow[colValue]);
                            showFootnote4 = false;
                            break;
                        case "16011": sheet.Cells[row, 5].Value = Convert.ToInt64(dataRow[colValue]);
                            break;
                        case "16010": sheet.Cells[row, 6].Value = Convert.ToInt64(dataRow[colValue]);
                            break;
                        case "16019": sheet.Cells[row, 7].Value = Convert.ToInt64(dataRow[colValue]);
                            break;
                        /*
                         * 16019 is replaced by ElementIDs 16021(+) and 16022(-) starting 06/2005
                         */
                        case "16021": sheet.Cells[row, 7].Value = Convert.ToInt64(sheet.Cells[row, 7].Value) +
                                                                 Convert.ToInt64(dataRow[colValue]);
                            break;
                        case "16022": sheet.Cells[row, 7].Value = Convert.ToInt64(sheet.Cells[row, 7].Value) -
                                                                 Convert.ToInt64(dataRow[colValue]);
                            break;
                        case "16005": sheet.Cells[row, 12].Value = Convert.ToInt64(dataRow[colValue]);
                            break;
                    }
                }

                ////				if ((sqlType == SQL_MONTHLY) &&
                ////				    (Convert.ToBoolean(row[7])) &&
                ////				    (sheet.Cells[11+rowOffset,2].Value.ToString() == ""))
                ////				{
                ////					sheet.Cells[11+rowOffset,2].Value = "*";
                ////					sheet.Cells[24,2].Value = "*";
                ////					sheet.Cells[31,1].Value = "*  Estimated -- prior month data used for one or more state agencies";
                ////				}
            }

            if ((sqlType == SQL_SA_TOTAL) || (sqlType == SQL_STATE_TOTAL) ||
                (sqlType == SQL_REGION_TOTAL) || (sqlType == SQL_US_TOTAL))
            {
                string col1, col3, col5, col6, col7, col12;
                int row = 12;
                do
                {
                    col1 = (sheet.Cells[row, 1].Value == null) ? "" : sheet.Cells[row, 1].Value.ToString();
                    col3 = (sheet.Cells[row, 3].Value == null) ? "" : sheet.Cells[row, 3].Value.ToString();
                    col5 = (sheet.Cells[row, 5].Value == null) ? "" : sheet.Cells[row, 5].Value.ToString();
                    col6 = (sheet.Cells[row, 6].Value == null) ? "" : sheet.Cells[row, 6].Value.ToString();
                    col7 = (sheet.Cells[row, 7].Value == null) ? "" : sheet.Cells[row, 7].Value.ToString();
                    col12 = (sheet.Cells[row, 12].Value == null) ? "" : sheet.Cells[row, 12].Value.ToString();

                    if ((col1 == "Bonus Total") || (col1 == "Entitlement Total") ||
                        (col1 == "Free Total") || (col1 == "Total"))
                    {
                        /*
                         * For rows displaying subtotals, let Excel calculate % via cell formula
                         */
                        sheet.Cells[row, 8].Formula = "=IF(AND((F" + row + "<>\"\"),(L" + row + "<>0)),ABS((F" + row + "/L" + row + ")*100),IF(L" + row + "=\"\",\"N/A\",\"\"))";
                        sheet.Cells[row, 8].Format.Number = "0.00";
                        sheet.Cells[row, 8].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                        sheet.Cells[row, 9].Formula = "=IF(AND((E" + row + "<>\"\"),(L" + row + "<>0)),ABS((E" + row + "/L" + row + ")*100),IF(L" + row + "=\"\",\"N/A\",\"\"))";
                        sheet.Cells[row, 9].Format.Number = "0.00";
                        sheet.Cells[row, 9].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                        sheet.Cells[row, 10].Formula = "=IF(AND((G" + row + "<>\"\"),(L" + row + "<>0)),ABS((G" + row + "/L" + row + ")*100),IF(L" + row + "=\"\",\"N/A\",\"\"))";
                        sheet.Cells[row, 10].Format.Number = "0.00";
                        sheet.Cells[row, 10].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                    }
                    else if ((col1 != "") && (col1.IndexOf("Group Total:") < 0))
                    {
                        /*
                         * For rows displaying individual commodities, calculate % if the
                         * "Amount Received (9b)" value stored in Column 12 is avaialble.
                         * Otherwise display N/A.
                         */
                        if (col12 == "")
                        {
                            sheet.Cells[row, 8].Value = "N/A";
                            sheet.Cells[row, 8].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                            sheet.Cells[row, 9].Value = "N/A";
                            sheet.Cells[row, 9].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                            sheet.Cells[row, 10].Value = "N/A";
                            sheet.Cells[row, 10].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                        }
                        else if (col12 != "0")
                        {
                            if (col5 != "")
                            {
                                sheet.Cells[row, 9].Value = Math.Abs((Convert.ToDouble(col5) / Convert.ToDouble(col12)) * 100);
                                sheet.Cells[row, 9].Format.Number = "0.00";
                            }
                            if (col6 != "")
                            {
                                sheet.Cells[row, 8].Value = Math.Abs((Convert.ToDouble(col6) / Convert.ToDouble(col12)) * 100);
                                sheet.Cells[row, 8].Format.Number = "0.00";
                            }
                            if (col7 != "")
                            {
                                sheet.Cells[row, 10].Value = Math.Abs((Convert.ToDouble(col7) / Convert.ToDouble(col12)) * 100);
                                sheet.Cells[row, 10].Format.Number = "0.00";
                            }
                        }
                    }

                    Debug.WriteLine(row);
                    row++;
                }
                while (col1 != "Total");
            }

            if (showFootnote4)
            {
                sheet.Cells[10, 4].Value = sheet.Cells[10, 4].Value.ToString() + "   4/";
                sheet.Cells[footnote4RowIndex, 1].Value = "4/   State warehouses issue only to ITO's not participants";
            }

            /*
             * Column 12 holds the value of ElementId 16008, which is "Amount Received (9b)"
             * on Form 152.  This value is the divider in the calculation formula for the
             * percentages in this report.  Though used in calculation, this column is not
             * shown in the mainframe report.  Set the column's width to zero to hide the column.
             */
            sheet.Cells.get_Columns(12, 1).ColumnWidth = 0;

            return true;
        }


        private void SetEmptySheet(string worksheetName, string regionLabel, string stateLabel, string reportDate, string reportTime, int sqlType)
        {
            SAWorksheet sheet;

            worksheetNameArray.Add(worksheetName);
            sheet = createOneSheet();

            sheet.Name = worksheetName;
            sheet.Cells[2, 1].Value = regionLabel;
            sheet.Cells[3, 1].Value = stateLabel;
            sheet.Cells[4, 4].Value = FYHeader;
            sheet.Cells[1, 11].Value = reportDate;
            sheet.Cells[2, 11].Value = reportTime;
            switch (sqlType)
            {
                case SQL_SA_MONTHLY:
                case SQL_SA_TOTAL: sheet.Cells[12, 1].Value = "  No activity for this ITO";
                    break;
                case SQL_STATE_MONTHLY:
                case SQL_STATE_TOTAL: sheet.Cells[12, 1].Value = "  No activity for this state";
                    break;
                case SQL_REGION_MONTHLY:
                case SQL_REGION_TOTAL: sheet.Cells[12, 1].Value = "  No activity for this region";
                    break;
                case SQL_US_MONTHLY:
                case SQL_US_TOTAL: sheet.Cells[12, 1].Value = "  No activity at the national level";
                    break;
            }
            sheet.Cells[12, 1].Format.Font.Bold = 1;
            sheet.Cells[12, 1].Format.WrapText = 0;

            sheet.Cells[10, 4].Value = sheet.Cells[10, 4].Value.ToString() + "   4/";
            sheet.Cells[16, 1].Value = "1/   Calculation performed on Y-T-D page only";
            sheet.Cells[17, 1].Value = "4/   State warehouses issue only to ITO's not participants";

            sheet.PageSetup.HeaderMargin = 0.25;
            sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
            sheet.PageSetup.LeftFooter = FOOTER_LEFT;
            sheet.PageSetup.CenterFooter = FOOTER_CENTER;
            //sheet.PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
        }


        private void GenerateRegionTotals(string regionId, string regionName, string regionShortName,
                                          string reportDate, string reportTime)
        {
            string regionCaption, worksheetName;
            DataView dv, dvCommodityGroup;

            if (dtCommGroupRegionMonthly.Rows.Count > 0)
            {
                for (int j = 0; j < monthArray.Count; j++)
                {
                    dtCommGroupRegionMonthly.DefaultView.RowFilter = "CYMonth = " + monthArray[j].ToString();
                    dvCommodityGroup = dtCommGroupRegionMonthly.DefaultView;
                    //
                    dtRegionMonthly.DefaultView.RowFilter = "CYMonth = " + monthArray[j].ToString();
                    dv = dtRegionMonthly.DefaultView;
                    //
                    regionCaption = "Region:  " + regionName;
                    worksheetName = regionShortName + " (" + monthName[j].ToString().Substring(0, 3) + ")";
                    FYHeader = monthName[j].ToUpper() + " " + monthArray[j].ToString().Substring(0, 4) + "  FISCAL YEAR " + reportYear.ToString();
                    //if ((dv.Count == 1) && (dv[0][1] == DBNull.Value))
                    if ((dvCommodityGroup.Count == 0) || (dv.Count == 0))
                        SetEmptySheet(worksheetName, regionCaption, "", reportDate, reportTime, SQL_REGION_MONTHLY);
                    else if (IsDataViewEmpty(dv, 3))
                        SetEmptySheet(worksheetName, regionCaption, "", reportDate, reportTime, SQL_REGION_MONTHLY);
                    else
                        BindData(regionCaption, worksheetName, reportDate, reportTime, dvCommodityGroup, dv, SQL_REGION_MONTHLY, monthArray[j].ToString());
                }

                if (monthArray.Count > 1)
                {
                    dvCommodityGroup = dtCommGroupRegionTotal.DefaultView;
                    dv = dtRegionTotal.DefaultView;

                    regionCaption = "Region:  " + regionName;
                    worksheetName = regionShortName + " Total";
                    FYHeader = "OCT - " + monthName[monthArray.Count - 1].ToString().ToUpper().Substring(0, 3) + " " + monthArray[monthArray.Count - 1].ToString().Substring(0, 4) + "  FISCAL YEAR " + reportYear.ToString();
                    if ((dvCommodityGroup.Count == 0) || (dv.Count == 0))
                        SetEmptySheet(worksheetName, regionCaption, "", reportDate, reportTime, SQL_REGION_TOTAL);
                    else if (IsDataViewEmpty(dv, 2))
                        SetEmptySheet(worksheetName, regionCaption, "", reportDate, reportTime, SQL_REGION_TOTAL);
                    else
                        BindData(regionCaption, worksheetName, reportDate, reportTime, dvCommodityGroup, dv, SQL_REGION_TOTAL, "");
                }
            }

            //			ds = GetForm153IsEstimateData(regionId);
            //			if (ds.Tables[0].Rows.Count > 0)
            //			{
            //				SetEstimateForTotalWorksheet(ds);
            //			}
        }


        private void GenerateUSTotals(string reportDate, string reportTime)
        {
            string regionCaption, worksheetName;
            DataView dv, dvCommodityGroup;

            for (int j = 0; j < monthArray.Count; j++)
            {
                dtCommGroupUSMonthly.DefaultView.RowFilter = "CYMonth = " + monthArray[j].ToString();
                dvCommodityGroup = dtCommGroupUSMonthly.DefaultView;
                //
                dtUSMonthly.DefaultView.RowFilter = "CYMonth = " + monthArray[j].ToString();
                dv = dtUSMonthly.DefaultView;
                //
                regionCaption = "National";
                worksheetName = "US (" + monthName[j].ToString().Substring(0, 3) + ")";
                FYHeader = monthName[j].ToUpper() + " " + monthArray[j].ToString().Substring(0, 4) + "  FISCAL YEAR " + reportYear.ToString();
                //if ((dv.Count == 1) && (dv[0][1] == DBNull.Value))
                if ((dvCommodityGroup.Count == 0) || (dv.Count == 0))
                    SetEmptySheet(worksheetName, regionCaption, "", reportDate, reportTime, SQL_US_MONTHLY);
                else if (IsDataViewEmpty(dv, 3))
                    SetEmptySheet(worksheetName, regionCaption, "", reportDate, reportTime, SQL_US_MONTHLY);
                else
                    BindData(regionCaption, worksheetName, reportDate, reportTime, dvCommodityGroup, dv, SQL_US_MONTHLY, monthArray[j].ToString());
            }

            if (monthArray.Count > 1)
            {
                dvCommodityGroup = dtCommGroupUSTotal.DefaultView;
                dv = dtUSTotal.DefaultView;

                regionCaption = "National";
                worksheetName = "US Total";
                FYHeader = "OCT - " + monthName[monthArray.Count - 1].ToString().ToUpper().Substring(0, 3) + " " + monthArray[monthArray.Count - 1].ToString().Substring(0, 4) + "  FISCAL YEAR " + reportYear.ToString();
                //if ((dv.Count == 1) && (dv[0][0] == DBNull.Value))
                if ((dvCommodityGroup.Count == 0) || (dv.Count == 0))
                    SetEmptySheet(worksheetName, regionCaption, "", reportDate, reportTime, SQL_US_TOTAL);
                else if (IsDataViewEmpty(dv, 2))
                    SetEmptySheet(worksheetName, regionCaption, "", reportDate, reportTime, SQL_US_TOTAL);
                else
                    BindData(regionCaption, worksheetName, reportDate, reportTime, dvCommodityGroup, dv, SQL_US_TOTAL, "");
            }


            //			ds = GetForm153IsEstimateData("ALL");
            //			if (ds.Tables[0].Rows.Count > 0)
            //			{
            //				SetEstimateForTotalWorksheet(ds);
            //			}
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


        private bool IsDataViewEmpty(DataView dv, int colIndex)
        {
            for (int row = 0; row < dv.Count; row++)
                if (dv[row][colIndex] != DBNull.Value)
                    return false;

            return true;
        }


        //		private bool IsDatasetNull(DataSet ds)
        //		{
        //			bool hasData = false; 
        //
        //			for (int i=0; i<ds.Tables[0].Rows.Count; i++)
        //			{
        //				//check the original CellValue column for NULL value
        //				if (ds.Tables[0].Rows[i][3] != DBNull.Value)
        //				{
        //					hasData = true;
        //					break;
        //				}
        //			}
        //
        //			return !hasData;
        //		}

        private SAWorksheet createOneSheet()
        {
            /*
             * 1) Round 1
             *    Copy blank report template (worksheet[1]).
             *    Blank template now becomes worksheet[2].
             *    Return worksheet[1] to be populated with data.
             * 2) Round 2
             *    Copy blank report template, which is now worksheet[2].
             *    Blank template now becomes worksheet[3].
             *    Return worksheet[2] to be populated with data.
             */
            xlApp.Worksheets[worksheetNameArray.Count].Copy();

            SAWorksheet sheet = xlApp.Worksheets[worksheetNameArray.Count];
            sheet.ShowGridlines = 0;

            /*
             * Re-initialize new worksheet
             */
            //			sheet.Cells[2,1].Value = "";
            //			sheet.Cells[3,1].Value = "";
            //			sheet.Cells[4,1].Value = "";
            //			sheet.Cells[4,2].Value = "";
            //			sheet.Cells[5,1].Value = "";

            for (int row = 11; row <= 500; row++)
                for (int col = 1; col <= 11; col++)
                {
                    sheet.Cells[row, col].ClearContents();
                    //sheet.Cells[row, col].Format.Font.Bold = 0;
                }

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
                    case "04": sheet.Cells[17, 2].Value = "*"; break;
                    case "05": sheet.Cells[18, 2].Value = "*"; break;
                    case "06": sheet.Cells[19, 2].Value = "*"; break;
                    case "07": sheet.Cells[20, 2].Value = "*"; break;
                    case "08": sheet.Cells[21, 2].Value = "*"; break;
                    case "09": sheet.Cells[22, 2].Value = "*"; break;
                }
            }

            sheet.Cells[24, 2].Value = "*";
            sheet.Cells[31, 1].Value = "*  Estimated -- prior month data used for one or more state agencies";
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


        //		private DataSet GetCommodityGroup(string location, int sqlType)
        //		{
        //			//			StringBuilder sql = new StringBuilder(@"
        //			//					DECLARE @TCommodityList TABLE
        //			//					(EntitlementCategoryCode CHAR(1),
        //			//                     FoodGroupId VARCHAR(10),
        //			//                     FoodGroupName VARCHAR(50),
        //			//					 CommodityCode VARCHAR(10),
        //			//					 CommodityShortname VARCHAR(50),
        //			//					 PackageSize SMALLINT,
        //			//					 MeasureUnit VARCHAR(10),
        //			//					 CYMonthStart INT,
        //			//					 CYMonthEnd INT
        //			//					)
        //			//
        //			//					INSERT INTO @TCommodityList
        //			//					SELECT DISTINCT CC.EntitlementCategoryCode, FG.FoodGroupId, FG.FoodGroupName,
        //			//                                    C.CommodityCode, C.Shortname, C.PackageSize, C.MeasureUnit,
        //			//									CC.CYMonthStart, CC.CYMonthEnd
        //			//					FROM TCommodity C
        //			//                         INNER JOIN TCommodityWhen CW
        //			//									ON CW.CommodityId = C.CommodityId
        //			//									AND CW.CYMonthStart <= $CYMonthEnd$
        //			//									AND CW.CYMonthEnd >= $CYMonthStart$
        //			//						 INNER JOIN TCommodityCategory CC
        //			//									ON CC.CommodityId = C.CommodityId
        //			//									AND CC.ProgramId = 'FDPIR'
        //			//									AND CC.CYMonthStart <= $CYMonthEnd$
        //			//									AND CC.CYMonthEnd >= $CYMonthStart$
        //			//						 INNER JOIN TFoodGroupFactor FGF
        //			//									ON FGF.CommodityId = C.CommodityId
        //			//						 INNER JOIN TFoodGroup FG
        //			//									ON FG.FoodGroupId = FGF.FoodGroupId
        //			//									AND FG.ProgramId = 'FDPIR'
        //			//
        //			//					SELECT $Columns$
        //			//					FROM @TCommodityList CL
        //			//						 INNER JOIN $DB$..TMeasure16$FY$ M
        //			//								   ON M.LookupId = CL.CommodityCode
        //			//								   AND M.CYMonth BETWEEN CL.CYMonthStart and CL.CYMonthEnd
        //			//								   AND M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
        //			//								   AND M.ElementId IN (16005,16008,16010,16011,16012,16013,16014,16015,16019)
        //			//								   AND M.AgencyId IN
        //			//										(SELECT APFW.AgencyId
        //			//										 FROM TAgency_Program_FormWhen APFW
        //			//										 INNER JOIN TAgency A 
        //			//													ON APFW.AgencyId = A.AgencyId
        //			//													AND APFW.FormId = '152'
        //			//													AND APFW.ProgramId = 'FDPIR'
        //			//													AND APFW.CYMonthStart <= $CYMonthEnd$
        //			//													AND APFW.CYMonthEnd >= $CYMonthStart$
        //			//										 INNER JOIN TState S 
        //			//													ON A.StateId = S.StateId
        //			//													$LocationSQL$
        //			//										)
        //			//						INNER JOIN TAgency A
        //			//								   ON A.AgencyId = M.AgencyId
        //			//						INNER JOIN TState S
        //			//								   ON S.StateId = A.StateId
        //			//                    $OrderBy$
        //			//			");
        //			StringBuilder sql = new StringBuilder(@"
        //					SELECT $Columns$
        //					FROM VSNCT013R1CommodityList CL
        //						 INNER JOIN $DB$..TMeasure16$FY$ M
        //								   ON M.LookupId = CL.CommodityCode
        //								   AND CL.CYMonthStart <= $CYMonthEnd$
        //								   AND CL.CYMonthEnd >= $CYMonthStart$
        //								   AND M.CYMonth BETWEEN CL.CYMonthStart and CL.CYMonthEnd
        //								   AND M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
        //								   AND M.ElementId IN (16005,16008,16010,16011,16012,16013,16014,16015,16019,16021,16022)
        //								   AND M.AgencyId IN
        //										(SELECT APFW.AgencyId
        //										 FROM TAgency_Program_FormWhen APFW
        //										 INNER JOIN TAgency A 
        //													ON APFW.AgencyId = A.AgencyId
        //													AND APFW.FormId = '152'
        //													AND APFW.ProgramId = 'FDPIR'
        //													AND APFW.CYMonthStart <= $CYMonthEnd$
        //													AND APFW.CYMonthEnd >= $CYMonthStart$
        //										 INNER JOIN TState S 
        //													ON A.StateId = S.StateId
        //													$LocationSQL$
        //										)
        //						INNER JOIN TAgency A
        //								   ON A.AgencyId = M.AgencyId
        //						INNER JOIN TState S
        //								   ON S.StateId = A.StateId
        //                    $OrderBy$
        //			");
        //
        //			if (location == "ALL")
        //			{
        //				switch(sqlType)
        //				{
        //					case SQL_US_MONTHLY:	 sql.Replace("$Columns$", "DISTINCT CL.EntitlementCategoryCode, CL.FoodGroupId, CL.FoodGroupName, CL.CommodityCode, CL.CommodityShortname, CL.PackageSize, CL.MeasureUnit, M.CYMonth ");
        //						sql.Replace("$LocationSQL$", "");
        //						sql.Replace("$OrderBy$", "ORDER BY M.CYMonth, CL.EntitlementCategoryCode, CL.FoodGroupId, CL.CommodityCode");
        //						break;
        //					case SQL_US_TOTAL:		 sql.Replace("$Columns$", "DISTINCT CL.EntitlementCategoryCode, CL.FoodGroupId, CL.FoodGroupName, CL.CommodityCode, CL.CommodityShortname, CL.PackageSize, CL.MeasureUnit ");
        //						sql.Replace("$LocationSQL$", "");
        //						sql.Replace("$OrderBy$", "ORDER BY CL.EntitlementCategoryCode, CL.FoodGroupId, CL.CommodityCode");
        //						break;
        //				}
        //			}
        //			else if (Convert.ToInt32(location) < 0)	//Region
        //			{
        //				switch(sqlType)
        //				{
        //					case SQL_SA_MONTHLY:	 sql.Replace("$Columns$", "DISTINCT CL.EntitlementCategoryCode, CL.FoodGroupId, CL.FoodGroupName, CL.CommodityCode, CL.CommodityShortname, CL.PackageSize, CL.MeasureUnit, M.AgencyId, M.CYMonth ");
        //						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
        //						sql.Replace("$OrderBy$", "ORDER BY M.AgencyId, M.CYMonth, CL.EntitlementCategoryCode, CL.FoodGroupId, CL.CommodityCode");
        //						break;
        //					case SQL_SA_TOTAL:		 sql.Replace("$Columns$", "DISTINCT CL.EntitlementCategoryCode, CL.FoodGroupId, CL.FoodGroupName, CL.CommodityCode, CL.CommodityShortname, CL.PackageSize, CL.MeasureUnit, M.AgencyId ");
        //						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
        //						sql.Replace("$OrderBy$", "ORDER BY M.AgencyId, CL.EntitlementCategoryCode, CL.FoodGroupId, CL.CommodityCode");
        //						break;
        //					case SQL_STATE_MONTHLY:	 sql.Replace("$Columns$", "DISTINCT CL.EntitlementCategoryCode, CL.FoodGroupId, CL.FoodGroupName, CL.CommodityCode, CL.CommodityShortname, CL.PackageSize, CL.MeasureUnit, S.StateId, M.CYMonth ");
        //						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
        //						sql.Replace("$OrderBy$", "ORDER BY S.StateId, M.CYMonth, CL.EntitlementCategoryCode, CL.FoodGroupId, CL.CommodityCode");
        //						break;
        //					case SQL_STATE_TOTAL:	 sql.Replace("$Columns$", "DISTINCT CL.EntitlementCategoryCode, CL.FoodGroupId, CL.FoodGroupName, CL.CommodityCode, CL.CommodityShortname, CL.PackageSize, CL.MeasureUnit, S.StateId ");
        //						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
        //						sql.Replace("$OrderBy$", "ORDER BY S.StateId, CL.EntitlementCategoryCode, CL.FoodGroupId, CL.CommodityCode");
        //						break;
        //					case SQL_REGION_MONTHLY: sql.Replace("$Columns$", "DISTINCT CL.EntitlementCategoryCode, CL.FoodGroupId, CL.FoodGroupName, CL.CommodityCode, CL.CommodityShortname, CL.PackageSize, CL.MeasureUnit, M.CYMonth ");
        //						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
        //						sql.Replace("$OrderBy$", "ORDER BY M.CYMonth, CL.EntitlementCategoryCode, CL.FoodGroupId, CL.CommodityCode");
        //						break;
        //					case SQL_REGION_TOTAL:	 sql.Replace("$Columns$", "DISTINCT CL.EntitlementCategoryCode, CL.FoodGroupId, CL.FoodGroupName, CL.CommodityCode, CL.CommodityShortname, CL.PackageSize, CL.MeasureUnit ");
        //						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
        //						sql.Replace("$OrderBy$", "ORDER BY CL.EntitlementCategoryCode, CL.FoodGroupId, CL.CommodityCode");
        //						break;
        //				}
        //			}
        //			else	//State
        //			{
        //				switch(sqlType)
        //				{
        //					case SQL_SA_MONTHLY:	sql.Replace("$Columns$", "DISTINCT CL.EntitlementCategoryCode, CL.FoodGroupId, CL.FoodGroupName, CL.CommodityCode, CL.CommodityShortname, CL.PackageSize, CL.MeasureUnit, M.AgencyId, M.CYMonth ");
        //						sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
        //						sql.Replace("$OrderBy$", "ORDER BY M.AgencyId, M.CYMonth, CL.EntitlementCategoryCode, CL.FoodGroupId, CL.CommodityCode");
        //						break;
        //					case SQL_SA_TOTAL:		sql.Replace("$Columns$", "DISTINCT CL.EntitlementCategoryCode, CL.FoodGroupId, CL.FoodGroupName, CL.CommodityCode, CL.CommodityShortname, CL.PackageSize, CL.MeasureUnit, M.AgencyId ");
        //						sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
        //						sql.Replace("$OrderBy$", "ORDER BY M.AgencyId, CL.EntitlementCategoryCode, CL.FoodGroupId, CL.CommodityCode");
        //						break;
        //					case SQL_STATE_MONTHLY:	sql.Replace("$Columns$", "DISTINCT CL.EntitlementCategoryCode, CL.FoodGroupId, CL.FoodGroupName, CL.CommodityCode, CL.CommodityShortname, CL.PackageSize, CL.MeasureUnit, M.CYMonth ");
        //						sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
        //						sql.Replace("$OrderBy$", "ORDER BY M.CYMonth, CL.EntitlementCategoryCode, CL.FoodGroupId, CL.CommodityCode");
        //						break;
        //					case SQL_STATE_TOTAL:	sql.Replace("$Columns$", "DISTINCT CL.EntitlementCategoryCode, CL.FoodGroupId, CL.FoodGroupName, CL.CommodityCode, CL.CommodityShortname, CL.PackageSize, CL.MeasureUnit ");
        //						sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
        //						sql.Replace("$OrderBy$", "ORDER BY CL.EntitlementCategoryCode, CL.FoodGroupId, CL.CommodityCode");
        //						break;
        //				}
        //			}
        //			sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
        //			sql.Replace("$FY$", reportYear.ToString());
        //			sql.Replace("$CYMonthStart$", CYMonthStart);
        //			sql.Replace("$CYMonthEnd$", CYMonthEnd);
        //
        //			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
        //			return ds;
        //		}
        //
        //		
        //		private DataSet GetForm152Data(string location, int sqlType)
        //		{
        //			//			StringBuilder sql = new StringBuilder(@"
        //			//					DECLARE @TCommodityList TABLE
        //			//					(CommodityCode VARCHAR(10),
        //			//					 PoundPerUnit DECIMAL(9,5),
        //			//					 CYMonthStart INT,
        //			//					 CYMonthEnd INT
        //			//					)
        //			//
        //			//					INSERT INTO @TCommodityList
        //			//					SELECT DISTINCT C.CommodityCode, (C.PackageWeight/C.PackageSize),
        //			//									CP.CYMonthStart, CP.CYMonthEnd
        //			//					FROM TCommodity C
        //			//						 INNER JOIN TCommodityCategory CC 
        //			//									ON CC.CommodityId = C.CommodityId
        //			//				                    AND CC.ProgramId = 'FDPIR'
        //			//					                AND CC.CYMonthStart <= $CYMonthEnd$
        //			//					                AND CC.CYMonthEnd >= $CYMonthStart$
        //			//						 INNER JOIN TCommodityPrice CP
        //			//									ON C.CommodityId = CP.CommodityId
        //			//									AND CP.CYMonthStart <= $CYMonthEnd$
        //			//									AND CP.CYMonthEnd >= $CYMonthStart$
        //			//												
        //			//					SELECT $Columns$
        //			//					FROM @TCommodityList CL
        //			//						 INNER JOIN $DB$..TMeasure16$FY$ M
        //			//								   ON M.LookupId = CL.CommodityCode
        //			//								   AND M.CYMonth BETWEEN CL.CYMonthStart and CL.CYMonthEnd
        //			//								   AND M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
        //			//								   AND M.ElementId IN (16005,16008,16010,16011,16012,16013,16014,16015,16019)
        //			//								   AND M.AgencyId IN
        //			//										(SELECT APFW.AgencyId
        //			//										 FROM TAgency_Program_FormWhen APFW
        //			//										 INNER JOIN TAgency A 
        //			//													ON APFW.AgencyId = A.AgencyId
        //			//													AND APFW.FormId = '152'
        //			//													AND APFW.ProgramId = 'FDPIR'
        //			//													AND APFW.CYMonthStart <= $CYMonthEnd$
        //			//													AND APFW.CYMonthEnd >= $CYMonthStart$
        //			//										 INNER JOIN TState S 
        //			//													ON A.StateId = S.StateId
        //			//													$LocationSQL$
        //			//										)
        //			//						 $InnerJoins$
        //			//					$TotalGroupBy$
        //			//                    $OrderBy$
        //			//			");
        //			//			StringBuilder sql = new StringBuilder(@"
        //			//					DECLARE @TCommodityList TABLE
        //			//					(CommodityCode VARCHAR(10),
        //			//					 PoundPerUnit DECIMAL(9,5),
        //			//					 CYMonthStart INT,
        //			//					 CYMonthEnd INT
        //			//					)
        //			//
        //			//					INSERT INTO @TCommodityList
        //			//					SELECT DISTINCT C.CommodityCode, (C.PackageWeight/C.PackageSize),
        //			//									CP.CYMonthStart, CP.CYMonthEnd
        //			//					FROM TCommodity C
        //			//						 INNER JOIN TCommodityCategory CC 
        //			//									ON CC.CommodityId = C.CommodityId
        //			//				                    AND CC.ProgramId = 'FDPIR'
        //			//					                AND CC.CYMonthStart <= $CYMonthEnd$
        //			//					                AND CC.CYMonthEnd >= $CYMonthStart$
        //			//						 INNER JOIN TCommodityPrice CP
        //			//									ON C.CommodityId = CP.CommodityId
        //			//									AND CP.CYMonthStart <= $CYMonthEnd$
        //			//									AND CP.CYMonthEnd >= $CYMonthStart$
        //			//							
        //			//				   (SELECT $NullColumns$
        //			//					FROM (
        //			//						  SELECT APFW.AgencyId, S.StateId, S.Shortname, A.Name, DA.DistributionAgencyId, CYMonth
        //			//						  FROM TCYMonth CYM,
        //			//							   TAgency_Program_FormWhen APFW,	
        //			//							   TAgency A,
        //			//							   TDistributionAgency DA,
        //			//							   TState S
        //			//						  WHERE APFW.FormId = '152'
        //			//						  AND APFW.ProgramId = 'FDPIR'
        //			//						  AND APFW.CYMonthStart <= $CYMonthEnd$
        //			//						  AND APFW.CYMonthEnd >= $CYMonthStart$
        //			//						  AND CYM.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
        //			//						  AND APFW.AgencyId = A.AgencyId
        //			//						  AND DA.AgencyId = A.AgencyId
        //			//						  AND A.StateId = S.StateId
        //			//						  $LocationSQL$
        //			//						 ) A
        //			//						 LEFT JOIN 
        //			//						 (
        //			//						  SELECT DISTINCT AgencyId, CYMonth
        //			//						  FROM $DB$..TMeasure16$FY$
        //			//						  WHERE CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
        //			//						  AND ElementId IN (16005,16008,16010,16011,16012,16013,16014,16015,16019)
        //			//						  AND AgencyId IN
        //			//							  (SELECT APFW.AgencyId
        //			//							   FROM TAgency_Program_FormWhen APFW
        //			//							   INNER JOIN TAgency A
        //			//										  ON APFW.AgencyId = A.AgencyId
        //			//										  AND APFW.FormId = '152'
        //			//										  AND APFW.ProgramId = 'FDPIR'
        //			//										  AND APFW.CYMonthStart <= $CYMonthEnd$
        //			//										  AND APFW.CYMonthEnd >= $CYMonthStart$
        //			//							   INNER JOIN TState S
        //			//										  ON A.StateId = S.StateId
        //			//										  $LocationSQL$
        //			//							  )
        //			//						 ) B ON A.AgencyId = B.AgencyId
        //			//							 AND A.CYMonth = B.CYMonth
        //			//					WHERE B.CYMonth IS NULL
        //			//				   )					
        //			//					UNION ALL
        //			//				   (SELECT $Columns$
        //			//					FROM @TCommodityList CL
        //			//						 INNER JOIN $DB$..TMeasure16$FY$ M
        //			//								   ON M.LookupId = CL.CommodityCode
        //			//								   AND M.CYMonth BETWEEN CL.CYMonthStart and CL.CYMonthEnd
        //			//								   AND M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
        //			//								   AND M.ElementId = 16008
        //			//								   AND M.AgencyId IN
        //			//										(SELECT APFW.AgencyId
        //			//										 FROM TAgency_Program_FormWhen APFW
        //			//										 INNER JOIN TAgency A 
        //			//													ON APFW.AgencyId = A.AgencyId
        //			//													AND APFW.AgencyId <> '3092701'
        //			//													AND APFW.FormId = '152'
        //			//													AND APFW.ProgramId = 'FDPIR'
        //			//													AND APFW.CYMonthStart <= $CYMonthEnd$
        //			//													AND APFW.CYMonthEnd >= $CYMonthStart$
        //			//										 INNER JOIN TState S 
        //			//													ON A.StateId = S.StateId
        //			//													$LocationSQL$
        //			//										)
        //			//						 $InnerJoins$
        //			//					$TotalGroupBy$
        //			//				   )
        //			//					UNION ALL 
        //			//				   (SELECT $Columns$
        //			//					FROM @TCommodityList CL
        //			//						 INNER JOIN $DB$..TMeasure16$FY$ M
        //			//								   ON M.LookupId = CL.CommodityCode
        //			//								   AND M.CYMonth BETWEEN CL.CYMonthStart and CL.CYMonthEnd
        //			//								   AND M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
        //			//								   AND M.ElementId IN (16005,16010,16011,16012,16013,16014,16015,16019)
        //			//								   AND M.AgencyId IN
        //			//										(SELECT APFW.AgencyId
        //			//										 FROM TAgency_Program_FormWhen APFW
        //			//										 INNER JOIN TAgency A 
        //			//													ON APFW.AgencyId = A.AgencyId
        //			//													AND APFW.FormId = '152'
        //			//													AND APFW.ProgramId = 'FDPIR'
        //			//													AND APFW.CYMonthStart <= $CYMonthEnd$
        //			//													AND APFW.CYMonthEnd >= $CYMonthStart$
        //			//										 INNER JOIN TState S 
        //			//													ON A.StateId = S.StateId
        //			//													$LocationSQL$
        //			//										)
        //			//						 $InnerJoins$
        //			//					$TotalGroupBy$
        //			//				   )	
        //			//                    $OrderBy$				
        //			//			");
        //			StringBuilder sql = new StringBuilder(@"
        //				   (SELECT $NullColumns$
        //					FROM (
        //						  SELECT APFW.AgencyId, S.StateId, S.Shortname, A.Name, DA.DistributionAgencyId, CYMonth
        //						  FROM TCYMonth CYM,
        //							   TAgency_Program_FormWhen APFW,	
        //							   TAgency A,
        //							   TDistributionAgency DA,
        //							   TState S
        //						  WHERE APFW.FormId = '152'
        //						  AND APFW.ProgramId = 'FDPIR'
        //						  AND APFW.CYMonthStart <= $CYMonthEnd$
        //						  AND APFW.CYMonthEnd >= $CYMonthStart$
        //						  AND CYM.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
        //						  AND APFW.AgencyId = A.AgencyId
        //						  AND DA.AgencyId = A.AgencyId
        //						  AND A.StateId = S.StateId
        //						  $LocationSQL$
        //						 ) A
        //						 LEFT JOIN 
        //						 (
        //						  SELECT DISTINCT AgencyId, CYMonth
        //						  FROM $DB$..TMeasure16$FY$
        //						  WHERE CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
        //						  AND ElementId IN (16005,16008,16010,16011,16012,16013,16014,16015,16019,16021,16022)
        //						  AND AgencyId IN
        //							  (SELECT APFW.AgencyId
        //							   FROM TAgency_Program_FormWhen APFW
        //							   INNER JOIN TAgency A
        //										  ON APFW.AgencyId = A.AgencyId
        //										  AND APFW.FormId = '152'
        //										  AND APFW.ProgramId = 'FDPIR'
        //										  AND APFW.CYMonthStart <= $CYMonthEnd$
        //										  AND APFW.CYMonthEnd >= $CYMonthStart$
        //							   INNER JOIN TState S
        //										  ON A.StateId = S.StateId
        //										  $LocationSQL$
        //							  )
        //						 ) B ON A.AgencyId = B.AgencyId
        //							 AND A.CYMonth = B.CYMonth
        //					WHERE B.CYMonth IS NULL
        //				   )					
        //					UNION ALL
        //				   (SELECT $Columns$
        //					FROM VSNCT013R1CommodityMeasure CM
        //						 INNER JOIN $DB$..TMeasure16$FY$ M
        //								   ON M.LookupId = CM.CommodityCode
        //								   AND CM.CYMonthStart <= $CYMonthEnd$
        //								   AND CM.CYMonthEnd >= $CYMonthStart$
        //								   AND M.CYMonth BETWEEN CM.CYMonthStart and CM.CYMonthEnd
        //								   AND M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
        //								   AND M.ElementId = 16008
        //								   AND M.AgencyId IN
        //										(SELECT APFW.AgencyId
        //										 FROM TAgency_Program_FormWhen APFW
        //										 INNER JOIN TAgency A 
        //													ON APFW.AgencyId = A.AgencyId
        //													AND APFW.AgencyId <> '3092701'
        //													AND APFW.FormId = '152'
        //													AND APFW.ProgramId = 'FDPIR'
        //													AND APFW.CYMonthStart <= $CYMonthEnd$
        //													AND APFW.CYMonthEnd >= $CYMonthStart$
        //										 INNER JOIN TState S 
        //													ON A.StateId = S.StateId
        //													$LocationSQL$
        //										)
        //						 $InnerJoins$
        //					$TotalGroupBy$
        //				   )
        //					UNION ALL 
        //				   (SELECT $Columns$
        //					FROM VSNCT013R1CommodityMeasure CM
        //						 INNER JOIN $DB$..TMeasure16$FY$ M
        //								   ON M.LookupId = CM.CommodityCode
        //								   AND CM.CYMonthStart <= $CYMonthEnd$
        //								   AND CM.CYMonthEnd >= $CYMonthStart$
        //								   AND M.CYMonth BETWEEN CM.CYMonthStart and CM.CYMonthEnd
        //								   AND M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
        //								   AND M.ElementId IN (16005,16010,16011,16012,16013,16014,16015,16019,16021,16022)
        //								   AND M.AgencyId IN
        //										(SELECT APFW.AgencyId
        //										 FROM TAgency_Program_FormWhen APFW
        //										 INNER JOIN TAgency A 
        //													ON APFW.AgencyId = A.AgencyId
        //													AND APFW.FormId = '152'
        //													AND APFW.ProgramId = 'FDPIR'
        //													AND APFW.CYMonthStart <= $CYMonthEnd$
        //													AND APFW.CYMonthEnd >= $CYMonthStart$
        //										 INNER JOIN TState S 
        //													ON A.StateId = S.StateId
        //													$LocationSQL$
        //										)
        //						 $InnerJoins$
        //					$TotalGroupBy$
        //				   )	
        //                    $OrderBy$				
        //			");
        //			string innerJoins = "INNER JOIN TAgency A ON M.AgencyId = A.AgencyId " +
        //				"INNER JOIN TDistributionAgencyWhen DAW ON DAW.AgencyId = A.AgencyId AND DAW.ProgramId = 'FDPIR' AND DAW.CYMonthStart/100 <= $CYMonthEnd$ AND DAW.CYMonthEnd/100 >= $CYMonthStart$ " +
        //				"INNER JOIN TState S ON S.StateId = A.StateId ";
        //
        //			if (location == "ALL")
        //			{
        //				switch(sqlType)
        //				{
        //					case SQL_US_MONTHLY:	 sql.Replace("$NullColumns$", "A.CYMonth AS CYMonth, NULL AS ElementId, NULL AS EntitlementCategoryCode, NULL AS FoodGroupId, NULL AS LookupId, NULL AS Value, NULL AS PoundPerUnit ");
        //						sql.Replace("$Columns$", "M.CYMonth, M.ElementId, CM.EntitlementCategoryCode, CM.FoodGroupId, M.LookupId, SUM(M.CellValue) AS Value, CM.PoundPerUnit ");
        //						sql.Replace("$LocationSQL$", "");
        //						sql.Replace("$InnerJoins$", "");
        //						sql.Replace("$TotalGroupBy$", "GROUP BY M.CYMonth, M.ElementId, CM.EntitlementCategoryCode, CM.FoodGroupId, M.LookupId, CM.PoundPerUnit");
        //						sql.Replace("$OrderBy$", "ORDER BY CYMonth, ElementId, LookupId");
        //						break;
        //					case SQL_US_TOTAL:		 sql.Replace("$NullColumns$", "NULL AS ElementId, NULL AS EntitlementCategoryCode, NULL AS FoodGroupId, NULL AS LookupId, NULL AS Value, NULL AS PoundPerUnit ");
        //						sql.Replace("$Columns$", "M.ElementId, CM.EntitlementCategoryCode, CM.FoodGroupId, M.LookupId, SUM(M.CellValue) AS Value, CM.PoundPerUnit ");
        //						sql.Replace("$LocationSQL$", "");
        //						sql.Replace("$InnerJoins$", "");
        //						sql.Replace("$TotalGroupBy$", "GROUP BY M.ElementId, CM.EntitlementCategoryCode, CM.FoodGroupId, M.LookupId, CM.PoundPerUnit");
        //						sql.Replace("$OrderBy$", "ORDER BY ElementId, LookupId");
        //						break;
        //				}
        //			}
        //			else if (Convert.ToInt32(location) < 0)	//Region
        //			{
        //				switch(sqlType)
        //				{
        //					case SQL_SA_MONTHLY:	 sql.Replace("$NullColumns$", "NULL AS EntitlementCategoryCode, NULL AS FoodGroupId, NULL AS CommodityCode, A.AgencyId AS AgencyId, A.ShortName AS Shortname, A.Name AS Name, A.DistributionAgencyId AS DistributionAgencyId, A.CYMonth AS CYMonth, NULL AS ElementId, NULL AS CellValue, NULL AS PoundPerUnit, A.StateId AS StateId ");
        //						sql.Replace("$Columns$", "CM.EntitlementCategoryCode, CM.FoodGroupId, CM.CommodityCode, M.AgencyId, S.ShortName, A.Name, DAW.DistributionAgencyId, M.CYMonth, M.ElementId, M.CellValue, CM.PoundPerUnit, S.StateId AS StateId ");
        //						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
        //						sql.Replace("$InnerJoins$", innerJoins);
        //						sql.Replace("$TotalGroupBy$", "");
        //						sql.Replace("$OrderBy$", "ORDER BY StateId, DistributionAgencyId, CYMonth, CommodityCode, ElementId");
        //						break;
        //					case SQL_SA_TOTAL:		 sql.Replace("$NullColumns$", "A.AgencyId AS AgencyId, A.ShortName AS Shortname, A.Name AS Name, A.DistributionAgencyId AS DistributionAgencyId,  NULL AS ElementId, NULL AS EntitlementCategoryCode, NULL AS FoodGroupId, NULL AS LookupId, NULL AS Value, NULL AS PoundPerUnit, A.StateId AS StateId ");
        //						sql.Replace("$Columns$", "M.AgencyId, S.ShortName, A.Name, DAW.DistributionAgencyId, M.ElementId, CM.EntitlementCategoryCode, CM.FoodGroupId, M.LookupId, SUM(M.CellValue) AS Value, CM.PoundPerUnit, S.StateId AS StateId ");
        //						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
        //						sql.Replace("$InnerJoins$", innerJoins);
        //						sql.Replace("$TotalGroupBy$", "GROUP BY M.AgencyId, S.ShortName, A.Name, DAW.DistributionAgencyId, M.ElementId, CM.EntitlementCategoryCode, CM.FoodGroupId, M.LookupId, CM.PoundPerUnit, S.StateId");
        //						sql.Replace("$OrderBy$", "ORDER BY StateId, DistributionAgencyId, ElementId, LookupId");
        //						break;
        //					case SQL_STATE_MONTHLY:	 sql.Replace("$NullColumns$", "NULL AS EntitlementCategoryCode, NULL AS FoodGroupId, NULL AS CommodityCode, A.ShortName AS Shortname, A.CYMonth AS CYMonth, NULL AS ElementId, NULL AS Value, NULL AS PoundPerUnit, A.StateId ");
        //						sql.Replace("$Columns$", "CM.EntitlementCategoryCode, CM.FoodGroupId, CM.CommodityCode, S.ShortName, M.CYMonth, M.ElementId, SUM(M.CellValue) AS Value, CM.PoundPerUnit, S.StateId ");
        //						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
        //						sql.Replace("$InnerJoins$", innerJoins);
        //						sql.Replace("$TotalGroupBy$", "GROUP BY CM.EntitlementCategoryCode, CM.FoodGroupId, CM.CommodityCode, S.Shortname, M.CYMonth, M.ElementId, CM.PoundPerUnit, S.StateId");
        //						sql.Replace("$OrderBy$", "ORDER BY ShortName, CYMonth, CommodityCode, ElementId");
        //						break;
        //					case SQL_STATE_TOTAL:	 sql.Replace("$NullColumns$", "A.ShortName AS Shortname, NULL AS ElementId, NULL AS EntitlementCategoryCode, NULL AS FoodGroupId, NULL AS LookupId, NULL AS Value, NULL AS PoundPerUnit, A.StateId ");
        //						sql.Replace("$Columns$", "S.ShortName, M.ElementId, CM.EntitlementCategoryCode, CM.FoodGroupId, M.LookupId, SUM(M.CellValue) AS Value, CM.PoundPerUnit, S.StateId ");
        //						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
        //						sql.Replace("$InnerJoins$", innerJoins);
        //						sql.Replace("$TotalGroupBy$", "GROUP BY S.ShortName, M.ElementId, CM.EntitlementCategoryCode, CM.FoodGroupId, M.LookupId, CM.PoundPerUnit, S.StateId");
        //						sql.Replace("$OrderBy$", "ORDER BY ShortName, ElementId, LookupId");
        //						break;
        //					case SQL_REGION_MONTHLY: sql.Replace("$NullColumns$", "A.CYMonth AS CYMonth, NULL AS ElementId, NULL AS EntitlementCategoryCode, NULL AS FoodGroupId, NULL AS LookupId, NULL AS Value, NULL AS PoundPerUnit ");
        //						sql.Replace("$Columns$", "M.CYMonth, M.ElementId, CM.EntitlementCategoryCode, CM.FoodGroupId, M.LookupId, SUM(M.CellValue) AS Value, CM.PoundPerUnit ");
        //						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
        //						sql.Replace("$InnerJoins$", "");
        //						sql.Replace("$TotalGroupBy$", "GROUP BY M.CYMonth, M.ElementId, CM.EntitlementCategoryCode, CM.FoodGroupId, M.LookupId, CM.PoundPerUnit");
        //						sql.Replace("$OrderBy$", "ORDER BY CYMonth, ElementId, LookupId");
        //						break;
        //					case SQL_REGION_TOTAL:	 sql.Replace("$NullColumns$", "NULL AS ElementId, NULL AS EntitlementCategoryCode, NULL AS FoodGroupId, NULL AS LookupId, NULL AS Value, NULL AS PoundPerUnit ");
        //						sql.Replace("$Columns$", "M.ElementId, CM.EntitlementCategoryCode, CM.FoodGroupId, M.LookupId, SUM(M.CellValue) AS Value, CM.PoundPerUnit ");
        //						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
        //						sql.Replace("$InnerJoins$", "");
        //						sql.Replace("$TotalGroupBy$", "GROUP BY M.ElementId, CM.EntitlementCategoryCode, CM.FoodGroupId, M.LookupId, CM.PoundPerUnit");
        //						sql.Replace("$OrderBy$", "ORDER BY ElementId, LookupId");
        //						break;
        //				}
        //			}
        //			else	//State
        //			{
        //				switch(sqlType)
        //				{
        //					case SQL_SA_MONTHLY:	sql.Replace("$NullColumns$", "NULL AS EntitlementCategoryCode, NULL AS FoodGroupId, NULL AS CommodityCode, A.AgencyId AS AgencyId, A.Shortname AS Shortname, A.Name AS Name, A.DistributionAgencyId AS DistributionAgencyId, A.CYMonth AS CYMonth, NULL AS ElementId, NULL AS CellValue, NULL AS PoundPerUnit ");
        //						sql.Replace("$Columns$", "CM.EntitlementCategoryCode, CM.FoodGroupId, CM.CommodityCode, M.AgencyId, S.ShortName, A.Name, DAW.DistributionAgencyId, M.CYMonth, M.ElementId, M.CellValue, CM.PoundPerUnit ");
        //						sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
        //						sql.Replace("$InnerJoins$", innerJoins);
        //						sql.Replace("$TotalGroupBy$", "");
        //						sql.Replace("$OrderBy$", "ORDER BY DistributionAgencyId, CYMonth, CommodityCode, ElementId");
        //						break;
        //					case SQL_SA_TOTAL:		sql.Replace("$NullColumns$", "A.AgencyId AS AgencyId, A.Shortname AS Shortname, A.Name AS Name, A.DistributionAgencyId AS DistributionAgencyId, NULL AS ElementId, NULL AS EntitlementCategoryCode, NULL AS FoodGroupId, NULL AS LookupId, NULL AS Value, NULL AS PoundPerUnit ");
        //						sql.Replace("$Columns$", "M.AgencyId AS AgencyId, S.ShortName AS Shortname, A.Name AS Name, DAW.DistributionAgencyId AS DistributionAgencyId, M.ElementId AS ElementId, CM.EntitlementCategoryCode, CM.FoodGroupId, M.LookupId AS LookupId, SUM(M.CellValue) AS Value, CM.PoundPerUnit AS PoundPerUnit ");
        //						sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
        //						sql.Replace("$InnerJoins$", innerJoins);
        //						sql.Replace("$TotalGroupBy$", "GROUP BY M.AgencyId, S.ShortName, A.Name, DAW.DistributionAgencyId, M.ElementId, CM.EntitlementCategoryCode, CM.FoodGroupId, M.LookupId, CM.PoundPerUnit");
        //						sql.Replace("$OrderBy$", "ORDER BY DistributionAgencyId, ElementId, LookupId");
        //						break;
        //					case SQL_STATE_MONTHLY: sql.Replace("$NullColumns$", "NULL AS EntitlementCategoryCode, NULL AS FoodGroupId, NULL AS CommodityCode, A.Shortname AS Shortname, A.CYMonth AS CYMonth, NULL AS ElementId, NULL AS Value, NULL AS PoundPerUnit ");
        //						sql.Replace("$Columns$", "CM.EntitlementCategoryCode, CM.FoodGroupId, CM.CommodityCode, S.Shortname, M.CYMonth, M.ElementId, SUM(M.CellValue) AS Value, CM.PoundPerUnit ");
        //						sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
        //						sql.Replace("$InnerJoins$", innerJoins);
        //						sql.Replace("$TotalGroupBy$", "GROUP BY CM.EntitlementCategoryCode, CM.FoodGroupId, CM.CommodityCode, S.Shortname,M.CYMonth, M.ElementId, CM.PoundPerUnit");
        //						sql.Replace("$OrderBy$", "ORDER BY CYMonth, CommodityCode, ElementId");
        //						break;
        //					case SQL_STATE_TOTAL:	sql.Replace("$NullColumns$", "A.Shortname AS Shortname, NULL AS ElementId, NULL AS CommodityGroupCode, NULL AS FoodGroupId, NULL AS LookupId, NULL AS Value, NULL AS PoundPerUnit ");
        //						sql.Replace("$Columns$", "S.ShortName, M.ElementId, CM.EntitlementCategoryCode, CM.FoodGroupId, M.LookupId, SUM(M.CellValue) AS Value, CM.PoundPerUnit ");
        //						sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
        //						sql.Replace("$InnerJoins$", innerJoins);
        //						sql.Replace("$TotalGroupBy$", "GROUP BY S.ShortName, M.ElementId, CM.EntitlementCategoryCode, CM.FoodGroupId, M.LookupId, CM.PoundPerUnit");
        //						sql.Replace("$OrderBy$", "ORDER BY M.ElementId, M.LookupId");
        //						break;
        //				}
        //			}
        //			sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
        //			sql.Replace("$FY$", reportYear.ToString());
        //			sql.Replace("$CYMonthStart$", CYMonthStart);
        //			sql.Replace("$CYMonthEnd$", CYMonthEnd);
        //
        //			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
        //			return ds;
        //		}                 
        //
        //
        //		private DataSet GetForm153IsEstimateData(string location)
        //		{
        //			StringBuilder sql = new StringBuilder(@"
        //					SELECT DISTINCT M.CYMonth
        //					FROM $DB$..TMeasure16 M
        //					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
        //					AND M.ElementId IN (16008,16011,16012,16013,16014,16015,16010,16019,16021,16022)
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
        //
        //
        //			if (location == "ALL")
        //			{
        //				sql.Replace("$LocationSQL$", "");
        //			}
        //			else if (Convert.ToInt32(location) < 0)	//Region
        //			{
        //				sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
        //			}
        //			sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
        //			sql.Replace("$CYMonthStart$", CYMonthStart);
        //			sql.Replace("$CYMonthEnd$", CYMonthEnd);
        //
        //			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
        //			return ds;
        //		}                 
    }
}