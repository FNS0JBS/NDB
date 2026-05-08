using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Text;
using System.Data;
using System.Collections;

namespace Ndb8.Business
{
    /*
     * CR 2290 EARS Item 4 for FNS-759 starting from FY 2017
     * Create by: Yue
     */
    public class NdbOfficeWriterNDBEARSIt4: NdbOfficeWriterReport
    {
       
        
        protected string reportLocationId;
        protected long LocationInId;
        protected int reportTime;
        public string timeList;

        public string elementList;
        protected string reportTemplatePath;
        protected int tabIndex = 0;
        
        protected string database_name = "";

        protected ExcelApplication xla = new ExcelApplication();
        protected Workbook workbook = null;
        public NdbOfficeWriterNDBEARSIt4()
        {
            this.ReportName = "NDBEARSIt4";
            this.database_name = "ANALYSIS";
            this.ElementList = "75259, 75260, 75261, 75262, 75263, " +
                               "75264, 75265, 75266, 75267, 75268, " +
                               "75269, 75270, 75271, 75272, 75273, " +
                               "75274, 75275, 75276, 75277, 75278, " +
                               "75221, 75222, 75223, 75224, " +
                               "75106, 75110, 75114, 75118";
        }

        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook()
        {            
            if (database_name=="ANALYSIS")
                this.DataBaseName = NdbConstant.DB_ANALYSIS;

            this.ElementList = "75259, 75260, 75261, 75262, 75263, " +
                               "75264, 75265, 75266, 75267, 75268, " +
                               "75269, 75270, 75271, 75272, 75273, " +
                               "75274, 75275, 75276, 75277, 75278, " +
                               "75221, 75222, 75223, 75224, " +
                               "75106, 75110, 75114, 75118";

            

            this.LocationList = LocationIn.Replace(",", "");
            this.timeList = TimeIn.Replace(",", "");


            string sql = "SELECT RegionId, Name, Shortname from TRegion";
            //DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
            //DataTable dtRegion = dsRegion.Tables[0];

            reportTime = Int32.Parse(TimeIn.Replace(",", ""));


            reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/EARSItem4.xlsx";

            workbook = xla.Open(reportTemplatePath);
            
            reportLocationId = LocationIn.Replace(",", "");
            //loc2 = LocationIn.Replace(",", "");//added for KD21
            reportTime = Int32.Parse(TimeIn.Replace(",", ""));

            if (reportLocationId == "X")
            {
                //ALL
                sql = "SELECT RegionId, Name, Shortname from TRegion";
                DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                int regionCount = dsRegion.Tables[0].Rows.Count;

                //Leaving the Tab 0 alone as the template and delete it at last
                

                for (int i = 0; i < regionCount; i++)
                {
                    // one region
                    string regionId = dsRegion.Tables[0].Rows[i][0].ToString();
                    
                    //exclude DOD tabs from the US report
                    if (regionId == "-1")
                        continue;
                    
                    sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
                    DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                    int stateCount = dsState.Tables[0].Rows.Count;

                    //For each state
                    for (int j = 0; j < stateCount; j++)
                    {
                        string currentStateId = dsState.Tables[0].Rows[j][3].ToString();
                        
                        ////exclude AS, GU, MP from the US reports since those are not in the location tree of EARS reports
                        //if (currentStateId == "3" || currentStateId == "14" || currentStateId == "75")
                        //    continue; CR 2498
                        if (currentStateId == "3" || currentStateId == "75")
                            continue;

                        string starttime = ((reportTime - 1) * 100 + 10).ToString();
                        string endtime = ((reportTime) * 100 + 9).ToString();
                        sql = "SELECT S.StateId, S.Shortname, S.Name, A.AgencyId FROM " +
                            "TState S INNER JOIN TAGENCY A ON S.StateId = A.StateId  AND S.StateId = " + currentStateId +
                            "INNER JOIN TAgency_Program_FormWhen APFW on APFW.AgencyId = A.AgencyId " +
                            "where APFW.ProgramId ='SNAP-ED' and APFW.FormId ='759' and APFW.CYMonthStart<= '" + endtime + "' and APFW.CYMonthEnd >= '" + starttime + "'";
                        
                        DataSet dsAgency = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                        int agencyCount = dsAgency.Tables[0].Rows.Count;
                        
                        //For each Agency, CopySheet and Write some basic meta info in each sheet
                        for (int k = 0; k < agencyCount; k++)
                        {
                            string currentAgencyId = dsAgency.Tables[0].Rows[k][3].ToString();

                            this.tabIndex++;
                            string agencyTabName = currentAgencyId;
                            workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, agencyTabName);

                            // put generate date
                            workbook.Worksheets[tabIndex].Cells["I1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                            workbook.Worksheets[tabIndex].Cells["I2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                            //put location related info
                            workbook.Worksheets[tabIndex].Cells["B2"].Value = dsRegion.Tables[0].Rows[i][2].ToString();
                            workbook.Worksheets[tabIndex].Cells["B3"].Value = dsAgency.Tables[0].Rows[k][1].ToString();
                            workbook.Worksheets[tabIndex].Cells["B4"].Value = dsAgency.Tables[0].Rows[k][3].ToString();

                            // put fiscal year
                            workbook.Worksheets[tabIndex].Cells["C4"].Value = workbook.Worksheets[tabIndex].Cells["C4"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());

                        }



                        //put the sheet for state total 
                        this.tabIndex++;
                        string TabName = dsState.Tables[0].Rows[j][4].ToString();
                        workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, TabName);

                        // put generate date
                        workbook.Worksheets[tabIndex].Cells["I1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                        workbook.Worksheets[tabIndex].Cells["I2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                        //put location related info
                        workbook.Worksheets[tabIndex].Cells["B2"].Value = dsState.Tables[0].Rows[j][2].ToString();
                        workbook.Worksheets[tabIndex].Cells["B3"].Value = dsState.Tables[0].Rows[j][4].ToString();
                        workbook.Worksheets[tabIndex].Cells["A4"].Value = "";

                        // put fiscal year
                        workbook.Worksheets[tabIndex].Cells["C4"].Value = workbook.Worksheets[tabIndex].Cells["C4"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());

                        //generateOneSheet(TabName, currentStateId, "S");

                    }

                    //Put Sheet for the regional total
                    this.tabIndex++;
                    string RegionTabName = dsRegion.Tables[0].Rows[i][2].ToString();
                    workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, RegionTabName);

                    // put generate date
                    workbook.Worksheets[tabIndex].Cells["I1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                    workbook.Worksheets[tabIndex].Cells["I2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                    //put location related info
                    workbook.Worksheets[tabIndex].Cells["B2"].Value = dsRegion.Tables[0].Rows[i][2].ToString();
                    workbook.Worksheets[tabIndex].Cells["A3"].Value = "";
                    workbook.Worksheets[tabIndex].Cells["A4"].Value = "";

                    // put fiscal year
                    workbook.Worksheets[tabIndex].Cells["C4"].Value = workbook.Worksheets[tabIndex].Cells["C4"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());

                    //generateOneSheet(RegionTabName, LocationInId.ToString(),"R");


                }

                //Sheet for US total
                this.tabIndex++;
                workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, "US");

                // put generate date
                workbook.Worksheets[tabIndex].Cells["I1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                workbook.Worksheets[tabIndex].Cells["I2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                //put location related info
                workbook.Worksheets[tabIndex].Cells["A2"].Value = "US Total";
                workbook.Worksheets[tabIndex].Cells["A3"].Value = "";
                workbook.Worksheets[tabIndex].Cells["A4"].Value = "";

                // put fiscal year
                workbook.Worksheets[tabIndex].Cells["C4"].Value = workbook.Worksheets[tabIndex].Cells["C4"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());




                SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlts = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
                xlts.RemoveExtraDataMarkers = true;
                xlts.PreserveStrings = true;

                xlts.Open(xla, workbook);

                //bind data sheet by sheet
                for (int i = 0; i < regionCount; i++)
                {
                    //one region
                    string regionId = dsRegion.Tables[0].Rows[i][0].ToString();
                    
                    //exclude DOD tabs from the US report
                    if (regionId == "-1")
                        continue;
                    
                    sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
                    DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                    int stateCount = dsState.Tables[0].Rows.Count;

                    for (int j = 0; j < stateCount; j++)
                    {
                        string currentStateId = dsState.Tables[0].Rows[j][3].ToString();

                        //if (currentStateId == "3" || currentStateId == "14" || currentStateId == "75") CR 2498
                        if (currentStateId == "3" || currentStateId == "75")
                                continue;

                        string starttime = ((reportTime - 1) * 100 + 10).ToString();
                        string endtime = ((reportTime) * 100 + 9).ToString();
                        sql = "SELECT S.StateId, S.Shortname, S.Name, A.AgencyId FROM " +
                            "TState S INNER JOIN TAGENCY A ON S.StateId = A.StateId  AND S.StateId = " + currentStateId +
                            "INNER JOIN TAgency_Program_FormWhen APFW on APFW.AgencyId = A.AgencyId " +
                            "where APFW.ProgramId ='SNAP-ED' and APFW.FormId ='759' and APFW.CYMonthStart<= '" + endtime + "' and APFW.CYMonthEnd >= '" + starttime + "'";
                        ;
                        DataSet dsAgency = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                        int agencyCount = dsAgency.Tables[0].Rows.Count;

                        //CopySheet and Write some basic meta info in each sheet
                        for (int k = 0; k < agencyCount; k++)
                        {
                            string currentAgencyId = dsAgency.Tables[0].Rows[k][3].ToString();
                            string agencyTabName = currentAgencyId;
                            generateOneSheet(agencyTabName, currentAgencyId, xlts);
                            
                        }

                        string TabName = dsState.Tables[0].Rows[j][4].ToString();
                        generateOneSheet(TabName, currentStateId, xlts);
                    }
                    string RegionTabName = dsRegion.Tables[0].Rows[i][2].ToString();

                    generateOneSheet(RegionTabName, regionId, xlts);

                }

                generateOneSheet("US", "0", xlts);

                xlts.Process();

                workbook = xla.Open(xlts);

                workbook.Worksheets.Delete(0);
            }
            else
            {

                LocationInId = Int64.Parse(LocationIn.Replace(",", ""));

                if (LocationInId > 60)
                {
                    //one agency

                    sql = "SELECT R.RegionId, R.Name, R.Shortname as RName, S.Name, S.Shortname AS SName, A.AgencyId FROM TRegion R INNER JOIN TState S " +
                          "ON R.RegionId = S.RegionId INNER JOIN TAGENCY A ON S.StateId = A.StateId AND A.AgencyId = '" + reportLocationId + "'";
                    DataSet dsAgency = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

                    string sheetname = dsAgency.Tables[0].Rows[0]["SName"] + "_" + dsAgency.Tables[0].Rows[0]["AgencyId"];
                    tabIndex++;
                    workbook.Worksheets.CopySheet(workbook.Worksheets[0], tabIndex, sheetname);

                    
                    NdbQuery ndbQuery = new NdbQuery(this.DataBaseName, this.ElementList, this.timeList, this.LocationList);
                    string dataQuery = ndbQuery.Sql + @"		
select [AgencyId],[StateId],[RegionId],[LocationId],
[75259],[75260],[75261],[75262],[75263],
[75264],[75265],[75266],[75267],[75268],
[75269],[75270],[75271],[75272],[75273],
[75274],[75275],[75276],[75277],[75278],
[75221],[75222],[75223],[75224],
[75106],[75110],[75114],[75118],
(isnull([75259],0)+isnull([75264],0)+isnull([75269],0)+isnull([75274],0)) as Sum1,
(isnull([75260],0)+isnull([75265],0)+isnull([75270],0)+isnull([75275],0)) as Sum2,
(isnull([75261],0)+isnull([75266],0)+isnull([75271],0)+isnull([75276],0)) as Sum3,
(isnull([75262],0)+isnull([75267],0)+isnull([75272],0)+isnull([75277],0)) as Sum4,
(isnull([75263],0)+isnull([75268],0)+isnull([75273],0)+isnull([75278],0)) as Sum5,
(case when [75259] IS NULL then '' else '0-30'+CHAR(13)+CHAR(10) end
+case when [75260] IS NULL then '' else '31-60'+CHAR(13)+CHAR(10) end
+case when [75261] IS NULL then '' else '61-90'+CHAR(13)+CHAR(10) end
+case when [75262] is NULL then '' else '91-120'+CHAR(13)+CHAR(10) end
+case when [75263] IS NULL then '' else 'Over 120' end
) as [11],
(case when [75259] IS NULL then '' else '0-30, '+cast(cast([75259] as int) as varchar(18))+CHAR(13)+CHAR(10) end
+case when [75260] IS NULL then '' else '31-60, '+cast(cast([75260] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75261] IS NULL then '' else '61-90, '+cast(cast([75261] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75262] is NULL then '' else '91-120, '+cast(cast([75262] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75263] IS NULL then '' else 'Over 120, '+cast(cast([75263] as int) as varchar(18)) end
) as [12],
(case when [75264] IS NULL then '' else '0-30'+CHAR(13)+CHAR(10) end
+case when [75265] IS NULL then '' else '31-60'+CHAR(13)+CHAR(10) end
+case when [75266] IS NULL then '' else '61-90'+CHAR(13)+CHAR(10) end
+case when [75267] is NULL then '' else '91-120'+CHAR(13)+CHAR(10) end
+case when [75268] IS NULL then '' else 'Over 120' end
) as [21],
(case when [75264] IS NULL then '' else '0-30, '+cast(cast([75264] as int) as varchar(18))+CHAR(13)+CHAR(10) end
+case when [75265] IS NULL then '' else '31-60, '+cast(cast([75265] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75266] IS NULL then '' else '61-90, '+cast(cast([75266] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75267] is NULL then '' else '91-120, '+cast(cast([75267] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75268] IS NULL then '' else 'Over 120, '+cast(cast([75268] as int) as varchar(18)) end
) as [22],
(case when [75269] IS NULL then '' else '0-30'+CHAR(13)+CHAR(10) end
+case when [75270] IS NULL then '' else '31-60'+CHAR(13)+CHAR(10) end
+case when [75271] IS NULL then '' else '61-90'+CHAR(13)+CHAR(10) end
+case when [75272] is NULL then '' else '91-120'+CHAR(13)+CHAR(10) end
+case when [75273] IS NULL then '' else 'Over 120' end
) as [31],
(case when [75269] IS NULL then '' else '0-30, '+cast(cast([75269] as int) as varchar(18))+CHAR(13)+CHAR(10) end
+case when [75270] IS NULL then '' else '31-60, '+cast(cast([75270] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75271] IS NULL then '' else '61-90, '+cast(cast([75271] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75272] is NULL then '' else '91-120, '+cast(cast([75272] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75273] IS NULL then '' else 'Over 120, '+cast(cast([75273] as int) as varchar(18)) end
) as [32],
(case when [75274] IS NULL then '' else '0-30'+CHAR(13)+CHAR(10) end
+case when [75275] IS NULL then '' else '31-60'+CHAR(13)+CHAR(10) end
+case when [75276] IS NULL then '' else '61-90'+CHAR(13)+CHAR(10) end
+case when [75277] is NULL then '' else '91-120'+CHAR(13)+CHAR(10) end
+case when [75278] IS NULL then '' else 'Over 120' end
) as [41],
(case when [75274] IS NULL then '' else '0-30, '+cast(cast([75274] as int) as varchar(18))+CHAR(13)+CHAR(10) end
+case when [75275] IS NULL then '' else '31-60, '+cast(cast([75275] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75276] IS NULL then '' else '61-90, '+cast(cast([75276] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75277] is NULL then '' else '91-120, '+cast(cast([75277] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75278] IS NULL then '' else 'Over 120, '+cast(cast([75278] as int) as varchar(18)) end
) as [42]
from 
(SELECT * FROM @MeasureTime
) sourcetable
pivot
( sum(CellValue)
for ElementId in
([75259],[75260],[75261],[75262],[75263],
[75264],[75265],[75266],[75267],[75268],
[75269],[75270],[75271],[75272],[75273],
[75274],[75275],[75276],[75277],[75278],
[75221],[75222],[75223],[75224],
[75106],[75110],[75114],[75118])
) as pvt
";//KDReportCommon.sqlTemplate;

                    DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, dataQuery);

                    // put generate date
                    workbook.Worksheets[tabIndex].Cells["I1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"); ;
                    workbook.Worksheets[tabIndex].Cells["I2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                    //put location related info
                    workbook.Worksheets[tabIndex].Cells["B2"].Value = dsAgency.Tables[0].Rows[0][2].ToString();
                    workbook.Worksheets[tabIndex].Cells["B3"].Value = dsAgency.Tables[0].Rows[0][4].ToString();
                    workbook.Worksheets[tabIndex].Cells["B4"].Value = dsAgency.Tables[0].Rows[0][5].ToString();


                    // put report time
                    workbook.Worksheets[tabIndex].Cells["C4"].Value = workbook.Worksheets[tabIndex].Cells["C4"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());

                    SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlts = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();

                    xlts.Open(xla, workbook);
                    DataBindingProperties bindingProperties = xlts.CreateDataBindingProperties();
                    bindingProperties.MaxRows = 200;
                    xlts.RemoveExtraDataMarkers = true;
                    xlts.PreserveStrings = true;
                    bindingProperties.WorksheetName = sheetname;

                    xlts.BindData(dsAgency, "M", bindingProperties); //bind meta data


                    if (ds.Tables[0].Rows.Count > 0)
                    {
                        //trim the trailing newline character before bind the data
                        string[] stringlist = { "11", "12", "21", "22", "31", "32", "41", "42" };
                        foreach (var cell in stringlist)
                        {
                            if (ds.Tables[0].Rows[0][cell] != null)
                            {
                                ds.Tables[0].Rows[0][cell] = ds.Tables[0].Rows[0][cell].ToString().Trim();
                            }
                        }
                        xlts.BindData(ds, "D", bindingProperties);   //bind data
                    }
                    else
                    {
                        xlts.BindCellData("No Data Available", "NoDataNote", bindingProperties);
                    }



                    xlts.Process();

                    workbook = xla.Open(xlts);
                    workbook.Worksheets.Delete(0);

                    //SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt2 = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();

                    //xlw is the one from base class
                    xlw.Open(xla, workbook);

                    return xlw;


                }
                else if (LocationInId > 0)
                { //State
                    string starttime = ((reportTime - 1) * 100 + 10).ToString();
                    string endtime = ((reportTime) * 100 + 9).ToString();
                    sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name, A.AgencyId FROM TRegion R " +
                        "INNER JOIN TState S ON R.RegionId = S.RegionId INNER JOIN TAGENCY A ON S.StateId = A.StateId  AND S.StateId = " + LocationInId +
                        "INNER JOIN TAgency_Program_FormWhen APFW on APFW.AgencyId = A.AgencyId " +
                        "where APFW.ProgramId ='SNAP-ED' and APFW.FormId ='759' and APFW.CYMonthStart<= '" + endtime + "' and APFW.CYMonthEnd >= '" + starttime + "'";
                    ;
                    DataSet dsAgency = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                    int agencyCount = dsAgency.Tables[0].Rows.Count;


                    
                    //CopySheet and Write some basic meta info in each sheet
                    for (int i = 0; i < agencyCount; i++)
                    {
                        string currentAgencyId = dsAgency.Tables[0].Rows[i][6].ToString();

                        this.tabIndex++;
                        string TabName = currentAgencyId;
                        workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, TabName);

                        // put generate date
                        workbook.Worksheets[tabIndex].Cells["I1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                        workbook.Worksheets[tabIndex].Cells["I2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                        //put location related info
                        workbook.Worksheets[tabIndex].Cells["B2"].Value = dsAgency.Tables[0].Rows[i][2].ToString();
                        workbook.Worksheets[tabIndex].Cells["B3"].Value = dsAgency.Tables[0].Rows[i][4].ToString();
                        workbook.Worksheets[tabIndex].Cells["B4"].Value = dsAgency.Tables[0].Rows[i][6].ToString();

                        // put fiscal year
                        workbook.Worksheets[tabIndex].Cells["C4"].Value = workbook.Worksheets[tabIndex].Cells["C4"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());

                    }

                    this.tabIndex++;

                    sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name FROM TRegion R " +
                        "INNER JOIN TState S ON R.RegionId = S.RegionId AND S.StateId = " + LocationInId;
                    ;
                    DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                    string StateTabName = dsState.Tables[0].Rows[0][4].ToString();

                    workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, StateTabName);
                    // put generate date
                    workbook.Worksheets[tabIndex].Cells["I1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                    workbook.Worksheets[tabIndex].Cells["I2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                    // put fiscal year
                    workbook.Worksheets[tabIndex].Cells["C4"].Value = workbook.Worksheets[tabIndex].Cells["C4"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());


                    //put location related info
                    workbook.Worksheets[tabIndex].Cells["B2"].Value = dsState.Tables[0].Rows[0][2].ToString();
                    workbook.Worksheets[tabIndex].Cells["B3"].Value = dsState.Tables[0].Rows[0][4].ToString();
                    //clean up AgencyId title
                    workbook.Worksheets[tabIndex].Cells["A4"].Value = "";

                    SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlts = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
                    xlts.RemoveExtraDataMarkers = true;
                    xlts.PreserveStrings = true;

                    xlts.Open(xla, workbook);

                    for (int i = 0; i < agencyCount; i++)
                    {
                        string currentAgencyId = dsAgency.Tables[0].Rows[i][6].ToString();
                        generateOneSheet(currentAgencyId, currentAgencyId, xlts);
                    }

                    generateOneSheet(StateTabName, LocationInId.ToString(), xlts);

                    xlts.Process();

                    workbook = xla.Open(xlts);

                    workbook.Worksheets.Delete(0);
                }
                else if (LocationInId < 0)
                {  // one region
                    sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + LocationInId;
                    DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                    int stateCount = dsState.Tables[0].Rows.Count;
                    //this.tabIndex = 1;
                    //string statelist = "";

                    //Write data in each sheet
                    for (int i = 0; i < stateCount; i++)
                    {
                        string currentStateId = dsState.Tables[0].Rows[i][3].ToString();
                        //if (currentStateId == "3" || currentStateId == "14" || currentStateId == "75") CR 2498
                        if (currentStateId == "3" || currentStateId == "75")
                                continue;

                        this.tabIndex++;
                        string TabName = dsState.Tables[0].Rows[i][4].ToString();
                        workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, TabName);
                        //generateOneSheet(TabName, currentStateId,"S");
                        // put generate date
                        workbook.Worksheets[tabIndex].Cells["I1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                        workbook.Worksheets[tabIndex].Cells["I2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                        //put location related info
                        workbook.Worksheets[tabIndex].Cells["B2"].Value = dsState.Tables[0].Rows[i][2].ToString();
                        workbook.Worksheets[tabIndex].Cells["B3"].Value = dsState.Tables[0].Rows[i][4].ToString();
                        workbook.Worksheets[tabIndex].Cells["A4"].Value = "";

                        // put fiscal year
                        workbook.Worksheets[tabIndex].Cells["C4"].Value = workbook.Worksheets[tabIndex].Cells["C4"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());


                    }

                    this.tabIndex++;
                    string RegionTabName = dsState.Tables[0].Rows[0][2].ToString();
                    workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, RegionTabName);
                    // put generate date
                    workbook.Worksheets[tabIndex].Cells["I1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                    workbook.Worksheets[tabIndex].Cells["I2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                    //put location related info
                    workbook.Worksheets[tabIndex].Cells["B2"].Value = dsState.Tables[0].Rows[0][2].ToString();
                    workbook.Worksheets[tabIndex].Cells["A3"].Value = "";
                    workbook.Worksheets[tabIndex].Cells["A4"].Value = "";

                    // put fiscal year
                    workbook.Worksheets[tabIndex].Cells["C4"].Value = workbook.Worksheets[tabIndex].Cells["C4"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());

                    //generateOneSheet(RegionTabName, LocationInId.ToString(),"R");


                    SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlts = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
                    xlts.RemoveExtraDataMarkers = true;
                    xlts.PreserveStrings = true;

                    xlts.Open(xla, workbook);

                    for (int i = 0; i < stateCount; i++)
                    {
                        string currentStateId = dsState.Tables[0].Rows[i][3].ToString();
                        //if (currentStateId == "3" || currentStateId == "14" || currentStateId == "75") CR 2498
                        if (currentStateId == "3" || currentStateId == "75")
                                continue;

                        string TabName = dsState.Tables[0].Rows[i][4].ToString();
                        generateOneSheet(TabName, currentStateId, xlts);
                    }

                    generateOneSheet(RegionTabName, LocationInId.ToString(), xlts);

                    xlts.Process();

                    workbook = xla.Open(xlts);

                    workbook.Worksheets.Delete(0);
                }
                else
                {//US

                    sql = "SELECT RegionId, Name, Shortname from TRegion";
                    DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                    int regionCount = dsRegion.Tables[0].Rows.Count;

                    //Leaving the Tab 0 along as the template and delete it at last
                    //this.tabIndex = 1;

                    for (int i = 0; i < regionCount; i++)
                    {
                        // one region
                        string regionId = dsRegion.Tables[0].Rows[i][0].ToString();
                        //string regionstatelist = "";

                        //exclude DOD tabs from the US report
                        if (regionId == "-1")
                            continue;

                        

                        //For the regional total
                        this.tabIndex++;
                        string RegionTabName = dsRegion.Tables[0].Rows[i][2].ToString();
                        workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, RegionTabName);

                        // put generate date
                        workbook.Worksheets[tabIndex].Cells["I1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                        workbook.Worksheets[tabIndex].Cells["I2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                        //put location related info
                        workbook.Worksheets[tabIndex].Cells["B2"].Value = dsRegion.Tables[0].Rows[i][2].ToString();
                        workbook.Worksheets[tabIndex].Cells["A3"].Value = "";
                        workbook.Worksheets[tabIndex].Cells["A4"].Value = "";

                        // put fiscal year
                        workbook.Worksheets[tabIndex].Cells["C4"].Value = workbook.Worksheets[tabIndex].Cells["C4"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());

                        //generateOneSheet(RegionTabName, LocationInId.ToString(),"R");


                    }

                    this.tabIndex++;
                    workbook.Worksheets.CopySheet(workbook.Worksheets[0], this.tabIndex, "US");

                    // put generate date
                    workbook.Worksheets[tabIndex].Cells["I1"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                    workbook.Worksheets[tabIndex].Cells["I2"].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss tt");

                    //put location related info
                    workbook.Worksheets[tabIndex].Cells["A2"].Value = "US Total";
                    workbook.Worksheets[tabIndex].Cells["A3"].Value = "";
                    workbook.Worksheets[tabIndex].Cells["A4"].Value = "";

                    // put fiscal year
                    workbook.Worksheets[tabIndex].Cells["C4"].Value = workbook.Worksheets[tabIndex].Cells["C4"].Value.ToString().Replace("$FISCALYEAR$", (reportTime).ToString());


                    SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlts = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
                    xlts.RemoveExtraDataMarkers = true;
                    xlts.PreserveStrings = true;

                    xlts.Open(xla, workbook);

                    for (int i = 0; i < regionCount; i++)
                    {
                        // one region
                        string regionId = dsRegion.Tables[0].Rows[i][0].ToString();
                        //string regionstatelist = "";

                        //exclude DOD tabs from the US report
                        if (regionId == "-1")
                            continue;

                        /* //put each state
                        sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname, S.Name FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
                        DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                        int stateCount = dsState.Tables[0].Rows.Count;

                        for (int j = 0; j < stateCount; j++)
                        {
                            string currentStateId = dsState.Tables[0].Rows[j][3].ToString();

                            if (currentStateId == "3" || currentStateId == "14" || currentStateId == "75")
                                continue;

                            string TabName = dsState.Tables[0].Rows[j][4].ToString();
                            generateOneSheet(TabName, currentStateId, xlts);
                        }*/
                        string RegionTabName = dsRegion.Tables[0].Rows[i][2].ToString();

                        generateOneSheet(RegionTabName, regionId, xlts);

                    }

                    generateOneSheet("US", "0", xlts);

                    xlts.Process();

                    workbook = xla.Open(xlts);

                    workbook.Worksheets.Delete(0);
                }
            }




            

            xlw.Open(xla, workbook);

            return xlw;
        }

        private void generateOneSheet(string TabName, string tabLocationId, SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlts)
        {
            NdbQuery ndbQuery = new NdbQuery(this.DataBaseName, this.ElementList, this.timeList, tabLocationId);
            string dataQuery = ndbQuery.Sql + @"		
select [AgencyId],[StateId],[RegionId],[LocationId],
[75259],[75260],[75261],[75262],[75263],
[75264],[75265],[75266],[75267],[75268],
[75269],[75270],[75271],[75272],[75273],
[75274],[75275],[75276],[75277],[75278],
[75221],[75222],[75223],[75224],
[75106],[75110],[75114],[75118],
(isnull([75259],0)+isnull([75264],0)+isnull([75269],0)+isnull([75274],0)) as Sum1,
(isnull([75260],0)+isnull([75265],0)+isnull([75270],0)+isnull([75275],0)) as Sum2,
(isnull([75261],0)+isnull([75266],0)+isnull([75271],0)+isnull([75276],0)) as Sum3,
(isnull([75262],0)+isnull([75267],0)+isnull([75272],0)+isnull([75277],0)) as Sum4,
(isnull([75263],0)+isnull([75268],0)+isnull([75273],0)+isnull([75278],0)) as Sum5,
(case when [75259] IS NULL then '' else '0-30'+CHAR(13)+CHAR(10) end
+case when [75260] IS NULL then '' else '31-60'+CHAR(13)+CHAR(10) end
+case when [75261] IS NULL then '' else '61-90'+CHAR(13)+CHAR(10) end
+case when [75262] is NULL then '' else '91-120'+CHAR(13)+CHAR(10) end
+case when [75263] IS NULL then '' else 'Over 120' end
) as [11],
(case when [75259] IS NULL then '' else '0-30, '+cast(cast([75259] as int) as varchar(18))+CHAR(13)+CHAR(10) end
+case when [75260] IS NULL then '' else '31-60, '+cast(cast([75260] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75261] IS NULL then '' else '61-90, '+cast(cast([75261] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75262] is NULL then '' else '91-120, '+cast(cast([75262] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75263] IS NULL then '' else 'Over 120, '+cast(cast([75263] as int) as varchar(18)) end
) as [12],
(case when [75264] IS NULL then '' else '0-30'+CHAR(13)+CHAR(10) end
+case when [75265] IS NULL then '' else '31-60'+CHAR(13)+CHAR(10) end
+case when [75266] IS NULL then '' else '61-90'+CHAR(13)+CHAR(10) end
+case when [75267] is NULL then '' else '91-120'+CHAR(13)+CHAR(10) end
+case when [75268] IS NULL then '' else 'Over 120' end
) as [21],
(case when [75264] IS NULL then '' else '0-30, '+cast(cast([75264] as int) as varchar(18))+CHAR(13)+CHAR(10) end
+case when [75265] IS NULL then '' else '31-60, '+cast(cast([75265] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75266] IS NULL then '' else '61-90, '+cast(cast([75266] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75267] is NULL then '' else '91-120, '+cast(cast([75267] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75268] IS NULL then '' else 'Over 120, '+cast(cast([75268] as int) as varchar(18)) end
) as [22],
(case when [75269] IS NULL then '' else '0-30'+CHAR(13)+CHAR(10) end
+case when [75270] IS NULL then '' else '31-60'+CHAR(13)+CHAR(10) end
+case when [75271] IS NULL then '' else '61-90'+CHAR(13)+CHAR(10) end
+case when [75272] is NULL then '' else '91-120'+CHAR(13)+CHAR(10) end
+case when [75273] IS NULL then '' else 'Over 120' end
) as [31],
(case when [75269] IS NULL then '' else '0-30, '+cast(cast([75269] as int) as varchar(18))+CHAR(13)+CHAR(10) end
+case when [75270] IS NULL then '' else '31-60, '+cast(cast([75270] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75271] IS NULL then '' else '61-90, '+cast(cast([75271] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75272] is NULL then '' else '91-120, '+cast(cast([75272] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75273] IS NULL then '' else 'Over 120, '+cast(cast([75273] as int) as varchar(18)) end
) as [32],
(case when [75274] IS NULL then '' else '0-30'+CHAR(13)+CHAR(10) end
+case when [75275] IS NULL then '' else '31-60'+CHAR(13)+CHAR(10) end
+case when [75276] IS NULL then '' else '61-90'+CHAR(13)+CHAR(10) end
+case when [75277] is NULL then '' else '91-120'+CHAR(13)+CHAR(10) end
+case when [75278] IS NULL then '' else 'Over 120' end
) as [41],
(case when [75274] IS NULL then '' else '0-30, '+cast(cast([75274] as int) as varchar(18))+CHAR(13)+CHAR(10) end
+case when [75275] IS NULL then '' else '31-60, '+cast(cast([75275] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75276] IS NULL then '' else '61-90, '+cast(cast([75276] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75277] is NULL then '' else '91-120, '+cast(cast([75277] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75278] IS NULL then '' else 'Over 120, '+cast(cast([75278] as int) as varchar(18)) end
) as [42]
from 
(SELECT * FROM @MeasureTime
) sourcetable
pivot
( sum(CellValue)
for ElementId in
([75259],[75260],[75261],[75262],[75263],
[75264],[75265],[75266],[75267],[75268],
[75269],[75270],[75271],[75272],[75273],
[75274],[75275],[75276],[75277],[75278],
[75221],[75222],[75223],[75224],
[75106],[75110],[75114],[75118])
) as pvt
";//KDReportCommon.sqlTemplate;

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, dataQuery);
            
            DataBindingProperties bindingProperties = xlts.CreateDataBindingProperties();
            bindingProperties.MaxRows = 200;
            bindingProperties.WorksheetName = TabName;


            if (ds.Tables[0].Rows.Count > 0)
            {
                //trim the trailing newline character before bind the data
                string[] stringlist = { "11", "12", "21", "22", "31", "32", "41", "42" };
                foreach (var cell in stringlist)
                {
                    if (ds.Tables[0].Rows[0][cell] != null)
                    {
                        ds.Tables[0].Rows[0][cell] = ds.Tables[0].Rows[0][cell].ToString().Trim();
                    }
                }
                xlts.BindData(ds, "D", bindingProperties);   //bind data
            }
            else
            {

                xlts.BindCellData("No Data Available","NoDataNote", bindingProperties);
            }
            

        }


        public DataSet getData(string DataBaseName, string ElementList, string timeList, string tabLocationId)
        {
            NdbQuery ndbQuery = new NdbQuery(DataBaseName, ElementList, timeList, tabLocationId);
            string dataQuery = ndbQuery.Sql + @"		
select [AgencyId],[StateId],[RegionId],[LocationId],
[75259],[75260],[75261],[75262],[75263],
[75264],[75265],[75266],[75267],[75268],
[75269],[75270],[75271],[75272],[75273],
[75274],[75275],[75276],[75277],[75278],
[75221],[75222],[75223],[75224],
[75106],[75110],[75114],[75118],
(isnull([75259],0)+isnull([75264],0)+isnull([75269],0)+isnull([75274],0)) as Sum1,
(isnull([75260],0)+isnull([75265],0)+isnull([75270],0)+isnull([75275],0)) as Sum2,
(isnull([75261],0)+isnull([75266],0)+isnull([75271],0)+isnull([75276],0)) as Sum3,
(isnull([75262],0)+isnull([75267],0)+isnull([75272],0)+isnull([75277],0)) as Sum4,
(isnull([75263],0)+isnull([75268],0)+isnull([75273],0)+isnull([75278],0)) as Sum5,
(case when [75259] IS NULL then '' else '0-30'+CHAR(13)+CHAR(10) end
+case when [75260] IS NULL then '' else '31-60'+CHAR(13)+CHAR(10) end
+case when [75261] IS NULL then '' else '61-90'+CHAR(13)+CHAR(10) end
+case when [75262] is NULL then '' else '91-120'+CHAR(13)+CHAR(10) end
+case when [75263] IS NULL then '' else 'Over 120' end
) as [11],
(case when [75259] IS NULL then '' else '0-30, '+cast(cast([75259] as int) as varchar(18))+CHAR(13)+CHAR(10) end
+case when [75260] IS NULL then '' else '31-60, '+cast(cast([75260] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75261] IS NULL then '' else '61-90, '+cast(cast([75261] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75262] is NULL then '' else '91-120, '+cast(cast([75262] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75263] IS NULL then '' else 'Over 120, '+cast(cast([75263] as int) as varchar(18)) end
) as [12],
(case when [75264] IS NULL then '' else '0-30'+CHAR(13)+CHAR(10) end
+case when [75265] IS NULL then '' else '31-60'+CHAR(13)+CHAR(10) end
+case when [75266] IS NULL then '' else '61-90'+CHAR(13)+CHAR(10) end
+case when [75267] is NULL then '' else '91-120'+CHAR(13)+CHAR(10) end
+case when [75268] IS NULL then '' else 'Over 120' end
) as [21],
(case when [75264] IS NULL then '' else '0-30, '+cast(cast([75264] as int) as varchar(18))+CHAR(13)+CHAR(10) end
+case when [75265] IS NULL then '' else '31-60, '+cast(cast([75265] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75266] IS NULL then '' else '61-90, '+cast(cast([75266] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75267] is NULL then '' else '91-120, '+cast(cast([75267] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75268] IS NULL then '' else 'Over 120, '+cast(cast([75268] as int) as varchar(18)) end
) as [22],
(case when [75269] IS NULL then '' else '0-30'+CHAR(13)+CHAR(10) end
+case when [75270] IS NULL then '' else '31-60'+CHAR(13)+CHAR(10) end
+case when [75271] IS NULL then '' else '61-90'+CHAR(13)+CHAR(10) end
+case when [75272] is NULL then '' else '91-120'+CHAR(13)+CHAR(10) end
+case when [75273] IS NULL then '' else 'Over 120' end
) as [31],
(case when [75269] IS NULL then '' else '0-30, '+cast(cast([75269] as int) as varchar(18))+CHAR(13)+CHAR(10) end
+case when [75270] IS NULL then '' else '31-60, '+cast(cast([75270] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75271] IS NULL then '' else '61-90, '+cast(cast([75271] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75272] is NULL then '' else '91-120, '+cast(cast([75272] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75273] IS NULL then '' else 'Over 120, '+cast(cast([75273] as int) as varchar(18)) end
) as [32],
(case when [75274] IS NULL then '' else '0-30'+CHAR(13)+CHAR(10) end
+case when [75275] IS NULL then '' else '31-60'+CHAR(13)+CHAR(10) end
+case when [75276] IS NULL then '' else '61-90'+CHAR(13)+CHAR(10) end
+case when [75277] is NULL then '' else '91-120'+CHAR(13)+CHAR(10) end
+case when [75278] IS NULL then '' else 'Over 120' end
) as [41],
(case when [75274] IS NULL then '' else '0-30, '+cast(cast([75274] as int) as varchar(18))+CHAR(13)+CHAR(10) end
+case when [75275] IS NULL then '' else '31-60, '+cast(cast([75275] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75276] IS NULL then '' else '61-90, '+cast(cast([75276] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75277] is NULL then '' else '91-120, '+cast(cast([75277] as int) as varchar(18)) +CHAR(13)+CHAR(10) end
+case when [75278] IS NULL then '' else 'Over 120, '+cast(cast([75278] as int) as varchar(18)) end
) as [42]
from 
(SELECT * FROM @MeasureTime
) sourcetable
pivot
( sum(CellValue)
for ElementId in
([75259],[75260],[75261],[75262],[75263],
[75264],[75265],[75266],[75267],[75268],
[75269],[75270],[75271],[75272],[75273],
[75274],[75275],[75276],[75277],[75278],
[75221],[75222],[75223],[75224],
[75106],[75110],[75114],[75118])
) as pvt
";//KDReportCommon.sqlTemplate;

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, dataQuery);

            //DataBindingProperties bindingProperties = xlts.CreateDataBindingProperties();
            //bindingProperties.MaxRows = 200;
            //bindingProperties.WorksheetName = TabName;


            if (ds.Tables[0].Rows.Count > 0)
            {
                //trim the trailing newline character before bind the data
                string[] stringlist = { "11", "12", "21", "22", "31", "32", "41", "42" };
                
                for (int i=0; i< ds.Tables[0].Rows.Count; i++)
                {
                    foreach (var cell in stringlist)
                    {
                        if (ds.Tables[0].Rows[i][cell] != null)
                        {
                            ds.Tables[0].Rows[i][cell] = ds.Tables[0].Rows[i][cell].ToString().Trim();
                        }
                    }
                }
                //xlts.BindData(ds, "D", bindingProperties);   //bind data
            }
            //else
            //{

            //    //xlts.BindCellData("No Data Available", "NoDataNote", bindingProperties);
            //}

            return ds;
        }

        protected override void GetTimeList()
        {

        }

        protected override void GetLocationList()
        {


        }
    }
}