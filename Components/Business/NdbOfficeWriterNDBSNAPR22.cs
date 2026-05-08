/**
 * Purpose: Create a new canned report for FNS-366BQ
 * Detail:  CR 2315
 *          The new canned report is called NDBSNAPR22
 * Author:  Yue Wang
 * Date:    12/4/2017
 * **/

using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using Ndb8.Business;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Text;
using System.Data;
using System.Data.SqlClient;

namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBSNAPR22 : NdbOfficeWriterReport
    {
        const int WORKSHEET_COUNT = 100;

        string sqlTime, sqlLocation;
        string[] WorksheetNames = new string[WORKSHEET_COUNT];
        int worksheetCount;

        ExcelApplication xlApp;
        Workbook xlw;
        
        public NdbOfficeWriterNDBSNAPR22() 
		{
            this.ReportName = "NDBSNAPR22";
		}
        public override SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate GenerateWorkBook() 
        {
            string sql, Region, State, WorksheetName;
            int timeStrYear;

            sql = "SELECT RegionId, Name, Shortname from TRegion";
            DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

            string timeStr = this.TimeIn.Split(new Char[] { ',' })[0];
            string FYHeader = "FY" + timeStr.Substring(0, 4);
            int reportYear = Convert.ToInt32(timeStr.Substring(0, 4));
            timeStrYear = Convert.ToInt32(timeStr.Substring(0, 4));
            sqlTime = "CYMONTH in ('" + (reportYear-1)+ "12','"
                                      + reportYear    + "03','"
                                      + reportYear    + "06','"
                                      + reportYear    + "09')";

            xlApp = new ExcelApplication();
            string templatePath;
            if (timeStrYear > 2022)
                templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/NDBSNAPR22FY23.xlsx";
            else
                templatePath = System.Web.HttpContext.Current.Request.MapPath(".") + "/template/NDBSNAPR22.xlsx";

            xlw = xlApp.Open(templatePath);

            string locationStr = this.LocationIn.Split(new Char[] { ',' })[0];
            if (locationStr == "X")
            {
                /******************************************
                 * ALL - include States, Regions, and US
                 *****************************************/

                for (int i = 0; i < dsRegion.Tables[0].Rows.Count; i++)
                {
                    DataTable dtRegion = dsRegion.Tables[0];
                    Region = dtRegion.Rows[i][1].ToString();

                    //
                    //	State Total
                    //
                    sql = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + dtRegion.Rows[i][0];
                    SqlDataReader drState = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                    while (drState.Read())
                    {
                        string StateId = drState[0].ToString();
                        sqlLocation = "AND StateId = " + StateId;
                        WorksheetName = drState[2].ToString();
                        State = drState[1].ToString();
                        BindData(reportYear, sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
                    }

                    //
                    //	Regional Total
                    //
                    sqlLocation = "AND RegionId = " + dtRegion.Rows[i][0].ToString();
                    WorksheetName = dtRegion.Rows[i][2].ToString();
                    State = "";
                    BindData(reportYear, sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
                }


                //
                // US Total
                //
                sqlLocation = "";
                WorksheetName = "US";
                Region = "National Total";
                State = "";
                BindData(reportYear, sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
            }
            else if (locationStr == "0")
            {
                /***********
                 * US Total
                 **********/
                sqlLocation = "";
                WorksheetName = "US";
                Region = "National Total";
                State = "";
                BindData(reportYear, sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
            }
            else if (Convert.ToInt32(locationStr) < 0)
            {
                /**********
                 * Region
                 *********/
                Region = GetRegionName(dsRegion, locationStr);

                //
                //	Process individual states within the selected region
                //
                sql = "SELECT StateId, Name, Shortname FROM TState WHERE RegionId = " + locationStr;
                SqlDataReader drState = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                while (drState.Read())
                {
                    string StateId = drState[0].ToString();
                    sqlLocation = "AND StateId = " + StateId;
                    WorksheetName = drState[2].ToString();
                    State = drState[1].ToString();
                    BindData(reportYear, sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
                }

                //
                //  Region Total
                //
                sqlLocation = "AND RegionId = " + locationStr;
                WorksheetName = GetRegionShortName(dsRegion, locationStr);
                State = "";
                BindData(reportYear, sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);

                //
                //	US Total
                //
                sqlLocation = "";
                WorksheetName = "US";
                Region = "National Total";
                State = "";
                BindData(reportYear, sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
            }
            else if (Convert.ToInt32(locationStr) > 0)
            {
                /**********
                 * State
                 *********/

                //
                //	Process the selected individual state
                //
                sqlLocation = "AND StateId = " + locationStr;
                sql = "SELECT R.RegionId, R.Name, R.Shortname, S.Name, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND S.StateId = " + locationStr;
                DataSet dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                string RegionId = dsState.Tables[0].Rows[0][0].ToString();
                Region = dsState.Tables[0].Rows[0][1].ToString();
                string RegionShortname = dsState.Tables[0].Rows[0][2].ToString();
                State = dsState.Tables[0].Rows[0][3].ToString();
                WorksheetName = dsState.Tables[0].Rows[0][4].ToString();
                //BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
                BindData(reportYear, sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);

                //
                //	Regional Total
                //
                sqlLocation = "AND RegionId = " + RegionId;
                WorksheetName = RegionShortname;
                State = "";
                //BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
                BindData(reportYear, sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);

                //
                // US Total
                //
                sqlLocation = "";
                WorksheetName = "US";
                Region = "National Total";
                State = "";
                //BindByBenefitType(sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
                BindData(reportYear, sqlTime, sqlLocation, WorksheetName, FYHeader, Region, State);
            }


            if (worksheetCount == 0)
            {
                Worksheet sheet = xlw.Worksheets[0];
                sheet.Cells[1, 0].Value = "";		//Region
                sheet.Cells[2, 0].Value = "";		//State
                sheet.Cells["B3"].Value = "";		//Location Covered
                sheet.Cells["B5"].Value = FYHeader;
                //sheet.Cells[5, 3].Value = "";		//Revision and Stamp Date
                //sheet.Cells[1, 10].Value = "DATE:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
                //sheet.Cells[2, 10].Value = "TIME:    " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");

                for (int row = 6; row <= 70; row++)
                    for (int col = 0; col <= 7; col++)
                    {
                        sheet.Cells[row, col].ClearContent();
                        sheet.Cells[row, col].Style.Border.Style = Border.LineStyle.None; //Format.set_BorderLineStyle(SACellBorderIndex.sabpOutline, SABorderLineStyle.sadgNone);
                    }

                //sheet.Cells["A6"].Style.Font.Size = 8;
                sheet.Cells["A7"].Style.WrapText = false;
                sheet.Cells["A7"].Unmerge();
                //sheet.Cells["A6"].Style.Font.Bold = false;
                sheet.Cells["A7"].Style.HorizontalAlignment = Style.HAlign.Left;
                sheet.Cells["A7"].Value = "No data found for the selected criteria";
            }
            else
            {
                /*
                 * Assign sequential numbers (1)...(n) to Excel worksheets having the same location 
                 * (i.e. region or state) name
                 */
                int index = 0;
                for (int i = 0; i < WORKSHEET_COUNT - 1; i++)
                {
                    if (WorksheetNames[i] != null)
                    {
                        if (WorksheetNames[i] == WorksheetNames[i + 1])
                        {
                            index++;
                            WorksheetNames[i] += " (" + index.ToString() + ")";
                            if ((i + 1) == (WORKSHEET_COUNT - 1))
                            {
                                index++;
                                WorksheetNames[i + 1] += " (" + index.ToString() + ")";
                            }
                        }
                        else
                        {
                            if ((i > 1) && (WorksheetNames[i - 1].IndexOf(WorksheetNames[i]) >= 0))
                            {
                                index++;
                                WorksheetNames[i] += " (" + index.ToString() + ")";
                            }
                            index = 0;
                        }
                    }
                    else break;
                }
            

                for (int i = 1; i <= worksheetCount; i++)
                {
                    xlw.Worksheets[i].Name = WorksheetNames[i];
                }

                xlw.Worksheets.Delete(0);
            }

            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();

            xlt.Open(xlApp, xlw);

            return xlt;
        }



        private void BindData(int reportY, string sqlTime, string sqlLocation,
                              string WorksheetName, string FYHeader, string Region, string State)
        {
            string sql = "";
            string LocationHeader = "";
            string originalState = State;
            if (reportY > 2022)
               {
                if (Region == "National Total")
                {
                    LocationHeader = Region;
                    sql = "SELECT ElementId, CYMonth, SUM(CellValue) " +
                          "FROM $DB$..TMeasure029 " +
                          "WHERE (ElementId in (29019, 29020, 29021, 29022, 29023) or ElementId BETWEEN 29052 AND 29060 or ElementId BETWEEN 29062 AND 29074 or ElementId BETWEEN 29079 AND 29122)" +
                          "AND $Time$ " +
                          "GROUP BY ElementId, CYMonth " +
                          "ORDER BY ElementId, CYMonth ";
                }
                else
                {
                    LocationHeader = Region.Replace("Region", "").Trim() + " Total";
                    Region = "Region:  " + Region.Replace("Region", "").Trim();

                    if (State == "")
                    {
                        sql = "SELECT ElementId, CYMonth, SUM(CellValue) " +
                              "FROM $DB$..TMeasure029 " +
                              "WHERE (ElementId in (29019, 29020, 29021, 29022, 29023) or ElementId BETWEEN 29052 AND 29060 or ElementId BETWEEN 29062 AND 29074 or ElementId BETWEEN 29079 AND 29122 ) " +
                              "AND $Time$ " +
                              "$Location$ " +
                              "GROUP BY ElementId, CYMonth " +
                              "ORDER BY ElementId, CYMonth ";
                    }
                    else
                    {
                        State = "State:  " + State;
                        sql = "SELECT ElementId, CYMonth, SUM(CellValue), AgencyId " +
                              "FROM $DB$..TMeasure029 " +
                              "WHERE (ElementId in (29019, 29020, 29021, 29022, 29023) or ElementId BETWEEN 29052 AND 29060 or ElementId BETWEEN 29062 AND 29074 or ElementId BETWEEN 29079 AND 29122) " +
                              "AND $Time$ " +
                              "$Location$ " +
                              "GROUP BY AgencyId, ElementId, CYMonth " +
                              "ORDER BY AgencyId, ElementId, CYMonth ";

                    }
                }
            }
            else
            {
                if (Region == "National Total")
                {
                    LocationHeader = Region;
                    sql = "SELECT ElementId, CYMonth, SUM(CellValue) " +
                          "FROM $DB$..TMeasure029 " +
                          "WHERE (ElementId in (29019, 29020, 29021, 29022, 29023) or ElementId BETWEEN 29052 AND 29108 )" +
                          "AND $Time$ " +
                          "GROUP BY ElementId, CYMonth " +
                          "ORDER BY ElementId, CYMonth ";
                }
                else
                {
                    LocationHeader = Region.Replace("Region", "").Trim() + " Total";
                    Region = "Region:  " + Region.Replace("Region", "").Trim();

                    if (State == "")
                    {
                        sql = "SELECT ElementId, CYMonth, SUM(CellValue) " +
                              "FROM $DB$..TMeasure029 " +
                              "WHERE (ElementId in (29019, 29020, 29021, 29022, 29023) or ElementId BETWEEN 29052 AND 29108 ) " +
                              "AND $Time$ " +
                              "$Location$ " +
                              "GROUP BY ElementId, CYMonth " +
                              "ORDER BY ElementId, CYMonth ";
                    }
                    else
                    {
                        State = "State:  " + State;
                        sql = "SELECT ElementId, CYMonth, SUM(CellValue), AgencyId " +
                              "FROM $DB$..TMeasure029 " +
                              "WHERE (ElementId in (29019, 29020, 29021, 29022, 29023) or ElementId BETWEEN 29052 AND 29108 ) " +
                              "AND $Time$ " +
                              "$Location$ " +
                              "GROUP BY AgencyId, ElementId, CYMonth " +
                              "ORDER BY AgencyId, ElementId, CYMonth ";

                    }
                }
            }
            sql = sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
            sql = sql.Replace("$Time$", sqlTime);
            sql = sql.Replace("$Location$", sqlLocation);


            DataSet dataSR = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);


            if (dataSR.Tables[0].Rows.Count > 0)
            {
                worksheetCount++;
                WorksheetNames[worksheetCount] = WorksheetName;
                
                
                Worksheet sheet = createOneSheet();

                DataTable dt = dataSR.Tables[0];
                
                sheet.Cells["A2"].Value = Region;
                sheet.Cells["A3"].Value = State;		//State Name
                    
                sheet.Cells["B5"].Value = FYHeader;

                //Location Header
                if (State.Length > 0)
                {
                    string agencySql = "select AgencyId+' '+Name from D2I..TAgency where AgencyId = '" + dt.Rows[0][3]+"'";
                    string agencyid_name = SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, agencySql).ToString();

                    sheet.Cells["B4"].Value = originalState + " - "+agencyid_name;
                    CharacterRun crun = sheet.Cells["B4"].GetCharacters(originalState.Length);
                    crun.Font.Color = Color.SystemColor.Black;
    
                }
                else 
                {
                    sheet.Cells["B4"].Value = LocationHeader;
                }

                if (reportY > 2022)
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        switch (dt.Rows[i][0].ToString())
                        {
                            //-------Fair Hearing Elements-----------------------------------------------------------------
                            case "29019":
                            case "29020":
                            case "29021":
                            case "29022":
                            case "29023":
                                int elementId1 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                int rowIndex1 = elementId1 + 23;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            case "29062":
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C47"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D47"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E47"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F47"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            //-----------Certification Elements---------------------------------------------------------------------------
                            case "29052":
                            case "29053":
                            case "29054":
                                elementId1 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                rowIndex1 = elementId1 - 45;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            case "29063":
                            case "29064":
                            case "29065":
                            case "29066":
                                elementId1 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                rowIndex1 = elementId1 - 53;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            case "29055":
                            case "29056":
                            case "29057":
                                elementId1 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                rowIndex1 = elementId1 - 41;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            case "29067":
                            case "29068":
                            case "29069":
                            case "29070":
                                elementId1 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                rowIndex1 = elementId1 - 50;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            case "29058":
                            case "29059":
                            case "29060":
                                elementId1 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                rowIndex1 = elementId1 - 37;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            case "29071":
                            case "29072":
                            case "29073":
                            case "29074":
                                elementId1 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                rowIndex1 = elementId1 - 47;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;


                            case "29109":
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C28"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D28"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E28"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F28"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            case "29112":
                            case "29113":
                            case "29114":
                            case "29115":
                                elementId1 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                rowIndex1 = elementId1 - 81;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            case "29116":
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C35"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D35"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E35"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F35"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            case "29119":
                            case "29120":
                            case "29121":
                            case "29122":
                                elementId1 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                rowIndex1 = elementId1 - 81;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            //-----------ElementId 79 to 108-------------------------------------------------------------
                            default:
                                int elementId2 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                int rowIndex2 = elementId2 - 31;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex2].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex2].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex2].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex2].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                        }

                    }
                }
                else
                {
                    for (int i = 0; i < dt.Rows.Count; i++)
                    {
                        switch (dt.Rows[i][0].ToString())
                        {
                            //-------Fair Hearing Elements-----------------------------------------------------------------
                            case "29019":
                            case "29020":
                            case "29021":
                            case "29022":
                            case "29023":
                                int elementId1 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                int rowIndex1 = elementId1 + 16;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            case "29062":
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C40"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D40"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E40"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F40"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            //-----------Certification Elements---------------------------------------------------------------------------
                            case "29052":
                            case "29053":
                            case "29054":
                                elementId1 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                rowIndex1 = elementId1 - 45;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            case "29063":
                            case "29064":
                            case "29065":
                            case "29066":
                                elementId1 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                rowIndex1 = elementId1 - 53;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            case "29055":
                            case "29056":
                            case "29057":
                                elementId1 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                rowIndex1 = elementId1 - 41;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            case "29067":
                            case "29068":
                            case "29069":
                            case "29070":
                                elementId1 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                rowIndex1 = elementId1 - 50;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            case "29058":
                            case "29059":
                            case "29060":
                                elementId1 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                rowIndex1 = elementId1 - 37;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            case "29071":
                            case "29072":
                            case "29073":
                            case "29074":
                                elementId1 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                rowIndex1 = elementId1 - 47;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;


                            case "29061":
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C28"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D28"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E28"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F28"].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            case "29075":
                            case "29076":
                            case "29077":
                            case "29078":
                                elementId1 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                rowIndex1 = elementId1 - 44;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex1].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                            //-----------ElementId 79 to 108-------------------------------------------------------------
                            default:
                                int elementId2 = Convert.ToInt32(dt.Rows[i][0].ToString().Substring(2));
                                int rowIndex2 = elementId2 - 38;
                                switch (dt.Rows[i][1].ToString().Substring(4, 2))
                                {
                                    case "12": sheet.Cells["C" + rowIndex2].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "03": sheet.Cells["D" + rowIndex2].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "06": sheet.Cells["E" + rowIndex2].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    case "09": sheet.Cells["F" + rowIndex2].Value = Convert.ToDecimal(dt.Rows[i][2].ToString()); break;
                                    default: break;
                                }
                                break;
                        }

                    }
                }

            }
        }


        private string GetRegionName(DataSet dsRegion, string RegionId)
        {
            string RegionName = "";

            if (dsRegion.Tables[0].Rows.Count > 0)
            {
                for (int i = 0; i < dsRegion.Tables[0].Rows.Count; i++)
                {
                    if (dsRegion.Tables[0].Rows[i][0].ToString() == RegionId)
                    {
                        RegionName = dsRegion.Tables[0].Rows[i][1].ToString();
                        break;
                    }
                }
            }

            return RegionName;
        }

        private string GetRegionShortName(DataSet dsRegion, string RegionId)
        {
            string Name = "";

            if (dsRegion.Tables[0].Rows.Count > 0)
            {
                for (int i = 0; i < dsRegion.Tables[0].Rows.Count; i++)
                {
                    if (dsRegion.Tables[0].Rows[i][0].ToString() == RegionId)
                    {
                        Name = dsRegion.Tables[0].Rows[i][2].ToString();
                        break;
                    }
                }
            }

            return Name;
        }

        private Worksheet createOneSheet()
        {
            xlw.Worksheets.CopySheet(xlw.Worksheets[0],worksheetCount, "Tab"+worksheetCount.ToString());

            //Worksheet sheet = xlApp.Worksheets[worksheetCount];
            //sheet.ShowGridlines = false;

            return xlw.Worksheets[worksheetCount];
        }

        protected override void GetTimeList()
        {

        }

        protected override void GetLocationList()
        {


        }
    }
}