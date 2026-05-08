/*
 * NdbSF6
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSF6.cs 2     6/04/13 4:08p Jshi $
 */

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
    /// <summary>
    /// Summary description for NdbSC1.
    /// </summary>
    public class NdbSF6 : NdbReport
    {
        StringBuilder sql;
        public NdbSF6()
        {
        }
        public void Getsql()
        {
            sql = new StringBuilder(@"
 			SELECT NN.ElementId, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PCM$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PCM$) THEN MM.CellValue ELSE NULL END)) END, 			
     CASE WHEN SUM(CASE WHEN (MM.TimeId = $PCM$) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.TimeId = $PCM$) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PM$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PM$) THEN MM.CellValue ELSE NULL END)) END, 			
     CASE WHEN SUM(CASE WHEN (MM.TimeId = $PM$) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.TimeId = $PM$) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $CM$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $CM$) THEN MM.CellValue ELSE NULL END)) END, 			
     CASE WHEN SUM(CASE WHEN (MM.TimeId = $CM$) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.TimeId = $CM$) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
			FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId
			");
        }

        public override SAExcelApplication GenerateWorkBook()
        {
            Lookup lookup = new Lookup();
            //CR 2198 added
            SAWorksheet sheet1; // = xlApp.Worksheets[1];

            if (this.TimeArray[3] == 7 || this.TimeArray[3] == 8)
            {
                xlw.Open(System.Web.HttpContext.Current.Request.MapPath("template/SF6b.xlsx"));
                xlw.set_DataSource("location", 65000, lookup.GetName(Int32.Parse(this.LocationList)));
                xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));

                
                //NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30006", TimeList, LocationIn);
                //CR 2198 updated following 1 line with more lines of code
                //NdbQuery ndbQuery = new NdbQuery(DataBaseName, "30706", TimeList, LocationIn);
                NdbQuery ndbQuery;
                if (ReportName.Trim() == "SF6KDADMIN")
                    ndbQuery = new NdbQuery("PRELOAD", "30706", TimeList, LocationIn);
                else
                    ndbQuery = new NdbQuery(DataBaseName, "30706", TimeList, LocationIn);

                //
                Getsql();
                if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
                    (NdbUser.ShowAnalysisToCurrentMonth()))
                {
                    sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + sql);
                }
                else
                    sql = new StringBuilder(ndbQuery.Sql + sql);

                //sql.Replace("$ELEMENTLIST$","30006");
                sql.Replace("$ELEMENTLIST$", "30706");
                //
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());
                DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                xlw.set_DataSource("data", 65000, ds);
                xlw.set_DataSource("reportTime", 65000, new DateTime(this.TimeArray[0] / 100, this.TimeArray[0] % 100, 1).ToString("MMM yyyy"));

                xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

                xlApp = xlw.Process("out.xlsx", SAProcessMethod.saProcessOpenForScripting, 0);
                //System.Runtime.InteropServices.Marshal.ReleaseComObject(xlw);

                //CR 2198 updated
                //SAWorksheet sheet1 = xlApp.Worksheets[1];
                sheet1 = xlApp.Worksheets[1];

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }
                        sheet1.Cells[7 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }

                // ROW 8
                NdbQuery ndbQuery2 = new NdbQuery(DataBaseName, "30702", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery2.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "30702");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                        sheet1.Cells[8 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }

                //ROW 11
                NdbQuery ndbQuery3 = new NdbQuery(DataBaseName, "5737", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery3.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "5737");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }
                        sheet1.Cells[11 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }
                //ROW 12
                NdbQuery ndbQuery4 = new NdbQuery(DataBaseName, "5705", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery4.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "5705");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }
                        sheet1.Cells[12 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }
                //ROW 13
                NdbQuery ndbQuery5 = new NdbQuery(DataBaseName, "5710", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery5.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "5710");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }
                        sheet1.Cells[13 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }
                //ROW 14
                NdbQuery ndbQuery6 = new NdbQuery(DataBaseName, "59027", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery6.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "59027");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                        sheet1.Cells[14 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }

                // ROW 17 AND ROW 18 HAS BEEN ADDED TO ADD 4704 AND 60016 ELEMENT IDS (CER 1336)
                //ROW 17
                NdbQuery ndbQuery23 = new NdbQuery(DataBaseName, "4704", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery23.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "4704");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }
                        sheet1.Cells[17 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }

                //ROW 18
                NdbQuery ndbQuery24 = new NdbQuery(DataBaseName, "60016", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery24.Sql + sql);
                sql.Replace("$ELEMENTLIST$", "60016");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }

                        sheet1.Cells[18 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }




                // Original Rows where row number has changed to rowno+4
                //ROW 21
                NdbQuery ndbQuery7 = new NdbQuery(DataBaseName, "48755", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery7.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "48755");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }
                        sheet1.Cells[21 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }

                //ROW 22
                NdbQuery ndbQuery8 = new NdbQuery(DataBaseName, "48707", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery8.Sql + sql);
                sql.Replace("$ELEMENTLIST$", "48707");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                        sheet1.Cells[22 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }

                //ROW 25
                NdbQuery ndbQuery9 = new NdbQuery(DataBaseName, "8703", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery9.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "8703");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }
                        sheet1.Cells[25 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }

                //ROW 26
                NdbQuery ndbQuery10 = new NdbQuery(DataBaseName, "8701", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery10.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "8701");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                        sheet1.Cells[26 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }
                //ROW 27
                NdbQuery ndbQuery11 = new NdbQuery(DataBaseName, "8702", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery11.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "8702");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                        sheet1.Cells[27 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }

                //ROW 30
                NdbQuery ndbQuery12 = new NdbQuery(DataBaseName, "16003", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery12.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "16003");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }
                        sheet1.Cells[30 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }
                //ROW 31
                NdbQuery ndbQuery13 = new NdbQuery(DataBaseName, "16702", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery13.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "16702");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }
                        sheet1.Cells[31 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }


                //ROW 34
                NdbQuery ndbQuery14 = new NdbQuery(DataBaseName, "59117", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery14.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "59117");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }
                        sheet1.Cells[34 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }
                //ROW 35
                NdbQuery ndbQuery15 = new NdbQuery(DataBaseName, "59118", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery15.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "59118");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }
                        sheet1.Cells[35 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }

                //ROW 36
                NdbQuery ndbQuery16 = new NdbQuery(DataBaseName, "50161", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery16.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "50161");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }
                        sheet1.Cells[36 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }

                //CR 2198 added for SF6 Admin reports
                if (this.ReportName == "SF6KDADMIN")
                    ProcessFootnotes(sheet1);
            }
            else
            {
                xlw.Open(System.Web.HttpContext.Current.Request.MapPath("template/SF6a.xlsx"));
                xlw.set_DataSource("location", 65000, lookup.GetName(Int32.Parse(this.LocationList)));
                xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));

                
                //NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30006", TimeList, LocationIn);
                //CR 2198 updated following 1 line with more lines of code
                //NdbQuery ndbQuery = new NdbQuery(DataBaseName, "30706", TimeList, LocationIn);

                NdbQuery ndbQuery;
                if (ReportName.Trim() == "SF6KDADMIN")
                    ndbQuery = new NdbQuery("PRELOAD", "30706", TimeList, LocationIn);
                else
                    ndbQuery = new NdbQuery(DataBaseName, "30706", TimeList, LocationIn);
                //
                Getsql();
                if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) &&
                    (NdbUser.ShowAnalysisToCurrentMonth()))
                {
                    sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + sql);
                }
                else
                    sql = new StringBuilder(ndbQuery.Sql + sql);

                //sql.Replace("$ELEMENTLIST$","30006");
                sql.Replace("$ELEMENTLIST$", "30706");
                //
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());
                DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                xlw.set_DataSource("data", 65000, ds);
                xlw.set_DataSource("reportTime", 65000, new DateTime(this.TimeArray[0] / 100, this.TimeArray[0] % 100, 1).ToString("MMM yyyy"));

                xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

                xlApp = xlw.Process("out.xlsx", SAProcessMethod.saProcessOpenForScripting, 0);
                //System.Runtime.InteropServices.Marshal.ReleaseComObject(xlw);

                //CR 2198 updated
                //SAWorksheet sheet1 = xlApp.Worksheets[1];
                sheet1 = xlApp.Worksheets[1];

                //CR 2396
                if (this.TimeArray[0] == 201901 || this.TimeArray[0] == 201902)
                {
                    xlApp.Worksheets[1].Cells[6, 1].Value = xlApp.Worksheets[1].Cells[6, 1].Value + @" 1/";
                    xlApp.Worksheets[1].Cells[45, 1].Value = xlApp.Worksheets[1].Cells[45, 1].Value.ToString().Replace("$ExtraNote$", @"1. *** Please Note:  Due to the partial Federal government shutdown, most of the February 2019 SNAP benefits were issued early in the month of January 2019.  This was done to ensure SNAP recipients would receive their February 2019 benefits in a timely manner.  As a result, January 2019's benefits will show a significant increase over the previous month and previous year same month.  In addition, February 2019 benefits and participation will show significantly less than January 2019 and February 2018. 
");
                }
                else
                {
                    xlApp.Worksheets[1].Cells[45, 1].Value = xlApp.Worksheets[1].Cells[45, 1].Value.ToString().Replace("$ExtraNote$", "");
                }


                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }

                        sheet1.Cells[7 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }


                // ROW 8
                NdbQuery ndbQuery1 = new NdbQuery(DataBaseName, "30702", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery1.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "30702");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                        sheet1.Cells[8 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }

                //ROW 11
                NdbQuery ndbQuery2 = new NdbQuery(DataBaseName, "1713", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery2.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "1713");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }

                        sheet1.Cells[11 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }
                //ROW 12
                NdbQuery ndbQuery3 = new NdbQuery(DataBaseName, "1765", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery3.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "1765");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }

                        sheet1.Cells[12 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }

                }
                //ROW 13
                NdbQuery ndbQuery4 = new NdbQuery(DataBaseName, "59003", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery4.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "59003");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                        sheet1.Cells[13 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }


                //ROW 14
                NdbQuery ndbQuery5 = new NdbQuery(DataBaseName, "1044", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery5.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "1044");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }

                        sheet1.Cells[14 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }

                //ROW 17
                NdbQuery ndbQuery6 = new NdbQuery(DataBaseName, "1743", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery6.Sql + sql);
                sql.Replace("$ELEMENTLIST$", "1743");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }

                        sheet1.Cells[17 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }

                //ROW 18
                NdbQuery ndbQuery7 = new NdbQuery(DataBaseName, "1766", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery7.Sql + sql);
                sql.Replace("$ELEMENTLIST$", "1766");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }

                        sheet1.Cells[18 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }
                //ROW 19
                NdbQuery ndbQuery8 = new NdbQuery(DataBaseName, "59001", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery8.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "59001");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                        sheet1.Cells[19 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }


                //ROW 22
                NdbQuery ndbQuery9 = new NdbQuery(DataBaseName, "5737", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery9.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "5737");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }

                        sheet1.Cells[22 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }
                //ROW 23
                NdbQuery ndbQuery10 = new NdbQuery(DataBaseName, "5705", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery10.Sql + sql);
                sql.Replace("$ELEMENTLIST$", "5705");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }

                        sheet1.Cells[23 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }
                //ROW 24
                NdbQuery ndbQuery11 = new NdbQuery(DataBaseName, "5710", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery11.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "5710");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }

                        sheet1.Cells[24 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }
                //ROW 25
                NdbQuery ndbQuery12 = new NdbQuery(DataBaseName, "59027", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery12.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "59027");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                        sheet1.Cells[25 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }

                //ROW 28
                NdbQuery ndbQuery13 = new NdbQuery(DataBaseName, "48755", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery13.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "48755");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }

                        sheet1.Cells[28 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }

                //ROW 29
                NdbQuery ndbQuery14 = new NdbQuery(DataBaseName, "48707", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery14.Sql + sql);
                sql.Replace("$ELEMENTLIST$", "48707");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                        sheet1.Cells[29 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }

                //ROW 32
                NdbQuery ndbQuery15 = new NdbQuery(DataBaseName, "8703", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery15.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "8703");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }

                        sheet1.Cells[32 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }

                //ROW 33
                NdbQuery ndbQuery16 = new NdbQuery(DataBaseName, "8701", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery16.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "8701");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                        sheet1.Cells[33 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }
                //ROW 34
                NdbQuery ndbQuery17 = new NdbQuery(DataBaseName, "8702", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery17.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "8702");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                        sheet1.Cells[34 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }


                //ROW 37
                NdbQuery ndbQuery18 = new NdbQuery(DataBaseName, "16003", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery18.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "16003");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }

                        sheet1.Cells[37 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }
                //ROW 38
                NdbQuery ndbQuery19 = new NdbQuery(DataBaseName, "16702", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery19.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "16702");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }

                        sheet1.Cells[38 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }

                //ROW 41
                NdbQuery ndbQuery20 = new NdbQuery(DataBaseName, "59117", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery20.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "59117");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }

                        sheet1.Cells[41 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }
                //ROW 42
                NdbQuery ndbQuery21 = new NdbQuery(DataBaseName, "59118", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery21.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "59118");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }

                        sheet1.Cells[42 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }

                //ROW 43
                NdbQuery ndbQuery22 = new NdbQuery(DataBaseName, "50161", TimeList, LocationIn);
                Getsql();
                sql = new StringBuilder(ndbQuery22.Sql + sql);

                sql.Replace("$ELEMENTLIST$", "50161");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
                sql.Replace("$PM$", this.TimeArray[1].ToString());
                sql.Replace("$PCM$", this.TimeArray[2].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
                        if (colIndex % 2 == 0)
                        {
                            ;
                        }
                        else
                        {

                            if (ColValue == "--")
                            {
                                ;
                            }
                            else
                            {
                                decimal newcol = Convert.ToDecimal(ColValue);
                                newcol = newcol / 1000;
                                ColValue = newcol.ToString();
                            }
                        }

                        sheet1.Cells[43 + rowIndex, 1 + colIndex].Value = RemoveEstimationMark(ColValue);
                    }
                }

                //CR 2198 added for SF6 Admin reports
                if (this.ReportName == "SF6KDADMIN")
                    ProcessFootnotes(sheet1);

                ////CR 2198 added for SF6 Admin reports
                //if (this.ReportName == "SF6KDADMIN")
                //{
                //    //remove datetime 
                //    sheet1.Cells[1, 6].Value = "";
                //    sheet1.Cells[2, 6].Value = "";

                //    //replace database name, from PRELOAD to PUBLIC, on report title
                //    sheet1.Cells[1, 1].Value = sheet1.Cells[1, 1].Value.ToString().Replace("$DATABASENAME$", "PUBLIC");

                //    //update footnotes
                //    string dateCurrent, datePreviousMonth, dateLastYear, snapChange, wicChange, snapOverUnder, wicOverUnder;
                //    string snapAmountCurrent, snapAmountLastYear, wicAmountCurrent, wicAmountLastYear;
                //    string snapFootNote, wicFootNote;

                //    //generate report footnote
                //    string snapAmountDifference, wicAmountDifference;

                //    string selectedDate = this.TimeIn.Substring(0, 6);

                //    dateCurrent = GetShowDate(selectedDate, 6);

                //    datePreviousMonth = GetPreviousDate(selectedDate, "M", 6);

                //    dateLastYear = GetPreviousDate(selectedDate, "Y", 6);

                //    snapAmountCurrent = Math.Round(Convert.ToDouble(sheet1.Cells[7, 6].Value.ToString()) / 1.0, 5).ToString();

                //    snapAmountLastYear = Math.Round(Convert.ToDouble(sheet1.Cells[7, 2].Value.ToString()) / 1.0, 5).ToString();

                //    wicAmountCurrent = Math.Round(Convert.ToDouble(sheet1.Cells[28, 6].Value.ToString()) / 1.0, 5).ToString();

                //    wicAmountLastYear = Math.Round(Convert.ToDouble(sheet1.Cells[28, 2].Value.ToString()) / 1.0, 5).ToString();

                //    snapChange = double.Parse(snapAmountCurrent) > double.Parse(snapAmountLastYear) ? "increase" : "decrease";

                //    wicChange = double.Parse(wicAmountCurrent) > double.Parse(wicAmountLastYear) ? "increase" : "decrease";

                //    snapAmountDifference = Math.Round(Math.Abs(double.Parse(snapAmountCurrent) - double.Parse(snapAmountLastYear)), 5).ToString("###,##0.00000");

                //    wicAmountDifference = Math.Round(Math.Abs(double.Parse(wicAmountCurrent) - double.Parse(wicAmountLastYear)), 5).ToString("###,##0.00000");

                //    snapOverUnder = Math.Round(double.Parse(snapAmountCurrent) / 100.0, 5) * 100 >= double.Parse(snapAmountCurrent) ? "under " : "over ";

                //    wicOverUnder = Math.Round(double.Parse(wicAmountCurrent) / 100, 5) * 100 >= double.Parse(wicAmountCurrent) ? "under " : "over ";

                //    snapFootNote = dateCurrent + " participation was " + GetAmountLevel(snapAmountCurrent) + " in persons, a " + snapChange + " of " + GetAmountLevel(snapAmountDifference) + " persons from " + dateLastYear + ".";

                //    wicFootNote = dateCurrent + " participation was " + GetAmountLevel(wicAmountCurrent) + " in persons, a " + wicChange + " of " + GetAmountLevel(wicAmountDifference) + " persons from " + dateLastYear + ".";

                //    sheet1.Cells[45, 1].Value = "SNAP: " + snapFootNote + "\r\n" + "WIC: " + wicFootNote;

                //    sheet1.Cells[1, 1].Value = "Nutrition Assistance Programs Report";

                //    sheet1.Cells[2, 1].Value = GetShowDate(selectedDate, 6);
                //}
            }

            //System.Runtime.InteropServices.Marshal.ReleaseComObject(xlw);
            SetFooter();
            return xlApp;

        }

        protected override void GetTimeList()
        {
            string[] timeIn = this.TimeIn.Split(new Char[] { ',' });
            int cm = Convert.ToInt32(timeIn[0]);
            int pm = lookup.GetCYMonth(cm, -1);
            int pfym = lookup.GetCYMonth(cm, -12);
            int cmm = (cm % 100);

            this.TimeList = cm.ToString() + "," + pm.ToString() + "," + pfym.ToString();
            this.TimeArray = new int[4] { cm, pm, pfym, cmm };

        }

        protected override void GetLocationList()
        {
            string[] locationIn = this.LocationIn.Split(new Char[] { ',' });
            this.LocationList = locationIn[0].ToString();
        }

        //CR 2198 for SF6 Admin report footnote
        protected virtual void ProcessFootnotes(SAWorksheet sheet1)
        {
            //remove datetime 
            sheet1.Cells[1, 6].Value = "";
            sheet1.Cells[2, 6].Value = "";

            //replace database name, from PRELOAD to PUBLIC, on report title
            sheet1.Cells[1, 1].Value = sheet1.Cells[1, 1].Value.ToString().Replace("$DATABASENAME$", "PUBLIC");

            //update footnotes
            string dateCurrent, datePreviousMonth, dateLastYear, snapChange, wicChange, snapOverUnder, wicOverUnder;
            string snapAmountCurrent, snapAmountLastYear, wicAmountCurrent, wicAmountLastYear;
            string snapFootNote, wicFootNote;

            //generate report footnote
            string snapAmountDifference, wicAmountDifference;

            string selectedDate = this.TimeIn.Substring(0, 6);

            sheet1.Cells[1, 1].Value = "Nutrition Assistance Programs Report";

            sheet1.Cells[2, 1].Value = GetShowDate(selectedDate, 6);

            dateCurrent = GetShowDate(selectedDate, 6);

            datePreviousMonth = GetPreviousDate(selectedDate, "M", 6);

            dateLastYear = GetPreviousDate(selectedDate, "Y", 6);

            snapAmountCurrent = Math.Round(Convert.ToDouble(sheet1.Cells[7, 6].Value.ToString()) / 1.0, 5).ToString();

            snapAmountLastYear = Math.Round(Convert.ToDouble(sheet1.Cells[7, 2].Value.ToString()) / 1.0, 5).ToString();

            if (sheet1.Cells[2, 1].Value.ToString().ToUpper().Contains("JULY") || sheet1.Cells[2, 1].Value.ToString().ToUpper().Contains("AUGUST"))
            {
                wicAmountCurrent = Math.Round(Convert.ToDouble(sheet1.Cells[21, 6].Value.ToString()) / 1.0, 5).ToString();

                wicAmountLastYear = Math.Round(Convert.ToDouble(sheet1.Cells[21, 2].Value.ToString()) / 1.0, 5).ToString();
            }
            else
            {
                wicAmountCurrent = Math.Round(Convert.ToDouble(sheet1.Cells[28, 6].Value.ToString()) / 1.0, 5).ToString();

                wicAmountLastYear = Math.Round(Convert.ToDouble(sheet1.Cells[28, 2].Value.ToString()) / 1.0, 5).ToString();
            }

            snapChange = double.Parse(snapAmountCurrent) > double.Parse(snapAmountLastYear) ? "increase" : "decrease";

            wicChange = double.Parse(wicAmountCurrent) > double.Parse(wicAmountLastYear) ? "increase" : "decrease";

            snapAmountDifference = Math.Round(Math.Abs(double.Parse(snapAmountCurrent) - double.Parse(snapAmountLastYear)), 5).ToString("###,##0.00000");

            wicAmountDifference = Math.Round(Math.Abs(double.Parse(wicAmountCurrent) - double.Parse(wicAmountLastYear)), 5).ToString("###,##0.00000");

            snapOverUnder = Math.Round(double.Parse(snapAmountCurrent) / 100.0, 5) * 100 >= double.Parse(snapAmountCurrent) ? "under " : "over ";

            wicOverUnder = Math.Round(double.Parse(wicAmountCurrent) / 100, 5) * 100 >= double.Parse(wicAmountCurrent) ? "under " : "over ";

            snapFootNote = dateCurrent + " participation was " + GetAmountLevel(snapAmountCurrent) + " in persons, a " + snapChange + " of " + GetAmountLevel(snapAmountDifference) + " persons from " + dateLastYear + ".";

            wicFootNote = dateCurrent + " participation was " + GetAmountLevel(wicAmountCurrent) + " in persons, a " + wicChange + " of " + GetAmountLevel(wicAmountDifference) + " persons from " + dateLastYear + ".";

            if (sheet1.Cells[2, 1].Value.ToString().ToUpper().Contains("JULY") || sheet1.Cells[2, 1].Value.ToString().ToUpper().Contains("AUGUST"))
                sheet1.Cells[38, 1].Value = "SNAP: " + snapFootNote + "\r\n" + "WIC: " + wicFootNote;
            else
                sheet1.Cells[45, 1].Value = "SNAP: " + snapFootNote + "\r\n" + "WIC: " + wicFootNote;

            //sheet1.Cells[1, 1].Value = "Nutrition Assistance Programs Report";

            //sheet1.Cells[2, 1].Value = GetShowDate(selectedDate, 6);

        }

        //CR 2198, removing estimation mark from report
        protected virtual string RemoveEstimationMark(string ColValue)
        {
            string retval = "";

            if ((this.ReportName == "SF6KDADMIN") && ((ColValue == "a") || (ColValue == "b")))
                ColValue = "";
            else
                retval = ColValue;

            return retval;
        }

        //CR 2198, if input is a 6 chars string for year and month and then output is a January 2016 style show date string.
        //If monthStyle is 3, output will be Jan 2016.
        protected virtual string GetShowDate(string dateValue, int monthStyle)
        {
            string retval = dateValue.Substring(0, 6);

            if ((monthStyle != 3) && (monthStyle != 6))
                monthStyle = 6;

            if (monthStyle == 3)
                retval = System.Globalization.CultureInfo.CurrentCulture.DateTimeFormat.GetMonthName(int.Parse(dateValue.Substring(4, 2))).Substring(0, 3) + " " + dateValue.Substring(0, 4);
            else
                retval = System.Globalization.CultureInfo.CurrentCulture.DateTimeFormat.GetMonthName(int.Parse(dateValue.Substring(4, 2))) + " " + dateValue.Substring(0, 4);

            return retval;
        }

        //CR 2198, get a string represents last month/year date values 
        //monthOrYear indicates that to get last month value or last year, same month value
        //style is same as it is on GetShowDate method
        protected virtual string GetPreviousDate(string dateValue, string monthOrYear, int style)
        {
            string retval;
            DateTime dt = new DateTime(int.Parse(dateValue.Substring(0, 4)), int.Parse(dateValue.Substring(4, 2)), 1);

            if (monthOrYear == "M")
                dt = dt.AddMonths(-1);
            else
                dt = dt.AddYears(-1);

            retval = GetShowDate(dt.Year.ToString() + dt.Month.ToString("0#") + "01", style);

            return retval;
        }

        //CR 2198 added To determine level of amount, under or over
        protected virtual string GetAmountLevel(string amount)
        {
            string retval = "", amountUnit = "", level = "";
            double dAmount = double.Parse(amount), roundAmount = 0.0, oriAmount = dAmount;

            if (dAmount > 1000.00000)
            {
                amountUnit = " million";
                dAmount = dAmount / 1000.00000;
            }
            else
                amountUnit = " thousand";

            if (amountUnit.Trim() == "thousand")
                roundAmount = Math.Round(dAmount, 0);
            else
                roundAmount = Math.Round(dAmount, 1);

            if (roundAmount * 1000 > dAmount * 1000)
                level = "under ";
            else
                level = "over ";

            retval = level + ((amountUnit.Trim() == "million") ? roundAmount.ToString("###,##0.0") + amountUnit : roundAmount.ToString("###,##0") + amountUnit);

            return retval;
        }
    }
}
