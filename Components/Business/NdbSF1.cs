/*
 * NdbSF1
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSF1.cs 2     6/04/13 3:39p Jshi $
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
	public class NdbSF1 : NdbReport 
	{
		StringBuilder sql;
		public NdbSF1() 
		{
		}
		public void Getsql()
		{
			sql = new StringBuilder(@"SELECT NN.ElementId, 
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
						
			if(this.TimeArray[3] == 7 || this.TimeArray[3] == 8)
			{
				xlw.Open(System.Web.HttpContext.Current.Request.MapPath("template/SF1b.xlsx"));
				xlw.set_DataSource("location", 65000, lookup.GetName(Int32.Parse(this.LocationList)));
				xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
				xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));
                
                //NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30006", TimeList, LocationIn);
                //NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30706", TimeList, LocationIn); //CR 2507
                NdbQuery ndbQuery = new NdbQuery(DataBaseName, "30757", TimeList, LocationIn);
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
				//sql.Replace("$ELEMENTLIST$","30706"); //CR 2507
                sql.Replace("$ELEMENTLIST$", "30757");
                //
                sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$",this.TimeArray[2].ToString());
				DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				xlw.set_DataSource("data", 65000, ds);
				xlw.set_DataSource("reportTime", 65000, new DateTime(this.TimeArray[0]/100, this.TimeArray[0]%100, 1).ToString("MMM yyyy"));

				xlApp = xlw.Process("out.xlsx", SAProcessMethod.saProcessOpenForScripting, 0);
				//System.Runtime.InteropServices.Marshal.ReleaseComObject(xlw);
				SAWorksheet sheet1 = xlApp.Worksheets[1];
				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[7+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
		
				// ROW 8
				//sql.Replace("30006","30011");
				//sql.Replace("30706","30708"); CR 2507
                sql.Replace("30757", "30758");
                //
                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[8+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
               
				//ROW 9
				//NdbQuery ndbQuery1 = new NdbQuery(DataBaseName,"60023", TimeList, LocationIn); CR 2507
                NdbQuery ndbQuery1 = new NdbQuery(DataBaseName, "60055", TimeList, LocationIn);
                Getsql();
				sql = new StringBuilder(ndbQuery1.Sql + sql);

				//sql.Replace("$ELEMENTLIST$","60023"); CR 2507
                sql.Replace("$ELEMENTLIST$", "60055");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[9+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				
				//ROW 10,11
				//NdbQuery ndbQuery2 = new NdbQuery(DataBaseName,"30702,60002", TimeList, LocationIn); CR 2507
                NdbQuery ndbQuery2 = new NdbQuery(DataBaseName, "30759,60056", TimeList, LocationIn);
                Getsql();
				sql = new StringBuilder(ndbQuery2.Sql + sql);

				//sql.Replace("$ELEMENTLIST$","30702,60002"); CR 2507
                sql.Replace("$ELEMENTLIST$", "30759,60056");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[10+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 14
				NdbQuery ndbQuery3 = new NdbQuery(DataBaseName,"5711", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery3.Sql + sql);

				sql.Replace("$ELEMENTLIST$","5711");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[14+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 15,16
				NdbQuery ndbQuery4 = new NdbQuery(DataBaseName,"5705,5737", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery4.Sql + sql);

				sql.Replace("$ELEMENTLIST$","5705,5737");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[15+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 17,18,19,20
				NdbQuery ndbQuery5 = new NdbQuery(DataBaseName,"5710,59027,59028,60012", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery5.Sql + sql);

				sql.Replace("$ELEMENTLIST$","5710,59027,59028,60012");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[17+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 23,24
				NdbQuery ndbQuery6 = new NdbQuery(DataBaseName,"4704,60016", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery6.Sql + sql);

				sql.Replace("$ELEMENTLIST$","4704,60016");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[23+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 27
				NdbQuery ndbQuery7 = new NdbQuery(DataBaseName,"48755", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery7.Sql + sql);

				sql.Replace("$ELEMENTLIST$","48755");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[27+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 28,29,30
				NdbQuery ndbQuery8 = new NdbQuery(DataBaseName,"48026,48707,48711", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery8.Sql + sql);

				sql.Replace("$ELEMENTLIST$","48026,48707,48711");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[28+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 33,34
				NdbQuery ndbQuery9 = new NdbQuery(DataBaseName,"8703,8705", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery9.Sql + sql);

				sql.Replace("$ELEMENTLIST$","8703,8705");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[33+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 37,38
				NdbQuery ndbQuery10 = new NdbQuery(DataBaseName,"16003,16702", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery10.Sql + sql);

				sql.Replace("$ELEMENTLIST$","16003,16702");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[37+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 41,42
				NdbQuery ndbQuery11 = new NdbQuery(DataBaseName,"59117,59118", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery11.Sql + sql);

				sql.Replace("$ELEMENTLIST$","59117,59118");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[41+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 43
				NdbQuery ndbQuery12 = new NdbQuery(DataBaseName,"50161", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery12.Sql + sql);

				sql.Replace("$ELEMENTLIST$","50161");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[43+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

			}
			else
			{
				xlw.Open(System.Web.HttpContext.Current.Request.MapPath("template/SF1a.xlsx"));
				xlw.set_DataSource("location", 65000, lookup.GetName(Int32.Parse(this.LocationList)));
				xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
				xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));


                //NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30006", TimeList, LocationIn);
                //NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30706", TimeList, LocationIn); CR 2507
                NdbQuery ndbQuery = new NdbQuery(DataBaseName, "30757", TimeList, LocationIn);
                Getsql();
				if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
					(NdbUser.ShowAnalysisToCurrentMonth()))
				{
					sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + sql);
				}
				else
					sql = new StringBuilder(ndbQuery.Sql + sql);

				//sql.Replace("$ELEMENTLIST$","30006");
				//sql.Replace("$ELEMENTLIST$","30706"); CR 2507
                sql.Replace("$ELEMENTLIST$", "30757");
                //
                sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$",this.TimeArray[2].ToString());
				DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				xlw.set_DataSource("data", 65000, ds);
				xlw.set_DataSource("reportTime", 65000, new DateTime(this.TimeArray[0]/100, this.TimeArray[0]%100, 1).ToString("MMM yyyy"));

				xlApp = xlw.Process("out.xlsx", SAProcessMethod.saProcessOpenForScripting, 0);
				//System.Runtime.InteropServices.Marshal.ReleaseComObject(xlw);
				SAWorksheet sheet1 = xlApp.Worksheets[1];

                //CR 2396
                if (this.TimeArray[0] == 201901 || this.TimeArray[0] == 201902)
                {
                    xlApp.Worksheets[1].Cells[57, 1].Value = xlApp.Worksheets[1].Cells[57, 1].Value.ToString().Replace("$ExtraNote$", @"*** Please Note:  Due to the partial Federal government shutdown, most of the February 2019 SNAP benefits were issued early in the month of January 2019.  This was done to ensure SNAP recipients would receive their February 2019 benefits in a timely manner.  As a result, January 2019's benefits will show a significant increase over the previous month and previous year same month.  In addition, February 2019 benefits and participation will show significantly less than January 2019 and February 2018.");
                }
                else
                {
                    xlApp.Worksheets[1].Cells[57, 1].Value = xlApp.Worksheets[1].Cells[57, 1].Value.ToString().Replace("$ExtraNote$", "");
                }

                for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[7+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
		
				// ROW 8
				//sql.Replace("30006","30011");
				//sql.Replace("30706","30708"); CR 2507
                sql.Replace("30757", "30758");
                //
                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[8+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 9
				//NdbQuery ndbQuery1 = new NdbQuery(DataBaseName,"60023", TimeList, LocationIn); CR 2507
                NdbQuery ndbQuery1 = new NdbQuery(DataBaseName, "60055", TimeList, LocationIn);
                Getsql();
				sql = new StringBuilder(ndbQuery1.Sql + sql);

				//sql.Replace("$ELEMENTLIST$","60023"); CR 2507
                sql.Replace("$ELEMENTLIST$", "60055");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[9+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				
				//ROW 10,11
				//NdbQuery ndbQuery2 = new NdbQuery(DataBaseName,"30702,60002", TimeList, LocationIn); CR 2507
                NdbQuery ndbQuery2 = new NdbQuery(DataBaseName, "30759,60056", TimeList, LocationIn);
                Getsql();
				sql = new StringBuilder(ndbQuery2.Sql + sql);

				//sql.Replace("$ELEMENTLIST$","30702,60002"); CR2507
                sql.Replace("$ELEMENTLIST$", "30759,60056");
                sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[10+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 14
				NdbQuery ndbQuery3 = new NdbQuery(DataBaseName,"1713", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery3.Sql + sql);

				sql.Replace("$ELEMENTLIST$","1713");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[14+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 15,16
				NdbQuery ndbQuery4 = new NdbQuery(DataBaseName,"1710,1711", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery4.Sql + sql);

				sql.Replace("$ELEMENTLIST$","1710,1711");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[15+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 17
				NdbQuery ndbQuery5 = new NdbQuery(DataBaseName,"1014", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery5.Sql + sql);

				sql.Replace("$ELEMENTLIST$","1014");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[17+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 18,19
				NdbQuery ndbQuery6 = new NdbQuery(DataBaseName,"59029,59030", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery6.Sql + sql);

				sql.Replace("$ELEMENTLIST$","59029,59030");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[18+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 20
				NdbQuery ndbQuery7 = new NdbQuery(DataBaseName,"1726", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery7.Sql + sql);

				sql.Replace("$ELEMENTLIST$","1726");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[20+rowIndex, 1+colIndex].Value = ColValue;
					}
				}


				//ROW 23
				NdbQuery ndbQuery8 = new NdbQuery(DataBaseName,"1743", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery8.Sql + sql);

				sql.Replace("$ELEMENTLIST$","1743");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[23+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 24,25,26,27
				NdbQuery ndbQuery9 = new NdbQuery(DataBaseName,"1074,59025,59026,60005", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery9.Sql + sql);

				sql.Replace("$ELEMENTLIST$","1074,59025,59026,60005");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[24+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 30
				NdbQuery ndbQuery10 = new NdbQuery(DataBaseName,"5711", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery10.Sql + sql);

				sql.Replace("$ELEMENTLIST$","5711");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[30+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 31,32
				NdbQuery ndbQuery11 = new NdbQuery(DataBaseName,"5705,5737", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery11.Sql + sql);

				sql.Replace("$ELEMENTLIST$","5705,5737");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[31+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 33,34,35,36
				NdbQuery ndbQuery12 = new NdbQuery(DataBaseName,"5710,59027,59028,60012", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery12.Sql + sql);

				sql.Replace("$ELEMENTLIST$","5710,59027,59028,60012");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[33+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 39
				NdbQuery ndbQuery13 = new NdbQuery(DataBaseName,"48755", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery13.Sql + sql);

				sql.Replace("$ELEMENTLIST$","48755");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[39+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 40,41,42
				NdbQuery ndbQuery14 = new NdbQuery(DataBaseName,"48026,48707,48711", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery14.Sql + sql);

				sql.Replace("$ELEMENTLIST$","48026,48707,48711");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[40+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 45,46
				NdbQuery ndbQuery15 = new NdbQuery(DataBaseName,"8703,8705", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery15.Sql + sql);

				sql.Replace("$ELEMENTLIST$","8703,8705");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[45+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 49,50
				NdbQuery ndbQuery16 = new NdbQuery(DataBaseName,"16003,16702", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery16.Sql + sql);

				sql.Replace("$ELEMENTLIST$","16003,16702");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[49+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 53,54
				NdbQuery ndbQuery17 = new NdbQuery(DataBaseName,"59117,59118", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery17.Sql + sql);

				sql.Replace("$ELEMENTLIST$","59117,59118");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[53+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 55
				NdbQuery ndbQuery18 = new NdbQuery(DataBaseName,"50161", TimeList, LocationIn);
				Getsql();
				sql = new StringBuilder(ndbQuery18.Sql + sql);

				sql.Replace("$ELEMENTLIST$","50161");
				sql.Replace("$CM$", this.TimeArray[0].ToString());
				sql.Replace("$PM$", this.TimeArray[1].ToString());
				sql.Replace("$PCM$", this.TimeArray[2].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[55+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

			}
            //System.Runtime.InteropServices.Marshal.ReleaseComObject(xlw);

            

            SetFooter();
            for (int i = 1; i < 60; i++)
                for (int j = 2; j <= 7; j++)
                {

                    if (xlApp.Worksheets[1].Cells[i, j].Formula.Equals(""))
                        try
                        {
                            xlApp.Worksheets[1].Cells[i, j].Value = Convert.ToDouble(xlApp.Worksheets[1].Cells[i, j].Value.ToString());
                        }
                        catch
                        {
                            xlApp.Worksheets[1].Cells[i, j].Value = xlApp.Worksheets[1].Cells[i, j].Value.ToString();
                        }

                }
			return xlApp;
				
		}

		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			int cm = Convert.ToInt32(timeIn[0]);
			int pm = lookup.GetCYMonth(cm, -1);
			int pfym = lookup.GetCYMonth(cm, -12);
			int cmm = (cm % 100);
			
			this.TimeList = cm.ToString() + "," + pm.ToString() + "," + pfym.ToString();
			this.TimeArray = new int[4] {cm, pm, pfym, cmm};

			
		}

		protected override void GetLocationList() 
		{
			//this.LocationList = "0";
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}
	}
}
