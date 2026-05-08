/*
 * NdbSC1
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSF2Auto.cs 2     6/04/13 3:47p Jshi $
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
	public class NdbSF2Auto : NdbReport 
	{
		StringBuilder sql;

		public NdbSF2Auto() 
		{
		}
		
		public void Getsql()
		{
			sql = new StringBuilder(	
				@"SELECT NN.ElementId, 
	
  CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PCM$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PCM$) THEN MM.CellValue ELSE NULL END)) END, 
         CASE WHEN SUM(CASE WHEN (MM.TimeId = $PCM$) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	     WHEN SUM(CASE WHEN (MM.TimeId = $PCM$) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PM$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PM$) THEN MM.CellValue ELSE NULL END)) END, 			
         CASE WHEN SUM(CASE WHEN (MM.TimeId = $PM$) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	     WHEN SUM(CASE WHEN (MM.TimeId = $PM$) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $CM$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $CM$) THEN MM.CellValue ELSE NULL END)) END, 			
         CASE WHEN SUM(CASE WHEN (MM.TimeId = $CM$) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	     WHEN SUM(CASE WHEN (MM.TimeId = $CM$) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END  
--,CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PFY$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
--ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $PFY$) THEN MM.CellValue ELSE NULL END)) END, 			
         --CASE WHEN SUM(CASE WHEN (MM.TimeId = $PFY$) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	     --WHEN SUM(CASE WHEN (MM.TimeId = $PFY$) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END
			FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId");
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			Lookup lookup = new Lookup();
			xlw.Open(System.Web.HttpContext.Current.Request.MapPath("template/SF2_Auto.xlsx"));
			xlw.set_DataSource("location", 65000, lookup.GetName(Int32.Parse(this.LocationList)));
			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			
			//NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30006", TimeList, LocationIn);
			NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30706", TimeList, LocationIn);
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
			sql.Replace("$ELEMENTLIST$","30706");
			//
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			xlw.set_DataSource("data", 65000, ds);
			xlw.set_DataSource("reportTime", 65000, new DateTime(this.TimeArray[0]/100, this.TimeArray[0]%100, 1).ToString("MMM yyyy"));
			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));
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
			NdbQuery ndbQuery51 = new NdbQuery(DataBaseName,"59004", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery51.Sql + sql);

			sql.Replace("$ELEMENTLIST$","59004");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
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
			//NdbQuery ndbQuery50 = new NdbQuery(DataBaseName,"30011", TimeList, LocationIn);
			NdbQuery ndbQuery52 = new NdbQuery(DataBaseName,"30708", TimeList, LocationIn);
			//
			Getsql();
			sql = new StringBuilder(ndbQuery52.Sql + sql);

			//sql.Replace("$ELEMENTLIST$","30011");
			sql.Replace("$ELEMENTLIST$","30708");
			//
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[9+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 10
			NdbQuery ndbQuery1 = new NdbQuery(DataBaseName,"60023", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery1.Sql + sql);

			sql.Replace("$ELEMENTLIST$","60023");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[10+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			
			//ROW 11,12
			NdbQuery ndbQuery2 = new NdbQuery(DataBaseName,"30702,30703", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery2.Sql + sql);

			sql.Replace("$ELEMENTLIST$","30702,30703");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[11+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 13 (Administrative Cost ($))

            NdbQuery ndbQuery3 = new NdbQuery(DataBaseName, "27560", TimeList, LocationIn);
            Getsql();
            sql = new StringBuilder(ndbQuery3.Sql + sql);

            sql.Replace("$ELEMENTLIST$", "27560");
            sql.Replace("$CM$", this.TimeArray[0].ToString());
            sql.Replace("$PM$", this.TimeArray[1].ToString());
            sql.Replace("$PFY$", this.TimeArray[2].ToString());
            sql.Replace("$PCM$", this.TimeArray[3].ToString());

            ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

            for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
            {
                for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                {
                    string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                    sheet1.Cells[13 + rowIndex, 1 + colIndex].Value = ColValue;
                }
            }

            //Row 14 
            //add "Nutrition Education ($) 1a/" in Row 14  

            ndbQuery3 = new NdbQuery(DataBaseName, "113521", TimeList, LocationIn);
            Getsql();
            sql = new StringBuilder(ndbQuery3.Sql + sql);

            sql.Replace("$ELEMENTLIST$", "113521");
            sql.Replace("$CM$", this.TimeArray[0].ToString());
            sql.Replace("$PM$", this.TimeArray[1].ToString());
            sql.Replace("$PFY$", this.TimeArray[2].ToString());
            sql.Replace("$PCM$", this.TimeArray[3].ToString());

            ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

            for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
            {
                for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                {
                    string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                    sheet1.Cells[14 + rowIndex, 1 + colIndex].Value = ColValue;
                }
            }

            //Original rows 14, 15 become Rows 15,16 respectively (Other Costs ($) and Total SNAP Cost ($)).

            ndbQuery3 = new NdbQuery(DataBaseName, "55002,60002", TimeList, LocationIn);
            Getsql();
            sql = new StringBuilder(ndbQuery3.Sql + sql);

            sql.Replace("$ELEMENTLIST$", "55002,60002");
            sql.Replace("$CM$", this.TimeArray[0].ToString());
            sql.Replace("$PM$", this.TimeArray[1].ToString());
            sql.Replace("$PFY$", this.TimeArray[2].ToString());
            sql.Replace("$PCM$", this.TimeArray[3].ToString());

            ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

            for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
            {
                for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                {
                    string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                    sheet1.Cells[15 + rowIndex, 1 + colIndex].Value = ColValue;
                }
            }


            //ROWs 18,19 become Rows 19,20(Average Daily Lunches and Number of Outlets Participating). 
			NdbQuery ndbQuery4 = new NdbQuery(DataBaseName,"1015,1715", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery4.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1015,1715");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[19+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 20 becomes Row 21(Children Participating). 
			NdbQuery ndbQuery5 = new NdbQuery(DataBaseName,"1713", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery5.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1713");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[21+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 21 becomes Row 22 (Total Lunches Served).
			NdbQuery ndbQuery6 = new NdbQuery(DataBaseName,"1014", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery6.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1014");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[22+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 22,23 become Rows 23,24(Average Daily Lunches and Lunches Served Reduced Price). 
			NdbQuery ndbQuery7 = new NdbQuery(DataBaseName,"1012,1013", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery7.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1012,1013");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[23+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 24 become Row 25(Lunches Served Paid)
			NdbQuery ndbQuery8 = new NdbQuery(DataBaseName,"1011,59029,59030", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery8.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1011,59029,59030");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[25+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 27 become Row 28 (Total After School Snacks Served)
			NdbQuery ndbQuery9 = new NdbQuery(DataBaseName,"1044,1723,60004", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery9.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1044,1723,60004");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[28+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 30 become Row 31 (Total NSLP Cost ($))
			NdbQuery ndbQuery10 = new NdbQuery(DataBaseName,"1726", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery10.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1726");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[31+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 33,34,35 become Row 34,35,36(Average Daily Breakfasts,Number of Outlets Participating,Children Participating). 
			NdbQuery ndbQuery11 = new NdbQuery(DataBaseName,"1075,1739,1743", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery11.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1075,1739,1743");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[34+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 36 become Row 37(Total Breakfasts Served). 
			NdbQuery ndbQuery12 = new NdbQuery(DataBaseName,"1074", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery12.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1074");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[37+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 37,38 become 38,39(Breakfasts Served Free,Breakfasts Served Reduced Price). 
			NdbQuery ndbQuery13 = new NdbQuery(DataBaseName,"1072,1073", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery13.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1072,1073");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[38+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 39,40,41,42 become Rows 40,41,42.43 (Breakfasts Served Paid,Percent Free (%),Percent Reduced (%),Total SBP Cost ($)).
			NdbQuery ndbQuery14 = new NdbQuery(DataBaseName,"1071,59025,59026,60005", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery14.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1071,59025,59026,60005");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[40+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
            //ROW 45 become Row 46 (Total 1/2 Pints Served). 
			NdbQuery ndbQuery15 = new NdbQuery(DataBaseName,"1703", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery15.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1703");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[46+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 46,47,48 become Rows 47,48,49 (1/2 Pints Served Free,1/2 Pints Served Paid,Total SMP Cost ($)). 
			NdbQuery ndbQuery16 = new NdbQuery(DataBaseName,"1701,1702,1704", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery16.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1701,1702,1704");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[47+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 51 becomes Row 52 (Average Daily Attendance).
			NdbQuery ndbQuery17 = new NdbQuery(DataBaseName,"5713", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery17.Sql + sql);

			sql.Replace("$ELEMENTLIST$","5713");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[52+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 52 becomes Row 53(Total Meals Served). 
			NdbQuery ndbQuery18 = new NdbQuery(DataBaseName,"5711", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery18.Sql + sql);

			sql.Replace("$ELEMENTLIST$","5711");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[53+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 53,54 become Rows 54,55(Child Care Centers Meals,Day Care Homes Meals). 
			NdbQuery ndbQuery19 = new NdbQuery(DataBaseName,"5705,5737", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery19.Sql + sql);

			sql.Replace("$ELEMENTLIST$","5705,5737");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[54+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 55,56,57 become Rows 56,57,58(Adult Care Meals,Percent Free (%),Percent Reduced (%)). 
			NdbQuery ndbQuery20 = new NdbQuery(DataBaseName,"5710,59027,59028", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery20.Sql + sql);

			sql.Replace("$ELEMENTLIST$","5710,59027,59028");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[56+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 58,59 become Rows 59,60(Cash Reimbursement ($),Food & Cash-In-Lieu ($)). 
			NdbQuery ndbQuery21 = new NdbQuery(DataBaseName,"5712,60010", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery21.Sql + sql);

			sql.Replace("$ELEMENTLIST$","5712,60010");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[59+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 60,61 become Rows 61,62 (Administrative Cost ($),Total CACFP Cost ($)). 
			NdbQuery ndbQuery22 = new NdbQuery(DataBaseName,"3702,60012", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery22.Sql + sql);

			sql.Replace("$ELEMENTLIST$","3702,60012");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[61+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 64,65,66,67 becomes Rows 65,66,67,68(Number of Sponsors,Number of Sites,Avg. Daily Attendance (July),Meals Served Total). 
			NdbQuery ndbQuery23 = new NdbQuery(DataBaseName,"4067,4073,4085,4704", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery23.Sql + sql);

			sql.Replace("$ELEMENTLIST$","4067,4073,4085,4704");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[65+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 68,69,70 become Rows 69,70,71(Meals Served Self-Prepared,Meals Served Other,Total Commodity Cost ($)). 
			NdbQuery ndbQuery24 = new NdbQuery(DataBaseName,"4029,4030,60015", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery24.Sql + sql);

			sql.Replace("$ELEMENTLIST$","4029,4030,60015");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[69+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 71 becomes Row 72 (Cash Reimbursement ($)). 
			NdbQuery ndbQuery25 = new NdbQuery(DataBaseName,"4902", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery25.Sql + sql);

			sql.Replace("$ELEMENTLIST$","4902");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[72+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 72,73 becomes Rows 73,74 (Administrative Cost ($),Total SFSP Cost ($)). 
			NdbQuery ndbQuery26 = new NdbQuery(DataBaseName,"3701,60016", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery26.Sql + sql);

			sql.Replace("$ELEMENTLIST$","3701,60016");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[73+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 76 becomes Row 77(State Admin. Expenses ($)). 
			NdbQuery ndbQuery27 = new NdbQuery(DataBaseName,"3629", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery27.Sql + sql);

			sql.Replace("$ELEMENTLIST$","3629");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[77+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
            //ROWs 77,78 become Rows 78,79(Nutrition Education & Training ($),Miscellaneous ($)). 
			NdbQuery ndbQuery28 = new NdbQuery(DataBaseName,"34042,59086", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery28.Sql + sql);

			sql.Replace("$ELEMENTLIST$","34042,59086");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[78+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 81 becomes Row 82(Total Participation). 
			NdbQuery ndbQuery29 = new NdbQuery(DataBaseName,"48755", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery29.Sql + sql);

			sql.Replace("$ELEMENTLIST$","48755");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[82+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 82,83,84 become Rows 83,84,85 (Women,Infants,Children). 
			NdbQuery ndbQuery30 = new NdbQuery(DataBaseName,"48752,48753,48754", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery30.Sql + sql);

			sql.Replace("$ELEMENTLIST$","48752,48753,48754");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[83+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 85,86,87 becomes Row 86,87,88(Food Cost ($),Administrative Cost ($),Total WIC Cost ($)). 
			NdbQuery ndbQuery31 = new NdbQuery(DataBaseName,"48026,48549,48711", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery31.Sql + sql);

			sql.Replace("$ELEMENTLIST$","48026,48549,48711");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[86+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 88 becomes Row 89 (Avg. Food Cost/Person ($)). 
			NdbQuery ndbQuery32 = new NdbQuery(DataBaseName,"48707", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery32.Sql + sql);

			sql.Replace("$ELEMENTLIST$","48707");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[89+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 91,92 become Rows 92,93 (Total Participation (Avg),Food Cost ($)). 
			NdbQuery ndbQuery33 = new NdbQuery(DataBaseName,"8703,8705", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery33.Sql + sql);

			sql.Replace("$ELEMENTLIST$","8703,8705");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[92+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 93 becomes Row 94(Administrative Cost ($)). 
			NdbQuery ndbQuery34 = new NdbQuery(DataBaseName,"10021", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery34.Sql + sql);

			sql.Replace("$ELEMENTLIST$","10021");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[94+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 94 - CSFP / Other Cost ($) becomes Row 95. 
			NdbQuery ndbQuery35 = new NdbQuery(DataBaseName,"55006", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery35.Sql + sql);

			sql.Replace("$ELEMENTLIST$","55006");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[95+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 95 - Total CSFP Cost ($) becomes Row 96. 
			NdbQuery ndbQuery36 = new NdbQuery(DataBaseName,"8706", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery36.Sql + sql);

			sql.Replace("$ELEMENTLIST$","8706");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[96+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 98 - FDPIR becomes Row 99. 
			NdbQuery ndbQuery37 = new NdbQuery(DataBaseName,"16003,16702,17542,18021,55005,60008", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery37.Sql + sql);

			sql.Replace("$ELEMENTLIST$","16003,16702,17542,18021,55005,60008");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[99+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 106 - NSIP / Total Meals Served become Row 107. 
			NdbQuery ndbQuery38 = new NdbQuery(DataBaseName,"60019", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery37.Sql + sql);

			sql.Replace("$ELEMENTLIST$","60019");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[107+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 107 - NSIP / Food / Total NPE Cost (R) becomes Row 108. 
			NdbQuery ndbQuery39 = new NdbQuery(DataBaseName,"60009,0", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery39.Sql + sql);

			sql.Replace("$ELEMENTLIST$","60009,0");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[108+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 111 - TEFAP / Total Pounds Distributed becomes Row 112. 
			NdbQuery ndbQuery40 = new NdbQuery(DataBaseName,"50167", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery40.Sql + sql);

			sql.Replace("$ELEMENTLIST$","50167");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[112+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 112 - TEFAP / Food Cost ($) becomes Row 113 . 
			NdbQuery ndbQuery41 = new NdbQuery(DataBaseName,"50161", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery41.Sql + sql);

			sql.Replace("$ELEMENTLIST$","50161");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[113+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 113,114 becomes Row 114,115(Administrative Cost ($),Total TEFAP Cost ($)). 
			NdbQuery ndbQuery42 = new NdbQuery(DataBaseName,"41544,50733", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery42.Sql + sql);

			sql.Replace("$ELEMENTLIST$","41544,50733");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[114+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 117 becomes Row 118(Summer Camps 12/ ($)). 
			NdbQuery ndbQuery43 = new NdbQuery(DataBaseName,"50728", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery43.Sql + sql);

			sql.Replace("$ELEMENTLIST$","50728");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[118+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 118,119,120,121 becomes 119,120,121,122 (Charitable Institutions 12/ ($),Disaster Feeding ($),Soup Kitchens 13/ ($),Food Banks ($)). 
			NdbQuery ndbQuery44 = new NdbQuery(DataBaseName,"50727,50729,50731,50732", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery44.Sql + sql);

			sql.Replace("$ELEMENTLIST$","50727,50729,50731,50732");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[119+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 122 becomes Row 123 (Other ($)). 
			NdbQuery ndbQuery45 = new NdbQuery(DataBaseName,"50730", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery45.Sql + sql);

			sql.Replace("$ELEMENTLIST$","50730");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[123+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 125,126 become Row 126,127(Entitlement Foods ($),Bonus Foods ($)). 
			NdbQuery ndbQuery46 = new NdbQuery(DataBaseName,"59117,59118", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery46.Sql + sql);

			sql.Replace("$ELEMENTLIST$","59117,59118");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[126+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 129 becomes Row 130(Food Program Admin. ($)). 
			NdbQuery ndbQuery47 = new NdbQuery(DataBaseName,"55001", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery47.Sql + sql);

			sql.Replace("$ELEMENTLIST$","55001");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[130+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 130, 131 become Row 131,132 (Puerto Rico Grant 14/ ($),CNMI FS Grant 14/ ($)).
			NdbQuery ndbQuery48 = new NdbQuery(DataBaseName,"51004,51005", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery48.Sql + sql);

			sql.Replace("$ELEMENTLIST$","51004,51005");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[131+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 132 becomes row 133 (American Samoa FS Grant 14/ ($)). 
			NdbQuery ndbQuery49 = new NdbQuery(DataBaseName,"51003", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery49.Sql + sql);

			sql.Replace("$ELEMENTLIST$","51003");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[133+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 133 becomes Row 134 (CNMI CN Grant 14/ ($)). 
			NdbQuery ndbQuery50 = new NdbQuery(DataBaseName,"51007", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery50.Sql + sql);

			sql.Replace("$ELEMENTLIST$","51007");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[134+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 134 becomes Row 135(American Samoa CN Grant 14/ ($)). 
			NdbQuery ndbQuery53 = new NdbQuery(DataBaseName,"51006", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery53.Sql + sql);

			sql.Replace("$ELEMENTLIST$","51006");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[135+rowIndex, 1+colIndex].Value = ColValue;
				}
			}


            //ROW 137 becomes Row 138 (Grand Total ($)). 
			NdbQuery ndbQuery54 = new NdbQuery(DataBaseName,"60022", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery54.Sql + sql);

			sql.Replace("$ELEMENTLIST$","60022");
			sql.Replace("$CM$", this.TimeArray[0].ToString());
			sql.Replace("$PM$", this.TimeArray[1].ToString());
			sql.Replace("$PFY$", this.TimeArray[2].ToString());
			sql.Replace("$PCM$", this.TimeArray[3].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[138+rowIndex, 1+colIndex].Value = ColValue;
				}
			}


			
			
			//System.Runtime.InteropServices.Marshal.ReleaseComObject(xlw);
			SetFooter();
			return xlApp;
	
		}

		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			//StringBuilder timeList = new StringBuilder();
			//return timeIn[0];
			int cm = Convert.ToInt32(timeIn[0]);
			int pm = lookup.GetCYMonth(cm, -1);
			int pfy = lookup.GetFiscalYear(cm) - 1;
			int pfym = lookup.GetCYMonth(cm, -12);
			this.TimeList = cm.ToString() + "," + pm.ToString() + "," + pfy.ToString() + "," + pfym.ToString();
			this.TimeArray = new int[4] {cm, pm, pfy, pfym};
		}

		protected override void GetLocationList() 
		{
			//this.LocationList = "0";
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}

	}
}
