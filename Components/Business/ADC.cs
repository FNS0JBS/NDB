/*
 * ADC
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/ADC.cs 2     6/04/13 4:57p Jshi $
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
	/// Summary description for ADC
	/// </summary>
	public class NdbADC : NdbReport 
	{
		StringBuilder sql;

		new public int FiscalYear;
		public string reportLocationName;
		public string reportTime;
		

		public NdbADC() 
		{
		}

		public void Getsql()
		{
			//Script added for solution of CER 1180 Row 78 (Miscellaneous) Element 59086 
			sql = new StringBuilder(@"

	            Update @MeasureTime
             SET Cellvalue = 0 
		     From @MeasureTime 
		     Where elementid  = 59086 and (LocationId <> '0' or stateid  <> '0' 
			   or regionid <> '0' )


 			SELECT NN.ElementId,
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $FY5$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $FY5$) THEN MM.CellValue ELSE NULL END)) END,  
               CASE WHEN SUM(CASE WHEN (MM.TimeId = $FY5$) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
               WHEN SUM(CASE WHEN (MM.TimeId = $FY5$) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END,
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $FY4$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $FY4$) THEN MM.CellValue ELSE NULL END)) END,                     
               CASE WHEN SUM(CASE WHEN (MM.TimeId = $FY4$) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	           WHEN SUM(CASE WHEN (MM.TimeId = $FY4$) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $FY3$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $FY3$) THEN MM.CellValue ELSE NULL END)) END,                     
               CASE WHEN SUM(CASE WHEN (MM.TimeId = $FY3$) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	           WHEN SUM(CASE WHEN (MM.TimeId = $FY3$) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $FY2$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $FY2$) THEN MM.CellValue ELSE NULL END)) END,                     
               CASE WHEN SUM(CASE WHEN (MM.TimeId = $FY2$) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	           WHEN SUM(CASE WHEN (MM.TimeId = $FY2$) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $FY1$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $FY1$) THEN MM.CellValue ELSE NULL END)) END,                     
               CASE WHEN SUM(CASE WHEN (MM.TimeId = $FY1$) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	           WHEN SUM(CASE WHEN (MM.TimeId = $FY1$) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $FY$) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.TimeId = $FY$) THEN MM.CellValue ELSE NULL END)) END, 					
               CASE WHEN SUM(CASE WHEN (MM.TimeId = $FY$) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	           WHEN SUM(CASE WHEN (MM.TimeId = $FY$) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END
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
			xlw.Open(System.Web.HttpContext.Current.Request.MapPath("template/SF3A.xlsx"));
			xlw.set_DataSource("location", 65000, lookup.GetName(Int32.Parse(this.LocationList)));
			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			
			//NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30006", TimeList, LocationIn);
			//NdbQuery ndbQuery = new NdbQuery("Preload","30706", TimeList, LocationIn); CR 2507
            NdbQuery ndbQuery = new NdbQuery("Preload", "30757", TimeList, LocationIn);
            //
            Getsql();
			sql = new StringBuilder(ndbQuery.Sql + sql);

            //sql.Replace("$ELEMENTLIST$","30006");
            //sql.Replace("$ELEMENTLIST$","30706"); CR 2507
            sql.Replace("$ELEMENTLIST$", "30757");
            //
            sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			xlw.set_DataSource("data", 65000, ds);
			xlw.set_DataSource("reportTime", 1, "FY " + this.TimeArray[0]);
			xlw.set_DataSource("reportTime1", 1, "FY " + this.TimeArray[1]); 
			xlw.set_DataSource("reportTime2", 1, "FY " + this.TimeArray[2]); 
			xlw.set_DataSource("reportTime3", 1, "FY " + this.TimeArray[3]); 
			xlw.set_DataSource("reportTime4", 1, "FY " + this.TimeArray[4]); 
			xlw.set_DataSource("reportTime5", 1, "FY " + this.TimeArray[5]); 

			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);
			SAWorksheet sheet1 = xlApp.Worksheets[1];
			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[7+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 8 (% Participants of Population)
			NdbQuery ndbQuery51 = new NdbQuery("Preload","59004", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery51.Sql + sql);

			sql.Replace("$ELEMENTLIST$","59004");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[8+rowIndex, 1+colIndex].Value = ColValue;
				}
			}


            //ROW 9 (Households Participating (Avg))
            //NdbQuery ndbQuery50 = new NdbQuery(DataBaseName,"30011", TimeList, LocationIn);
            //NdbQuery ndbQuery50 = new NdbQuery("Preload","30708", TimeList, LocationIn); CR 2507
            NdbQuery ndbQuery50 = new NdbQuery("Preload", "30758", TimeList, LocationIn);
            //
            Getsql();
			sql = new StringBuilder(ndbQuery50.Sql + sql);

            //sql.Replace("$ELEMENTLIST$","30011");
            //sql.Replace("$ELEMENTLIST$","30708"); CR 2507
            sql.Replace("$ELEMENTLIST$", "30758");
            //
            sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[9+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
            //ROW 10 (Value of Benefits ($))
            //NdbQuery ndbQuery1 = new NdbQuery("Preload","60023", TimeList, LocationIn); CR 2507
            NdbQuery ndbQuery1 = new NdbQuery("Preload", "60055", TimeList, LocationIn);
            Getsql();
			sql = new StringBuilder(ndbQuery1.Sql + sql);

            //sql.Replace("$ELEMENTLIST$","60023");CR 2507
            sql.Replace("$ELEMENTLIST$", "60055");
            sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[10+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 11,12 (Avg. Benefit/Person/Month ($) and Avg. Benefit/Household/Month ($))
            //NdbQuery ndbQuery2 = new NdbQuery("Preload","30702,30703", TimeList, LocationIn); CR 2507
            NdbQuery ndbQuery2 = new NdbQuery("Preload", "30759,30760", TimeList, LocationIn);
            Getsql();
			sql = new StringBuilder(ndbQuery2.Sql + sql);

            //sql.Replace("$ELEMENTLIST$","30702,30703"); CR 2507
            sql.Replace("$ELEMENTLIST$", "30759,30760");
            sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[11+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 13(Administrative Cost ($))
            
			NdbQuery ndbQuery3 = new NdbQuery("Preload","27560", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery3.Sql + sql);

			sql.Replace("$ELEMENTLIST$","27560");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[13+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //Row 14(Nutrition Education ($))
            ndbQuery3 = new NdbQuery("Preload", "113521", TimeList, LocationIn);
            Getsql();
            sql = new StringBuilder(ndbQuery3.Sql + sql);

            sql.Replace("$ELEMENTLIST$", "113521");
            sql.Replace("$FY$", this.TimeArray[0].ToString());
            sql.Replace("$FY1$", this.TimeArray[1].ToString());
            sql.Replace("$FY2$", this.TimeArray[2].ToString());
            sql.Replace("$FY3$", this.TimeArray[3].ToString());
            sql.Replace("$FY4$", this.TimeArray[4].ToString());
            sql.Replace("$FY5$", this.TimeArray[5].ToString());

            ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

            for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
            {
                for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                {
                    string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                    sheet1.Cells[14 + rowIndex, 1 + colIndex].Value = ColValue;
                }
            }

            //Row 15(Other Costs ($))

            ndbQuery3 = new NdbQuery("Preload", "55002", TimeList, LocationIn);
            Getsql();
            sql = new StringBuilder(ndbQuery3.Sql + sql);

            sql.Replace("$ELEMENTLIST$", "55002");
            sql.Replace("$FY$", this.TimeArray[0].ToString());
            sql.Replace("$FY1$", this.TimeArray[1].ToString());
            sql.Replace("$FY2$", this.TimeArray[2].ToString());
            sql.Replace("$FY3$", this.TimeArray[3].ToString());
            sql.Replace("$FY4$", this.TimeArray[4].ToString());
            sql.Replace("$FY5$", this.TimeArray[5].ToString());

            ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

            for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
            {
                for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                {
                    string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                    sheet1.Cells[15 + rowIndex, 1 + colIndex].Value = ColValue;
                }
            }


            //Row 17 (Total SNAP Cost ($))
			//ndbQuery3 = new NdbQuery("Preload","60002", TimeList, LocationIn); CR 2507
            ndbQuery3 = new NdbQuery("Preload", "60056", TimeList, LocationIn);
            Getsql();
			sql = new StringBuilder(ndbQuery3.Sql + sql);

			//sql.Replace("$ELEMENTLIST$","60002"); CR 2507
            sql.Replace("$ELEMENTLIST$", "60056");
            sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[17+rowIndex, 1+colIndex].Value = ColValue;
				}
			}


            //ROW 19,20 becomes Rows 20,21 (Average Daily Lunches and Number of Outlets Participating)
			NdbQuery ndbQuery4 = new NdbQuery("Preload","1015,1715", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery4.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1015,1715");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[20+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 21 becomes Row 22 (Children Participating)
			NdbQuery ndbQuery5 = new NdbQuery("Preload","1713", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery5.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1713");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[22+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 22 becomes Row 23 (Total Lunches Served)
			NdbQuery ndbQuery6 = new NdbQuery("Preload","1014", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery6.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1014");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[23+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 23 becomes Row 24 (Lunches Served Free)
			NdbQuery ndbQuery7 = new NdbQuery("Preload","1012,1013", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery7.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1012,1013");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[24+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 25 becomes Row 26 (Lunches Served Reduced Price)
			NdbQuery ndbQuery8 = new NdbQuery("Preload","1011,59029,59030", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery8.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1011,59029,59030");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[26+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 29 becomes Row 30 (
			NdbQuery ndbQuery9 = new NdbQuery("Preload","1044,1723,60004", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery9.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1044,1723,60004");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[30+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 32 becomes Row 33
			NdbQuery ndbQuery10 = new NdbQuery("Preload","1726", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery10.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1726");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[33+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 35,36,37 becomes Row 36,37,38
			NdbQuery ndbQuery11 = new NdbQuery("Preload","1075,1739,1743", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery11.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1075,1739,1743");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[36+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 38 becomes Row 39
			NdbQuery ndbQuery12 = new NdbQuery("Preload","1074", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery12.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1074");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[39+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 39,40 becomes Row 40, 41
			NdbQuery ndbQuery13 = new NdbQuery("Preload","1072,1073", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery13.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1072,1073");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[40+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 41 becomes Row 42
			NdbQuery ndbQuery14 = new NdbQuery("Preload","1071,59025,59026", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery14.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1071,59025,59026");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[42+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //Row 45 becomes Row 46
			ndbQuery14 = new NdbQuery("Preload","60005", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery14.Sql + sql);

			sql.Replace("$ELEMENTLIST$","60005");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[46+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 48 becomes Row 49
			NdbQuery ndbQuery15 = new NdbQuery("Preload","1703", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery15.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1703");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[49+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 49,50,51 becomes Row 50
			NdbQuery ndbQuery16 = new NdbQuery("Preload","1701,1702,1704", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery16.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1701,1702,1704");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[50+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 56 becomes Row 57
			NdbQuery ndbQuery17 = new NdbQuery("Preload","5713", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery17.Sql + sql);

			sql.Replace("$ELEMENTLIST$","5713");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[57+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 57 becomes Row 58
			NdbQuery ndbQuery18 = new NdbQuery("Preload","5711", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery18.Sql + sql);

			sql.Replace("$ELEMENTLIST$","5711");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[58+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 58,59 become Row 59,60
			NdbQuery ndbQuery19 = new NdbQuery("Preload","5705,5737", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery19.Sql + sql);

			sql.Replace("$ELEMENTLIST$","5705,5737");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[59+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 60,61,62 becomes Row 61,62,63
			NdbQuery ndbQuery20 = new NdbQuery("Preload","5710,59027,59028", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery20.Sql + sql);

			sql.Replace("$ELEMENTLIST$","5710,59027,59028");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[61+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 64,65 becomes Row 65,66
			NdbQuery ndbQuery21 = new NdbQuery("Preload","5712,60010", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery21.Sql + sql);

			sql.Replace("$ELEMENTLIST$","5712,60010");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[65+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 66,67 becomes Row 67,68
			NdbQuery ndbQuery22 = new NdbQuery("Preload","3702,60012", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery22.Sql + sql);

			sql.Replace("$ELEMENTLIST$","3702,60012");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[67+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 70,71,72,73 becomes Row 71,72,73,74
			NdbQuery ndbQuery23 = new NdbQuery("Preload","4067,4073,4085,4704", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery23.Sql + sql);

			sql.Replace("$ELEMENTLIST$","4067,4073,4085,4704");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[71+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 74,75,76 becomes Row 75,76,77
			NdbQuery ndbQuery24 = new NdbQuery("Preload","4029,4030,60015", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery24.Sql + sql);

			sql.Replace("$ELEMENTLIST$","4029,4030,60015");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[75+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 77 becomes Row 78
			NdbQuery ndbQuery25 = new NdbQuery("Preload","4902", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery25.Sql + sql);

			sql.Replace("$ELEMENTLIST$","4902");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[78+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 78,79 becomes Row 79,80
			NdbQuery ndbQuery26 = new NdbQuery("Preload","3701,60016", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery26.Sql + sql);

			sql.Replace("$ELEMENTLIST$","3701,60016");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[79+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 82 becomes Row 83
			NdbQuery ndbQuery27 = new NdbQuery("Preload","3629", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery27.Sql + sql);

			sql.Replace("$ELEMENTLIST$","3629");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[83+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 77,78
			/*
			 * 07/14/2006
			 * Per Steve Isaacson's instruction for CER 1276, use ElementId 55003
			 * for Row 78 (Other Child Nutrition Costs, Miscellaneous ($)) 
			 * instead of ElementId 59086.
			 */

            //Row 83 becomes Row 84
			//NdbQuery ndbQuery28 = new NdbQuery(DataBaseName,"34042,59086", TimeList, LocationIn);
			NdbQuery ndbQuery28 = new NdbQuery("Preload","34042,55003", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery28.Sql + sql);

			//sql.Replace("$ELEMENTLIST$","34042,59086");
			sql.Replace("$ELEMENTLIST$","34042,55003");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[84+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 87 becomes Row 88
			NdbQuery ndbQuery29 = new NdbQuery("Preload","48755", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery29.Sql + sql);

			sql.Replace("$ELEMENTLIST$","48755");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[88+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 88,89,90 becomes Row 89,90,91
			NdbQuery ndbQuery30 = new NdbQuery("Preload","48752,48753,48754", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery30.Sql + sql);

			sql.Replace("$ELEMENTLIST$","48752,48753,48754");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[89+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 91 becomes Row 92
			NdbQuery ndbQuery31 = new NdbQuery("Preload","48026,48549,48711", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery31.Sql + sql);

			sql.Replace("$ELEMENTLIST$","48026,48549,48711");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[92+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 94 becomes Row 95
			NdbQuery ndbQuery32 = new NdbQuery("Preload","48707", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery32.Sql + sql);

			sql.Replace("$ELEMENTLIST$","48707");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[95+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 97,98 becomes Row 98,99
			NdbQuery ndbQuery33 = new NdbQuery("Preload","8703,8705", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery33.Sql + sql);

			sql.Replace("$ELEMENTLIST$","8703,8705");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[98+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 99,100 Added 55006 now. becomes Row 100,101
			NdbQuery ndbQuery34 = new NdbQuery("Preload","10021,55006", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery34.Sql + sql);

			sql.Replace("$ELEMENTLIST$","10021,55006");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[100+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			
			//ROW 101 becomes Row 102
			NdbQuery ndbQuery35 = new NdbQuery("Preload","8706", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery35.Sql + sql);

			sql.Replace("$ELEMENTLIST$","8706");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[102+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//$ Element Id 18021 added  9/08/06 8:10a RSharma $
			//ROW 104 becomes Row 105
			NdbQuery ndbQuery36 = new NdbQuery("Preload","16003,16702,17542,18021,55005,60008", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery36.Sql + sql);

			sql.Replace("$ELEMENTLIST$","16003,16702,17542,18021,55005,60008");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[105+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 112 becomes Row 113
			NdbQuery ndbQuery37 = new NdbQuery("Preload","60019", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery37.Sql + sql);

			sql.Replace("$ELEMENTLIST$","60019");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[113+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 113 becomes Row 114
			NdbQuery ndbQuery38 = new NdbQuery("Preload","60009,0", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery38.Sql + sql);

			sql.Replace("$ELEMENTLIST$","60009,0");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[114+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 117 becomes Row 118
			NdbQuery ndbQuery39 = new NdbQuery("Preload","50167", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery39.Sql + sql);

			sql.Replace("$ELEMENTLIST$","50167");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[118+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 118 becomes Row 119
			NdbQuery ndbQuery40 = new NdbQuery("Preload","50161", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery40.Sql + sql);

			sql.Replace("$ELEMENTLIST$","50161");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[119+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 119,120 becomes Row 120,121
			NdbQuery ndbQuery41 = new NdbQuery("Preload","41544,50733", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery41.Sql + sql);

			sql.Replace("$ELEMENTLIST$","41544,50733");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[120+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 123 becomes Row 124
			NdbQuery ndbQuery42 = new NdbQuery("Preload","50728", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery42.Sql + sql);

			sql.Replace("$ELEMENTLIST$","50728");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[124+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 124,125,126,127 becomes Row 125,126,127,128
			NdbQuery ndbQuery43 = new NdbQuery("Preload","50727", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery43.Sql + sql);

			sql.Replace("$ELEMENTLIST$","50727");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[125+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
            
			ndbQuery43 = new NdbQuery("Preload","50729,50731,50732", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery43.Sql + sql);

			sql.Replace("$ELEMENTLIST$","50729,50731,50732");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[126+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 129 becomes Row 130
			NdbQuery ndbQuery44 = new NdbQuery("Preload","50730", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery44.Sql + sql);

			sql.Replace("$ELEMENTLIST$","50730");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[130+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 132,133 becomes Row 133,134
			NdbQuery ndbQuery45 = new NdbQuery("Preload","59117,59118", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery45.Sql + sql);

			sql.Replace("$ELEMENTLIST$","59117,59118");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[133+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 136 becomes Row 137
			NdbQuery ndbQuery46 = new NdbQuery("Preload","55001", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery46.Sql + sql);

			sql.Replace("$ELEMENTLIST$","55001");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[137+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 137,138 becomes Row 138,139
			NdbQuery ndbQuery47 = new NdbQuery("Preload","51004,51005", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery47.Sql + sql);

			sql.Replace("$ELEMENTLIST$","51004,51005");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[138+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 139 becomes Row 140
			NdbQuery ndbQuery48 = new NdbQuery("Preload","51003", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery48.Sql + sql);

			sql.Replace("$ELEMENTLIST$","51003");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[140+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 140 becomes Row 141
			NdbQuery ndbQuery49 = new NdbQuery("Preload","51007", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery49.Sql + sql);

			sql.Replace("$ELEMENTLIST$","51007");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[141+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 141 becomes Row 142
			NdbQuery ndbQuery52 = new NdbQuery("Preload","51006", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery52.Sql + sql);

			sql.Replace("$ELEMENTLIST$","51006");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[142+rowIndex, 1+colIndex].Value = ColValue;
				}
			}


			//ROW 144 becomes Row 145
			NdbQuery ndbQuery53 = new NdbQuery("Preload","60022", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery53.Sql + sql);

			sql.Replace("$ELEMENTLIST$","60022");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[145+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			SetFooter();
			return xlApp;
	
		}

		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new char[] {','});
			int FY = Convert.ToInt32(timeIn[0]);
			int FY1 = FY - 1;
			int FY2 = FY - 2;
			int FY3 = FY - 3;
			int FY4 = FY - 4;
			int FY5 = FY - 5;
			this.TimeList = FY.ToString() + "," + FY1.ToString() + "," + FY2.ToString() + "," + FY3.ToString() + "," + 
				FY4.ToString() + "," + FY5.ToString();
			this.TimeArray = new int[6] {FY,FY1,FY2,FY3,FY4,FY5};

		}

		protected override void GetLocationList() 
		{
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}

	}
}
