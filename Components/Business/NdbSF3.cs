/*
 * NdbSC1
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSF3.cs 3     9/20/13 10:54a Jshi $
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
	public class NdbSF3 : NdbReport 
	{
		StringBuilder sql;

		new public int FiscalYear;
		public string reportLocationName;
		public string reportTime;

		public NdbSF3() 
		{
		}

		public void Getsql()
		{
			//Script added for solution of CER 1180 Row 78 (Miscellaneous) Element 59086 
			sql = new StringBuilder(@"

          Update @MeasureTime
             SET Cellvalue = Cellvalue   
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
			xlw.Open(System.Web.HttpContext.Current.Request.MapPath("template/SF3.xlsx"));
			xlw.set_DataSource("location", 65000, lookup.GetName(Int32.Parse(this.LocationList)));
			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			
			//NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30006", TimeList, LocationIn);
			NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30706", TimeList, LocationIn);
			//
			Getsql();
			sql = new StringBuilder(ndbQuery.Sql + sql);

			//sql.Replace("$ELEMENTLIST$","30006");
			sql.Replace("$ELEMENTLIST$","30706");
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

			xlApp = xlw.Process("out.xlsx", SAProcessMethod.saProcessOpenForScripting, 0);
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
			NdbQuery ndbQuery51 = new NdbQuery(DataBaseName,"59004", TimeList, LocationIn);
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
			NdbQuery ndbQuery50 = new NdbQuery(DataBaseName,"30708", TimeList, LocationIn);
			//
			Getsql();
			sql = new StringBuilder(ndbQuery50.Sql + sql);

			//sql.Replace("$ELEMENTLIST$","30011");
			sql.Replace("$ELEMENTLIST$","30708");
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
			NdbQuery ndbQuery1 = new NdbQuery(DataBaseName,"60023", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery1.Sql + sql);

			sql.Replace("$ELEMENTLIST$","60023");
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

            //ROW 11,12 (Avg. Benefit/Person/Month ($),Avg. Benefit/Household/Month ($))
			NdbQuery ndbQuery2 = new NdbQuery(DataBaseName,"30702,30703", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery2.Sql + sql);

			sql.Replace("$ELEMENTLIST$","30702,30703");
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

            //ROWs 13 (Administrative Cost ($))
            
			NdbQuery ndbQuery3 = new NdbQuery(DataBaseName,"27560", TimeList, LocationIn);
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


            
            //We add "Nutrition Education ($) 1a/" in Row 14. 
            ndbQuery3 = new NdbQuery(DataBaseName, "113521", TimeList, LocationIn);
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

            //ROWs 14,15 become Rows 15,16 respectively (Other Costs ($) and Total SNAP Cost ($)) 
            
            ndbQuery3 = new NdbQuery(DataBaseName, "55002,60002", TimeList, LocationIn);
            Getsql();
            sql = new StringBuilder(ndbQuery3.Sql + sql);

            sql.Replace("$ELEMENTLIST$", "55002,60002");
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


            //ROWs 18,19 become Row 19,20 (Average Daily Lunches,Number of Outlets Participating). 
			NdbQuery ndbQuery4 = new NdbQuery(DataBaseName,"1015,1715", TimeList, LocationIn);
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
						
					sheet1.Cells[19+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 20 becomes Row 21(Children Participating). 
			NdbQuery ndbQuery5 = new NdbQuery(DataBaseName,"1713", TimeList, LocationIn);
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
						
					sheet1.Cells[21+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 21 becomes Row 22(Total Lunches Served). 
			NdbQuery ndbQuery6 = new NdbQuery(DataBaseName,"1014", TimeList, LocationIn);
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
						
					sheet1.Cells[22+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 22,23 becomes Row 23,24(Lunches Served Free,Lunches Served Reduced Price). 
			NdbQuery ndbQuery7 = new NdbQuery(DataBaseName,"1012,1013", TimeList, LocationIn);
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
						
					sheet1.Cells[23+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 24,25,26 becomes Row 25,26,27(Lunches Served Paid,Percent Free (%),Percent Reduced (%)). 
			NdbQuery ndbQuery8 = new NdbQuery(DataBaseName,"1011,59029,59030", TimeList, LocationIn);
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
						
					sheet1.Cells[25+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 27,28,29 becomes Row 28,29,30 (Total After School Snacks Served,Cash Reimbursement ($),Food & Cash-In-Lieu ($)). 
			NdbQuery ndbQuery9 = new NdbQuery(DataBaseName,"1044,1723,60004", TimeList, LocationIn);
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
						
					sheet1.Cells[28+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 30 becomes Row 31(Total NSLP Cost ($)). 
			NdbQuery ndbQuery10 = new NdbQuery(DataBaseName,"1726", TimeList, LocationIn);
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
						
					sheet1.Cells[31+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 33,34,35 become Row 34,35,36(Average Daily Breakfasts,Number of Outlets Participating,Children Participating). 
			NdbQuery ndbQuery11 = new NdbQuery(DataBaseName,"1075,1739,1743", TimeList, LocationIn);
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
						
					sheet1.Cells[34+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 36 becomes Row 37(Total Breakfasts Served). 
			NdbQuery ndbQuery12 = new NdbQuery(DataBaseName,"1074", TimeList, LocationIn);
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
						
					sheet1.Cells[37+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 37,38 become Row 38,39 (Breakfasts Served Free,Breakfasts Served Reduced Price). 
			NdbQuery ndbQuery13 = new NdbQuery(DataBaseName,"1072,1073", TimeList, LocationIn);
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
						
					sheet1.Cells[38+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 39,40,41,42 becomes Row 40,41,42,43(Breakfasts Served Paid,Percent Free (%),Percent Reduced (%),Total SBP Cost ($))
			NdbQuery ndbQuery14 = new NdbQuery(DataBaseName,"1071,59025,59026,60005", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery14.Sql + sql);

			sql.Replace("$ELEMENTLIST$","1071,59025,59026,60005");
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

            //ROW 45 becomes Row 46(Total 1/2 Pints Served). 
			NdbQuery ndbQuery15 = new NdbQuery(DataBaseName,"1703", TimeList, LocationIn);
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
						
					sheet1.Cells[46+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 46,47,48 become Row 47,48,49(1/2 Pints Served Free,1/2 Pints Served Paid,Total SMP Cost ($)).
			NdbQuery ndbQuery16 = new NdbQuery(DataBaseName,"1701,1702,1704", TimeList, LocationIn);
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
						
					sheet1.Cells[47+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 51 becomes Row 52(Average Daily Attendance). 
			NdbQuery ndbQuery17 = new NdbQuery(DataBaseName,"5713", TimeList, LocationIn);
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
						
					sheet1.Cells[52+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 52 becomes Row 53(Total Meals Served). 
			NdbQuery ndbQuery18 = new NdbQuery(DataBaseName,"5711", TimeList, LocationIn);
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
						
					sheet1.Cells[53+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 53,54 become Rows 54,55(Child Care Centers Meals,Day Care Homes Meals). 
			NdbQuery ndbQuery19 = new NdbQuery(DataBaseName,"5705,5737", TimeList, LocationIn);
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
						
					sheet1.Cells[54+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 55,56,57 become Rows 56,57,58 (Adult Care Meals,Percent Free (%),Percent Reduced (%)). 
			NdbQuery ndbQuery20 = new NdbQuery(DataBaseName,"5710,59027,59028", TimeList, LocationIn);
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
						
					sheet1.Cells[56+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 58,59 become Row 59,60(Cash Reimbursement ($),Food & Cash-In-Lieu ($)). 
			NdbQuery ndbQuery21 = new NdbQuery(DataBaseName,"5712,60010", TimeList, LocationIn);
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
						
					sheet1.Cells[59+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 60,61 become Row 61,62(Administrative Cost ($),Total CACFP Cost ($)). 
			NdbQuery ndbQuery22 = new NdbQuery(DataBaseName,"3702,60012", TimeList, LocationIn);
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
						
					sheet1.Cells[61+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 64,65,66,67 become Rows 65,66,67,68(Number of Sponsors,Number of Sites,Avg. Daily Attendence (July),Meals Served Total). 
			NdbQuery ndbQuery23 = new NdbQuery(DataBaseName,"4067,4073,4085,4704", TimeList, LocationIn);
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
						
					sheet1.Cells[65+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 68,69,70 become Rows 69,70,71(Meals Served Self-Prepared,Meals Served Other,Total Commodity Cost ($)). 
			NdbQuery ndbQuery24 = new NdbQuery(DataBaseName,"4029,4030,60015", TimeList, LocationIn);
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
						
					sheet1.Cells[69+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 71 become Row 72(Cash Reimbursement ($)). 
			NdbQuery ndbQuery25 = new NdbQuery(DataBaseName,"4902", TimeList, LocationIn);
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
						
					sheet1.Cells[72+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 72,73 becomes Row 73,74 (Administrative Cost ($),Total SFSP Cost ($)). 
			NdbQuery ndbQuery26 = new NdbQuery(DataBaseName,"3701,60016", TimeList, LocationIn);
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
						
					sheet1.Cells[73+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 76 becomes Row 77(State Admin. Expenses ($)). 
			NdbQuery ndbQuery27 = new NdbQuery(DataBaseName,"3629", TimeList, LocationIn);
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
						
					sheet1.Cells[77+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 77,78 become Rows 78,79(Nutrition Education & Training ($),Miscellaneous ($)). 
			/*
			 * 07/14/2006
			 * Per Steve Isaacson's instruction for CER 1276, use ElementId 55003
			 * for Row 78 (Other Child Nutrition Costs, Miscellaneous ($)) 
			 * instead of ElementId 59086.
			 */

			//CER 1725 2nd round, 59086 is used for Other Cost in KD reports and 
			//it's part of calculation for 60022 CN FNS Total (Grant Total line in SF3 report)
			// Per JB, change from 55003 to 59086 here 
			// and add 59086 to element tree or modify 55003 (in element tree) later

			NdbQuery ndbQuery28 = new NdbQuery(DataBaseName,"34042,59086", TimeList, LocationIn);
			//NdbQuery ndbQuery28 = new NdbQuery(DataBaseName,"34042,55003", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery28.Sql + sql);

			sql.Replace("$ELEMENTLIST$","34042,59086");
			//sql.Replace("$ELEMENTLIST$","34042,55003");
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

            //ROW 81 becomes Row 82(Total Participation). 
			NdbQuery ndbQuery29 = new NdbQuery(DataBaseName,"48755", TimeList, LocationIn);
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
						
					sheet1.Cells[82+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 82,83,84 become Rows 83,84,85(Women,Infants,Children). 
			NdbQuery ndbQuery30 = new NdbQuery(DataBaseName,"48752,48753,48754", TimeList, LocationIn);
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
						
					sheet1.Cells[83+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 85,86,87 becomes Row 86,87,88(Food Cost ($),Administrative Cost ($),Total WIC Cost ($)). 
			NdbQuery ndbQuery31 = new NdbQuery(DataBaseName,"48026,48549,48711", TimeList, LocationIn);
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
						
					sheet1.Cells[86+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 88 becomes Row 89(Avg. Food Cost/Person ($)). 
			NdbQuery ndbQuery32 = new NdbQuery(DataBaseName,"48707", TimeList, LocationIn);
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
						
					sheet1.Cells[89+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 91,92 become Row 92,93 (Total Participation (Avg),Food Cost ($)). 
			NdbQuery ndbQuery33 = new NdbQuery(DataBaseName,"8703,8705", TimeList, LocationIn);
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
						
					sheet1.Cells[92+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 93,94 Added 55006 now. become Rows 94,95(Administrative Cost ($),Other Costs ($)).
			NdbQuery ndbQuery34 = new NdbQuery(DataBaseName,"10021,55006", TimeList, LocationIn);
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
						
					sheet1.Cells[94+rowIndex, 1+colIndex].Value = ColValue;
				}
			}


            //ROW 95 becomes Row 96(Total CSFP Cost ($)). 
			NdbQuery ndbQuery35 = new NdbQuery(DataBaseName,"8706", TimeList, LocationIn);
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
						
					sheet1.Cells[96+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//$ Element Id 18021 added  9/08/06 8:10a RSharma $
            //ROW 98,99,100,101,102,103 becomes Row 99,100,101,102,103,104 (Total Participation (Avg),Food Cost ($),Administrative Cost ($),Nutrition Education & Training ($),Other Costs ($),Total FDPIR Cost ($)). 
			NdbQuery ndbQuery36 = new NdbQuery(DataBaseName,"16003,16702,17542,18021,55005,60008", TimeList, LocationIn);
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
						
					sheet1.Cells[99+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 106 becomes Row 107(Total Meals Served). 
			NdbQuery ndbQuery37 = new NdbQuery(DataBaseName,"60019", TimeList, LocationIn);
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
						
					sheet1.Cells[107+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 107 becomes Row 108 (Food / Total NPE Cost ($)). 
			NdbQuery ndbQuery38 = new NdbQuery(DataBaseName,"60009,0", TimeList, LocationIn);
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
						
					sheet1.Cells[108+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 111 becomes Row 112(Total Pounds Distributed). 
			NdbQuery ndbQuery39 = new NdbQuery(DataBaseName,"50167", TimeList, LocationIn);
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
						
					sheet1.Cells[112+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 112 becomes Row 113(Food Cost ($)). 
			NdbQuery ndbQuery40 = new NdbQuery(DataBaseName,"50161", TimeList, LocationIn);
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
						
					sheet1.Cells[113+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 113,114 becomes Rows 114 and 115 (Administrative Cost ($),Total TEFAP Cost ($)). 
			NdbQuery ndbQuery41 = new NdbQuery(DataBaseName,"41544,50733", TimeList, LocationIn);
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
						
					sheet1.Cells[114+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 117 becomes Row 118(Summer Camps 12/ ($)). 
			NdbQuery ndbQuery42 = new NdbQuery(DataBaseName,"50728", TimeList, LocationIn);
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
						
					sheet1.Cells[118+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 118,119,120,121 becomes Rows 119,120,121,122(Charitable Institutions 12/ ($),Disaster Feeding ($),Soup Kitchens 13/ ($),Food Banks ($)). 
			NdbQuery ndbQuery43 = new NdbQuery(DataBaseName,"50727,50729,50731,50732", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery43.Sql + sql);

			sql.Replace("$ELEMENTLIST$","50727,50729,50731,50732");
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

            //ROW 122 becomes Row 123(Other ($)). 
			NdbQuery ndbQuery44 = new NdbQuery(DataBaseName,"50730", TimeList, LocationIn);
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
						
					sheet1.Cells[123+rowIndex, 1+colIndex].Value = ColValue;
				}
			}


            //ROW 125 becomes Row 126(Food Program Admin. ($)). 
			NdbQuery ndbQuery45 = new NdbQuery(DataBaseName,"55001", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery45.Sql + sql);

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
						
					sheet1.Cells[126+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROWs 126,127 becomes Rows 127,128(Puerto Rico Grant 14/ ($),CNMI FS Grant 14/ ($)).
			NdbQuery ndbQuery46 = new NdbQuery(DataBaseName,"51004,51005", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery46.Sql + sql);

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
						
					sheet1.Cells[127+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 128 becomes Row 129(American Samoa FS Grant 14/ ($)). 
			NdbQuery ndbQuery47 = new NdbQuery(DataBaseName,"51003", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery47.Sql + sql);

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
						
					sheet1.Cells[129+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 129 becomes Row 130(CNMI CN Grant 14/ ($)). 
			NdbQuery ndbQuery48 = new NdbQuery(DataBaseName,"51007", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery48.Sql + sql);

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
						
					sheet1.Cells[130+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 130 becomes Row 131(American Samoa CN Grant 14/ ($)).
			NdbQuery ndbQuery49 = new NdbQuery(DataBaseName,"51006", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery49.Sql + sql);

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
						
					sheet1.Cells[131+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

            //ROW 133 to 140 becomes Row 134 to 141(RA-SNAP-State Admin Expenses ($),RA-FDPIR ($),RA-CN-NSLP ($),RA-TEFAP Admin ($),RA-WIC-EBT ($),RA-WIC-MISC ($),RA-WIC-SAM ($)
            //ARRA excluding SNAP Issuance and WIC Contingency Funds ($)
 
			NdbQuery ndbQuery52 = new NdbQuery(DataBaseName,"87560,80521,79521,86544,81521,82521,83521,60028", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery52.Sql + sql);

			sql.Replace("$ELEMENTLIST$","87560,80521,79521,86544,81521,82521,83521,60028");
			sql.Replace("$FY$",this.TimeArray[0].ToString());
			sql.Replace("$FY1$",this.TimeArray[1].ToString());
			sql.Replace("$FY2$",this.TimeArray[2].ToString());
			sql.Replace("$FY3$",this.TimeArray[3].ToString());
			sql.Replace("$FY4$",this.TimeArray[4].ToString());
			sql.Replace("$FY5$",this.TimeArray[5].ToString());
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			
			// map ordered element list to corresponding rows in the template
			int[] elementOrder = {8, 3, 2, 5, 6, 7, 4, 1};

			for (int rowIndex = 0;rowIndex < elementOrder.Length;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
			
					if(ColValue == "0.0000")
					{
						ColValue = "--";
						ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex+1]]="";
					}
			
					sheet1.Cells[133+elementOrder[rowIndex], 1+colIndex].Value = ColValue;
				}
			}

			//ROW 143 becomes Row 144. 
			NdbQuery ndbQuery53 = new NdbQuery(DataBaseName,"60022", TimeList, LocationIn);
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
						
					sheet1.Cells[144+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROWs 146,147 become Rows 147,148. 
			NdbQuery ndbQuery54 = new NdbQuery(DataBaseName,"59117,59118", TimeList, LocationIn);
			Getsql();
			sql = new StringBuilder(ndbQuery54.Sql + sql);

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
						
					sheet1.Cells[147+rowIndex, 1+colIndex].Value = ColValue;
				}
			}


			SetFooter();
            for (int i = 1; i < 150; i++)
                for (int j = 2; j <= 12; j++)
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
