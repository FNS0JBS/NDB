/*
 * NdbSC1
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSF4.cs 2     6/04/13 3:58p Jshi $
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
	public class NdbSF4 : NdbReport 
	{
		string  reportType;
		StringBuilder sql;

		public NdbSF4() 
		{
		}
		public void Getsql()
		{
		    if (reportType.Equals("Q"))//(TimeList.ToUpper().IndexOf("Q")>0) 
			{
				sql = new StringBuilder(@"
 			SELECT NN.ElementId, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -8) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -8) THEN MM.CellValue ELSE NULL END)) END, 
	 CASE WHEN SUM(CASE WHEN (MM.LocationId = -8) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	 WHEN SUM(CASE WHEN (MM.LocationId = -8) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -7) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -7) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -7) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	   WHEN SUM(CASE WHEN (MM.LocationId = -7) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END,  
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -6) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -6) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -6) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -6) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -5) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -5) THEN MM.CellValue ELSE NULL END)) END,            
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -5) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -5) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -4) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -4) THEN MM.CellValue ELSE NULL END)) END,          
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -4) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -4) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -3) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -3) THEN MM.CellValue ELSE NULL END)) END,            
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -3) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -3) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -2) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -2) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -2) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -2) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -1) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -1) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -1) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -1) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END,  
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END,            
       CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END 
			FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
            HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$
			");
						
			}
			else
			{
				sql = new StringBuilder(@"
 			SELECT NN.ElementId, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -8) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -8) THEN MM.CellValue ELSE NULL END)) END, 
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -8) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -8) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -7) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -7) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -7) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -7) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END,  
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -6) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -6) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -6) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -6) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -5) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -5) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -5) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -5) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -4) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -4) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -4) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -4) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -3) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -3) THEN MM.CellValue ELSE NULL END)) END,            
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -3) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -3) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -2) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -2) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -2) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -2) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -1) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -1) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -1) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -1) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END,  
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END 
			FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.TIMEID
            HAVING MM.TIMEID = $time$
             ");
			}
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			xlw.Open(System.Web.HttpContext.Current.Request.MapPath("template/SF4.xlsx"));
			xlw.set_DataSource("location", 65000, this.LocationList);
			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			
			//NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30006", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
			NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30706", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
			//
			if (TimeList.ToUpper().IndexOf("Q")>0) 
			{
				string ndbQuerySQL;
				if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
					(NdbUser.ShowAnalysisToCurrentMonth()))
				{
					Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
					ndbQuerySQL = lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql);
				}
				else
					ndbQuerySQL = ndbQuery.Sql;

				sql = new StringBuilder(ndbQuery.Sql + @"
 			SELECT NN.ElementId, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -8) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -8) THEN MM.CellValue ELSE NULL END)) END, 
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -8) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -8) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -7) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -7) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -7) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -7) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END,  
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -6) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -6) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -6) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -6) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -5) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -5) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -5) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -5) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -4) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -4) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -4) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -4) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -3) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -3) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -3) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -3) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -2) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -2) THEN MM.CellValue ELSE NULL END)) END, 
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -2) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -2) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -1) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -1) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -1) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -1) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END,  
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END 
			FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
            HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$
			");
				//sql.Replace("$ELEMENTLIST$","30006"); 
				sql.Replace("$ELEMENTLIST$","30706"); 
				//
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());			
			}
			else
			{
				string ndbQuerySQL;
				if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
					(NdbUser.ShowAnalysisToCurrentMonth()))
				{
					Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
					ndbQuerySQL = lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql);
				}
				else
					ndbQuerySQL = ndbQuery.Sql;

				sql = new StringBuilder(ndbQuery.Sql + @"
 			SELECT NN.ElementId, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -8) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -8) THEN MM.CellValue ELSE NULL END)) END, 
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -8) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -8) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -7) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -7) THEN MM.CellValue ELSE NULL END)) END, 
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -7) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -7) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END,  
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -6) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -6) THEN MM.CellValue ELSE NULL END)) END, 
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -6) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -6) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -5) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -5) THEN MM.CellValue ELSE NULL END)) END,             
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -5) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -5) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -4) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -4) THEN MM.CellValue ELSE NULL END)) END,    
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -4) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -4) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -3) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -3) THEN MM.CellValue ELSE NULL END)) END, 
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -3) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -3) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -2) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -2) THEN MM.CellValue ELSE NULL END)) END, 
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -2) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -2) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END, 
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -1) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -1) THEN MM.CellValue ELSE NULL END)) END, 
       CASE WHEN SUM(CASE WHEN (MM.LocationId = -1) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = -1) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END,  
  CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
       CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END)>0 THEN 'b' 
	        WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END)>0 THEN 'a' ELSE NULL END 
			FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.TIMEID
            HAVING MM.TIMEID = $time$
             ");
				//sql.Replace("$ELEMENTLIST$","30006");
				sql.Replace("$ELEMENTLIST$","30706");
				//
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			//xlw.set_DataSource("data", 65000, ds);
			if((this.TimeList.ToString()).Length == 4) 
			{
				xlw.set_DataSource("reportTime", 65000, "FY " + new DateTime(this.TimeArray[0],1, 1).ToString("yyyy"));
			}
			else if((this.TimeList.ToString()).ToUpper().IndexOf("Q")>0) 
			{
				xlw.set_DataSource("reportTime", 65000, "FY " + new DateTime(this.TimeArray[0],1, 1).ToString("yyyy") + " Q"  + this.TimeArray[1]);
			}
			else
			{
				xlw.set_DataSource("reportTime", 65000, new DateTime(this.TimeArray[0]/100, this.TimeArray[0]%100, 1).ToString("MMM yyyy"));
			}
           // xlw.set_DataSource("reportTime", 65000, "time");
			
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

			if (reportType.Equals("Q"))
			{
                //ROW 8 (% Participants of Population)
				NdbQuery ndbQuery1 = new NdbQuery(DataBaseName,"59004", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery1.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59004"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		
			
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
				//NdbQuery ndbQuery2 = new NdbQuery(DataBaseName,"30011", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				NdbQuery ndbQuery2 = new NdbQuery(DataBaseName,"30708", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				//
				Getsql();
				sql = new StringBuilder(ndbQuery2.Sql + sql);
				//sql.Replace("$ELEMENTLIST$","30011"); 
				sql.Replace("$ELEMENTLIST$","30708"); 
				//
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		
			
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
				NdbQuery ndbQuery3 = new NdbQuery(DataBaseName,"60023", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery3.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60023"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[10+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 11 (Avg. Benefit/Person/Month ($))
				NdbQuery ndbQuery4 = new NdbQuery(DataBaseName,"30702", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery4.Sql + sql);
				sql.Replace("$ELEMENTLIST$","30702"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[11+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 12 (Avg. Benefit/Household/Month ($))
				NdbQuery ndbQuery5 = new NdbQuery(DataBaseName,"30703", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery5.Sql + sql);
				sql.Replace("$ELEMENTLIST$","30703"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[12+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 13(Administrative Cost ($))
				NdbQuery ndbQuery6 = new NdbQuery(DataBaseName,"27560", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery6.Sql + sql);
				sql.Replace("$ELEMENTLIST$","27560"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[13+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //Add Nutrition Education ($) 1a/ in Row 14 
                ndbQuery6 = new NdbQuery(DataBaseName, "113521", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
                Getsql();
                sql = new StringBuilder(ndbQuery6.Sql + sql);
                sql.Replace("$ELEMENTLIST$", "113521");
                sql.Replace("$time1$", this.TimeArray[0].ToString());
                sql.Replace("$time2$", this.TimeArray[1].ToString());


                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                        sheet1.Cells[14 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }

				//ROW 14 becomes Row 15. (Other costs)
				NdbQuery ndbQuery7 = new NdbQuery(DataBaseName,"55002", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery7.Sql + sql);
				sql.Replace("$ELEMENTLIST$","55002"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[15+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 15 becomes Row 16. (SNAP FNS Total)
				NdbQuery ndbQuery8 = new NdbQuery(DataBaseName,"60002", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery8.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60002"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[16+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 18 becomes Row 19(Average Daily Lunches). 
				NdbQuery ndbQuery9 = new NdbQuery(DataBaseName,"1015", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery9.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1015"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[19+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 19 becomes Row 20 (Number of Outlets Participating). 
				NdbQuery ndbQuery10 = new NdbQuery(DataBaseName,"1715", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery10.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1715"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[20+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 20 becomes Row 21 (Children Participating). 
				NdbQuery ndbQuery11 = new NdbQuery(DataBaseName,"1713", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery11.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1713"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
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
				NdbQuery ndbQuery12 = new NdbQuery(DataBaseName,"1014", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery12.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1014"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[22+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 22 becomes Row 23 (Lunches Served Free). 
				NdbQuery ndbQuery13 = new NdbQuery(DataBaseName,"1012", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery13.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1012"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[23+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 23 becomes Row 24 (Lunches Served Reduced Price). 
				NdbQuery ndbQuery14 = new NdbQuery(DataBaseName,"1013", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery14.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1013"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[24+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 24 becomes Row 25(Lunches Served Paid). 
				NdbQuery ndbQuery15 = new NdbQuery(DataBaseName,"1011", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery15.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1011"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[25+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 25 becomes Row 26(Percent Free (%)). 
				NdbQuery ndbQuery16 = new NdbQuery(DataBaseName,"59029", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery16.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59029"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[26+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 26 becomes Row 27(Percent Reduced (%)). 
				NdbQuery ndbQuery17 = new NdbQuery(DataBaseName,"59030", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery17.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59030"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[27+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 27 becomes Row 28 (Total After School Snacks Served). 
				NdbQuery ndbQuery18 = new NdbQuery(DataBaseName,"1044", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery18.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1044"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[28+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 28 becomes Row 29(Cash Reimbursement ($)). 
				NdbQuery ndbQuery19 = new NdbQuery(DataBaseName,"1723", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery19.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1723"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[29+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 29 becomes Row 30 (Food & Cash-In-Lieu ($)). 
				NdbQuery ndbQuery20 = new NdbQuery(DataBaseName,"60004", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery20.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60004"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[30+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 30 becomes Row 31 (Total NSLP Cost ($)). 
				NdbQuery ndbQuery21 = new NdbQuery(DataBaseName,"1726", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery21.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1726"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[31+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 33 becomes Row 34 (Average Daily Breakfasts). 
				NdbQuery ndbQuery22 = new NdbQuery(DataBaseName,"1075", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery22.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1075"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[34+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 34 becomes Row 35 (Number of Outlets Participating). 
				NdbQuery ndbQuery23 = new NdbQuery(DataBaseName,"1739", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery23.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1739"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[35+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 35 becomes Row 36 (Children Participating). 
				NdbQuery ndbQuery24 = new NdbQuery(DataBaseName,"1743", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery24.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1743"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[36+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 36 becomes Row 37(Total Breakfasts Served). 
				NdbQuery ndbQuery25 = new NdbQuery(DataBaseName,"1074", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery25.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1074"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[37+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 37 becomes Row 38(Breakfasts Served Free).
				NdbQuery ndbQuery26 = new NdbQuery(DataBaseName,"1072", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery26.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1072"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[38+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 38 becomes Row 39(Breakfasts Served Reduced Price). 
				NdbQuery ndbQuery27 = new NdbQuery(DataBaseName,"1073", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery27.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1073"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[39+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 39 becomes Row 40(Breakfasts Served Paid). 
				NdbQuery ndbQuery28 = new NdbQuery(DataBaseName,"1071", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery28.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1071"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[40+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 40 becomes Row 41 (Percent Free (%)). 
				NdbQuery ndbQuery29 = new NdbQuery(DataBaseName,"59025", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery29.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59025"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[41+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 41 becomes Row 42(Percent Reduced (%)). 
				NdbQuery ndbQuery30 = new NdbQuery(DataBaseName,"59026", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery30.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59026"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[42+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 42 becomes Row 43 (Total SBP Cost ($)). 
				NdbQuery ndbQuery31 = new NdbQuery(DataBaseName,"60005", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery31.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60005"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[43+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 45 becomes Row 46 (Total 1/2 Pints Served). 
				NdbQuery ndbQuery32 = new NdbQuery(DataBaseName,"1703", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery32.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1703"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[46+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 46 becomes Row 47 (1/2 Pints Served Free). 
				NdbQuery ndbQuery33 = new NdbQuery(DataBaseName,"1701", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery33.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1701"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[47+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 47 becomes Row 48 (1/2 Pints Served Paid). 
				NdbQuery ndbQuery34 = new NdbQuery(DataBaseName,"1702", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery34.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1702"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[48+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 48 becomes Row 49 (Total SMP Cost ($)). 
				NdbQuery ndbQuery35 = new NdbQuery(DataBaseName,"1704", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery35.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1704"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[49+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 51 becomes Row 52 (Average Daily Attendance). 
				NdbQuery ndbQuery36 = new NdbQuery(DataBaseName,"5713", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery36.Sql + sql);
				sql.Replace("$ELEMENTLIST$","5713"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[52+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 52 becomes Row 53 (Total Meals Served).
				NdbQuery ndbQuery37 = new NdbQuery(DataBaseName,"5711", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery37.Sql + sql);
				sql.Replace("$ELEMENTLIST$","5711"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[53+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 53 becomes Row 54(Child Care Centers Meals). 
				NdbQuery ndbQuery38 = new NdbQuery(DataBaseName,"5705", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery38.Sql + sql);
				sql.Replace("$ELEMENTLIST$","5705"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[54+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 54 becomes Row 55(Day Care Homes Meals). 
				NdbQuery ndbQuery39 = new NdbQuery(DataBaseName,"5737", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery39.Sql + sql);
				sql.Replace("$ELEMENTLIST$","5737"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[55+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 55 becomes Row 56 (Adult Care Meals). 
				NdbQuery ndbQuery40 = new NdbQuery(DataBaseName,"5710", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery40.Sql + sql);
				sql.Replace("$ELEMENTLIST$","5710"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[56+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 56 becomes Row 57(Percent Free (%)). 
				NdbQuery ndbQuery41 = new NdbQuery(DataBaseName,"59027", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery41.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59027"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[57+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 57 becomes Row 58 (Percent Reduced (%). 
				NdbQuery ndbQuery42 = new NdbQuery(DataBaseName,"59028", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery42.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59028"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[58+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 58 becomes Row 59(Cash Reimbursement ($)). 
				NdbQuery ndbQuery43 = new NdbQuery(DataBaseName,"5712", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery43.Sql + sql);
				sql.Replace("$ELEMENTLIST$","5712"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[59+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 59 becomes Row 60(Food & Cash-In-Lieu ($)).  
				NdbQuery ndbQuery44 = new NdbQuery(DataBaseName,"60010", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery44.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60010"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[60+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 60 becomes Row 61(Administrative Cost ($)). 
				NdbQuery ndbQuery45 = new NdbQuery(DataBaseName,"3702", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery45.Sql + sql);
				sql.Replace("$ELEMENTLIST$","3702"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[61+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 61 becomes Row 62(Total CACFP Cost ($)). 
				NdbQuery ndbQuery46 = new NdbQuery(DataBaseName,"60012", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery46.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60012"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[62+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 64 becomes Row 65(Number of Sponsors). 
				NdbQuery ndbQuery47 = new NdbQuery(DataBaseName,"4067", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery47.Sql + sql);
				sql.Replace("$ELEMENTLIST$","4067"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[65+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 65 becomes Row 66(Number of Sites). 
				NdbQuery ndbQuery48 = new NdbQuery(DataBaseName,"4073", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery48.Sql + sql);
				sql.Replace("$ELEMENTLIST$","4073"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[66+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 66 becomes Row 67(Avg. Daily Attendence (July)). 
				NdbQuery ndbQuery49 = new NdbQuery(DataBaseName,"4085", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery49.Sql + sql);
				sql.Replace("$ELEMENTLIST$","4085"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[67+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 67 becomes Row 68 (Meals Served Total). 
				NdbQuery ndbQuery50 = new NdbQuery(DataBaseName,"4704", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery50.Sql + sql);
				sql.Replace("$ELEMENTLIST$","4704"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[68+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 68 becomes Row 69 (Meals Served Self-Prepared)
				NdbQuery ndbQuery51 = new NdbQuery(DataBaseName,"4029", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery51.Sql + sql);
				sql.Replace("$ELEMENTLIST$","4029"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[69+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 69 becomes Row 70 (Meals Served Other)
				NdbQuery ndbQuery52 = new NdbQuery(DataBaseName,"4030", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery52.Sql + sql);
				sql.Replace("$ELEMENTLIST$","4030"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[70+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 70 becomes Row 71(Total Commodity Cost ($)). 
				NdbQuery ndbQuery53 = new NdbQuery(DataBaseName,"60015", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery53.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60015"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[71+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 71 becomes Row 72(Cash Reimbursement ($)). 
				NdbQuery ndbQuery54 = new NdbQuery(DataBaseName,"4902", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery54.Sql + sql);
				sql.Replace("$ELEMENTLIST$","4902"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[72+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 72 becomes Row 73(Administrative Cost ($)). 
				NdbQuery ndbQuery55 = new NdbQuery(DataBaseName,"3701", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery55.Sql + sql);
				sql.Replace("$ELEMENTLIST$","3701"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[73+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 73 becomes Row 74(Total SFSP Cost ($)). 
				NdbQuery ndbQuery56 = new NdbQuery(DataBaseName,"60016", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery56.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60016"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[74+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 76 becomes Row 77 (State Admin. Expenses ($))
				NdbQuery ndbQuery57 = new NdbQuery(DataBaseName,"3629", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery57.Sql + sql);
				sql.Replace("$ELEMENTLIST$","3629"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[77+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 77 becomes Row 78(Nutrition Education & Training ($)). 
				NdbQuery ndbQuery58 = new NdbQuery(DataBaseName,"34042", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery58.Sql + sql);
				sql.Replace("$ELEMENTLIST$","34042"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[78+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 78 becomes Row 79 (Miscellaneous ($)) 
				NdbQuery ndbQuery59 = new NdbQuery(DataBaseName,"59086", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery59.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59086"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[79+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 81 becomes Row 82(Total Participation)
				NdbQuery ndbQuery60 = new NdbQuery(DataBaseName,"48755", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery60.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48755"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[82+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 82 becomes Row 83 (Women). 
				NdbQuery ndbQuery61 = new NdbQuery(DataBaseName,"48752", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery61.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48752"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[83+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 83 becomes Row 84(Infants). 
				NdbQuery ndbQuery62 = new NdbQuery(DataBaseName,"48753", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery62.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48753"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[84+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 84 becomes Row 85 (Children). 
				NdbQuery ndbQuery63 = new NdbQuery(DataBaseName,"48754", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery63.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48754"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[85+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 85 becomes Row 86(Food Cost ($)). 
				NdbQuery ndbQuery64 = new NdbQuery(DataBaseName,"48026", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery64.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48026"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[86+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 86 becomes Row 87(Administrative Cost ($)). 
				NdbQuery ndbQuery65 = new NdbQuery(DataBaseName,"48549", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery65.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48549"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[87+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 87 becomes Row 88 (Total WIC Cost ($)). 
				NdbQuery ndbQuery66 = new NdbQuery(DataBaseName,"48711", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery66.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48711"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[88+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 88 becomes Row 89(Avg. Food Cost/Person ($)). 
				NdbQuery ndbQuery67 = new NdbQuery(DataBaseName,"48707", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery67.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48707"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[89+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 91 becomes Row 92(Total Participation (Avg)). 
				NdbQuery ndbQuery68 = new NdbQuery(DataBaseName,"8703", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery68.Sql + sql);
				sql.Replace("$ELEMENTLIST$","8703"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[92+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 92 becomes Row 93(Food Cost ($)). 
				NdbQuery ndbQuery69 = new NdbQuery(DataBaseName,"8705", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery69.Sql + sql);
				sql.Replace("$ELEMENTLIST$","8705"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[93+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 93 becomes Row 94 (Administrative Cost ($)). 
				NdbQuery ndbQuery70 = new NdbQuery(DataBaseName,"10021", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery70.Sql + sql);
				sql.Replace("$ELEMENTLIST$","10021"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[94+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 94 added now this 55006 for Other costs becomes Row 95 (Other Costs ($)). 
				NdbQuery ndbQuery95 = new NdbQuery(DataBaseName,"55006", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery95.Sql + sql);
				sql.Replace("$ELEMENTLIST$","55006"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[95+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 95 becomes Row 96 (Total CSFP Cost ($)). 
				NdbQuery ndbQuery71 = new NdbQuery(DataBaseName,"8706", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery71.Sql + sql);
				sql.Replace("$ELEMENTLIST$","8706"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[96+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 98 becomes Row 99 (Total Participation (Avg)). 
				NdbQuery ndbQuery72 = new NdbQuery(DataBaseName,"16003", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery72.Sql + sql);
				sql.Replace("$ELEMENTLIST$","16003"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[99+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 99 becomes Row 100(Food Cost ($)). 
				NdbQuery ndbQuery73 = new NdbQuery(DataBaseName,"16702", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery73.Sql + sql);
				sql.Replace("$ELEMENTLIST$","16702"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[100+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 100 becomes Row 101(Administrative Cost ($)). 
				NdbQuery ndbQuery74 = new NdbQuery(DataBaseName,"17542", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery74.Sql + sql);
				sql.Replace("$ELEMENTLIST$","17542"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[101+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 101 here 18021 has been newly added for CER1334. becomes Row 102 (Nutrition Education & Training ($)). 
				NdbQuery ndbQuery99 = new NdbQuery(DataBaseName,"18021", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery99.Sql + sql);
				sql.Replace("$ELEMENTLIST$","18021"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[102+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 102 here 55005 has been newly added for other costs becomes Row 103. 
				NdbQuery ndbQuery96 = new NdbQuery(DataBaseName,"55005", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery96.Sql + sql);
				sql.Replace("$ELEMENTLIST$","55005"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[103+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 103 becomes Row 104(Total FDPIR Cost ($)). 
				NdbQuery ndbQuery75 = new NdbQuery(DataBaseName,"60008", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery75.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60008"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[104+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 106 becomes Row 107(Total Meals Served). 
				NdbQuery ndbQuery76 = new NdbQuery(DataBaseName,"60019", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery76.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60019"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[107+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 107 becomes Row 108(Food / Total NPE Cost ($)). 
				NdbQuery ndbQuery77 = new NdbQuery(DataBaseName,"60009,0", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery77.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60009,0"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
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
				NdbQuery ndbQuery78 = new NdbQuery(DataBaseName,"50167", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery78.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50167"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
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
				NdbQuery ndbQuery79 = new NdbQuery(DataBaseName,"50161", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery79.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50161"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[113+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 113 becomes Row 114(Administrative Cost ($)). 
				NdbQuery ndbQuery80 = new NdbQuery(DataBaseName,"41544", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery80.Sql + sql);
				sql.Replace("$ELEMENTLIST$","41544"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[114+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 114 becomes Row 115(Total TEFAP Cost ($)). 
				NdbQuery ndbQuery81 = new NdbQuery(DataBaseName,"50733", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery81.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50733"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[115+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 117 becomes Row 118(Summer Camps 12/ ($)). 
				NdbQuery ndbQuery82 = new NdbQuery(DataBaseName,"50728", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery82.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50728"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[118+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 118 becomes Row 119(Charitable Institutions 12/ ($)). 
				NdbQuery ndbQuery83 = new NdbQuery(DataBaseName,"50727", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery83.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50727"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[119+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 119 becomes Row 120(Disaster Feeding ($)). 
				NdbQuery ndbQuery84 = new NdbQuery(DataBaseName,"50729", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery84.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50729"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[120+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 120 becomes Row 121(Soup Kitchens 13/ ($)). 
				NdbQuery ndbQuery85 = new NdbQuery(DataBaseName,"50731", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery85.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50731"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[121+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 121 becomes Row 122(Food Banks ($)). 
				NdbQuery ndbQuery86 = new NdbQuery(DataBaseName,"50732", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery86.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50732"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[122+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 122 becomes Row 123(Other ($)). 
				NdbQuery ndbQuery87 = new NdbQuery(DataBaseName,"50730", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery87.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50730"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[123+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 125 become Row 126(Food Program Admin. ($)). 
				NdbQuery ndbQuery88 = new NdbQuery(DataBaseName,"59117", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery88.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59117"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[126+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 126 becomes Row 127(Puerto Rico Grant 14/ ($)). 
				NdbQuery ndbQuery89 = new NdbQuery(DataBaseName,"59118", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery89.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59118"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[127+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 129 becomes Row 130(CNMI FS Grant 14/ ($)). 
				NdbQuery ndbQuery90 = new NdbQuery(DataBaseName,"55001", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery90.Sql + sql);
				sql.Replace("$ELEMENTLIST$","55001"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[130+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 130 becomes Row 131. 
				NdbQuery ndbQuery91 = new NdbQuery(DataBaseName,"51004", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery91.Sql + sql);
				sql.Replace("$ELEMENTLIST$","51004"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[131+rowIndex, 1+colIndex].Value = ColValue;
					}
				} 
				//ROW 131 becomes Row 132. 
				NdbQuery ndbQuery92 = new NdbQuery(DataBaseName,"51005", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery92.Sql + sql);
				sql.Replace("$ELEMENTLIST$","51005"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[132+rowIndex, 1+colIndex].Value = ColValue;
					}
				}   
				//ROW 132 becomes Row 133. 
				NdbQuery ndbQuery93 = new NdbQuery(DataBaseName,"51003", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery93.Sql + sql);
				sql.Replace("$ELEMENTLIST$","51003"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[133+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 135 becomes Row 136. 
				NdbQuery ndbQuery94 = new NdbQuery(DataBaseName,"60022", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery94.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60022"); 
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());		

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[136+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				

			}
			else
			{
				//ROW 8
				NdbQuery ndbQuery1 = new NdbQuery(DataBaseName,"59004", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery1.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59004"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
						
			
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
				//NdbQuery ndbQuery2 = new NdbQuery(DataBaseName,"30011", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				NdbQuery ndbQuery2 = new NdbQuery(DataBaseName,"30708", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				//
				Getsql();
				sql = new StringBuilder(ndbQuery2.Sql + sql);
				//sql.Replace("$ELEMENTLIST$","30011"); 
				sql.Replace("$ELEMENTLIST$","30708"); 
				//
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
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
				NdbQuery ndbQuery3 = new NdbQuery(DataBaseName,"60023", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery3.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60023"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
					
		
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[10+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			
				//ROW 11
				NdbQuery ndbQuery4 = new NdbQuery(DataBaseName,"30702", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery4.Sql + sql);
				sql.Replace("$ELEMENTLIST$","30702"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
					

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[11+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 12
				NdbQuery ndbQuery5 = new NdbQuery(DataBaseName,"30703", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery5.Sql + sql);
				sql.Replace("$ELEMENTLIST$","30703"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
					

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[12+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 13
				NdbQuery ndbQuery6 = new NdbQuery(DataBaseName,"27560", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery6.Sql + sql);
				sql.Replace("$ELEMENTLIST$","27560"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
								
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[13+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //Row 14 
                //add "Nutrition Education ($) 1a/" in Row 14  

                ndbQuery6 = new NdbQuery(DataBaseName, "113521", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
                Getsql();
                sql = new StringBuilder(ndbQuery6.Sql + sql);
                sql.Replace("$ELEMENTLIST$", "113521");
                sql.Replace("$time$", this.TimeArray[0].ToString());

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                        sheet1.Cells[14 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }


				//ROW 14 becomes Row 15. 
				NdbQuery ndbQuery7 = new NdbQuery(DataBaseName,"55002", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery7.Sql + sql);
				sql.Replace("$ELEMENTLIST$","55002"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
					

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[15+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 15 becomes Row 16. 
				NdbQuery ndbQuery8 = new NdbQuery(DataBaseName,"60002", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery8.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60002"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[16+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 18 becomes Row 19
				NdbQuery ndbQuery9 = new NdbQuery(DataBaseName,"1015", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery9.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1015"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[19+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 19 becomes Row 20 
				NdbQuery ndbQuery10 = new NdbQuery(DataBaseName,"1715", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery10.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1715"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[20+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 20 becomes Row 21. 
				NdbQuery ndbQuery11 = new NdbQuery(DataBaseName,"1713", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery11.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1713"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
		
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[21+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 21 becomes Row 22.
				NdbQuery ndbQuery12 = new NdbQuery(DataBaseName,"1014", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery12.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1014"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
		
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[22+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 22 becomes Row 23. 
				NdbQuery ndbQuery13 = new NdbQuery(DataBaseName,"1012", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery13.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1012"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
	
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[23+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 23 becomes Row 24. 
				NdbQuery ndbQuery14 = new NdbQuery(DataBaseName,"1013", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery14.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1013"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
		
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[24+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 24 becomes Row 25. 
				NdbQuery ndbQuery15 = new NdbQuery(DataBaseName,"1011", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery15.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1011"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
	
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[25+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 25 becomes Row 26. 
				NdbQuery ndbQuery16 = new NdbQuery(DataBaseName,"59029", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery16.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59029"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[26+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 26 becomes Row 27. 
				NdbQuery ndbQuery17 = new NdbQuery(DataBaseName,"59030", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery17.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59030"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
		
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[27+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 27 becomes Row 28. 
				NdbQuery ndbQuery18 = new NdbQuery(DataBaseName,"1044", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery18.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1044"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
		
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[28+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 28 becomes Row 29. 
				NdbQuery ndbQuery19 = new NdbQuery(DataBaseName,"1723", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery19.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1723"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
	
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[29+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 29 becomes Row 30. 
				NdbQuery ndbQuery20 = new NdbQuery(DataBaseName,"60004", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery20.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60004"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[30+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 30 becomes Row 31. 
				NdbQuery ndbQuery21 = new NdbQuery(DataBaseName,"1726", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery21.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1726"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[31+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 33 becomes Row 34. 
				NdbQuery ndbQuery22 = new NdbQuery(DataBaseName,"1075", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery22.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1075"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[34+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 34 becomes Row 35. 
				NdbQuery ndbQuery23 = new NdbQuery(DataBaseName,"1739", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery23.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1739"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
		
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[35+rowIndex, 1+colIndex].Value = ColValue;
					}
				}   
				//ROW 35 becomes Row 36. 
				NdbQuery ndbQuery24 = new NdbQuery(DataBaseName,"1743", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery24.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1743"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[36+rowIndex, 1+colIndex].Value = ColValue;
					}
				}   
				//ROW 36 becomes Row 37. 
				NdbQuery ndbQuery25 = new NdbQuery(DataBaseName,"1074", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery25.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1074"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
		
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[37+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 37 becomes Row 38. 
				NdbQuery ndbQuery26 = new NdbQuery(DataBaseName,"1072", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery26.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1072"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
	
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[38+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 38 becomes Row 39. 
				NdbQuery ndbQuery27 = new NdbQuery(DataBaseName,"1073", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery27.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1073"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
	
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[39+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 39 becomes Row 40. 
				NdbQuery ndbQuery28 = new NdbQuery(DataBaseName,"1071", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery28.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1071"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[40+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 40 becomes Row 41. 
				NdbQuery ndbQuery29 = new NdbQuery(DataBaseName,"59025", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery29.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59025"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[41+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 41 becomes Row 42. 
				NdbQuery ndbQuery30 = new NdbQuery(DataBaseName,"59026", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery30.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59026"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
		
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[42+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 42 becomes Row 43. 
				NdbQuery ndbQuery31 = new NdbQuery(DataBaseName,"60005", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery31.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60005"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
		
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[43+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 45 becomes Row 46. 
				NdbQuery ndbQuery32 = new NdbQuery(DataBaseName,"1703", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery32.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1703"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
		
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[46+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 46 becomes Row 47. 
				NdbQuery ndbQuery33 = new NdbQuery(DataBaseName,"1701", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery33.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1701"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[47+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 47 becomes Row 48
				NdbQuery ndbQuery34 = new NdbQuery(DataBaseName,"1702", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery34.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1702"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
					
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[48+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 48 becomes Row 49. 
				NdbQuery ndbQuery35 = new NdbQuery(DataBaseName,"1704", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery35.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1704"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[49+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 51 becomes Row 52.
				NdbQuery ndbQuery36 = new NdbQuery(DataBaseName,"5713", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery36.Sql + sql);
				sql.Replace("$ELEMENTLIST$","5713"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[52+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 52 becomes Row 53
				NdbQuery ndbQuery37 = new NdbQuery(DataBaseName,"5711", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery37.Sql + sql);
				sql.Replace("$ELEMENTLIST$","5711"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
					
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[53+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 53 becomes Row 54.
				NdbQuery ndbQuery38 = new NdbQuery(DataBaseName,"5705", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery38.Sql + sql);
				sql.Replace("$ELEMENTLIST$","5705"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
					
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[54+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 54 becomes Row 55. 
				NdbQuery ndbQuery39 = new NdbQuery(DataBaseName,"5737", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery39.Sql + sql);
				sql.Replace("$ELEMENTLIST$","5737"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[55+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 55 becomes Row 56.
				NdbQuery ndbQuery40 = new NdbQuery(DataBaseName,"5710", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery40.Sql + sql);
				sql.Replace("$ELEMENTLIST$","5710"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
							
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[56+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 56 becomes Row 57.
				NdbQuery ndbQuery41 = new NdbQuery(DataBaseName,"59027", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery41.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59027"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
		
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[57+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 57 becomes Row 58. 
				NdbQuery ndbQuery42 = new NdbQuery(DataBaseName,"59028", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery42.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59028"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
		
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[58+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 58 becomes Row 59. 
				NdbQuery ndbQuery43 = new NdbQuery(DataBaseName,"5712", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery43.Sql + sql);
				sql.Replace("$ELEMENTLIST$","5712"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
		
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[59+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 59 becomes Row 60. 
				NdbQuery ndbQuery44 = new NdbQuery(DataBaseName,"60010", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery44.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60010"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
		
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[60+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 60 becomes Row 61.
				NdbQuery ndbQuery45 = new NdbQuery(DataBaseName,"3702", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery45.Sql + sql);
				sql.Replace("$ELEMENTLIST$","3702"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
						
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[61+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 61 becomes Row 62. 
				NdbQuery ndbQuery46 = new NdbQuery(DataBaseName,"60012", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery46.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60012"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
					
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[62+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 64 becomes Row 65. 
				NdbQuery ndbQuery47 = new NdbQuery(DataBaseName,"4067", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery47.Sql + sql);
				sql.Replace("$ELEMENTLIST$","4067"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
	
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[65+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 65 becomes Row 66. 
				NdbQuery ndbQuery48 = new NdbQuery(DataBaseName,"4073", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery48.Sql + sql);
				sql.Replace("$ELEMENTLIST$","4073"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
	
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[66+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 66 becomes Row 67. 
				NdbQuery ndbQuery49 = new NdbQuery(DataBaseName,"4085", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery49.Sql + sql);
				sql.Replace("$ELEMENTLIST$","4085"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
					
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[67+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 67 becomes Row 68. 
				NdbQuery ndbQuery50 = new NdbQuery(DataBaseName,"4704", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery50.Sql + sql);
				sql.Replace("$ELEMENTLIST$","4704"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
						
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[68+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 68 becomes Row 69. 
				NdbQuery ndbQuery51 = new NdbQuery(DataBaseName,"4029", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery51.Sql + sql);
				sql.Replace("$ELEMENTLIST$","4029"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[69+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 69 becomes Row 70.
				NdbQuery ndbQuery52 = new NdbQuery(DataBaseName,"4030", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery52.Sql + sql);
				sql.Replace("$ELEMENTLIST$","4030"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[70+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 70 becomes Row 71(Total Commodity Cost ($)). 
				NdbQuery ndbQuery53 = new NdbQuery(DataBaseName,"60015", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery53.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60015"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[71+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 71 becomes Row 72(Cash Reimbursement ($)). 
				NdbQuery ndbQuery54 = new NdbQuery(DataBaseName,"4902", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery54.Sql + sql);
				sql.Replace("$ELEMENTLIST$","4902"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
		
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[72+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 72 becomes Row 73(Administrative Cost ($)). 
				NdbQuery ndbQuery55 = new NdbQuery(DataBaseName,"3701", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery55.Sql + sql);
				sql.Replace("$ELEMENTLIST$","3701"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[73+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 73 becomes Row 74(Total SFSP Cost ($)). 
				NdbQuery ndbQuery56 = new NdbQuery(DataBaseName,"60016", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery56.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60016"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[74+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 76 becomes Row 77(State Admin. Expenses ($)). 
				NdbQuery ndbQuery57 = new NdbQuery(DataBaseName,"3629", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery57.Sql + sql);
				sql.Replace("$ELEMENTLIST$","3629"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[77+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 77 becomes Row 78(Nutrition Education & Training ($)). 
				NdbQuery ndbQuery58 = new NdbQuery(DataBaseName,"34042", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery58.Sql + sql);
				sql.Replace("$ELEMENTLIST$","34042"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[78+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 78 becomes Row 79(Miscellaneous ($)). 
				NdbQuery ndbQuery59 = new NdbQuery(DataBaseName,"59086", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery59.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59086"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[79+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 81 becomes Row 82(Total Participation). 
				NdbQuery ndbQuery60 = new NdbQuery(DataBaseName,"48755", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery60.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48755"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
					
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[82+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 82 becomes Row 83 (Women). 
				NdbQuery ndbQuery61 = new NdbQuery(DataBaseName,"48752", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery61.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48752"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			

			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[83+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 83 becomes Row 84(Infants). 
				NdbQuery ndbQuery62 = new NdbQuery(DataBaseName,"48753", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery62.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48753"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
						
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[84+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 84 becomes Row 85(Children). 
				NdbQuery ndbQuery63 = new NdbQuery(DataBaseName,"48754", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery63.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48754"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[85+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 85 becomes Row 86(Food Cost ($)). 
				NdbQuery ndbQuery64 = new NdbQuery(DataBaseName,"48026", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery64.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48026"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[86+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 86 becomes Row 87(Administrative Cost ($)).
				NdbQuery ndbQuery65 = new NdbQuery(DataBaseName,"48549", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery65.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48549"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[87+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 87 becomes Row 88 (Total WIC Cost ($)).
				NdbQuery ndbQuery66 = new NdbQuery(DataBaseName,"48711", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery66.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48711"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[88+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 88 becomes Row 89 (Avg. Food Cost/Person ($))
				NdbQuery ndbQuery67 = new NdbQuery(DataBaseName,"48707", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery67.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48707"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
						
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[89+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 91 becomes Row 92 (Total Participation (Avg)). 
				NdbQuery ndbQuery68 = new NdbQuery(DataBaseName,"8703", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery68.Sql + sql);
				sql.Replace("$ELEMENTLIST$","8703"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
							
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[92+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 92 becomes Row 93(Food Cost ($)). 
				NdbQuery ndbQuery69 = new NdbQuery(DataBaseName,"8705", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery69.Sql + sql);
				sql.Replace("$ELEMENTLIST$","8705"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[93+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 93 becomes Row 94(Administrative Cost ($)). 
				NdbQuery ndbQuery70 = new NdbQuery(DataBaseName,"10021", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery70.Sql + sql);
				sql.Replace("$ELEMENTLIST$","10021"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[94+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 94 becomes Row 95(Other Costs ($)). 
				NdbQuery ndbQuery95 = new NdbQuery(DataBaseName,"55006", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery95.Sql + sql);
				sql.Replace("$ELEMENTLIST$","55006"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[95+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 95 becomes Row 96 (Total CSFP Cost ($)). 
				NdbQuery ndbQuery71 = new NdbQuery(DataBaseName,"8706", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery71.Sql + sql);
				sql.Replace("$ELEMENTLIST$","8706"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[96+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 98 becomes Row 99(Total Participation (Avg)). 
				NdbQuery ndbQuery72 = new NdbQuery(DataBaseName,"16003", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery72.Sql + sql);
				sql.Replace("$ELEMENTLIST$","16003"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[99+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 99 becomes Row 100 (Food Cost ($)). 
				NdbQuery ndbQuery73 = new NdbQuery(DataBaseName,"16702", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery73.Sql + sql);
				sql.Replace("$ELEMENTLIST$","16702"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[100+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 100 becomes Row 101 (Administrative Cost ($)). 
				NdbQuery ndbQuery74 = new NdbQuery(DataBaseName,"17542", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery74.Sql + sql);
				sql.Replace("$ELEMENTLIST$","17542"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[101+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 101 added to include 18021 as a result of CER 1334 becomes Row 102 (Nutrition Education & Training ($)). 
				NdbQuery ndbQuery99 = new NdbQuery(DataBaseName,"18021", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery99.Sql + sql);
				sql.Replace("$ELEMENTLIST$","18021"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[102+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 102 becomes Row 103(Other Costs ($)). 
				NdbQuery ndbQuery96 = new NdbQuery(DataBaseName,"55005", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery96.Sql + sql);
				sql.Replace("$ELEMENTLIST$","55005"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[103+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 103 becomes Row 104(Total FDPIR Cost ($)). 
				NdbQuery ndbQuery75 = new NdbQuery(DataBaseName,"60008", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery75.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60008"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[104+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 106 becomes Row 107(Total Meals Served). 
				NdbQuery ndbQuery76 = new NdbQuery(DataBaseName,"60019", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery76.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60019"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[107+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 107 becomes Row 108(Food / Total NPE Cost ($)). 
				NdbQuery ndbQuery77 = new NdbQuery(DataBaseName,"60009,0", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery77.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60009,0"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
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
				NdbQuery ndbQuery78 = new NdbQuery(DataBaseName,"50167", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery78.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50167"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[112+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 112 becomes Row 113 (Food Cost ($)). 
				NdbQuery ndbQuery79 = new NdbQuery(DataBaseName,"50161", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery79.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50161"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[113+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 113 becomes Row 114(Administrative Cost ($)). 
				NdbQuery ndbQuery80 = new NdbQuery(DataBaseName,"41544", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery80.Sql + sql);
				sql.Replace("$ELEMENTLIST$","41544"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[114+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 114 becomes Row 115(Total TEFAP Cost ($)). 
				NdbQuery ndbQuery81 = new NdbQuery(DataBaseName,"50733", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery81.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50733"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[115+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 117 becomes Row 118(Summer Camps 12/ ($)). 
				NdbQuery ndbQuery82 = new NdbQuery(DataBaseName,"50728", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery82.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50728"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[118+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 118 becomes Row 119(Charitable Institutions 12/ ($)). 
				NdbQuery ndbQuery83 = new NdbQuery(DataBaseName,"50727", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery83.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50727"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[119+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 119 becomes Row 120(Disaster Feeding ($)). 
				NdbQuery ndbQuery84 = new NdbQuery(DataBaseName,"50729", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery84.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50729"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[120+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 120 becomes Row 121(Soup Kitchens 13/ ($)). 
				NdbQuery ndbQuery85 = new NdbQuery(DataBaseName,"50731", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery85.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50731"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
						
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[121+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 121 becomes Row 122(Food Banks ($)).
				NdbQuery ndbQuery86 = new NdbQuery(DataBaseName,"50732", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery86.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50732"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[122+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 122 becomes Row 123(Other ($)). 
				NdbQuery ndbQuery87 = new NdbQuery(DataBaseName,"50730", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery87.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50730"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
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
				NdbQuery ndbQuery90 = new NdbQuery(DataBaseName,"55001", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery90.Sql + sql);
				sql.Replace("$ELEMENTLIST$","55001"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
					
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[126+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 126 becomes Row 127 (Puerto Rico Grant 14/ ($)). 
				NdbQuery ndbQuery91 = new NdbQuery(DataBaseName,"51004", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery91.Sql + sql);
				sql.Replace("$ELEMENTLIST$","51004"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[127+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 127 becomes Row 128(CNMI FS Grant 14/ ($)). 
				NdbQuery ndbQuery92 = new NdbQuery(DataBaseName,"51005", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery92.Sql + sql);
				sql.Replace("$ELEMENTLIST$","51005"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[128+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 128 becomes Row 129 (American Samoa FS Grant 14/ ($)). 
				NdbQuery ndbQuery93 = new NdbQuery(DataBaseName,"51003", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery93.Sql + sql);
				sql.Replace("$ELEMENTLIST$","51003"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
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
				NdbQuery ndbQuery94 = new NdbQuery(DataBaseName,"51007", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery94.Sql + sql);
				sql.Replace("$ELEMENTLIST$","51007"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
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
				NdbQuery ndbQuery97 = new NdbQuery(DataBaseName,"51006", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery97.Sql + sql);
				sql.Replace("$ELEMENTLIST$","51006"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[131+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 133 to 140 for ARRA

                //ROW 133 becomes Row 134(RA-SNAP-State Admin Expenses ($)). 
				NdbQuery ndbQuery100 = new NdbQuery(DataBaseName,"87560", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery100.Sql + sql);

				sql.Replace("$ELEMENTLIST$","87560");
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			
				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++){
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++){
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

						if(ColValue == "0.0000"){
							ColValue = "--";
							ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex+1]]="";
						}
						sheet1.Cells[134+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 134 becomes Row 135(RA-FDPIR ($)). 
				NdbQuery ndbQuery101 = new NdbQuery(DataBaseName,"80521", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery101.Sql + sql);

				sql.Replace("$ELEMENTLIST$","80521");
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			
				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++){
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++){
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

						if(ColValue == "0.0000"){
							ColValue = "--";
							ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex+1]]="";
						}
						sheet1.Cells[135+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 135 becomes Row 136(RA-CN-NSLP ($)). 
				NdbQuery ndbQuery102 = new NdbQuery(DataBaseName,"79521", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery102.Sql + sql);

				sql.Replace("$ELEMENTLIST$","79521");
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			
				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++){
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++){
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

						if(ColValue == "0.0000"){
							ColValue = "--";
							ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex+1]]="";
						}
						sheet1.Cells[136+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 136 becomes Row 137(RA-TEFAP Admin ($)). 
				NdbQuery ndbQuery103 = new NdbQuery(DataBaseName,"86544", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery103.Sql + sql);

				sql.Replace("$ELEMENTLIST$","86544");
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			
				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++){
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++){
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

						if(ColValue == "0.0000"){
							ColValue = "--";
							ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex+1]]="";
						}
						sheet1.Cells[137+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 137 becomes Row 138(RA-WIC-EBT ($)). 
				NdbQuery ndbQuery104 = new NdbQuery(DataBaseName,"81521", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery104.Sql + sql);

				sql.Replace("$ELEMENTLIST$","81521");
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			
				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++){
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++){
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

						if(ColValue == "0.0000"){
							ColValue = "--";
							ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex+1]]="";
						}
						sheet1.Cells[138+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 138 becomes Row 139(RA-WIC-MISC ($)). 
				NdbQuery ndbQuery105 = new NdbQuery(DataBaseName,"82521", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery105.Sql + sql);

				sql.Replace("$ELEMENTLIST$","82521");
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			
				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++){
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++){
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

						if(ColValue == "0.0000"){
							ColValue = "--";
							ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex+1]]="";
						}
						sheet1.Cells[139+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 139 becomes Row 140(RA-WIC-SAM ($)). 
				NdbQuery ndbQuery106 = new NdbQuery(DataBaseName,"83521", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery106.Sql + sql);

				sql.Replace("$ELEMENTLIST$","83521");
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			
				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++){
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++){
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

						if(ColValue == "0.0000"){
							ColValue = "--";
							ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex+1]]="";
						}
						sheet1.Cells[140+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 140 becomes Row 141(ARRA excluding SNAP Issuance and WIC Contingency Funds ($)).
				NdbQuery ndbQuery107 = new NdbQuery(DataBaseName,"60028", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery107.Sql + sql);

				sql.Replace("$ELEMENTLIST$","60028");
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			
				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

						if(ColValue == "0.0000"){
							ColValue = "--";
							ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex+1]]="";
						}
						sheet1.Cells[141+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 143 becomes Row 144 (Grand Total ($)).
				NdbQuery ndbQuery98 = new NdbQuery(DataBaseName,"60022", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery98.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60022"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
							
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[144+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

                //ROW 146 becomes Row 147(Entitlement Foods ($)). 
				NdbQuery ndbQuery88 = new NdbQuery(DataBaseName,"59117", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery88.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59117"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
			
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[147+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 147 becomes Row (148 Bonus Foods ($)). 
				NdbQuery ndbQuery89 = new NdbQuery(DataBaseName,"59118", TimeList, "-8,-7,-6,-5,-4,-3,-2,-1,0");
				Getsql();
				sql = new StringBuilder(ndbQuery89.Sql + sql);
				sql.Replace("$ELEMENTLIST$","59118"); 
				sql.Replace("$time$",this.TimeArray[0].ToString());
				
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[148+rowIndex, 1+colIndex].Value = ColValue;
					}
				} 

			}
			
					
			//System.Runtime.InteropServices.Marshal.ReleaseComObject(xlw);
			SetFooter();
			return xlApp;
	
		}

		protected override void GetTimeList() 
		{
			int FY,FQ;
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			this.TimeList = timeIn[0];
			
			if (TimeList.ToUpper().IndexOf("Q")>0) 
			{	
				
				this.TimeList = timeIn[0];
                  
				FY = Int32.Parse(timeIn[0].Substring(0,4));
				FQ = Int32.Parse(timeIn[0].Substring(5,1));
				this.TimeArray = new int[2] {FY,FQ};
				reportType = "Q";
			}
			else
			{
				
				int time = Convert.ToInt32(timeIn[0]);
               	this.TimeList = time.ToString();
				this.TimeArray = new int[1] {time};
				reportType = "Other";
			}
			
									
		}

		protected override void GetLocationList() 
		{
			//this.LocationList = "0";
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}

	}
}
