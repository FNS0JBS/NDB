/*
 * NdbSF5
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSF5.cs 2     6/04/13 4:06p Jshi $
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
	/// Summary description for NdbSF5.
	/// </summary>
	public class NdbSF5 : NdbReport 
	{
		string  reportType;
		StringBuilder sql;
		StringBuilder sql1;
		StringBuilder sql2;
		StringBuilder sql3;
		StringBuilder sql4;
		StringBuilder sql5;
		StringBuilder sql6;
		StringBuilder sql7;
		StringBuilder sql8;
		

		public NdbSF5() 
		{
		}
		
		public void Get8sql()
		{	
			if (reportType.Equals("Q"))
			{
				sql = new StringBuilder(
                    @"SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 9) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 9) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 9) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 9) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 23) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 23) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 23) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 23) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 25) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 25) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 25) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 25) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 33) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 33) THEN MM.CellValue ELSE NULL END)) END,      
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 33) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 33) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 36) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 36) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 36) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 36) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 44) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 44) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 44) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 44) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 50) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 50) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 50) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 50) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 52) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 52) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 52) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 52) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -8) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -8) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -8) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -8) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
                      HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$");
			}
			else
			{
				sql = new StringBuilder(
                    @"SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 9) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 9) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 9) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 9) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 23) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 23) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 23) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 23) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 25) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 25) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 25) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 25) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 33) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 33) THEN MM.CellValue ELSE NULL END)) END,      
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 33) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 33) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 36) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 36) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 36) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 36) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 44) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 44) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 44) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 44) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 50) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 50) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 50) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 50) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 52) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 52) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 52) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 52) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -8) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -8) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -8) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -8) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.TIMEID
            HAVING MM.TIMEID = $time$ ");
			}
		}
   		
		public void Get7sql()
		{
			if (reportType.Equals("Q"))
			{
				sql = new StringBuilder(@"
 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 10) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 10) THEN MM.CellValue ELSE NULL END)) END, 
	 CASE WHEN SUM(CASE WHEN (MM.LocationId = 10) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 10) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 11) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 11) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 11) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 11) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 24) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 24) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 24) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 24) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 34) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 34) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 34) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 34) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 42) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 42) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 42) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 42) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 43) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 43) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 43) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 43) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 51) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 51) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 51) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 51) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 54) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 54) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 54) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 54) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -7) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -7) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -7) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -7) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
                      HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$");
			}
			else
			{
				sql = new StringBuilder(@"
 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 10) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 10) THEN MM.CellValue ELSE NULL END)) END, 
	 CASE WHEN SUM(CASE WHEN (MM.LocationId = 10) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 10) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 11) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 11) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 11) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 11) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 24) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 24) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 24) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 24) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 34) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 34) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 34) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 34) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 42) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 42) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 42) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 42) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 43) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 43) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 43) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 43) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 51) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 51) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 51) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 51) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 54) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 54) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 54) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 54) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -7) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -7) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -7) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -7) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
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

		public void Get6sql()
		{
			if (reportType.Equals("Q"))
			{
				sql = new StringBuilder(@"
 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 1) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 1) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 1) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 1) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 12) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 12) THEN MM.CellValue ELSE NULL END)) END, 
      CASE WHEN SUM(CASE WHEN (MM.LocationId = 12) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
      WHEN SUM(CASE WHEN (MM.LocationId = 12) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 13) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 13) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 13) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 13) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 21) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 21) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 21) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 21) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 28) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 28) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 28) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 28) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 37) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 37) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 37) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 37) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 45) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 45) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 45) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 45) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 47) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 47) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 47) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 47) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -6) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -6) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -6) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -6) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
                      HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$");
			}
			else
			{
				sql = new StringBuilder(@"
 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 1) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 1) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 1) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 1) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 12) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 12) THEN MM.CellValue ELSE NULL END)) END, 
      CASE WHEN SUM(CASE WHEN (MM.LocationId = 12) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
      WHEN SUM(CASE WHEN (MM.LocationId = 12) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 13) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 13) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 13) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 13) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 21) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 21) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 21) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 21) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 28) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 28) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 28) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 28) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 37) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 37) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 37) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 37) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 45) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 45) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 45) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 45) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 47) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 47) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 47) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 47) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -6) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -6) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -6) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -6) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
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

		public void Get5sql()
		{
			if (reportType.Equals("Q"))
			{
				sql = new StringBuilder(@"
 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 17) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 17) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 17) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 17) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 18) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 18) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 18) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 18) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 19) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 19) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 19) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 19) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 26) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 26) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 26) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 26) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 27) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 27) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 27) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 27) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 39) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 39) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 39) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 39) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 55) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 55) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 55) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 55) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -5) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -5) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -5) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -5) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
                      HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$");
			}
			else
			{
				sql = new StringBuilder(@"
 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 17) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 17) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 17) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 17) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 18) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 18) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 18) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 18) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 19) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 19) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 19) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 19) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 26) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 26) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 26) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 26) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 27) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 27) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 27) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 27) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 39) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 39) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 39) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 39) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 55) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 55) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 55) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 55) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -5) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -5) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -5) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -5) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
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

		public void Get4sql()
		{
			if (reportType.Equals("Q"))
			{
				sql = new StringBuilder(@"
 			SELECT NN.ElementId,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 4) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 4) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 4) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 4) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 5) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 5) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 5) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 5) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 22) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 22) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 22) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 22) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 35) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 35) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 35) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 35) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 40) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 40) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 40) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 40) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 48) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 48) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 48) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 48) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 49) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 49) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 49) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 49) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -4) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -4) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -4) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -4) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
                      HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$");
			}
			else
			{
				sql = new StringBuilder(@"
 			SELECT NN.ElementId,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 4) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 4) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 4) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 4) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 5) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 5) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 5) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 5) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 22) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 22) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 22) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 22) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 35) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 35) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 35) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 35) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 40) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 40) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 40) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 40) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 48) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 48) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 48) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 48) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 49) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 49) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 49) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 49) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -4) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -4) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -4) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -4) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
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

		public void Get3sql()
		{
			if (reportType.Equals("Q"))
			{
				sql = new StringBuilder(@"
 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 8) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 8) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 8) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 8) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 20) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 20) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 20) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 20) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 29) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 29) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 29) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 29) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 30) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 30) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 30) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 30) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 31) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 31) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 31) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 31) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 38) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 38) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 38) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 38) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 46) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 46) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 46) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 46) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 56) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 56) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 56) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 56) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -3) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -3) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -3) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -3) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
                      HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$");
			}
			else
			{
				sql = new StringBuilder(@"
 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 8) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 8) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 8) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 8) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 20) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 20) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 20) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 20) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 29) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 29) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 29) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 29) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 30) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 30) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 30) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 30) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 31) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 31) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 31) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 31) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 38) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 38) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 38) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 38) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 46) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 46) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 46) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 46) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 56) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 56) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 56) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 56) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -3) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -3) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -3) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -3) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.TIMEID
            HAVING MM.TIMEID = $time$  ");
            
			}
		}

		public void Get2sql() 
		{
			if (reportType.Equals("Q"))
			{
				sql = new StringBuilder(@"
 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 2) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 2) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 2) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 2) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 3) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 3) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 3) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 3) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 6) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 6) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 6) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 6) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 14) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 14) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 14) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 14) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 15) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 15) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 15) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 15) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 16) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 16) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 16) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 16) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 32) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 32) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 32) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 32) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 41) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 41) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 41) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 41) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 53) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 53) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 53) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 53) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,  
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 75) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 75) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 75) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 75) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -2) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -2) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -2) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -2) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END 
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
                      HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$");
			}
			else
			{
				sql = new StringBuilder(@"
 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 2) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 2) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 2) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 2) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 3) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 3) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 3) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 3) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 6) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 6) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 6) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 6) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 14) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 14) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 14) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 14) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 15) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 15) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 15) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 15) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 16) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 16) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 16) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 16) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 32) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 32) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 32) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 32) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 41) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 41) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 41) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 41) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 53) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 53) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 53) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 53) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,  
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 75) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 75) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 75) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 75) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -2) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -2) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -2) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -2) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END 
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.TIMEID
            HAVING MM.TIMEID = $time$ ");
             
			}
		}
      
		public void Get1sql() 
		{
			if (reportType.Equals("Q"))
			{
				sql = new StringBuilder(@"
 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 80) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 80) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 80) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 80) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 81) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 81) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 81) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 81) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 82) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 82) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 82) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 82) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 85) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 85) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 85) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 85) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -1) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -1) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -1) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -1) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
                      HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$");
			}
			else
			{
				sql = new StringBuilder(@"
 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 80) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 80) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 80) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 80) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 81) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 81) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 81) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 81) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 82) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 82) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 82) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 82) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 85) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 85) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 85) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 85) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -1) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -1) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -1) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -1) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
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


        //The functions added below is to fix Cer 1144 for Row 9, 81, 91 and 97.
		public void Get8_AVG_sql()
        {	
			if (reportType.Equals("Q"))
			{
				sql = new StringBuilder(
                    @"
                     Update @MeasureTime
                     SET Cellvalue = (Select Sum(Cellvalue) From @MeasureTime Where LocationId not in(-8,0))
                     Where LocationId=-8

             SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 9) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 9) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 9) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 9) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 23) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 23) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 23) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 23) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 25) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 25) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 25) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 25) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 33) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 33) THEN MM.CellValue ELSE NULL END)) END,      
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 33) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 33) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 36) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 36) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 36) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 36) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 44) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 44) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 44) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 44) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 50) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 50) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 50) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 50) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 52) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 52) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 52) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 52) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,


 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -8) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -8) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -8) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -8) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
                      HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$");
			}
			else
			{
				sql = new StringBuilder(
                    @"
                     Update @MeasureTime
                     SET Cellvalue = (Select Sum(Cellvalue) From @MeasureTime Where LocationId not in(-8,0))
                     Where LocationId=-8


             SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 9) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 9) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 9) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 9) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 23) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 23) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 23) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 23) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 25) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 25) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 25) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 25) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 33) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 33) THEN MM.CellValue ELSE NULL END)) END,      
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 33) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 33) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 36) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 36) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 36) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 36) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 44) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 44) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 44) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 44) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 50) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 50) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 50) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 50) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 52) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 52) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 52) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 52) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -8) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -8) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -8) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -8) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.TIMEID
            HAVING MM.TIMEID = $time$ ");
			}
		}
   		
        public void Get7_AVG_sql()
		{
			if (reportType.Equals("Q"))
			{
				sql = new StringBuilder(@"

                      Update @MeasureTime
                     SET Cellvalue = (Select Sum(Cellvalue) From @MeasureTime Where LocationId not in(-7,0))
                     Where LocationId=-7


 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 10) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 10) THEN MM.CellValue ELSE NULL END)) END, 
	 CASE WHEN SUM(CASE WHEN (MM.LocationId = 10) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 10) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 11) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 11) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 11) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 11) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 24) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 24) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 24) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 24) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 34) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 34) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 34) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 34) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 42) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 42) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 42) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 42) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 43) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 43) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 43) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 43) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 51) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 51) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 51) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 51) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 54) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 54) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 54) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 54) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -7) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -7) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -7) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -7) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
                      HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$");
			}
			else
			{
            sql = new StringBuilder(@"
             Update @MeasureTime
                     SET Cellvalue = (Select Sum(Cellvalue) From @MeasureTime Where LocationId not in(-7,0))
                     Where LocationId=-7


 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 10) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 10) THEN MM.CellValue ELSE NULL END)) END, 
	 CASE WHEN SUM(CASE WHEN (MM.LocationId = 10) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 10) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 11) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 11) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 11) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 11) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 24) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 24) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 24) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 24) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 34) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 34) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 34) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 34) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
 CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 42) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 42) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 42) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 42) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 43) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 43) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 43) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 43) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 51) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 51) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 51) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 51) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 54) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 54) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 54) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 54) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -7) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -7) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -7) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -7) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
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

		public void Get6_AVG_sql()
		{
			if (reportType.Equals("Q"))
			{
				sql = new StringBuilder(@"
                 Update @MeasureTime
                     SET Cellvalue = (Select Sum(Cellvalue) From @MeasureTime Where LocationId not in(-6,0))
                     Where LocationId=-6


 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 1) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 1) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 1) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 1) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 12) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 12) THEN MM.CellValue ELSE NULL END)) END, 
      CASE WHEN SUM(CASE WHEN (MM.LocationId = 12) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
      WHEN SUM(CASE WHEN (MM.LocationId = 12) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 13) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 13) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 13) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 13) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 21) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 21) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 21) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 21) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 28) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 28) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 28) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 28) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 37) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 37) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 37) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 37) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 45) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 45) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 45) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 45) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 47) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 47) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 47) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 47) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -6) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -6) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -6) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -6) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
                      HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$");
			}
			else
			{
				sql = new StringBuilder(@"
                 Update @MeasureTime
                     SET Cellvalue = (Select Sum(Cellvalue) From @MeasureTime Where LocationId not in(-6,0))
                     Where LocationId=-6


 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 1) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 1) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 1) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 1) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 12) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 12) THEN MM.CellValue ELSE NULL END)) END, 
      CASE WHEN SUM(CASE WHEN (MM.LocationId = 12) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
      WHEN SUM(CASE WHEN (MM.LocationId = 12) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 13) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 13) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 13) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 13) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 21) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 21) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 21) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 21) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 28) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 28) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 28) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 28) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 37) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 37) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 37) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 37) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 45) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 45) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 45) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 45) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 47) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 47) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 47) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 47) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -6) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -6) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -6) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -6) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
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

		public void Get5_AVG_sql()
		{
			if (reportType.Equals("Q"))
			{
				sql = new StringBuilder(@"
                 Update @MeasureTime
                     SET Cellvalue = (Select Sum(Cellvalue) From @MeasureTime Where LocationId not in(-5,0))
                     Where LocationId=-5


 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 17) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 17) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 17) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 17) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 18) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 18) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 18) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 18) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 19) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 19) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 19) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 19) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 26) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 26) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 26) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 26) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 27) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 27) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 27) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 27) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 39) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 39) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 39) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 39) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 55) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 55) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 55) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 55) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -5) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -5) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -5) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -5) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
                      HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$");
			}
			else
			{
				sql = new StringBuilder(@"

                 Update @MeasureTime
                     SET Cellvalue = (Select Sum(Cellvalue) From @MeasureTime Where LocationId not in(-5,0))
                     Where LocationId=-5


 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 17) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 17) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 17) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 17) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 18) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 18) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 18) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 18) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 19) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 19) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 19) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 19) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 26) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 26) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 26) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 26) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 27) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 27) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 27) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 27) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 39) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 39) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 39) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 39) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 55) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 55) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 55) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 55) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -5) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -5) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -5) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -5) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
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

		public void Get4_AVG_sql()
		{
			if (reportType.Equals("Q"))
			{
				sql = new StringBuilder(@"
                 Update @MeasureTime
                     SET Cellvalue = (Select Sum(Cellvalue) From @MeasureTime Where LocationId not in(-4,0))
                     Where LocationId=-4

 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 4) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 4) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 4) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 4) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 5) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 5) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 5) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 5) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 22) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 22) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 22) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 22) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 35) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 35) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 35) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 35) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 40) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 40) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 40) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 40) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 48) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 48) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 48) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 48) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 49) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 49) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 49) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 49) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -4) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -4) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -4) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -4) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
                      HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$");
			}
			else
			{
				sql = new StringBuilder(@"
                 Update @MeasureTime
                     SET Cellvalue = (Select Sum(Cellvalue) From @MeasureTime Where LocationId not in(-4,0))
                     Where LocationId=-4


 			SELECT NN.ElementId,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 4) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 4) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 4) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 4) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 5) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 5) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 5) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 5) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 22) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 22) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 22) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 22) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 35) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 35) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 35) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 35) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 40) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 40) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 40) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 40) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 48) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 48) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 48) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 48) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 49) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 49) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 49) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 49) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -4) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -4) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -4) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -4) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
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

		public void Get3_AVG_sql()
		{
			if (reportType.Equals("Q"))
			{
				sql = new StringBuilder(@"
                 Update @MeasureTime
                     SET Cellvalue = (Select Sum(Cellvalue) From @MeasureTime Where LocationId not in(-3,0))
                     Where LocationId=-3


 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 8) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 8) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 8) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 8) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 20) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 20) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 20) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 20) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 29) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 29) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 29) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 29) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 30) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 30) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 30) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 30) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 31) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 31) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 31) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 31) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 38) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 38) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 38) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 38) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 46) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 46) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 46) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 46) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 56) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 56) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 56) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 56) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -3) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -3) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -3) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -3) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
                      HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$");
			}
			else
			{
				sql = new StringBuilder(@"
                 Update @MeasureTime
                     SET Cellvalue = (Select Sum(Cellvalue) From @MeasureTime Where LocationId not in(-3,0))
                     Where LocationId=-3


 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 8) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 8) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 8) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 8) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 20) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 20) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 20) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 20) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 29) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 29) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 29) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 29) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 30) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 30) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 30) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 30) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 31) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 31) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 31) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 31) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 38) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 38) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 38) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 38) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 46) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 46) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 46) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 46) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 56) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 56) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 56) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 56) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -3) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -3) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -3) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -3) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.TIMEID
            HAVING MM.TIMEID = $time$  ");
            
			}
		}

		public void Get2_AVG_sql() 
		{
			if (reportType.Equals("Q"))
			{
				sql = new StringBuilder(@"
                 Update @MeasureTime
                     SET Cellvalue = (Select Sum(Cellvalue) From @MeasureTime Where LocationId not in(-2,0))
                     Where LocationId=-2


 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 2) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 2) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 2) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 2) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 3) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 3) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 3) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 3) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,

CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 6) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 6) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 6) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 6) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 14) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 14) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 14) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 14) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 15) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 15) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 15) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 15) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 16) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 16) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 16) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 16) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 32) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 32) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 32) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 32) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 41) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 41) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 41) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 41) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 53) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 53) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 53) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 53) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,  
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 75) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 75) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 75) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 75) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -2) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -2) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -2) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -2) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END 
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
                      HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$");
			}
			else
			{
				sql = new StringBuilder(@"
                 Update @MeasureTime
                     SET Cellvalue = (Select Sum(Cellvalue) From @MeasureTime Where LocationId not in(-2,0))
                     Where LocationId=-2

 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 2) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 2) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 2) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 2) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 3) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 3) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 3) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 3) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 6) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 6) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 6) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 6) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 14) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 14) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 14) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 14) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 15) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 15) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 15) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 15) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 16) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 16) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 16) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 16) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 32) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 32) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 32) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 32) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 41) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 41) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 41) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 41) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 53) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 53) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 53) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 53) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,  
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 75) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 75) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 75) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 75) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -2) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -2) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -2) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -2) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END 
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.TIMEID
            HAVING MM.TIMEID = $time$ ");
             
			}
		}
      
		public void Get1_AVG_sql() 
		{
			if (reportType.Equals("Q"))
			{
				sql = new StringBuilder(@"
                 Update @MeasureTime
                     SET Cellvalue = (Select Sum(Cellvalue) From @MeasureTime Where LocationId not in(-1,0))
                     Where LocationId=-1


 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 80) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 80) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 80) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 80) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 81) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 81) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 81) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 81) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 82) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 82) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 82) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 82) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 85) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 85) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 85) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 85) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -1) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -1) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -1) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -1) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
            FROM (
			SELECT * FROM @MeasureTime
			) MM RIGHT JOIN (
			SELECT * FROM FSplitElement('$ELEMENTLIST$')
			) NN ON MM.ElementId = NN.ElementId
			GROUP BY NN.ElementId,MM.FiscalYear,MM.FiscalQuarter
                      HAVING MM.FiscalYear = $time1$ and MM.FiscalQuarter = $time2$");
			}
			else
			{
				sql = new StringBuilder(@"
                 Update @MeasureTime
                     SET Cellvalue = (Select Sum(Cellvalue) From @MeasureTime Where LocationId not in(-1,0))
                     Where LocationId=-1

 			SELECT NN.ElementId,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 80) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 80) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 80) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 80) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 81) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 81) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 81) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 81) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 82) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 82) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 82) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 82) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 85) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 85) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 85) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 85) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -1) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = -1) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = -1) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = -1) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END,
CASE WHEN CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) IS NULL THEN '--' 
ELSE CONVERT(varchar(100),SUM(CASE WHEN (MM.LocationId = 0) THEN MM.CellValue ELSE NULL END)) END, 
     CASE WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsUserEstimate ELSE 0 END) > 0 THEN 'b'
     WHEN SUM(CASE WHEN (MM.LocationId = 0) THEN MM.IsSystemEstimate ELSE 0 END) > 0 THEN 'a' ELSE NULL END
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
			xlw.Open(System.Web.HttpContext.Current.Request.MapPath("template/SF5.xlsx"));
			xlw.set_DataSource("location", 65000, this.LocationList);
			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			
			if((this.LocationIn).Equals("-8,"))
			{
				//NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30006", TimeList,LocationList);
				NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30706", TimeList,LocationList);
				//
				Get8sql();
				if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
					(NdbUser.ShowAnalysisToCurrentMonth()))
				{
					Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
					sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + sql);
				}
				else
					sql = new StringBuilder(ndbQuery.Sql + sql);
 			
				//sql.Replace("$ELEMENTLIST$","30006");
				sql.Replace("$ELEMENTLIST$","30706");
				//
				if (reportType.Equals("Q"))
				{
					sql.Replace("$time1$",this.TimeArray[0].ToString());
					sql.Replace("$time2$",this.TimeArray[1].ToString());
				}
				else
				{
					sql.Replace("$time$", this.TimeArray[0].ToString());
				}

			}	
			if((this.LocationIn).Equals("-7,"))
			{
				//NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30006", TimeList,LocationList);
				NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30706", TimeList,LocationList);
				//
				Get7sql();
				if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
					(NdbUser.ShowAnalysisToCurrentMonth()))
				{
					Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
					sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + sql);
				}
				else
					sql = new StringBuilder(ndbQuery.Sql + sql);
 			
				//sql.Replace("$ELEMENTLIST$","30006");
				sql.Replace("$ELEMENTLIST$","30706");
				//
				if (reportType.Equals("Q"))
				{
					sql.Replace("$time1$",this.TimeArray[0].ToString());
					sql.Replace("$time2$",this.TimeArray[1].ToString());
				}
				else
				{
					sql.Replace("$time$", this.TimeArray[0].ToString());
				}
			}
			if((this.LocationIn).Equals("-6,"))
			{
				//NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30006", TimeList,LocationList);
				NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30706", TimeList,LocationList);
				//
				Get6sql();
				if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
					(NdbUser.ShowAnalysisToCurrentMonth()))
				{
					Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
					sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + sql);
				}
				else
					sql = new StringBuilder(ndbQuery.Sql + sql);
 			
				//sql.Replace("$ELEMENTLIST$","30006");
				sql.Replace("$ELEMENTLIST$","30706");
				//
				if (reportType.Equals("Q"))
				{
					sql.Replace("$time1$",this.TimeArray[0].ToString());
					sql.Replace("$time2$",this.TimeArray[1].ToString());
				}
				else
				{
					sql.Replace("$time$", this.TimeArray[0].ToString());
				}
			}
			if((this.LocationIn).Equals("-5,"))
			{
				//NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30006", TimeList,LocationList);
				NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30706", TimeList,LocationList);
				//
				Get5sql();
				if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
					(NdbUser.ShowAnalysisToCurrentMonth()))
				{
					Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
					sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + sql);
				}
				else
					sql = new StringBuilder(ndbQuery.Sql + sql);
 			
				//sql.Replace("$ELEMENTLIST$","30006");
				sql.Replace("$ELEMENTLIST$","30706");
				//
				if (reportType.Equals("Q"))
				{
					sql.Replace("$time1$",this.TimeArray[0].ToString());
					sql.Replace("$time2$",this.TimeArray[1].ToString());
				}
				else
				{
					sql.Replace("$time$", this.TimeArray[0].ToString());
				}
			}
			if((this.LocationIn).Equals("-4,"))
			{
				//NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30006", TimeList,LocationList);
				NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30706", TimeList,LocationList);
				//
				Get4sql();
				if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
					(NdbUser.ShowAnalysisToCurrentMonth()))
				{
					Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
					sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + sql);
				}
				else
					sql = new StringBuilder(ndbQuery.Sql + sql);
 			
				//sql.Replace("$ELEMENTLIST$","30006");
				sql.Replace("$ELEMENTLIST$","30706");
				//
				if (reportType.Equals("Q"))
				{
					sql.Replace("$time1$",this.TimeArray[0].ToString());
					sql.Replace("$time2$",this.TimeArray[1].ToString());
				}
				else
				{
					sql.Replace("$time$", this.TimeArray[0].ToString());
				}
			}	
			if((this.LocationIn).Equals("-3,"))
			{
				//NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30006", TimeList,LocationList);
				NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30706", TimeList,LocationList);
				//
				Get3sql();
				if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
					(NdbUser.ShowAnalysisToCurrentMonth()))
				{
					Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
					sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + sql);
				}
				else
					sql = new StringBuilder(ndbQuery.Sql + sql);
 			
				//sql.Replace("$ELEMENTLIST$","30006");
				sql.Replace("$ELEMENTLIST$","30706");
				//
				if (reportType.Equals("Q"))
				{
					sql.Replace("$time1$",this.TimeArray[0].ToString());
					sql.Replace("$time2$",this.TimeArray[1].ToString());
				}
				else
				{
					sql.Replace("$time$", this.TimeArray[0].ToString());
				}
			}	
			if((this.LocationIn).Equals("-2,"))
			{
				//NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30006", TimeList,LocationList);
				NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30706", TimeList,LocationList);
				//
				Get2sql();
				if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
					(NdbUser.ShowAnalysisToCurrentMonth()))
				{
					Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
					sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + sql);
				}
				else
					sql = new StringBuilder(ndbQuery.Sql + sql);
 			
				//sql.Replace("$ELEMENTLIST$","30006");
				sql.Replace("$ELEMENTLIST$","30706");
				//
				if (reportType.Equals("Q"))
				{
					sql.Replace("$time1$",this.TimeArray[0].ToString());
					sql.Replace("$time2$",this.TimeArray[1].ToString());
				}
				else
				{
					sql.Replace("$time$", this.TimeArray[0].ToString());
				}
			}	
			if((this.LocationIn).Equals("-1,"))
			{
				//NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30006", TimeList,LocationList);
				NdbQuery ndbQuery = new NdbQuery(DataBaseName,"30706", TimeList,LocationList);
				//
				Get1sql();
				if ((DataBaseName.ToUpper() == NdbConstant.DB_ANALYSIS) && 
					(NdbUser.ShowAnalysisToCurrentMonth()))
				{
					Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
					sql = new StringBuilder(lookup.ConvertSQLToCurrentMonth(ndbQuery.Sql) + sql);
				}
				else
					sql = new StringBuilder(ndbQuery.Sql + sql);
 			
				//sql.Replace("$ELEMENTLIST$","30006");
				sql.Replace("$ELEMENTLIST$","30706");
				//
				if (reportType.Equals("Q"))
				{
					sql.Replace("$time1$",this.TimeArray[0].ToString());
					sql.Replace("$time2$",this.TimeArray[1].ToString());
				}
				else
				{
					sql.Replace("$time$", this.TimeArray[0].ToString());
				}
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

			
			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

			//xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);
            xlApp = xlw.Process("out.xlsx", SAProcessMethod.saOpenInExcel, 0);
			SAWorksheet sheet1 = xlApp.Worksheets[1];

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
					sheet1.Cells[7+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//FOR HEADER
            if((this.LocationIn).Equals("-8,"))  
			{
			sql1 = new StringBuilder(@" 
            SELECT NAME FROM TSTATE WHERE REGIONID = -8 
            UNION all SELECT NAME FROM TREGION WHERE REGIONID = -8");
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql1.ToString());
				for(int colIndex = 0;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						sheet1.Cells[4, 2+(rowIndex*2)].Value = ColValue;
					}
				}

			}
			if((this.LocationIn).Equals("-7,"))
			{
				sql2 = new StringBuilder(@" 
            SELECT NAME FROM TSTATE WHERE REGIONID = -7 
            UNION all SELECT NAME FROM TREGION WHERE REGIONID = -7");
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql2.ToString());
				for(int colIndex = 0;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						sheet1.Cells[4, 2+(rowIndex*2)].Value = ColValue;
					}
				}
			}	 
			if((this.LocationIn).Equals("-6,"))
			{
				sql3 = new StringBuilder(@" 
            SELECT NAME FROM TSTATE WHERE REGIONID = -6 
            UNION all SELECT NAME FROM TREGION WHERE REGIONID = -6");
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql3.ToString());
				for(int colIndex = 0;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						sheet1.Cells[4, 2+(rowIndex*2)].Value = ColValue;
					}
				}
			}
			if((this.LocationIn).Equals("-5,"))
			{
				sql4 = new StringBuilder(@" 
            SELECT NAME FROM TSTATE WHERE REGIONID = -5 
            UNION all SELECT NAME FROM TREGION WHERE REGIONID = -5");
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql4.ToString());
				for(int colIndex = 0;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						sheet1.Cells[4, 2+(rowIndex*2)].Value = ColValue;
					}
				}
			}
			if((this.LocationIn).Equals("-4,"))
			{
				sql5 = new StringBuilder(@" 
            SELECT NAME FROM TSTATE WHERE REGIONID = -4 
            UNION all SELECT NAME FROM TREGION WHERE REGIONID = -4");
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql5.ToString());
				for(int colIndex = 0;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						sheet1.Cells[4, 2+(rowIndex*2)].Value = ColValue;
					}
				}
			}
			if((this.LocationIn).Equals("-3,"))
			{
				sql6 = new StringBuilder(@" 
            SELECT NAME FROM TSTATE WHERE REGIONID = -3 
            UNION all SELECT NAME FROM TREGION WHERE REGIONID = -3");
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql6.ToString());
				for(int colIndex = 0;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						sheet1.Cells[4, 2+(rowIndex*2)].Value = ColValue;
					}
				}
			}
			if((this.LocationIn).Equals("-2,"))
			{
				sql7 = new StringBuilder(@" 
            SELECT NAME FROM TSTATE WHERE REGIONID = -2 
            UNION all SELECT NAME FROM TREGION WHERE REGIONID = -2");
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql7.ToString());
				for(int colIndex = 0;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						sheet1.Cells[4, 2+(rowIndex*2)].Value = ColValue;
					}
				}
			}
			if((this.LocationIn).Equals("-1,"))
			{
				sql8 = new StringBuilder(@" 
            SELECT top 4 NAME FROM TSTATE WHERE REGIONID = -1 
            UNION all SELECT NAME FROM TREGION WHERE REGIONID = -1");
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql8.ToString());
				for(int colIndex = 0;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						sheet1.Cells[4, 2+(rowIndex*2)].Value = ColValue;
					}
				}
			}
		//For US
			sheet1.Cells[4, (2+(ds.Tables[0].Rows.Count*2))].Value = "US";

//ADD
			//ROW 8
			NdbQuery ndbQuery1 = new NdbQuery(DataBaseName,"59004", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery1.Sql + sql);
			sql.Replace("$ELEMENTLIST$","59004");
				
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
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
				//NdbQuery ndbQuery2 = new NdbQuery(DataBaseName,"30011", TimeList, LocationList);
				NdbQuery ndbQuery2 = new NdbQuery(DataBaseName,"30708", TimeList, LocationList);
				//
				if((this.LocationIn).Equals("-8,"))
				{
					Get8_AVG_sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7_AVG_sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6_AVG_sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5_AVG_sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4_AVG_sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3_AVG_sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2_AVG_sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1_AVG_sql();
				}
         
				sql = new StringBuilder(ndbQuery2.Sql + sql);
				//sql.Replace("$ELEMENTLIST$","30011");
				sql.Replace("$ELEMENTLIST$","30708");
				//
		 	   if (reportType.Equals("Q"))
			   {
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			   }
			   else
			   {
				sql.Replace("$time$", this.TimeArray[0].ToString());
			   }
						
							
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
				NdbQuery ndbQuery3 = new NdbQuery(DataBaseName,"60023", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery3.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60023");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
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
				NdbQuery ndbQuery4 = new NdbQuery(DataBaseName,"30702", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery4.Sql + sql);
				sql.Replace("$ELEMENTLIST$","30702");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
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
			NdbQuery ndbQuery5 = new NdbQuery(DataBaseName,"30703", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery5.Sql + sql);
			sql.Replace("$ELEMENTLIST$","30703");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[12+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

               //ROW 13 (Administrative Cost ($))
				NdbQuery ndbQuery6 = new NdbQuery(DataBaseName,"27560", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery6.Sql + sql);
				sql.Replace("$ELEMENTLIST$","27560");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[13+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
                //ROW 14 (Nutrition Education)
                ndbQuery6 = new NdbQuery(DataBaseName, "113521", TimeList, LocationList);
                if ((this.LocationIn).Equals("-8,"))
                {
                    Get8sql();
                }
                else if ((this.LocationIn).Equals("-7,"))
                {
                    Get7sql();
                }
                else if ((this.LocationIn).Equals("-6,"))
                {
                    Get6sql();
                }
                else if ((this.LocationIn).Equals("-5,"))
                {
                    Get5sql();
                }
                else if ((this.LocationIn).Equals("-4,"))
                {
                    Get4sql();
                }
                else if ((this.LocationIn).Equals("-3,"))
                {
                    Get3sql();
                }
                else if ((this.LocationIn).Equals("-2,"))
                {
                    Get2sql();
                }
                else if ((this.LocationIn).Equals("-1,"))
                {
                    Get1sql();
                }

                sql = new StringBuilder(ndbQuery6.Sql + sql);
                sql.Replace("$ELEMENTLIST$", "113521");
                if (reportType.Equals("Q"))
                {
                    sql.Replace("$time1$", this.TimeArray[0].ToString());
                    sql.Replace("$time2$", this.TimeArray[1].ToString());
                }
                else
                {
                    sql.Replace("$time$", this.TimeArray[0].ToString());
                }

                ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

                for (int rowIndex = 0; rowIndex < ds.Tables[0].Rows.Count; rowIndex++)
                {
                    for (int colIndex = 1; colIndex < ds.Tables[0].Columns.Count; colIndex++)
                    {
                        string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();

                        sheet1.Cells[14 + rowIndex, 1 + colIndex].Value = ColValue;
                    }
                }

                //Row 15 (Other Costs ($))
			NdbQuery ndbQuery7 = new NdbQuery(DataBaseName,"55002", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery7.Sql + sql);
			sql.Replace("$ELEMENTLIST$","55002");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[15+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
            //ROW 15 become Row 16 (Total SNAP Cost ($))
			NdbQuery ndbQuery8 = new NdbQuery(DataBaseName,"60002", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery8.Sql + sql);
			sql.Replace("$ELEMENTLIST$","60002");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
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
				NdbQuery ndbQuery9 = new NdbQuery(DataBaseName,"1015", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery9.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1015");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[19+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 19 becomes row 20
			NdbQuery ndbQuery10 = new NdbQuery(DataBaseName,"1715", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery10.Sql + sql);
			sql.Replace("$ELEMENTLIST$","1715");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[20+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

				//ROW 20 becomes Row 21
				NdbQuery ndbQuery11 = new NdbQuery(DataBaseName,"1713", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery11.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1713");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[21+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 21 becomes Row 22
				NdbQuery ndbQuery12 = new NdbQuery(DataBaseName,"1014", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery12.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1014");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[22+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 22 becomes Row 23
				NdbQuery ndbQuery13 = new NdbQuery(DataBaseName,"1012", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery13.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1012");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[23+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 23 becomes Row 24
			NdbQuery ndbQuery14 = new NdbQuery(DataBaseName,"1013", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery14.Sql + sql);
			sql.Replace("$ELEMENTLIST$","1013");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[24+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
				//ROW 24 becomes Row 25
				NdbQuery ndbQuery15 = new NdbQuery(DataBaseName,"1011", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery15.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1011");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[25+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 25 becomes Row 26
			NdbQuery ndbQuery16 = new NdbQuery(DataBaseName,"59029", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery16.Sql + sql);
			sql.Replace("$ELEMENTLIST$","59029");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[26+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 26 becomes Row 27
			NdbQuery ndbQuery17 = new NdbQuery(DataBaseName,"59030", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery17.Sql + sql);
			sql.Replace("$ELEMENTLIST$","59030");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[27+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

				//ROW 27 becomes Row 28
				NdbQuery ndbQuery18 = new NdbQuery(DataBaseName,"1044", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery18.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1044");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[28+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 28 becomes Row 29
			NdbQuery ndbQuery19 = new NdbQuery(DataBaseName,"1723", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery19.Sql + sql);
			sql.Replace("$ELEMENTLIST$","1723");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[29+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 29 becomes Row 30
			NdbQuery ndbQuery20 = new NdbQuery(DataBaseName,"60004", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery20.Sql + sql);
			sql.Replace("$ELEMENTLIST$","60004");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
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
				NdbQuery ndbQuery21 = new NdbQuery(DataBaseName,"1726", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery21.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1726");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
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
				NdbQuery ndbQuery22 = new NdbQuery(DataBaseName,"1075", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery22.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1075");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[34+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 34 becomes Row 35
			NdbQuery ndbQuery23 = new NdbQuery(DataBaseName,"1739", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery23.Sql + sql);
			sql.Replace("$ELEMENTLIST$","1739");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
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
			NdbQuery ndbQuery24 = new NdbQuery(DataBaseName,"1743", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery24.Sql + sql);
			sql.Replace("$ELEMENTLIST$","1743");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[36+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

				//ROW 36 becomes Row 37 
				NdbQuery ndbQuery25 = new NdbQuery(DataBaseName,"1074", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery25.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1074");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[37+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 37 becomes Row 38
				NdbQuery ndbQuery26 = new NdbQuery(DataBaseName,"1072", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery26.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1072");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[38+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 38 becomes Row 39
			NdbQuery ndbQuery27 = new NdbQuery(DataBaseName,"1073", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery27.Sql + sql);
			sql.Replace("$ELEMENTLIST$","1073");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[39+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

				//ROW 39 becomes Row 40 
				NdbQuery ndbQuery28 = new NdbQuery(DataBaseName,"1071", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery28.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1071");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[40+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 40 becomes Row 41
			NdbQuery ndbQuery29 = new NdbQuery(DataBaseName,"59025", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery29.Sql + sql);
			sql.Replace("$ELEMENTLIST$","59025");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[41+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 41 becomes Row 42
			NdbQuery ndbQuery30 = new NdbQuery(DataBaseName,"59026", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery30.Sql + sql);
			sql.Replace("$ELEMENTLIST$","59026");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[42+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 42 becomes Row 43
			NdbQuery ndbQuery31 = new NdbQuery(DataBaseName,"60005", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery31.Sql + sql);
			sql.Replace("$ELEMENTLIST$","60005");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[43+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
				//ROW 45 becomes Row 46
				NdbQuery ndbQuery32 = new NdbQuery(DataBaseName,"1703", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery32.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1703");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[46+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 46 becomes Row 47
				NdbQuery ndbQuery33 = new NdbQuery(DataBaseName,"1701", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery33.Sql + sql);
				sql.Replace("$ELEMENTLIST$","1701");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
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
			NdbQuery ndbQuery34 = new NdbQuery(DataBaseName,"1702", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery34.Sql + sql);
			sql.Replace("$ELEMENTLIST$","1702");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[48+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 48 becomes Row 49
			NdbQuery ndbQuery35 = new NdbQuery(DataBaseName,"1704", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery35.Sql + sql);
			sql.Replace("$ELEMENTLIST$","1704");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[49+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

				//ROW 51 becomes Row 52
				NdbQuery ndbQuery36 = new NdbQuery(DataBaseName,"5713", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery36.Sql + sql);
				sql.Replace("$ELEMENTLIST$","5713");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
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
				NdbQuery ndbQuery37 = new NdbQuery(DataBaseName,"5711", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery37.Sql + sql);
				sql.Replace("$ELEMENTLIST$","5711");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[53+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 53 becomes Row 54
				NdbQuery ndbQuery38 = new NdbQuery(DataBaseName,"5705", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery38.Sql + sql);
				sql.Replace("$ELEMENTLIST$","5705");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[54+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 54 b ecomes Row 55.
			NdbQuery ndbQuery39 = new NdbQuery(DataBaseName,"5737", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery39.Sql + sql);
			sql.Replace("$ELEMENTLIST$","5737");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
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
				NdbQuery ndbQuery40 = new NdbQuery(DataBaseName,"5710", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery40.Sql + sql);
				sql.Replace("$ELEMENTLIST$","5710");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[56+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 56 becomes Row 57
			NdbQuery ndbQuery41 = new NdbQuery(DataBaseName,"59027", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery41.Sql + sql);
			sql.Replace("$ELEMENTLIST$","59027");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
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
			NdbQuery ndbQuery42 = new NdbQuery(DataBaseName,"59028", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery42.Sql + sql);
			sql.Replace("$ELEMENTLIST$","59028");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[58+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

				//ROW 58 becomes Row 59
				NdbQuery ndbQuery43 = new NdbQuery(DataBaseName,"5712", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery43.Sql + sql);
				sql.Replace("$ELEMENTLIST$","5712");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[59+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 59 becomes Row 60
			NdbQuery ndbQuery44 = new NdbQuery(DataBaseName,"60010", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery44.Sql + sql);
			sql.Replace("$ELEMENTLIST$","60010");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[60+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

				//ROW 60 becomes Row 61
				NdbQuery ndbQuery45 = new NdbQuery(DataBaseName,"3702", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery45.Sql + sql);
				sql.Replace("$ELEMENTLIST$","3702");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[61+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 61 becomes Row 62
			NdbQuery ndbQuery46 = new NdbQuery(DataBaseName,"60012", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery46.Sql + sql);
			sql.Replace("$ELEMENTLIST$","60012");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[62+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

				//ROW 64 becomes Row 65
				NdbQuery ndbQuery47 = new NdbQuery(DataBaseName,"4067", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery47.Sql + sql);
				sql.Replace("$ELEMENTLIST$","4067");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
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
			NdbQuery ndbQuery48 = new NdbQuery(DataBaseName,"4073", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery48.Sql + sql);
			sql.Replace("$ELEMENTLIST$","4073");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[66+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 66 becomes Row 67
			NdbQuery ndbQuery49 = new NdbQuery(DataBaseName,"4085", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery49.Sql + sql);
			sql.Replace("$ELEMENTLIST$","4085");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[67+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 67 becomes Row 68
			NdbQuery ndbQuery50 = new NdbQuery(DataBaseName,"4704", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery50.Sql + sql);
			sql.Replace("$ELEMENTLIST$","4704");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[68+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

				//ROW 68 becomes Row 69
				NdbQuery ndbQuery51 = new NdbQuery(DataBaseName,"4029", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery51.Sql + sql);
				sql.Replace("$ELEMENTLIST$","4029");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[69+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 69 becomes Row 70
			NdbQuery ndbQuery52 = new NdbQuery(DataBaseName,"4030", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery52.Sql + sql);
			sql.Replace("$ELEMENTLIST$","4030");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[70+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 70 becomes Row 71
			NdbQuery ndbQuery53 = new NdbQuery(DataBaseName,"60015", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery53.Sql + sql);
			sql.Replace("$ELEMENTLIST$","60015");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[71+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

				//ROW 71 becomes Row 72
				NdbQuery ndbQuery54 = new NdbQuery(DataBaseName,"4902", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery54.Sql + sql);
				sql.Replace("$ELEMENTLIST$","4902");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[72+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 72 becomes Row 73
				NdbQuery ndbQuery55 = new NdbQuery(DataBaseName,"3701", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery55.Sql + sql);
				sql.Replace("$ELEMENTLIST$","3701");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[73+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 73 becomes Row 74
			NdbQuery ndbQuery56 = new NdbQuery(DataBaseName,"60016", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery56.Sql + sql);
			sql.Replace("$ELEMENTLIST$","60016");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[74+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

				//ROW 76 becomes Row 77
				NdbQuery ndbQuery57 = new NdbQuery(DataBaseName,"3629", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery57.Sql + sql);
				sql.Replace("$ELEMENTLIST$","3629");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[77+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
				//ROW 77 becomes Row 78
				NdbQuery ndbQuery58 = new NdbQuery(DataBaseName,"34042", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery58.Sql + sql);
				sql.Replace("$ELEMENTLIST$","34042");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[78+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

			//ROW 78 becomes Row 79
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

			NdbQuery ndbQuery59 = new NdbQuery(DataBaseName,"59086", TimeList, LocationList);
			//NdbQuery ndbQuery59 = new NdbQuery(DataBaseName,"55003", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery59.Sql + sql);
			sql.Replace("$ELEMENTLIST$","59086");
			//sql.Replace("$ELEMENTLIST$","55003");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[79+rowIndex, 1+colIndex].Value = ColValue;
				}
			}


				//ROW 81 becomes Row 82
				NdbQuery ndbQuery60 = new NdbQuery(DataBaseName,"48755", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8_AVG_sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7_AVG_sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6_AVG_sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5_AVG_sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4_AVG_sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3_AVG_sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2_AVG_sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1_AVG_sql();
				}
         
				sql = new StringBuilder(ndbQuery60.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48755");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[82+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 82 becomes Row 83
				NdbQuery ndbQuery61 = new NdbQuery(DataBaseName,"48752", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery61.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48752");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[83+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 83 becomes Row 84
			NdbQuery ndbQuery62 = new NdbQuery(DataBaseName,"48753", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery62.Sql + sql);
			sql.Replace("$ELEMENTLIST$","48753");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[84+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 84 becomes Row 85
			NdbQuery ndbQuery63 = new NdbQuery(DataBaseName,"48754", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery63.Sql + sql);
			sql.Replace("$ELEMENTLIST$","48754");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[85+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
				//ROW 85 becomes Row 86
				NdbQuery ndbQuery64 = new NdbQuery(DataBaseName,"48026", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery64.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48026");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[86+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 86 becomes Row 87
			NdbQuery ndbQuery65 = new NdbQuery(DataBaseName,"48549", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery65.Sql + sql);
			sql.Replace("$ELEMENTLIST$","48549");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[87+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 87 becomes Row 88
			NdbQuery ndbQuery66 = new NdbQuery(DataBaseName,"48711", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery66.Sql + sql);
			sql.Replace("$ELEMENTLIST$","48711");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[88+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

				//ROW 88 becomes Row 89
				NdbQuery ndbQuery67 = new NdbQuery(DataBaseName,"48707", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery67.Sql + sql);
				sql.Replace("$ELEMENTLIST$","48707");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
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
				NdbQuery ndbQuery68 = new NdbQuery(DataBaseName,"8703", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8_AVG_sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7_AVG_sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6_AVG_sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5_AVG_sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4_AVG_sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3_AVG_sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2_AVG_sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1_AVG_sql();
				}
         
				sql = new StringBuilder(ndbQuery68.Sql + sql);
				sql.Replace("$ELEMENTLIST$","8703");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[92+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 92 becomes Row 93
			NdbQuery ndbQuery69 = new NdbQuery(DataBaseName,"8705", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery69.Sql + sql);
			sql.Replace("$ELEMENTLIST$","8705");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[93+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

				//ROW 93 becomes Row 94
				NdbQuery ndbQuery70 = new NdbQuery(DataBaseName,"10021", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery70.Sql + sql);
				sql.Replace("$ELEMENTLIST$","10021");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[94+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 94, newly added ndbquery95 for the element 55006 for other costs. becomes Row 95
			NdbQuery ndbQuery95 = new NdbQuery(DataBaseName,"55006", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery95.Sql + sql);
			sql.Replace("$ELEMENTLIST$","55006");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[95+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
				//ROW 95 becomes Row 96
				NdbQuery ndbQuery71 = new NdbQuery(DataBaseName,"8706", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery71.Sql + sql);
				sql.Replace("$ELEMENTLIST$","8706");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[96+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 98 becomes Row 99
				NdbQuery ndbQuery72 = new NdbQuery(DataBaseName,"16003", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8_AVG_sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7_AVG_sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6_AVG_sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5_AVG_sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4_AVG_sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3_AVG_sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2_AVG_sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1_AVG_sql();
				}
         
				sql = new StringBuilder(ndbQuery72.Sql + sql);
				sql.Replace("$ELEMENTLIST$","16003");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[99+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 99  becomes Row 100
			NdbQuery ndbQuery73 = new NdbQuery(DataBaseName,"16702", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery73.Sql + sql);
			sql.Replace("$ELEMENTLIST$","16702");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[100+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 100 becomes Row 101
			NdbQuery ndbQuery74 = new NdbQuery(DataBaseName,"17542", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery74.Sql + sql);
			sql.Replace("$ELEMENTLIST$","17542");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[101+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 101 becomes Row 102
			NdbQuery ndbQuery99 = new NdbQuery(DataBaseName,"18021", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery99.Sql + sql);
			sql.Replace("$ELEMENTLIST$","18021");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[102+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 102, newly added ndbquery96 for element 55005 for other costs. becomes Row 103
			NdbQuery ndbQuery96 = new NdbQuery(DataBaseName,"55005", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery96.Sql + sql);
			sql.Replace("$ELEMENTLIST$","55005");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[103+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 103 becomes Row 104
			NdbQuery ndbQuery75 = new NdbQuery(DataBaseName,"60008", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery75.Sql + sql);
			sql.Replace("$ELEMENTLIST$","60008");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[104+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

				//ROW 106 becomes Row 107
				NdbQuery ndbQuery76 = new NdbQuery(DataBaseName,"60019", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery76.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60019");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[107+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 107 becomes Row 108
				NdbQuery ndbQuery77 = new NdbQuery(DataBaseName,"60009,0", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery77.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60009,0");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[108+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 111 becomes Row 112
				NdbQuery ndbQuery78 = new NdbQuery(DataBaseName,"50167", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery78.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50167");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[112+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 112 becomes Row 113.
				NdbQuery ndbQuery79 = new NdbQuery(DataBaseName,"50161", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery79.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50161");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[113+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 113 becomes Row 114. 
				NdbQuery ndbQuery80 = new NdbQuery(DataBaseName,"41544", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery80.Sql + sql);
				sql.Replace("$ELEMENTLIST$","41544");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[114+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 114 becomes Row 115.
			NdbQuery ndbQuery81 = new NdbQuery(DataBaseName,"50733", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery81.Sql + sql);
			sql.Replace("$ELEMENTLIST$","50733");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[115+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
				//ROW 117 becomes Row 118
				NdbQuery ndbQuery82 = new NdbQuery(DataBaseName,"50728", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery82.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50728");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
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
				NdbQuery ndbQuery83 = new NdbQuery(DataBaseName,"50727", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery83.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50727");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[119+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 119 becomes Row 120
			NdbQuery ndbQuery84 = new NdbQuery(DataBaseName,"50729", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery84.Sql + sql);
			sql.Replace("$ELEMENTLIST$","50729");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[120+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 120 becomes Row 121
			NdbQuery ndbQuery85 = new NdbQuery(DataBaseName,"50731", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery85.Sql + sql);
			sql.Replace("$ELEMENTLIST$","50731");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[121+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 121 becomes Row 122
			NdbQuery ndbQuery86 = new NdbQuery(DataBaseName,"50732", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery86.Sql + sql);
			sql.Replace("$ELEMENTLIST$","50732");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[122+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
   
				//ROW 122 becomes Row 123
				NdbQuery ndbQuery87 = new NdbQuery(DataBaseName,"50730", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery87.Sql + sql);
				sql.Replace("$ELEMENTLIST$","50730");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[123+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 125 becomes Row 126
				NdbQuery ndbQuery90 = new NdbQuery(DataBaseName,"55001", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery90.Sql + sql);
				sql.Replace("$ELEMENTLIST$","55001");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[126+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

				//ROW 126 becomes Row 127
				NdbQuery ndbQuery91 = new NdbQuery(DataBaseName,"51004", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery91.Sql + sql);
				sql.Replace("$ELEMENTLIST$","51004");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[127+rowIndex, 1+colIndex].Value = ColValue;
					}
				}
			//ROW 127 becomes Row 128
			NdbQuery ndbQuery92 = new NdbQuery(DataBaseName,"51005", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery92.Sql + sql);
			sql.Replace("$ELEMENTLIST$","51005");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[128+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

				//ROW 128 becomes Row 129
				NdbQuery ndbQuery93 = new NdbQuery(DataBaseName,"51003", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery93.Sql + sql);
				sql.Replace("$ELEMENTLIST$","51003");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[129+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

			//ROW 129 becomes Row 130
			NdbQuery ndbQuery94 = new NdbQuery(DataBaseName,"51007", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery94.Sql + sql);
			sql.Replace("$ELEMENTLIST$","51007");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[130+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			//ROW 130 becomes Row 131
			NdbQuery ndbQuery97 = new NdbQuery(DataBaseName,"51006", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery97.Sql + sql);
			sql.Replace("$ELEMENTLIST$","51006");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[131+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			// row 133 to 140 for ARRA, element 87560,80521,79521,86544,81521,82521,83521,60028

			//Row 133 becomes Row 134
			NdbQuery ndbQuery100 = new NdbQuery(DataBaseName,"87560", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
				Get8sql();
			else if((this.LocationIn).Equals("-7,")) 
				Get7sql();
			else if((this.LocationIn).Equals("-6,")) 
				Get6sql();
			else if((this.LocationIn).Equals("-5,")) 
				Get5sql();
			else if((this.LocationIn).Equals("-4,")) 
				Get4sql();
			else if((this.LocationIn).Equals("-3,")) 
				Get3sql();
			else if((this.LocationIn).Equals("-2,")) 
				Get2sql();
			else if((this.LocationIn).Equals("-1,")) 
				Get1sql();
         
			sql = new StringBuilder(ndbQuery100.Sql + sql);
			sql.Replace("$ELEMENTLIST$","87560");
			if (reportType.Equals("Q")){
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
				sql.Replace("$time$", this.TimeArray[0].ToString());
			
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

			//Row 134 becomes Row 135
			NdbQuery ndbQuery101 = new NdbQuery(DataBaseName,"80521", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
				Get8sql();
			else if((this.LocationIn).Equals("-7,")) 
				Get7sql();
			else if((this.LocationIn).Equals("-6,")) 
				Get6sql();
			else if((this.LocationIn).Equals("-5,")) 
				Get5sql();
			else if((this.LocationIn).Equals("-4,")) 
				Get4sql();
			else if((this.LocationIn).Equals("-3,")) 
				Get3sql();
			else if((this.LocationIn).Equals("-2,")) 
				Get2sql();
			else if((this.LocationIn).Equals("-1,")) 
				Get1sql();
         
			sql = new StringBuilder(ndbQuery101.Sql + sql);
			sql.Replace("$ELEMENTLIST$","80521");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
				sql.Replace("$time$", this.TimeArray[0].ToString());
			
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
					sheet1.Cells[135+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//Row 135 becomes Row 136
			NdbQuery ndbQuery102 = new NdbQuery(DataBaseName,"79521", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
				Get8sql();
			else if((this.LocationIn).Equals("-7,")) 
				Get7sql();
			else if((this.LocationIn).Equals("-6,")) 
				Get6sql();
			else if((this.LocationIn).Equals("-5,")) 
				Get5sql();
			else if((this.LocationIn).Equals("-4,")) 
				Get4sql();
			else if((this.LocationIn).Equals("-3,")) 
				Get3sql();
			else if((this.LocationIn).Equals("-2,")) 
				Get2sql();
			else if((this.LocationIn).Equals("-1,")) 
				Get1sql();
         
			sql = new StringBuilder(ndbQuery102.Sql + sql);
			sql.Replace("$ELEMENTLIST$","79521");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
				sql.Replace("$time$", this.TimeArray[0].ToString());
			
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
					sheet1.Cells[136+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//Row 136 becomes Row 137
			NdbQuery ndbQuery103 = new NdbQuery(DataBaseName,"86544", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
				Get8sql();
			else if((this.LocationIn).Equals("-7,")) 
				Get7sql();
			else if((this.LocationIn).Equals("-6,")) 
				Get6sql();
			else if((this.LocationIn).Equals("-5,")) 
				Get5sql();
			else if((this.LocationIn).Equals("-4,")) 
				Get4sql();
			else if((this.LocationIn).Equals("-3,")) 
				Get3sql();
			else if((this.LocationIn).Equals("-2,")) 
				Get2sql();
			else if((this.LocationIn).Equals("-1,")) 
				Get1sql();
         
			sql = new StringBuilder(ndbQuery103.Sql + sql);
			sql.Replace("$ELEMENTLIST$","86544");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
				sql.Replace("$time$", this.TimeArray[0].ToString());
			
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
					sheet1.Cells[137+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//Row 137 becomes Row 138
			NdbQuery ndbQuery104 = new NdbQuery(DataBaseName,"81521", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
				Get8sql();
			else if((this.LocationIn).Equals("-7,")) 
				Get7sql();
			else if((this.LocationIn).Equals("-6,")) 
				Get6sql();
			else if((this.LocationIn).Equals("-5,")) 
				Get5sql();
			else if((this.LocationIn).Equals("-4,")) 
				Get4sql();
			else if((this.LocationIn).Equals("-3,")) 
				Get3sql();
			else if((this.LocationIn).Equals("-2,")) 
				Get2sql();
			else if((this.LocationIn).Equals("-1,")) 
				Get1sql();
         
			sql = new StringBuilder(ndbQuery104.Sql + sql);
			sql.Replace("$ELEMENTLIST$","81521");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
				sql.Replace("$time$", this.TimeArray[0].ToString());
			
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
					sheet1.Cells[138+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//Row 138 becomes Row 139
			NdbQuery ndbQuery105 = new NdbQuery(DataBaseName,"82521", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
				Get8sql();
			else if((this.LocationIn).Equals("-7,")) 
				Get7sql();
			else if((this.LocationIn).Equals("-6,")) 
				Get6sql();
			else if((this.LocationIn).Equals("-5,")) 
				Get5sql();
			else if((this.LocationIn).Equals("-4,")) 
				Get4sql();
			else if((this.LocationIn).Equals("-3,")) 
				Get3sql();
			else if((this.LocationIn).Equals("-2,")) 
				Get2sql();
			else if((this.LocationIn).Equals("-1,")) 
				Get1sql();
         
			sql = new StringBuilder(ndbQuery105.Sql + sql);
			sql.Replace("$ELEMENTLIST$","82521");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
				sql.Replace("$time$", this.TimeArray[0].ToString());
			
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
					sheet1.Cells[139+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//Row 139 becomes Row 140
			NdbQuery ndbQuery106 = new NdbQuery(DataBaseName,"83521", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
				Get8sql();
			else if((this.LocationIn).Equals("-7,")) 
				Get7sql();
			else if((this.LocationIn).Equals("-6,")) 
				Get6sql();
			else if((this.LocationIn).Equals("-5,")) 
				Get5sql();
			else if((this.LocationIn).Equals("-4,")) 
				Get4sql();
			else if((this.LocationIn).Equals("-3,")) 
				Get3sql();
			else if((this.LocationIn).Equals("-2,")) 
				Get2sql();
			else if((this.LocationIn).Equals("-1,")) 
				Get1sql();
         
			sql = new StringBuilder(ndbQuery106.Sql + sql);
			sql.Replace("$ELEMENTLIST$","83521");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
				sql.Replace("$time$", this.TimeArray[0].ToString());
			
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
					sheet1.Cells[140+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//Row 140 becomes Row 141
			NdbQuery ndbQuery107 = new NdbQuery(DataBaseName,"60028", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
				Get8sql();
			else if((this.LocationIn).Equals("-7,")) 
				Get7sql();
			else if((this.LocationIn).Equals("-6,")) 
				Get6sql();
			else if((this.LocationIn).Equals("-5,")) 
				Get5sql();
			else if((this.LocationIn).Equals("-4,")) 
				Get4sql();
			else if((this.LocationIn).Equals("-3,")) 
				Get3sql();
			else if((this.LocationIn).Equals("-2,")) 
				Get2sql();
			else if((this.LocationIn).Equals("-1,")) 
				Get1sql();
         
			sql = new StringBuilder(ndbQuery107.Sql + sql);
			sql.Replace("$ELEMENTLIST$","60028");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
				sql.Replace("$time$", this.TimeArray[0].ToString());
			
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

			//ROW 143 becomes Row 144
				NdbQuery ndbQuery98 = new NdbQuery(DataBaseName,"60022", TimeList, LocationList);
				if((this.LocationIn).Equals("-8,"))
				{
					Get8sql();
				}
				else if((this.LocationIn).Equals("-7,")) 
				{
					Get7sql();
				}
				else if((this.LocationIn).Equals("-6,")) 
				{
					Get6sql();
				}
				else if((this.LocationIn).Equals("-5,")) 
				{
					Get5sql();
				}
				else if((this.LocationIn).Equals("-4,")) 
				{
					Get4sql();
				}
				else if((this.LocationIn).Equals("-3,")) 
				{
					Get3sql();
				}
				else if((this.LocationIn).Equals("-2,")) 
				{
					Get2sql();
				}
				else if((this.LocationIn).Equals("-1,")) 
				{
					Get1sql();
				}
         
				sql = new StringBuilder(ndbQuery98.Sql + sql);
				sql.Replace("$ELEMENTLIST$","60022");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

				for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
				{
					for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
					{
						string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
						sheet1.Cells[144+rowIndex, 1+colIndex].Value = ColValue;
					}
				}

			//ROW 146 becomes Row 147
			NdbQuery ndbQuery88 = new NdbQuery(DataBaseName,"59117", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery88.Sql + sql);
			sql.Replace("$ELEMENTLIST$","59117");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[147+rowIndex, 1+colIndex].Value = ColValue;
				}
			}
			//ROW 147 becomes Row 148
			NdbQuery ndbQuery89 = new NdbQuery(DataBaseName,"59118", TimeList, LocationList);
			if((this.LocationIn).Equals("-8,"))
			{
				Get8sql();
			}
			else if((this.LocationIn).Equals("-7,")) 
			{
				Get7sql();
			}
			else if((this.LocationIn).Equals("-6,")) 
			{
				Get6sql();
			}
			else if((this.LocationIn).Equals("-5,")) 
			{
				Get5sql();
			}
			else if((this.LocationIn).Equals("-4,")) 
			{
				Get4sql();
			}
			else if((this.LocationIn).Equals("-3,")) 
			{
				Get3sql();
			}
			else if((this.LocationIn).Equals("-2,")) 
			{
				Get2sql();
			}
			else if((this.LocationIn).Equals("-1,")) 
			{
				Get1sql();
			}
         
			sql = new StringBuilder(ndbQuery89.Sql + sql);
			sql.Replace("$ELEMENTLIST$","59118");
			if (reportType.Equals("Q"))
			{
				sql.Replace("$time1$",this.TimeArray[0].ToString());
				sql.Replace("$time2$",this.TimeArray[1].ToString());
			}
			else
			{
				sql.Replace("$time$", this.TimeArray[0].ToString());
			}
			
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			for (int rowIndex = 0;rowIndex < ds.Tables[0].Rows.Count;rowIndex++)
			{
				for(int colIndex = 1;colIndex <ds.Tables[0].Columns.Count;colIndex++)
				{
					string ColValue = ds.Tables[0].Rows[rowIndex][ds.Tables[0].Columns[colIndex]].ToString();
						
					sheet1.Cells[148+rowIndex, 1+colIndex].Value = ColValue;
				}
			}

			        
							
			//System.Runtime.InteropServices.Marshal.ReleaseComObject(xlw);

			string[] locationId = LocationList.Split(new Char[] {','});
			int printAreaLastCol = (locationId.Length * 2) + 1;

			SAStyle emptyStyle = xlApp.CreateStyle();
			for(int row=3; row<=137; row++)
			{
				for(int col=printAreaLastCol+1; col<=26; col++)
				{
					sheet1.Cells[row,col].Style = emptyStyle;
				}
			}
			SAPageSetup pageSetup = sheet1.PageSetup;
            //pageSetup.PrintArea = sheet1.Cells.get_Columns(1, printAreaLastCol);
            pageSetup.PrintArea = sheet1.Cells.get_Range(1,1, 188, printAreaLastCol);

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
			//this.LocationList = locationIn[0].ToString();
			if((this.LocationIn).Equals("-8,"))
			{
				this.LocationList = "9,23,25,33,36,44,50,52,-8,0";
			}	
			if((this.LocationIn).Equals("-7,"))
			{
				this.LocationList = "10,11,24,34,42,43,51,54,-7,0";
			}			
			if((this.LocationIn).Equals("-6,"))
			{
				this.LocationList = "1,12,13,21,28,37,45,47,-6,0";
			}			
			if((this.LocationIn).Equals("-5,"))
			{
				this.LocationList = "17,18,19,26,27,39,55,-5,0";
			}			
			if((this.LocationIn).Equals("-4,"))
			{
				this.LocationList = "4,5,22,35,40,48,49,-4,0";
			}			
			if((this.LocationIn).Equals("-3,"))
			{
				this.LocationList = "8,20,29,30,31,38,46,56,-3,0";
			}			
			if((this.LocationIn).Equals("-2,"))
			{
				this.LocationList = "2,3,6,14,15,16,32,41,53,75,-2,0";
			}			
			if((this.LocationIn).Equals("-1,"))
			{
				this.LocationList = "80,81,82,85,-1,0";
			}			
        
		}

               
		

	}
}
