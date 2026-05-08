using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Diagnostics;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbSNCT027R5 : NdbReport {
		protected string[] timeArray;
		protected string[] projectArray;
		int reportYear;
		int monthCount, monthCountCSFPSUP;
		string CYMonthStart, CYMonthEnd, FYHeader;
		string reportDate, reportTime;
		ArrayList SAArray = new ArrayList();
		ArrayList ROArray = new ArrayList();
		ArrayList worksheetNameArray = new ArrayList();

		const int SQL_INDV_SA = 0;
		const int SQL_TOTAL = 1;


		public NdbSNCT027R5() 
		{
			this.ReportName = "SNCT027R5";
		}

		public override SAExcelApplication GenerateWorkBook() {
			DataView dv;
			string sql, regionId, regionName, regionShortName, regionLabel, stateName, worksheetName = "";
			string emptyRegion = "", emptyState = "";
			int timeStrYear;

			sql = "SELECT RegionId, Name, Shortname from TRegion";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			DataTable dtRegion = dsRegion.Tables[0];

			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));
			if (timeStr.Length == 4)
			{
				string cutoff = lookup.GetReportCutOffTime("SNCT027R5", NdbConstant.DB_ANALYSIS).ToString();
				int cutoffYear = Convert.ToInt32(cutoff.Substring(0,4));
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
					CYMonthStart = (reportYear-1) + "10";
					CYMonthEnd = cutoff;

					if (10 <= cutoffMonth)
						monthCount = cutoffMonth - 9;
					else
						monthCount = cutoffMonth + 3;

					if (timeStrYear == 2006)
					{
						if ((10 <= cutoffMonth) || (cutoffMonth <= 6))
							monthCountCSFPSUP = 1;
						else
							monthCountCSFPSUP = cutoffMonth - 6;
					}
					else
					{
						monthCountCSFPSUP = monthCount;
					}

					DateTime dt = new DateTime(cutoffYear, cutoffMonth, 1);
				}
				else
				{
					/*
					 * If the report year is prior to the current fiscal year,
					 * then run report for all 12 months.
					 */
					CYMonthStart = (reportYear-1) + "10";
					CYMonthEnd = reportYear + "09";
					monthCount = 12;
					if (timeStrYear == 2006)
						monthCountCSFPSUP = 3;
					else
						monthCountCSFPSUP = 12;
				}
			}
			else if (timeStr.Length == 6)
			{
				/*
				 * Exact fiscal year and month is selected.
				 */
				int month = Convert.ToInt32(timeStr.Substring(4,2));

				if (10 <= month)
				{
					reportYear = timeStrYear + 1;
					CYMonthStart = timeStrYear + "10";
					monthCount = month - 9;
				}
				else
				{
					reportYear = timeStrYear;
					CYMonthStart = (reportYear-1) + "10";
					monthCount = month + 3;
				}

				if ((200510 <= Convert.ToInt32(timeStr)) &&
					(Convert.ToInt32(timeStr) <= 200609))
				{
					if ((10 <= month) || (month <= 6))
						monthCountCSFPSUP = 1;
					else
						monthCountCSFPSUP = month - 6;
				}
				else
				{
					monthCountCSFPSUP = monthCount;
				}

				CYMonthEnd = timeStr;
			}
			FYHeader = "FISCAL YEAR " + reportYear.ToString();


			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNCT027R5.xlsx", false);

			reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");

			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			if (locationStr == "X")
			{
				/******************************************
				 * ALL - include States, Regions, and US
				 *****************************************/
				DataSet dsState, ds;
				emptyRegion = "Location:  ALL";
				emptyState = "";

				//
				// Loop through each region and individual states within region
				//
				for (int regionIndex = -8; regionIndex <= -2; regionIndex++)
				{
					regionId = regionIndex.ToString();
					sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
					dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
					regionName = dsState.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
					regionLabel = "Region:  " + regionName;
					regionShortName = dsState.Tables[0].Rows[0][2].ToString();

					ds = GetForm153Data(regionId, SQL_INDV_SA);
					CategorizeAgencyId(ds);
					for (int i = 0; i < SAArray.Count; i++)
					{
						worksheetName = GetStateAbbr(dsState, SAArray[i].ToString().Substring(0,2));
						ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
						dv = ds.Tables[0].DefaultView;
						BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_SA);
					}

					if (SAArray.Count > 0)
						GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);
				}

				GenerateUSTotals(reportDate, reportTime);
			}
			else if (locationStr == "0")
			{
				/**********
				 * US
				 *********/
				emptyRegion = "National Totals";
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

				DataSet ds = GetForm153Data(locationStr, SQL_INDV_SA);
				CategorizeAgencyId(ds);
				for (int i = 0; i < SAArray.Count; i++)
				{
					worksheetName = GetStateAbbr(dsState, SAArray[i].ToString().Substring(0,2));
					ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dv = ds.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_SA);
				}

				GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);

				GenerateUSTotals(reportDate, reportTime);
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
				worksheetName = dsState.Tables[0].Rows[0][4].ToString();

				DataSet ds = GetForm153Data(locationStr, SQL_INDV_SA);
				CategorizeAgencyId(ds);
				for (int i = 0; i < SAArray.Count; i++)
				{
					ds.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
					dv = ds.Tables[0].DefaultView;
					BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_INDV_SA);
				}

				GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);

				GenerateUSTotals(reportDate, reportTime);
			}


			/*
			 * Assign sequential numbers (1)...(n) to Excel worksheets having the location 
			 * (i.e. region or state) name
			 */
			int index = 0;
			for (int i = 0; i < worksheetNameArray.Count-1; i++)
			{
				if (worksheetNameArray[i].ToString() == worksheetNameArray[i+1].ToString())
				{
					index++;
					worksheetNameArray[i] += " (" + index.ToString() + ")";
					if ((i+1) == (worksheetNameArray.Count-1))
					{
						index++;
						worksheetNameArray[i+1] += " (" + index.ToString() + ")";
					}
				}
				else
				{
					if ((i > 0) && (worksheetNameArray[i-1].ToString().IndexOf(worksheetNameArray[i].ToString()) >= 0))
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
				sheet.Cells[2,1].Value = emptyRegion;
				sheet.Cells[3,1].Value = emptyState;
				sheet.Cells[4,1].Value = "";
				sheet.Cells[4,5].Value = FYHeader;
				sheet.Cells[1,12].Value = reportDate;
				sheet.Cells[2,12].Value = reportTime;
                //for (int row=11; row<=24; row++)
                //    for (int col=1; col<=12; col++)
                //    {
                //        sheet.Cells[row, col].ClearContents();
                //    }
                //for (int col=3; col<=12; col++)
                //{
                //    sheet.Cells[25, col].ClearContents();
                //}
				sheet.Cells[12,1].Value = "  No data found for the selected criteria";
				sheet.Cells[12,1].Format.Font.Bold = 1;
				sheet.Cells[12,1].Format.WrapText = 0;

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
					SAWorksheet sheet = xlApp.Worksheets[i+1];
					sheet.Name = worksheetNameArray[i].ToString();
					sheet.PageSetup.HeaderMargin = 0.25;
					sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
					sheet.PageSetup.LeftFooter = FOOTER_LEFT;
					sheet.PageSetup.CenterFooter = FOOTER_CENTER;
					//sheet.PageSetup.RightFooter = FOOTER_RIGHT + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
				}
			}

			return xlApp;
		}

		
		private DataSet GetForm153Data(string location, int sqlType)
		{
			StringBuilder sql = null;
			StringBuilder sql1 = new StringBuilder(@"
					SELECT A.AgencyId, S.Name, DA.DistributionAgencyId, A.Name,
                           M.CYMonth, M.ElementId, M.CellValue,
                           (M.IsSystemEstimate|M.IsUserEstimate) AS IsEstimate
					FROM TAgency A
					     INNER JOIN TState S
                                    ON A.StateId = S.StateId
                         LEFT JOIN TDistributionAgency DA
                                   ON A.AgencyId = DA.AgencyId
                                   AND DA.ProgramId = 'CSFP'
                         LEFT JOIN $DB$..TMeasure019 M
                                   ON M.AgencyId = A.AgencyId
                                   AND M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
                                   AND M.ElementId IN (19007,19725,19731,19722,19728,19726,19732,19723,19729,19727,19733,19724,19730)
					WHERE A.AgencyId IN
						  (SELECT APFW.AgencyId
						   FROM TAgency_Program_FormWhen APFW
						        INNER JOIN TAgency A 
							  			   ON APFW.AgencyId = A.AgencyId
										   AND APFW.FormId = '153'
										   AND APFW.ProgramId = 'CSFP-SUP'
										   AND APFW.CYMonthStart <= $CYMonthEnd$
										   AND APFW.CYMonthEnd >= $CYMonthStart$
							    INNER JOIN TState S 
								  		   ON A.StateId = S.StateId
										   $LocationSQL$
						  )
                    ORDER BY A.AgencyId, M.CYMonth, M.ElementId
			");

			StringBuilder sql2 = new StringBuilder(@"
					SELECT M.CYMonth, M.ElementId, SUM(M.CellValue)
					FROM $DB$..TMeasure019 M
					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
					AND M.ElementId IN (19007,19725,19731,19722,19728,19726,19732,19723,19729,19727,19733,19724,19730)
					AND M.AgencyId IN
						(SELECT APFW.AgencyId
						 FROM TAgency_Program_FormWhen APFW
						      INNER JOIN TAgency A 
										 ON APFW.AgencyId = A.AgencyId
										 AND APFW.FormId = '153'
										 AND APFW.ProgramId = 'CSFP-SUP'
										 AND APFW.CYMonthStart <= $CYMonthEnd$
										 AND APFW.CYMonthEnd >= $CYMonthStart$
							  INNER JOIN TState S 
										 ON A.StateId = S.StateId
										 $LocationSQL$
						)
					GROUP BY M.CYMonth, M.ElementId
					ORDER BY M.CYMonth, M.ElementId
			");

			if (location == "ALL")
			{
				switch(sqlType)
				{
					case SQL_INDV_SA:	sql = sql1;
										sql.Replace("$LocationSQL$", "");
										break;
					case SQL_TOTAL:		sql = sql2;
										sql.Replace("$LocationSQL$", "");
										break;
				}
			}
			else if (Convert.ToInt32(location) < 0)	//Region
			{
				switch(sqlType)
				{
					case SQL_INDV_SA:	sql = sql1;
										sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
										break;
					case SQL_TOTAL:		sql = sql2;
										sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
										break;
				}
			}
			else	//State
			{
				sql = sql1;
				sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
			}
			sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sql.Replace("$CYMonthStart$", CYMonthStart);
			sql.Replace("$CYMonthEnd$", CYMonthEnd);

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}                 


		private DataSet GetForm153IsEstimateData(string location)
		{
			StringBuilder sql = new StringBuilder(@"
					SELECT DISTINCT M.CYMonth
					FROM $DB$..TMeasure019 M
					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
					AND M.ElementId IN (19007,19725,19731,19722,19728,19726,19732,19723,19729,19727,19733,19724,19730)
					AND M.AgencyId IN
						(SELECT APFW.AgencyId
						 FROM TAgency_Program_FormWhen APFW
						      INNER JOIN TAgency A 
										 ON APFW.AgencyId = A.AgencyId
										 AND APFW.FormId = '153'
										 AND APFW.ProgramId = 'CSFP-SUP'
										 AND APFW.CYMonthStart <= $CYMonthEnd$
										 AND APFW.CYMonthEnd >= $CYMonthStart$
							  INNER JOIN TState S 
										 ON A.StateId = S.StateId
										 $LocationSQL$
						)
					AND ((M.IsSystemEstimate = 1) OR (M.IsUserEstimate = 1))
					ORDER BY M.CYMonth
			");


			if (location == "ALL")
			{
				sql.Replace("$LocationSQL$", "");
			}
			else if (Convert.ToInt32(location) < 0)	//Region
			{
				sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
			}
			sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sql.Replace("$CYMonthStart$", CYMonthStart);
			sql.Replace("$CYMonthEnd$", CYMonthEnd);

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}                 


		private void CategorizeAgencyId (DataSet ds)
		{
			DataTable dt = ds.Tables[0];
			string agencyId;

			SAArray.Clear();

			for (int i = 0; i < dt.Rows.Count; i++)
			{
				agencyId = dt.Rows[i][0].ToString().Trim();
				if (!SAArray.Contains(agencyId))
					SAArray.Add(agencyId);
			}
		}


		private bool BindData(string region, string worksheetName,
							  string reportDate, string reportTime,
							  DataView dv, int sqlType)
		{
			SAWorksheet sheet;
			string[] monthAbbrv = new string[] {"October","November","December","January","February","March",
												"April","May","June","July","August","September"};

			worksheetNameArray.Add(worksheetName);
			sheet = createOneSheet();


			// Report Header
			sheet.Cells[2,1].Value = region;
			sheet.Cells[4,5].Value = FYHeader;
			sheet.Cells[1,12].Value = reportDate;
			sheet.Cells[2,12].Value = reportTime;

			int colCYMonth = 0, colElementId = 0, colCellValue = 0;
			if (sqlType == SQL_INDV_SA)
			{
				foreach (DataRowView row in dv)
				{
					sheet.Cells[3,1].Value = "State:  " + row[1].ToString();	
					sheet.Cells[4,1].Value = "Reporting Unit:";
                    //sheet.Cells[4,2].Value = row[2].ToString();		//Reporting Unit No.
					//sheet.Cells.MergeCells(4,2,1,2);
                    using (NdbSNCT002R1 fc = new NdbSNCT002R1())
                    {
                        sheet.Cells[4, 2].Value = fc.GetSoldToCodeBYDAId(reportYear, row[2].ToString());
                    }
					sheet.Cells[5,2].Value = row[3].ToString();		//Agency Name
					break;
				}

				colCYMonth = 4;
				colElementId = 5;
				colCellValue = 6;
			}
			else  
			{
				//Hide the Reporting Unit field for Regional or National Total worksheet
				sheet.Cells[4,1].Value = "";
				sheet.Cells[4,2].Value = "";
				sheet.Cells[5,2].Value = "";

				colCYMonth = 0;
				colElementId = 1;
				colCellValue = 2;
			}


			if (monthCount <= 6)
			{
				for (int i=0; i<monthCount; i++)
				{
					sheet.Cells[11+i,1].Value = monthAbbrv[i];
				}

                //for (int row=11+monthCount; row<=23; row++)
                //    for (int col=1; col<=12; col++)
                //        sheet.Cells[row,col].ClearContents();
			}
			else
			{
				for (int i=0; i<6; i++)
				{
					sheet.Cells[11+i,1].Value = monthAbbrv[i];
				}
				for (int i=6; i<monthCount; i++)
				{
					sheet.Cells[12+i,1].Value = monthAbbrv[i];
				}

                //for (int row=12+monthCount; row<=23; row++)
                //    for (int col=1; col<=12; col++)
                //        sheet.Cells[row,col].ClearContents();
			}


			/*
			 * If the DataView object contains agency-level data, has only 1 record and
			 * the CYMonth field is NULL, then the participating agency has no
			 * submission data available.
			 */
			if (((sqlType == SQL_INDV_SA) && (dv.Count > 1) && (dv[0][4] != null)) ||
				(sqlType == SQL_TOTAL))
			{
				int month, rowOffset;
				double[] cumulativeTotal = new double[9];
				foreach (DataRowView row in dv)
				{
					month = Convert.ToInt32(row[colCYMonth].ToString().Substring(4));
					if (month >= 10)
						rowOffset = month - 10;
					else if (month <= 3)
						rowOffset = month + 2;
					else 
						rowOffset = month + 3;

					/**************************************************
					 *	Column                 | ElementId(s)
					 *  -----------------------|---------------------
					 *	Actual Participation   | 19007 
					 *  Entitlements lbs.      | 19725 - 19731 
					 *  Entitlements $         | 19722 - 19728
					 *  Bonus        lbs.      | 19726 - 19732
					 *  Bonus        $         | 19723 - 19729
					 *  Free         lbs.      | 19727 - 19733
					 *  Free         $         | 19724 - 19730
					 **************************************************/
					switch(row[colElementId].ToString())
					{
						case "19007":	sheet.Cells[11+rowOffset,4].Value = Convert.ToInt64(row[colCellValue]);
										cumulativeTotal[0] += Convert.ToInt64(row[colCellValue]);
										break;
						case "19725":	sheet.Cells[11+rowOffset,5].Value = Convert.ToDouble(row[colCellValue]); 
										cumulativeTotal[1] += Convert.ToDouble(row[colCellValue]);
										break;
						case "19731":	sheet.Cells[11+rowOffset,5].Value = Convert.ToDouble(sheet.Cells[11+rowOffset,5].Value) - Convert.ToDouble(row[colCellValue]); 
										cumulativeTotal[1] -= Convert.ToDouble(row[colCellValue]);
										break;
						case "19722":	sheet.Cells[11+rowOffset,6].Value = Convert.ToDouble(row[colCellValue]); 
										cumulativeTotal[2] += Convert.ToDouble(row[colCellValue]);
										break;
						case "19728":	sheet.Cells[11+rowOffset,6].Value = Convert.ToDouble(sheet.Cells[11+rowOffset,6].Value) - Convert.ToDouble(row[colCellValue]); 
										cumulativeTotal[2] -= Convert.ToDouble(row[colCellValue]);
										break;
						case "19726":	sheet.Cells[11+rowOffset,7].Value = Convert.ToDouble(row[colCellValue]); 
										cumulativeTotal[3] += Convert.ToDouble(row[colCellValue]);
										break;
						case "19732":	sheet.Cells[11+rowOffset,7].Value = Convert.ToDouble(sheet.Cells[11+rowOffset,7].Value) - Convert.ToDouble(row[colCellValue]); 
										cumulativeTotal[3] -= Convert.ToDouble(row[colCellValue]);
										break;
						case "19723":	sheet.Cells[11+rowOffset,8].Value = Convert.ToDouble(row[colCellValue]); 
										cumulativeTotal[4] += Convert.ToDouble(row[colCellValue]);
										break;
						case "19729":	sheet.Cells[11+rowOffset,8].Value = Convert.ToDouble(sheet.Cells[11+rowOffset,8].Value) - Convert.ToDouble(row[colCellValue]); 
										cumulativeTotal[4] -= Convert.ToDouble(row[colCellValue]);
										break;
						case "19727":	sheet.Cells[11+rowOffset,9].Value = Convert.ToDouble(row[colCellValue]); 
										cumulativeTotal[5] += Convert.ToDouble(row[colCellValue]);
										break;
						case "19733":	sheet.Cells[11+rowOffset,9].Value = Convert.ToDouble(sheet.Cells[11+rowOffset,9].Value) - Convert.ToDouble(row[colCellValue]); 
										cumulativeTotal[5] -= Convert.ToDouble(row[colCellValue]);
										break;
						case "19724":	sheet.Cells[11+rowOffset,10].Value = Convert.ToDouble(row[colCellValue]); 
										cumulativeTotal[6] += Convert.ToDouble(row[colCellValue]);
										break;
						case "19730":	sheet.Cells[11+rowOffset,10].Value = Convert.ToDouble(sheet.Cells[11+rowOffset,10].Value) - Convert.ToDouble(row[colCellValue]); 
										cumulativeTotal[6] -= Convert.ToDouble(row[colCellValue]);
										break;
					}

					if ((sqlType == SQL_INDV_SA) &&
						(Convert.ToBoolean(row[7])) &&
						(sheet.Cells[11+rowOffset,3].Value.ToString() == ""))
					{
						sheet.Cells[11+rowOffset,3].Value = "*";
						sheet.Cells[25,3].Value = "*";
						sheet.Cells[27,3].Value = "*";
						sheet.Cells[35,1].Value = "*  Estimated";
					}
				}

				cumulativeTotal[7] = cumulativeTotal[1] +	//Entitlements Pounds
									 cumulativeTotal[3] +	//Bonus Pounds
									 cumulativeTotal[5];	//Free Pounds
				cumulativeTotal[8] = cumulativeTotal[2] +	//Entitlements Dollars
									 cumulativeTotal[4] +	//Bonus Dollars
									 cumulativeTotal[6];	//Free Dollars

				/*
				 * Mon. AVG/Person 
				 */
				sheet.Cells[27,4].Value = cumulativeTotal[0] / monthCountCSFPSUP;
				if (cumulativeTotal[0] == 0)
				{
					for (int i=1; i<=8; i++)
						sheet.Cells[27,4+i].Value = 0;
				}
				else
				{
					for (int i=1; i<=8; i++)
						sheet.Cells[27,4+i].Value = Convert.ToDouble(cumulativeTotal[i]) / Convert.ToDouble(cumulativeTotal[0]);
				}
			}

			return true;
		}


		private bool SetEmptyRegionalWorksheet(string region, string worksheetName,
											   string reportDate, string reportTime)
		{
			SAWorksheet sheet;
			string[] monthAbbrv = new string[] {"October","November","December","January","February","March",
 											    "April","May","June","July","August","September"};

			worksheetNameArray.Add(worksheetName);
			sheet = createOneSheet();


			// Report Header
			sheet.Cells[2,1].Value = region;
			sheet.Cells[4,5].Value = FYHeader;
			sheet.Cells[1,12].Value = reportDate;
			sheet.Cells[2,12].Value = reportTime;
			sheet.Cells[4,1].Value = "";
			sheet.Cells[4,2].Value = "";
			sheet.Cells[5,2].Value = "";


			if (monthCount <= 6)
			{
				for (int i=0; i<monthCount; i++)
				{
					sheet.Cells[11+i,1].Value = monthAbbrv[i];
				}

                //for (int row=11+monthCount; row<=23; row++)
                //    for (int col=1; col<=12; col++)
                //        sheet.Cells[row,col].ClearContents();
			}
			else
			{
				for (int i=0; i<6; i++)
				{
					sheet.Cells[11+i,1].Value = monthAbbrv[i];
				}
				for (int i=6; i<monthCount; i++)
				{
					sheet.Cells[12+i,1].Value = monthAbbrv[i];
				}

                //for (int row=12+monthCount; row<=23; row++)
                //    for (int col=1; col<=12; col++)
                //        sheet.Cells[row,col].ClearContents();
			}

			return true;
		}


		private void GenerateRegionTotals(string regionId, string regionName, string regionShortName, 
										  string reportDate, string reportTime)
		{
			string regionCaption = "REGION:  " + regionName ;
			string worksheetName = regionShortName + " Total";

			DataSet	ds = GetForm153Data(regionId, SQL_TOTAL);
			if (ds.Tables[0].Rows.Count > 0)
			{
				DataView dv = ds.Tables[0].DefaultView;
				BindData(regionCaption, worksheetName, reportDate, reportTime, dv, SQL_TOTAL);

				ds = GetForm153IsEstimateData(regionId);
				if (ds.Tables[0].Rows.Count > 0)
				{
					SetEstimateForTotalWorksheet(ds);
				}
			}
			else
				SetEmptyRegionalWorksheet(regionCaption, worksheetName, reportDate, reportTime);
		}

		
		private void GenerateUSTotals(string reportDate, string reportTime)
		{
			DataSet ds = GetForm153Data("ALL", SQL_TOTAL);
			DataView dv = ds.Tables[0].DefaultView;
			BindData("National Totals", "U.S. Total", reportDate, reportTime, dv, SQL_TOTAL);

			ds = GetForm153IsEstimateData("ALL");
			if (ds.Tables[0].Rows.Count > 0)
			{
				SetEstimateForTotalWorksheet(ds);
			}
		}
        

		private string GetRegionName(DataTable dtRegion, string regionId)
		{
			string RegionName = "";

			if (dtRegion.Rows.Count > 0)
			{
				for (int i=0; i<dtRegion.Rows.Count; i++)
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
				for (int i=0; i<dtRegion.Rows.Count; i++)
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
	
	
		private bool IsDatasetNull(DataSet ds)
		{
			bool hasData = false; 

			for (int i=0; i<ds.Tables[0].Rows.Count; i++)
			{
				//check the original CellValue column for NULL value
				if (ds.Tables[0].Rows[i][3] != DBNull.Value)
				{
					hasData = true;
					break;
				}
			}

			return !hasData;
		}

		private SAWorksheet createOneSheet() 
		{

			if (worksheetNameArray.Count > 1 ) 
				xlApp.Worksheets[worksheetNameArray.Count-1].Copy(); 
			
			SAWorksheet sheet = xlApp.Worksheets[worksheetNameArray.Count]; 
			sheet.ShowGridlines = 0;

			/*
			 * Re-initialize new worksheet
			 */
			sheet.Cells[2,1].Value = "";
			sheet.Cells[3,1].Value = "";
			sheet.Cells[4,1].Value = "";
			sheet.Cells[4,2].Value = "";
			sheet.Cells[5,2].Value = "";
			for (int row=11; row<=27; row++)
			{
				sheet.Cells[row,3].Value = "";
			}
            //for (int row=11; row<=16; row++)
            //    for (int col=4; col<=10; col++)
            //    {
            //        sheet.Cells[row,col].Value = "0";

            //    }
            //for (int row=18; row<=23; row++)
            //    for (int col=4; col<=10; col++)
            //    {
            //        sheet.Cells[row,col].Value = "0";

            //    }
            //for (int col=4; col<=12; col++)
            //{
            //    sheet.Cells[27,col].Value = "0";
            //}
			sheet.Cells[35,1].Value = "";

			return sheet; 
		}

		private void SetEstimateForTotalWorksheet(DataSet ds)
		{
			SAWorksheet sheet = xlApp.Worksheets[worksheetNameArray.Count]; 

			for (int i=0; i<ds.Tables[0].Rows.Count; i++)
			{
				switch(ds.Tables[0].Rows[i][0].ToString().Substring(4))
				{
					case "10":	sheet.Cells[11,3].Value = "*"; break;
					case "11":	sheet.Cells[12,3].Value = "*"; break;
					case "12":	sheet.Cells[13,3].Value = "*"; break;
					case "01":	sheet.Cells[14,3].Value = "*"; break;
					case "02":	sheet.Cells[15,3].Value = "*"; break;
					case "03":	sheet.Cells[16,3].Value = "*"; break;
					case "04":	sheet.Cells[18,3].Value = "*"; break;
					case "05":	sheet.Cells[19,3].Value = "*"; break;
					case "06":	sheet.Cells[20,3].Value = "*"; break;
					case "07":	sheet.Cells[21,3].Value = "*"; break;
					case "08":	sheet.Cells[22,3].Value = "*"; break;
					case "09":	sheet.Cells[23,3].Value = "*"; break;
				}
			}

			sheet.Cells[25,3].Value = "*";
			sheet.Cells[27,3].Value = "*";
			sheet.Cells[35,1].Value = "*  Estimated";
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


		protected override void GetLocationList() {
//			//this.LocationList = "0";
//			string[] locationIn = this.LocationIn.Split(new Char[] {','});
//			this.LocationList = locationIn[0].ToString();
		}
	}
}