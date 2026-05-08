using System;
using System.Collections;
using System.Collections.Specialized;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Diagnostics;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbSNCT022R1 : NdbReport {
		int reportYear, monthCount;
		string CYMonthStart, CYMonthEnd, FYHeader;
		string reportDate, reportTime;
		ArrayList monthArray = new ArrayList();
		ArrayList SAArray = new ArrayList();
		ArrayList SAIndexArray = new ArrayList();
		ArrayList worksheetNameArray = new ArrayList();
		DataTable dtCommodityGroup;
		DataTable dtSAMonthly, dtSATotal;
		DataTable dtRegionMonthly, dtRegionTotal;
		DataTable dtUSMonthly, dtUSTotal;
		StringDictionary codeRow = new StringDictionary();

		const int SQL_SA_MONTHLY = 0;
		const int SQL_SA_TOTAL = 1;
		const int SQL_STATE_MONTHLY = 2;
		const int SQL_STATE_TOTAL = 3;
		const int SQL_REGION_MONTHLY = 4;
		const int SQL_REGION_TOTAL = 5;
		const int SQL_US_MONTHLY = 6;
		const int SQL_US_TOTAL = 7;

		string[] monthName = new string[] {"October","November","December","January","February","March",
											"April","May","June","July","August","September"};

		public NdbSNCT022R1() 
		{
			this.ReportName = "SNCT022R1";
		}

		public override SAExcelApplication GenerateWorkBook() {
			DataSet  ds;//, dsTotal = null;
			DataView dv, dvTotal;
			string sql, regionId, regionName, regionShortName, regionLabel, stateName, stateAbbrev, worksheetName = "";
			string emptyRegion = "", emptyState = "";
			int timeStrYear;

			sql = "SELECT RegionId, Name, Shortname from TRegion";
			DataSet dsRegion = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			DataTable dtRegion = dsRegion.Tables[0];

			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));
			if (timeStr.Length == 4)
			{
				string cutoff = lookup.GetReportCutOffTime("SNCT022R1", NdbConstant.DB_ANALYSIS).ToString();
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
					{
						monthCount = cutoffMonth - 9;

						for (int i=10; i<=cutoffMonth; i++)
							monthArray.Add((reportYear-1) + i.ToString());
					}
					else
					{
						monthCount = cutoffMonth + 3;

						monthArray.Add((reportYear-1) + "10");
						monthArray.Add((reportYear-1) + "11");
						monthArray.Add((reportYear-1) + "12");
						for (int i=1; i<=cutoffMonth; i++)
							monthArray.Add(timeStrYear + "0" + i.ToString());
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

					monthArray.Add((reportYear-1) + "10");
					monthArray.Add((reportYear-1) + "11");
					monthArray.Add((reportYear-1) + "12");
					for (int i=1; i<=9; i++)
						monthArray.Add(timeStrYear + "0" + i.ToString());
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

					for (int i=10; i<=month; i++)
						monthArray.Add(timeStrYear + i.ToString());
				}
				else
				{
					reportYear = timeStrYear;
					CYMonthStart = (reportYear-1) + "10";
					monthCount = month + 3;

					monthArray.Add((reportYear-1) + "10");
					monthArray.Add((reportYear-1) + "11");
					monthArray.Add((reportYear-1) + "12");
					for (int i=1; i<=month; i++)
						monthArray.Add(timeStrYear + "0" + i.ToString());
				}
				CYMonthEnd = timeStr;
			}
			FYHeader = "FISCAL YEAR " + reportYear.ToString();


			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNCT022R1.xlsx", false);

			reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");

			string locationStr = this.LocationIn.Split(new Char[]{','})[0];

			sql = "EXEC POutputReportSNCT022R1 " +
				  "@Database=" + SqlAccess.SqlDB_Analysis + ", " +
				  "@LocationId=" + locationStr + ", " +
				  "@CYMonthStart=" + CYMonthStart + ", " +
				  "@CYMonthEnd=" + CYMonthEnd;
			ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, 			                              CommandType.Text, sql);
			dtCommodityGroup = ds.Tables[0];

			if (locationStr == "X")
			{
//				/******************************************
//				 * ALL - include States, Regions, and US
//				 *****************************************/
//				DataSet dsState;
//				emptyRegion = "Location:  ALL";
//				emptyState = "";
//
//				//
//				// Loop through each region and individual states within region
//				//
//				for (int regionIndex = -8; regionIndex <= -2; regionIndex++)
//				{
//					regionId = regionIndex.ToString();
//					sql = "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
//					dsState = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
//					regionName = dsState.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
//					regionLabel = "Region:  " + regionName;
//					regionShortName = dsState.Tables[0].Rows[0][2].ToString();
//
//					ds = GetForm153Data(regionId, SQL_STATE_MONTHLY);
//					if (monthArray.Count > 1)
//					{
//						dsTotal = GetForm153Data(regionId, SQL_STATE_TOTAL);
//					}
//					CategorizeAgencyId(ds);
//					for (int i = 0; i < SAArray.Count; i++)
//					{
//						for (int j = 0; j < monthArray.Count; j++)
//						{
//							ds.Tables[0].DefaultView.RowFilter = "(AgencyId = '" + SAArray[i].ToString() + "' AND " +
//								" CYMonth = " + monthArray[j].ToString() +
//								") OR " +
//								"(AgencyId IS NULL AND " +
//								monthArray[j].ToString() + " >= CYMonthStart AND " +
//								monthArray[j].ToString() + " <= CYMonthEnd" +
//								")";						   
//							dv = ds.Tables[0].DefaultView;
//							FYHeader = monthName[j].ToUpper() + " " + monthArray[j].ToString().Substring(0,4) + "  FISCAL YEAR " + reportYear.ToString();
//							BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_STATE_MONTHLY, monthArray[j].ToString());
//						}
//					
//						if (monthArray.Count > 1)
//						{
//							dsTotal.Tables[0].DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
//							dvTotal = dsTotal.Tables[0].DefaultView;
//							FYHeader = "OCT - " + monthName[monthArray.Count-1].ToString().ToUpper().Substring(0,3) + " " + monthArray[monthArray.Count-1].ToString().Substring(0,4) + "  FISCAL YEAR " + reportYear.ToString();
//							BindData(regionLabel, worksheetName, reportDate, reportTime, dvTotal, SQL_STATE_TOTAL, "");
//						}
//					}
//
//					GenerateRegionTotals(regionId, regionName, regionShortName, reportDate, reportTime);
//				}
//
//				GenerateUSTotals(reportDate, reportTime);
			}
			else if (locationStr == "0")
			{
				/**********
				 * US
				 *********/
				emptyRegion = "National";

				dtUSMonthly = ds.Tables[1];
				dtUSTotal = ds.Tables[2];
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

				dtSAMonthly = ds.Tables[1];
				dtSATotal = ds.Tables[2];
				dtRegionMonthly = ds.Tables[3];
				dtRegionTotal = ds.Tables[4];
				dtUSMonthly = ds.Tables[5];
				dtUSTotal = ds.Tables[6];
				CategorizeAgencyId(dtSAMonthly);
				for (int i = 0; i < SAArray.Count; i++)
				{
					string stateNameIndexed = GetStateAbbr(dsState, SAArray[i].ToString().Substring(0,2)) +
									          SAIndexArray[i];
					for (int j = 0; j < monthArray.Count; j++)
					{
						dtSAMonthly.DefaultView.RowFilter =  "(AgencyId = '" + SAArray[i].ToString() + "' AND " +
															 " CYMonth = " + monthArray[j].ToString() +
															 ") OR " +
															 "(AgencyId IS NULL AND " +
															 monthArray[j].ToString() + " >= CYMonthStart AND " +
															 monthArray[j].ToString() + " <= CYMonthEnd" +
															 ")";						   
						dv = dtSAMonthly.DefaultView;
						FYHeader = monthName[j].ToUpper() + " " + monthArray[j].ToString().Substring(0,4) + "  FISCAL YEAR " + reportYear.ToString();
						worksheetName = stateNameIndexed + " (" + monthName[j].ToString().Substring(0,3) + ")";
						BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_STATE_MONTHLY, monthArray[j].ToString());
					}
					
					if (monthArray.Count > 1)
					{
						dtSATotal.DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
						dvTotal = dtSATotal.DefaultView;
						FYHeader = "OCT - " + monthName[monthArray.Count-1].ToString().ToUpper().Substring(0,3) + " " + monthArray[monthArray.Count-1].ToString().Substring(0,4) + "  FISCAL YEAR " + reportYear.ToString();
						worksheetName = stateNameIndexed + " Total";
						BindData(regionLabel, worksheetName, reportDate, reportTime, dvTotal, SQL_STATE_TOTAL, "");
					}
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
				stateAbbrev = dsState.Tables[0].Rows[0][4].ToString();

				dtSAMonthly = ds.Tables[1];
				dtSATotal = ds.Tables[2];
				dtRegionMonthly = ds.Tables[3];
				dtRegionTotal = ds.Tables[4];
				dtUSMonthly = ds.Tables[5];
				dtUSTotal = ds.Tables[6];
				CategorizeAgencyId(dtSAMonthly);
				for (int i = 0; i < SAArray.Count; i++)
				{
					string stateNameIndexed = stateAbbrev + SAIndexArray[i];
					for (int j = 0; j < monthArray.Count; j++)
					{
						dtSAMonthly.DefaultView.RowFilter =  "(AgencyId = '" + SAArray[i].ToString() + "' AND " +
															 " CYMonth = " + monthArray[j].ToString() +
															 ") OR " +
															 "(AgencyId IS NULL AND " +
															 monthArray[j].ToString() + " >= CYMonthStart AND " +
															 monthArray[j].ToString() + " <= CYMonthEnd" +
															 ")";						   

						dv = dtSAMonthly.DefaultView;
						FYHeader = monthName[j].ToUpper() + " " + monthArray[j].ToString().Substring(0,4) + "  FISCAL YEAR " + reportYear.ToString();
						worksheetName = stateNameIndexed + " (" + monthName[j].ToString().Substring(0,3) + ")";
						BindData(regionLabel, worksheetName, reportDate, reportTime, dv, SQL_SA_MONTHLY, monthArray[j].ToString());
					}
				
					if (monthArray.Count > 1)
					{
						dtSATotal.DefaultView.RowFilter = "AgencyId = '" + SAArray[i].ToString() + "'";
						dvTotal = dtSATotal.DefaultView;
						FYHeader = "OCT - " + monthName[monthArray.Count-1].ToString().ToUpper().Substring(0,3) + " " + monthArray[monthArray.Count-1].ToString().Substring(0,4) + "  FISCAL YEAR " + reportYear.ToString();
						worksheetName = stateNameIndexed + " Total";
						BindData(regionLabel, worksheetName, reportDate, reportTime, dvTotal, SQL_SA_TOTAL, "");
					}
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
				sheet.Cells[4,4].Value = FYHeader;
				sheet.Cells[1,11].Value = reportDate;
				sheet.Cells[2,11].Value = reportTime;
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
					sheet.PageSetup.SetPrintTitleRows(1,10);
					sheet.PageSetup.SetPrintTitleColumns(1,12);
				}

				/*
				 * The last worksheet is the original, blank report template.  
				 * Hide this blank worksheet.
				 */
				xlApp.Worksheets[xlApp.Worksheets.Count].Visible = 0;
			}

			return xlApp;
		}


		private void CategorizeAgencyId (DataTable dt)
		{
			string agencyId;

			SAArray.Clear();

			/*
			 * Loop through DataSet to pick out distinct AgencyId(s) and
			 * store the distinct AgencyId(s) in SAArray.
			 */
			for (int i = 0; i < dt.Rows.Count; i++)
			{
				agencyId = dt.Rows[i][6].ToString().Trim();
				if (agencyId != "")
				{
					if (!SAArray.Contains(agencyId))
						SAArray.Add(agencyId);
				}
			}

			/*
			 * Loop through SAArray and assign sequential number (1, 2, etc.) to
			 * AgencyIDs that belong to the same state.   Such sequential indexing 
			 * is used to construct unique worksheet names that will be shown in 
			 * Excel workbook.
			 */
            if (SAArray.Count > 0)
            {
                int index = 0;
                if (SAArray.Count == 1)
                {
                    SAIndexArray.Add("");
                }
                else
                {
                    SAIndexArray.Add("");
                    for (int i = 0; i < (SAArray.Count - 1); i++)
                    {
                        if (SAArray[i].ToString().Substring(0, 2) == SAArray[i + 1].ToString().Substring(0, 2))
                        {
                            index++;
                            SAIndexArray.Add("_" + index.ToString());
                            if ((i + 1) == SAArray.Count)
                            {
                                index++;
                                SAIndexArray.Add("_" + index.ToString());
                                i++;
                            }
                        }
                        else
                        {
                            //if ((i > 0) && (SAArray[i - 1].ToString().Substring(0, 2) == SAArray[i].ToString().Substring(0, 2)))
                            //{
                            //    index++;
                            //    SAIndexArray.Add("_" + index.ToString());
                            //}
                            //else
                            //{
                                SAIndexArray.Add("");
                                if ((i + 1) == SAArray.Count)
                                {
                                    SAIndexArray.Add("");
                                    i++;
                                }

                            //}
                            index = 0;
                        }
                    }
                }
            }
		}


		private void BindCommodity(SAWorksheet sheet, int sqlType, string CYMonth)
		{
			int rowIndex = 12;
			string dataViewFilter, formulaGrandTotal = "";

			codeRow.Clear();

			dataViewFilter = "EntitlementCategoryCode = '$Code$'";
			if (CYMonth != "")
				dataViewFilter += " AND " + CYMonth + " >= CYMonthStart" +
					              " AND " + CYMonth + " <= CYMonthEnd";
			/*
			 * Load Commodity Name and Code for groups under Entitlement
			 */
			dtCommodityGroup.DefaultView.RowFilter = dataViewFilter.Replace("$Code$", "E");
			DataView dv = dtCommodityGroup.DefaultView;
			//dv.Sort = "GroupId, Shortname, CommodityId";
			if (dv.Count > 0)
			{
				rowIndex = BindCommodityGroup(sheet, dv, "Entitlement", rowIndex, sqlType);
				formulaGrandTotal = "$Col$" + rowIndex + ",";
			}
			/*
			 * Load Commodity Name and Code for groups under Free
			 */
			dtCommodityGroup.DefaultView.RowFilter = dataViewFilter.Replace("$Code$", "F");
			dv = dtCommodityGroup.DefaultView;
			if (dv.Count > 0)
			{
				rowIndex = BindCommodityGroup(sheet, dv, "Free", rowIndex+2, sqlType);
				formulaGrandTotal += "$Col$" + rowIndex + ",";
			}
			/*
			 * Load Commodity Name and Code for groups under Bonus
			 */ 
			dtCommodityGroup.DefaultView.RowFilter = dataViewFilter.Replace("$Code$", "B");
			dv = dtCommodityGroup.DefaultView;
			if (dv.Count > 0)
			{
				rowIndex = BindCommodityGroup(sheet, dv, "Bonus", rowIndex+2, sqlType);
				formulaGrandTotal += "$Col$" + rowIndex + ",";
			}
			/*
			 * Create the grand total row of Entitlement, Free, and Bonus.
			 */
			if (formulaGrandTotal != "")
			{
				formulaGrandTotal = "=SUM(" + formulaGrandTotal.Substring(0, formulaGrandTotal.Length-1) + ")";
				rowIndex = rowIndex + 2;
				sheet.Cells.MergeCells(rowIndex, 1, 1, 2);
				sheet.Cells[rowIndex,1].Value = "Total";
				sheet.Cells[rowIndex,1].Format.Font.Bold = 1;
				sheet.Cells[rowIndex,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
				sheet.Cells[rowIndex,3].Style.Number = 3;
				sheet.Cells[rowIndex,3].Formula = formulaGrandTotal.Replace("$Col$", "C");
				sheet.Cells[rowIndex,4].Style.Number = 3;
				sheet.Cells[rowIndex,4].Formula = formulaGrandTotal.Replace("$Col$", "D");
				sheet.Cells[rowIndex,5].Style.Number = 3;
				sheet.Cells[rowIndex,5].Formula = "=SUM(C" + rowIndex + ",D" + rowIndex + ")";
				sheet.Cells[rowIndex,6].Style.Number = 3;
				sheet.Cells[rowIndex,6].Formula = formulaGrandTotal.Replace("$Col$", "F");
				sheet.Cells[rowIndex,7].Style.Number = 3;
				sheet.Cells[rowIndex,7].Formula = formulaGrandTotal.Replace("$Col$", "G");
				sheet.Cells[rowIndex,8].Style.Number = 3;
				sheet.Cells[rowIndex,8].Formula = formulaGrandTotal.Replace("$Col$", "H");
				sheet.Cells[rowIndex,9].Style.Number = 3;
				sheet.Cells[rowIndex,9].Formula = formulaGrandTotal.Replace("$Col$", "I");
				sheet.Cells[rowIndex,10].Style.Number = 3;
				sheet.Cells[rowIndex,10].Formula = formulaGrandTotal.Replace("$Col$", "J");
				sheet.Cells[rowIndex,11].Style.Number = 3;
				sheet.Cells[rowIndex,11].Formula = "=SUM(F" + rowIndex + ":H" + rowIndex + ")";
				for (int col = 1; col <= 12; col++)
					sheet.Cells[rowIndex,col].Format.BackgroundColor = sheet.Cells[6,1].Format.BackgroundColor;
			}
			/*
			 * Footnote
			 */
			rowIndex += 3;
			sheet.Cells[rowIndex,1].Value = "*  Sum of columns 24, 25, and 26";
		}

		private int BindCommodityGroup(SAWorksheet sheet, DataView dv, string commodityGroup, int rowIndex, int sqlType)
		{
			int prevGroupId = -1;
			int groupRowStart = rowIndex;
			ArrayList groupTotalRowArray = new ArrayList();
			string key;
			try
			{
				foreach (DataRowView dataRow in dv)
				{
					if ((prevGroupId == -1) ||
						((prevGroupId != -1) && (prevGroupId == Convert.ToInt32(dataRow[1]))))
					{
					   
						if((sqlType==SQL_REGION_TOTAL)||(sqlType==SQL_SA_TOTAL)||(sqlType==SQL_US_TOTAL)||(sqlType==SQL_STATE_TOTAL))
						{
                            key = dataRow[0].ToString() + dataRow[1].ToString() + dataRow[3].ToString();
							if(codeRow.ContainsKey(key)==false)
							{
								//Commodity Name
								sheet.Cells[rowIndex,1].Value = dataRow[2].ToString();	
								//Commodity Code
								sheet.Cells[rowIndex,2].Value = dataRow[3].ToString();	
								sheet.Cells[rowIndex,2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
								// - 22 - WIC (A)
								sheet.Cells[rowIndex,3].Style.Number = 3;
								sheet.Cells[rowIndex,3].Value = 0;
								// - 22 - Elderly (B)
								sheet.Cells[rowIndex,4].Style.Number = 3;
								sheet.Cells[rowIndex,4].Value = 0;
								// - 23 -
								sheet.Cells[rowIndex,5].Style.Number = 3;
								sheet.Cells[rowIndex,5].Formula = "=SUM(C" + rowIndex + ",D" + rowIndex + ")";
								// - 24 -
								sheet.Cells[rowIndex,6].Style.Number = 3;
								sheet.Cells[rowIndex,6].Value = 0;
								// - 25 -
								sheet.Cells[rowIndex,7].Style.Number = 3;
								sheet.Cells[rowIndex,7].Value = 0;
								// - 26 -
								sheet.Cells[rowIndex,8].Style.Number = 3;
								sheet.Cells[rowIndex,8].Value = 0;
								// - 27 - Gains (A)
								sheet.Cells[rowIndex,9].Style.Number = 3;
								sheet.Cells[rowIndex,9].Value = 0;
								// - 27 - Loss (B)
								sheet.Cells[rowIndex,10].Style.Number = 3;
								sheet.Cells[rowIndex,10].Value = 0;
								// - 28 -
								sheet.Cells[rowIndex,11].Style.Number = 3;
								sheet.Cells[rowIndex,11].Formula = "=SUM(F" + rowIndex + ":H" + rowIndex + ")";
								codeRow[key] = rowIndex.ToString();
								prevGroupId = Convert.ToInt32(dataRow[1]);
								rowIndex++;
							}
						}
						else 
						{
							//Commodity Name
							sheet.Cells[rowIndex,1].Value = dataRow[2].ToString();	
							//Commodity Code
							sheet.Cells[rowIndex,2].Value = dataRow[3].ToString();	
							sheet.Cells[rowIndex,2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
							sheet.Cells[rowIndex,2].Format.Number = "49";
							// - 22 - WIC (A)
							sheet.Cells[rowIndex,3].Style.Number = 3;
							sheet.Cells[rowIndex,3].Value = 0;
							// - 22 - Elderly (B)
							sheet.Cells[rowIndex,4].Style.Number = 3;
							sheet.Cells[rowIndex,4].Value = 0;
							// - 23 -
							sheet.Cells[rowIndex,5].Style.Number = 3;
							sheet.Cells[rowIndex,5].Formula = "=SUM(C" + rowIndex + ",D" + rowIndex + ")";
							// - 24 -
							sheet.Cells[rowIndex,6].Style.Number = 3;
							sheet.Cells[rowIndex,6].Value = 0;
							// - 25 -
							sheet.Cells[rowIndex,7].Style.Number = 3;
							sheet.Cells[rowIndex,7].Value = 0;
							// - 26 -
							sheet.Cells[rowIndex,8].Style.Number = 3;
							sheet.Cells[rowIndex,8].Value = 0;
							// - 27 - Gains (A)
							sheet.Cells[rowIndex,9].Style.Number = 3;
							sheet.Cells[rowIndex,9].Value = 0;
							// - 27 - Loss (B)
							sheet.Cells[rowIndex,10].Style.Number = 3;
							sheet.Cells[rowIndex,10].Value = 0;
							// - 28 -
							sheet.Cells[rowIndex,11].Style.Number = 3;
							sheet.Cells[rowIndex,11].Formula = "=SUM(F" + rowIndex + ":H" + rowIndex + ")";
							// - 29 -
							switch (sqlType)
							{
								case SQL_SA_MONTHLY:
								case SQL_STATE_MONTHLY:	sheet.Cells[rowIndex,12].Format.Number = "0.00000";
									sheet.Cells[rowIndex,12].Value = 0;
									break;
								default:				sheet.Cells[rowIndex,12].Value = "";
									break;
							}

							key = dataRow[0].ToString() + dataRow[1].ToString() + dataRow[3].ToString();
							codeRow[key] = rowIndex.ToString();
							prevGroupId = Convert.ToInt32(dataRow[1]);
							rowIndex++;
						}
					}
					else
					{
						/*
						 * Current row in DataView starts a new commodity group.
						 * Create a "Group Total" row for the previous commodity group.
						 */
						sheet.Cells.MergeCells(rowIndex, 1, 1, 2);
						sheet.Cells[rowIndex,1].Value = "Group Total";
						sheet.Cells[rowIndex,1].Format.Font.Bold = 1;
						sheet.Cells[rowIndex,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
						sheet.Cells[rowIndex,3].Style.Number = 3;
						sheet.Cells[rowIndex,3].Formula = "=SUM(C" + groupRowStart + ":C" + (rowIndex-1) + ")";
						sheet.Cells[rowIndex,4].Style.Number = 3;
						sheet.Cells[rowIndex,4].Formula = "=SUM(D" + groupRowStart + ":D" + (rowIndex-1) + ")";
						sheet.Cells[rowIndex,5].Style.Number = 3;
						sheet.Cells[rowIndex,5].Formula = "=SUM(C" + rowIndex + ",D" + rowIndex + ")";
						sheet.Cells[rowIndex,6].Style.Number = 3;
						sheet.Cells[rowIndex,6].Formula = "=SUM(F" + groupRowStart + ":F" + (rowIndex-1) + ")";
						sheet.Cells[rowIndex,7].Style.Number = 3;
						sheet.Cells[rowIndex,7].Formula = "=SUM(G" + groupRowStart + ":G" + (rowIndex-1) + ")";
						sheet.Cells[rowIndex,8].Style.Number = 3;
						sheet.Cells[rowIndex,8].Formula = "=SUM(H" + groupRowStart + ":H" + (rowIndex-1) + ")";
						sheet.Cells[rowIndex,9].Style.Number = 3;
						sheet.Cells[rowIndex,9].Formula = "=SUM(I" + groupRowStart + ":I" + (rowIndex-1) + ")";
						sheet.Cells[rowIndex,10].Style.Number = 3;
						sheet.Cells[rowIndex,10].Formula = "=SUM(J" + groupRowStart + ":J" + (rowIndex-1) + ")";
						sheet.Cells[rowIndex,11].Style.Number = 3;
						sheet.Cells[rowIndex,11].Formula = "=SUM(F" + rowIndex + ":H" + rowIndex + ")";
						sheet.Cells[rowIndex,12].Value = "";
						for (int col = 1; col <= 12; col++)
							sheet.Cells[rowIndex,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgDotted);
						prevGroupId = Convert.ToInt32(dataRow[1]);
						groupTotalRowArray.Add(rowIndex);
						rowIndex = rowIndex + 2;
						/*
						 * Write the current row in DataView, which starts a new commodity group.
						 */
						groupRowStart = rowIndex;
						sheet.Cells[rowIndex,1].Value = dataRow[2].ToString();
						sheet.Cells[rowIndex,2].Value = dataRow[3].ToString();
						sheet.Cells[rowIndex,2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
						sheet.Cells[rowIndex,2].Format.Number = "49";
						sheet.Cells[rowIndex,3].Style.Number = 3;
						sheet.Cells[rowIndex,3].Value = 0;
						sheet.Cells[rowIndex,4].Style.Number = 3;
						sheet.Cells[rowIndex,4].Value = 0;
						sheet.Cells[rowIndex,5].Style.Number = 3;
						sheet.Cells[rowIndex,5].Formula = "=SUM(C" + rowIndex + ",D" + rowIndex + ")";
						sheet.Cells[rowIndex,6].Style.Number = 3;
						sheet.Cells[rowIndex,6].Value = 0;
						sheet.Cells[rowIndex,7].Style.Number = 3;
						sheet.Cells[rowIndex,7].Value = 0;
						sheet.Cells[rowIndex,8].Style.Number = 3;
						sheet.Cells[rowIndex,8].Value = 0;
						sheet.Cells[rowIndex,9].Style.Number = 3;
						sheet.Cells[rowIndex,9].Value = 0;
						sheet.Cells[rowIndex,10].Style.Number = 3;
						sheet.Cells[rowIndex,10].Value = 0;
						sheet.Cells[rowIndex,11].Style.Number = 3;
						sheet.Cells[rowIndex,11].Formula = "=SUM(F" + rowIndex + ":H" + rowIndex + ")";
						switch (sqlType)
						{
							case SQL_SA_MONTHLY:
							case SQL_STATE_MONTHLY:	sheet.Cells[rowIndex,12].Format.Number = "0.00000";
								sheet.Cells[rowIndex,12].Value = 0;
								break;
							default:				sheet.Cells[rowIndex,12].Value = "";
								break;
						}

						prevGroupId = Convert.ToInt32(dataRow[1]);
						key = dataRow[0].ToString() + dataRow[1].ToString() + dataRow[3].ToString();
						codeRow[key] = rowIndex.ToString();
						rowIndex++;
					}
				}

				/*
				 * At the end of the DataView; create the last Group Total row.
				 */
				sheet.Cells.MergeCells(rowIndex, 1, 1, 2);
				sheet.Cells[rowIndex,1].Value = "Group Total";
				sheet.Cells[rowIndex,1].Format.Font.Bold = 1;
				sheet.Cells[rowIndex,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
				sheet.Cells[rowIndex,3].Style.Number = 3;
				sheet.Cells[rowIndex,3].Formula = "=SUM(C" + groupRowStart + ":C" + (rowIndex-1) + ")";
				sheet.Cells[rowIndex,4].Style.Number = 3;
				sheet.Cells[rowIndex,4].Formula = "=SUM(D" + groupRowStart + ":D" + (rowIndex-1) + ")";
				sheet.Cells[rowIndex,5].Style.Number = 3;
				sheet.Cells[rowIndex,5].Formula = "=SUM(C" + rowIndex + ",D" + rowIndex + ")";
				sheet.Cells[rowIndex,6].Style.Number = 3;
				sheet.Cells[rowIndex,6].Formula = "=SUM(F" + groupRowStart + ":F" + (rowIndex-1) + ")";
				sheet.Cells[rowIndex,7].Style.Number = 3;
				sheet.Cells[rowIndex,7].Formula = "=SUM(G" + groupRowStart + ":G" + (rowIndex-1) + ")";
				sheet.Cells[rowIndex,8].Style.Number = 3;
				sheet.Cells[rowIndex,8].Formula = "=SUM(H" + groupRowStart + ":H" + (rowIndex-1) + ")";
				sheet.Cells[rowIndex,9].Style.Number = 3;
				sheet.Cells[rowIndex,9].Formula = "=SUM(I" + groupRowStart + ":I" + (rowIndex-1) + ")";
				sheet.Cells[rowIndex,10].Style.Number = 3;
				sheet.Cells[rowIndex,10].Formula = "=SUM(J" + groupRowStart + ":J" + (rowIndex-1) + ")";
				sheet.Cells[rowIndex,11].Style.Number = 3;
				sheet.Cells[rowIndex,11].Formula = "=SUM(F" + rowIndex + ":H" + rowIndex + ")";
				sheet.Cells[rowIndex,12].Value = "";
				for (int col = 1; col <= 12; col++)
					sheet.Cells[rowIndex,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgDotted);
				groupTotalRowArray.Add(rowIndex);

				/*
				 * Create the Excel SUM() formula that calculates the sum total for Entitlement,
				 * Free, or Bonus.
				 */
				string formulaEFBTotal = "";
				for (int i = 0; i < groupTotalRowArray.Count; i++)
					formulaEFBTotal += "$Col$" + groupTotalRowArray[i].ToString() + ",";
				formulaEFBTotal = "=SUM(" + formulaEFBTotal.Substring(0, formulaEFBTotal.Length-1) + ")";

				/*
				 * Create the total row for Entitlement, Free, or Bonus.
				 */
				rowIndex = rowIndex + 2;
				sheet.Cells.MergeCells(rowIndex, 1, 1, 2);
				sheet.Cells[rowIndex,1].Value = commodityGroup + " Total";
				sheet.Cells[rowIndex,1].Format.Font.Bold = 1;
				sheet.Cells[rowIndex,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
				sheet.Cells[rowIndex,3].Style.Number = 3;
				sheet.Cells[rowIndex,3].Formula = formulaEFBTotal.Replace("$Col$", "C");
				sheet.Cells[rowIndex,4].Style.Number = 3;
				sheet.Cells[rowIndex,4].Formula = formulaEFBTotal.Replace("$Col$", "D");
				sheet.Cells[rowIndex,5].Style.Number = 3;
				sheet.Cells[rowIndex,5].Formula = "=SUM(C" + rowIndex + ",D" + rowIndex + ")";
				sheet.Cells[rowIndex,6].Style.Number = 3;
				sheet.Cells[rowIndex,6].Formula = formulaEFBTotal.Replace("$Col$", "F");
				sheet.Cells[rowIndex,7].Style.Number = 3;
				sheet.Cells[rowIndex,7].Formula = formulaEFBTotal.Replace("$Col$", "G");
				sheet.Cells[rowIndex,8].Style.Number = 3;
				sheet.Cells[rowIndex,8].Formula = formulaEFBTotal.Replace("$Col$", "H");
				sheet.Cells[rowIndex,9].Style.Number = 3;
				sheet.Cells[rowIndex,9].Formula = formulaEFBTotal.Replace("$Col$", "I");
				sheet.Cells[rowIndex,10].Style.Number = 3;
				sheet.Cells[rowIndex,10].Formula = formulaEFBTotal.Replace("$Col$", "J");
				sheet.Cells[rowIndex,11].Style.Number = 3;
				sheet.Cells[rowIndex,11].Formula = "=SUM(F" + rowIndex + ":H" + rowIndex + ")";
				for (int col = 1; col <= 12; col++)
					sheet.Cells[rowIndex,col].Format.BackgroundColor = sheet.Cells[6,1].Format.BackgroundColor;

				return rowIndex;
			}
			catch(Exception e)
			{
				string str=e.Message; 
				return 0;
			}
		}


		private bool BindData(string region, string worksheetName,
							  string reportDate, string reportTime,
							  DataView dv, int sqlType, string CYMonth)
		{
			SAWorksheet sheet;

			worksheetNameArray.Add(worksheetName);
			sheet = createOneSheet();

			BindCommodity(sheet, sqlType, CYMonth);

			// Report Header
			sheet.Cells[2,1].Value = region;
			sheet.Cells[4,4].Value = FYHeader;
			sheet.Cells[1,11].Value = reportDate;
			sheet.Cells[2,11].Value = reportTime;

			int colEntitlementCategoryCode = 0, colFoodGroupId = 0, colCommodityCode = 0;
			int colPerUnitCost = 0,colElementId = 0, colValue = 0;// colCYMonth = 0, 
			if ((sqlType == SQL_SA_MONTHLY) ||
				(sqlType == SQL_STATE_MONTHLY))
			{
				foreach (DataRowView row in dv)
				{
					if (row[8].ToString() != "")
					{
						sheet.Cells[3,1].Value = "State:  " + row[7].ToString() + " - " + row[8].ToString();	
						break;
					}
				}

				colEntitlementCategoryCode = 0;
				colFoodGroupId = 1;
				colCommodityCode = 2;
				colPerUnitCost = 3;
//				colCYMonth = 9;
				colElementId = 10;
				colValue = 11;
			}
			else if (sqlType == SQL_SA_TOTAL)
			{
				foreach (DataRowView row in dv)
				{
					if (row[2].ToString() != "")
					{
						sheet.Cells[3,1].Value = "State:  " + row[1].ToString() + " - " + row[2].ToString();	
						break;
					}
				}

				colElementId = 3;
				colEntitlementCategoryCode = 4;
				colFoodGroupId = 5;
				colCommodityCode = 6;
				colValue = 7;
			}
			else if (sqlType == SQL_STATE_TOTAL)
			{
				foreach (DataRowView row in dv)
				{
					if (row[2].ToString() != "")
					{
						sheet.Cells[3,1].Value = "State:  " + row[1].ToString() + " - " + row[2].ToString();	
						break;
					}
				}

				colElementId = 3;
				colEntitlementCategoryCode = 4;
				colFoodGroupId = 5;
				colCommodityCode = 6;
				colValue = 7;			}
			else if ((sqlType == SQL_REGION_MONTHLY) ||
				     (sqlType == SQL_US_MONTHLY))
			{
				sheet.Cells[3,1].Value = "";

//				colCYMonth = 0;
				colElementId = 1;
				colEntitlementCategoryCode = 2;
				colFoodGroupId = 3;
				colCommodityCode = 4;
				colValue = 5;
			}
			else if ((sqlType == SQL_REGION_TOTAL) ||
					 (sqlType == SQL_US_TOTAL))
			{
				sheet.Cells[3,1].Value = "";

				colElementId = 0;
				colEntitlementCategoryCode = 1;
				colFoodGroupId = 2;
				colCommodityCode = 3;
				colValue = 4;
			}
			else  
			{
				//Hide the Reporting Unit field for Regional or National Total worksheet
				sheet.Cells[4,1].Value = "";
				sheet.Cells[4,2].Value = "";
				sheet.Cells[5,2].Value = "";

//				colCYMonth = 0;
				colElementId = 1;
				colValue = 2;
			}

			
			foreach (DataRowView dataRow in dv)
			{
				string key = dataRow[colEntitlementCategoryCode].ToString() + 
					         dataRow[colFoodGroupId].ToString() + 
					         dataRow[colCommodityCode].ToString();
				if (codeRow.ContainsKey(key))
				{
					int row = Convert.ToInt32(codeRow[key]);					

					if ((sqlType == SQL_SA_MONTHLY) || (sqlType == SQL_STATE_MONTHLY))
						sheet.Cells[row,12].Value = Convert.ToDouble(dataRow[colPerUnitCost]);
					else
						sheet.Cells[row,12].Value = "";
					switch(dataRow[colElementId].ToString())
					{
						/*
						 * ElementId dictates the column in which data should appear in the worksheet.
						 * CommodityId, as stored in the codeRow StringDictionary object, is 
						 * translated into the row number in which data should appear.
						 */
						case "8013":	sheet.Cells[row,3].Value = Convert.ToInt64(dataRow[colValue]); 
										break;
						case "8014":	sheet.Cells[row,4].Value = Convert.ToInt64(dataRow[colValue]); 
										break;
						case "8016":	sheet.Cells[row,6].Value = Convert.ToInt64(dataRow[colValue]); 
										break;
						case "8017":	sheet.Cells[row,7].Value = Convert.ToInt64(dataRow[colValue]); 
										break;
//						case "8018":	sheet.Cells[row,7].Value = Convert.ToInt64(dataRow[colValue]); 
//										break;
//						case "8019":	sheet.Cells[row,7].Value = Convert.ToInt64(dataRow[colValue]); 
//										break;
						case "8020":	sheet.Cells[row,8].Value = Convert.ToInt64(dataRow[colValue]); 
										break;
						case "8022":	sheet.Cells[row,9].Value = Convert.ToInt64(dataRow[colValue]); 
										break;
//						case "8023":	sheet.Cells[row,9].Value = Convert.ToInt64(dataRow[colValue]); 
//										break;
//						case "8024":	sheet.Cells[row,9].Value = Convert.ToInt64(dataRow[colValue]); 
//										break;
//						case "8025":	sheet.Cells[row,9].Value = Convert.ToInt64(dataRow[colValue]); 
//										break;
						case "8026":	sheet.Cells[row,10].Value = Convert.ToInt64(dataRow[colValue]); 
										break;
//						case "8027":	sheet.Cells[row,10].Value = Convert.ToInt64(dataRow[colValue]); 
//										break;
//						case "8028":	sheet.Cells[row,10].Value = Convert.ToInt64(dataRow[colValue]); 
//										break;
					}
				}

////				if ((sqlType == SQL_MONTHLY) &&
////				    (Convert.ToBoolean(row[7])) &&
////				    (sheet.Cells[11+rowOffset,2].Value.ToString() == ""))
////				{
////					sheet.Cells[11+rowOffset,2].Value = "*";
////					sheet.Cells[24,2].Value = "*";
////					sheet.Cells[31,1].Value = "*  Estimated -- prior month data used for one or more state agencies";
////				}
			}

		return true;
		}


		private void GenerateRegionTotals(string regionId, string regionName, string regionShortName, 
										  string reportDate, string reportTime)
		{
			string regionCaption, worksheetName;
			DataView dv;

			for (int j = 0; j < monthArray.Count; j++)
			{
				dtRegionMonthly.DefaultView.RowFilter = "CYMonth = " + monthArray[j].ToString();						   
				dv = dtRegionMonthly.DefaultView;
				regionCaption = "Region:  " + regionName ;
				worksheetName = regionShortName + " (" + monthName[j].ToString().Substring(0,3) + ")";
				FYHeader = monthName[j].ToUpper() + " " + monthArray[j].ToString().Substring(0,4) + "  FISCAL YEAR " + reportYear.ToString();
				BindData(regionCaption, worksheetName, reportDate, reportTime, dv, SQL_REGION_MONTHLY, monthArray[j].ToString());
			}
				
			if (monthArray.Count > 1)
			{
				dv = dtRegionTotal.DefaultView;
				regionCaption = "Region:  " + regionName ;
				worksheetName = regionShortName + " Total";
				FYHeader = "OCT - " + monthName[monthArray.Count-1].ToString().ToUpper().Substring(0,3) + " " + monthArray[monthArray.Count-1].ToString().Substring(0,4) + "  FISCAL YEAR " + reportYear.ToString();
				BindData(regionCaption, worksheetName, reportDate, reportTime, dv, SQL_REGION_TOTAL, "");
			}


//			ds = GetForm153IsEstimateData(regionId);
//			if (ds.Tables[0].Rows.Count > 0)
//			{
//				SetEstimateForTotalWorksheet(ds);
//			}
		}

		
		private void GenerateUSTotals(string reportDate, string reportTime)
		{
			string regionCaption, worksheetName;
			DataView dv;

			for (int j = 0; j < monthArray.Count; j++)
			{
				dtUSMonthly.DefaultView.RowFilter = "CYMonth = " + monthArray[j].ToString();						   
				dv = dtUSMonthly.DefaultView;
				regionCaption = "National";
				worksheetName = "US (" + monthName[j].ToString().Substring(0,3) + ")";
				FYHeader = monthName[j].ToUpper() + " " + monthArray[j].ToString().Substring(0,4) + "  FISCAL YEAR " + reportYear.ToString();
				BindData(regionCaption, worksheetName, reportDate, reportTime, dv, SQL_US_MONTHLY, monthArray[j].ToString());
			}
				
			if (monthArray.Count > 1)
			{
				dv = dtUSTotal.DefaultView;
				regionCaption = "National";
				worksheetName = "US Total";
				FYHeader = "OCT - " + monthName[monthArray.Count-1].ToString().ToUpper().Substring(0,3) + " " + monthArray[monthArray.Count-1].ToString().Substring(0,4) + "  FISCAL YEAR " + reportYear.ToString();
				BindData(regionCaption, worksheetName, reportDate, reportTime, dv, SQL_US_TOTAL, "");
			}

			
//			ds = GetForm153IsEstimateData("ALL");
//			if (ds.Tables[0].Rows.Count > 0)
//			{
//				SetEstimateForTotalWorksheet(ds);
//			}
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
                    int t = Convert.ToInt32(dsState.Tables[0].Rows[i][3].ToString());
                    string tt = dsState.Tables[0].Rows[i][4].ToString();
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
			/*
			 * 1) Round 1
			 *    Copy blank report template (worksheet[1]).
			 *    Blank template now becomes worksheet[2].
			 *    Return worksheet[1] to be populated with data.
			 * 2) Round 2
			 *    Copy blank report template, which is now worksheet[2].
			 *    Blank template now becomes worksheet[3].
			 *    Return worksheet[2] to be populated with data.
			 */
			xlApp.Worksheets[worksheetNameArray.Count].Copy();

			SAWorksheet sheet = xlApp.Worksheets[worksheetNameArray.Count]; 
			sheet.ShowGridlines = 0;

			/*
			 * Re-initialize new worksheet
			 */
//			sheet.Cells[2,1].Value = "";
//			sheet.Cells[3,1].Value = "";
//			sheet.Cells[4,1].Value = "";
//			sheet.Cells[4,2].Value = "";
//			sheet.Cells[5,1].Value = "";

			for (int row = 12; row <= 500; row++)
				for (int col = 1; col <= 12; col++)
				{
					sheet.Cells[row,col].ClearContents();
					sheet.Cells[row,col].Format.Font.Bold = 0;
				}

			return sheet; 
		}

		private void SetEstimateForTotalWorksheet(DataSet ds)
		{
			SAWorksheet sheet = xlApp.Worksheets[worksheetNameArray.Count]; 

			for (int i=0; i<ds.Tables[0].Rows.Count; i++)
			{
				switch(ds.Tables[0].Rows[i][0].ToString().Substring(4))
				{
					case "10":	sheet.Cells[11,2].Value = "*"; break;
					case "11":	sheet.Cells[12,2].Value = "*"; break;
					case "12":	sheet.Cells[13,2].Value = "*"; break;
					case "01":	sheet.Cells[14,2].Value = "*"; break;
					case "02":	sheet.Cells[15,2].Value = "*"; break;
					case "03":	sheet.Cells[16,2].Value = "*"; break;
					case "04":	sheet.Cells[17,2].Value = "*"; break;
					case "05":	sheet.Cells[18,2].Value = "*"; break;
					case "06":	sheet.Cells[19,2].Value = "*"; break;
					case "07":	sheet.Cells[20,2].Value = "*"; break;
					case "08":	sheet.Cells[21,2].Value = "*"; break;
					case "09":	sheet.Cells[22,2].Value = "*"; break;
				}
			}

			sheet.Cells[24,2].Value = "*";
			sheet.Cells[31,1].Value = "*  Estimated -- prior month data used for one or more state agencies";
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

//		private DataSet GetCommodityGroup()
//		{
//			//			StringBuilder sql = new StringBuilder(@"
//			//					SELECT FGCC.EntitlementCategoryCode, FGCC.FoodGroupId, C.Shortname, C.CommodityCode,
//			//						   FGCC.CYMonthStart, FGCC.CYMonthEnd
//			//					FROM TFoodGroup_CommodityCategory FGCC
//			//						 INNER JOIN TCommodity C
//			//									ON FGCC.CommodityId = C.CommodityId
//			//									AND FGCC.ProgramId = 'CSFP'
//			//									AND FGCC.CYMonthStart <= $CYMonthEnd$
//			//									AND FGCC.CYMonthEnd >= $CYMonthStart$
//			//					ORDER BY FGCC.EntitlementCategoryCode, FGCC.FoodGroupId, C.Shortname, C.CommodityCode			
//			//			");
//			StringBuilder sql = new StringBuilder(@"
//					SELECT DISTINCT CC.EntitlementCategoryCode, FG.FoodGroupId, 
//						            C.Shortname, C.CommodityCode, 
//                                    CC.CYMonthStart, CC.CYMonthEnd
//					FROM TCommodity C
//						 INNER JOIN TCommodityWhen CW
//									ON CW.CommodityId = C.CommodityId
//									AND CW.CYMonthStart <= $CYMonthEnd$
//									AND CW.CYMonthEnd >= $CYMonthStart$
//						 INNER JOIN TCommodityCategory CC
//									ON CC.CommodityId = C.CommodityId
//									AND CC.ProgramId = 'CSFP'
//									AND CC.CYMonthStart <= $CYMonthEnd$
//									AND CC.CYMonthEnd >= $CYMonthStart$
//						 INNER JOIN TFoodGroupFactor FGF
//									ON FGF.CommodityId = C.CommodityId
//                                    AND FGF.CYMonthStart <= $CYMonthEnd$
//                                    AND FGF.CYMonthEnd >= $CYMonthStart$
//                                    AND FGF.CYMonthStart <= CC.CYMonthEnd
//                                    AND FGF.CYMonthEnd >= CC.CYMonthStart
//						 INNER JOIN TFoodGroup FG
//									ON FG.FoodGroupId = FGF.FoodGroupId
//									AND FG.ProgramId = 'CSFP'
//			");
//
//			sql.Replace("$CYMonthStart$", CYMonthStart);
//			sql.Replace("$CYMonthEnd$", CYMonthEnd);
//
//			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
//			return ds;
//		}
//
//		
//		private DataSet GetForm153Data(string location, int sqlType)
//		{
//			/*
//			 * TFoodGroup_CommodityCategory contains duplicate records for identical CommodityId, 
//			 * thus resulting in double records of UnitCost and doubling the $ amount in report.
//			 * For now use DISTINCT to filter out duplicate records in @TPerUnitCost.
//			 */
//			//			StringBuilder sql1 = new StringBuilder(@"
//			//					DECLARE @TPerUnitCost TABLE
//			//					(CommodityCode VARCHAR(10),
//			//					 PerUnitCost DECIMAL(9,5),
//			//					 CYMonthStart INT,
//			//					 CYMonthEnd INT
//			//					)
//			//
//			//					INSERT INTO @TPerUnitCost
//			//					SELECT DISTINCT C.CommodityCode, (C.PackageWeight*CP.Price/C.PackageSize),
//			//						   CP.CYMonthStart, CP.CYMonthEnd
//			//					FROM TFoodGroup_CommodityCategory FGCC
//			//						 INNER JOIN TCommodity C
//			//									ON FGCC.CommodityId = C.CommodityId
//			//									AND FGCC.ProgramId = 'CSFP'
//			//									AND FGCC.CYMonthStart <= $CYMonthEnd$
//			//									AND FGCC.CYMonthEnd >= $CYMonthStart$
//			//						 INNER JOIN TCommodityPrice CP
//			//									ON C.CommodityId = CP.CommodityId
//			//									AND CP.CYMonthStart <= $CYMonthEnd$
//			//									AND CP.CYMonthEnd >= $CYMonthStart$
//			//			");
//			StringBuilder sql1 = new StringBuilder(@"
//					DECLARE @TPerUnitCost TABLE
//					(EntitlementCategoryCode CHAR(1),
//                     FoodGroupId INT,
//                     CommodityId INT,
//                     CommodityCode VARCHAR(10),
//					 PerUnitCost DECIMAL(9,5),
//					 CYMonthStart INT,
//					 CYMonthEnd INT
//					)
//
//					INSERT INTO @TPerUnitCost
//					SELECT DISTINCT CC.EntitlementCategoryCode, FG.FoodGroupId, C.CommodityId, C.CommodityCode, 
//                                    (C.PackageWeight*CP.Price/C.PackageSize), CP.CYMonthStart, CP.CYMonthEnd
//					FROM TCommodity C
//						 INNER JOIN TCommodityWhen CW
//									ON C.CommodityId = CW.CommodityId
//									AND CW.CYMonthStart <= $CYMonthEnd$
//									AND CW.CYMonthEnd >= $CYMonthStart$
//						 INNER JOIN TCommodityCategory CC
//									ON C.CommodityId = CC.CommodityId
//									AND CC.ProgramId = 'CSFP'
//									AND CC.CYMonthStart <= $CYMonthEnd$
//									AND CC.CYMonthEnd >= $CYMonthStart$
//						 INNER JOIN TCommodityPrice CP
//									ON C.CommodityId = CP.CommodityId
//									AND CP.CYMonthStart <= $CYMonthEnd$
//									AND CP.CYMonthEnd >= $CYMonthStart$
//                                    AND CP.CYMonthStart <= CC.CYMonthEnd
//                                    AND CP.CYMonthEnd >= CC.CYMonthStart
//                         INNER JOIN TFoodGroupFactor FGF
//                                    ON FGF.CommodityId = C.CommodityId
//                                    AND FGF.CYMonthStart <= $CYMonthEnd$
//                                    AND FGF.CYMonthEnd >= $CYMonthStart$
//                                    AND FGF.CYMonthStart <= CC.CYMonthEnd
//                                    AND FGF.CYMonthEnd >= CC.CYMonthStart
//                         INNER JOIN TFoodGroup FG
//                                    ON FG.FoodGroupId = FGF.FoodGroupId
//                                    AND FG.ProgramId = 'CSFP'
//			");
//			StringBuilder sql2 = new StringBuilder(@"
//					SELECT $Columns$
//					FROM @TPerUnitCost PUC
//						 LEFT JOIN $DB$..TMeasure08 M
//								   ON M.LookupId = PUC.CommodityCode
//								   AND M.CYMonth BETWEEN PUC.CYMonthStart and PUC.CYMonthEnd
//								   AND M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
//								   AND M.ElementId IN (8013,8014,8016,8017,8018,8019,8020,8022,8023,8024,8025,8026,8027,8028)
//								   AND M.AgencyId IN
//										(SELECT APFW.AgencyId
//										 FROM TAgency_Program_FormWhen APFW
//										 INNER JOIN TAgency A 
//													ON APFW.AgencyId = A.AgencyId
//													AND APFW.FormId = '153'
//													AND APFW.ProgramId = 'CSFP'
//													AND APFW.CYMonthStart <= $CYMonthEnd$
//													AND APFW.CYMonthEnd >= $CYMonthStart$
//										 INNER JOIN TState S 
//													ON A.StateId = S.StateId
//													$LocationSQL$
//										)
//						 LEFT JOIN TAgency A
//								   ON M.AgencyId = A.AgencyId
//						 LEFT JOIN TState S
//								   ON S.StateId = A.StateId
//					$TotalGroupBy$
//                    $OrderBy$
//			");
//			StringBuilder sql3 = new StringBuilder(@"
//					SELECT $Columns$
//					FROM @TPerUnitCost PUC
//						 INNER JOIN $DB$..TMeasure08 M
//								   ON M.LookupId = PUC.CommodityCode
//								   AND M.CYMonth BETWEEN PUC.CYMonthStart and PUC.CYMonthEnd
//								   AND M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
//								   AND M.ElementId IN (8013,8014,8016,8017,8018,8019,8020,8022,8023,8024,8025,8026,8027,8028)
//								   AND M.AgencyId IN
//										(SELECT APFW.AgencyId
//										 FROM TAgency_Program_FormWhen APFW
//										 INNER JOIN TAgency A 
//													ON APFW.AgencyId = A.AgencyId
//													AND APFW.FormId = '153'
//													AND APFW.ProgramId = 'CSFP'
//													AND APFW.CYMonthStart <= $CYMonthEnd$
//													AND APFW.CYMonthEnd >= $CYMonthStart$
//										 INNER JOIN TState S 
//													ON A.StateId = S.StateId
//													$LocationSQL$
//										)
//						 INNER JOIN TAgency A
//								   ON M.AgencyId = A.AgencyId
//						 INNER JOIN TState S
//								   ON S.StateId = A.StateId
//					$TotalGroupBy$
//                    $OrderBy$
//			");
//			StringBuilder sql = new StringBuilder();
//
//			if (location == "ALL")
//			{
//				switch(sqlType)
//				{
//					case SQL_US_MONTHLY:	 sql = sql1.Append(sql3);
//						sql.Replace("$Columns$", "M.CYMonth, M.ElementId, PUC.EntitlementCategoryCode, PUC.FoodGroupId, M.LookupId, SUM(M.CellValue*PUC.PerUnitCost) AS Value ");
//						sql.Replace("$LocationSQL$", "");
//						sql.Replace("$TotalGroupBy$", "GROUP BY M.CYMonth, M.ElementId, PUC.EntitlementCategoryCode, PUC.FoodGroupId, M.LookupId");
//						sql.Replace("$OrderBy$", "ORDER BY M.CYMonth, M.ElementId, M.LookupId");
//						break;
//					case SQL_US_TOTAL:		 sql = sql1.Append(sql3);
//						sql.Replace("$Columns$", "M.ElementId, PUC.EntitlementCategoryCode, PUC.FoodGroupId, M.LookupId, SUM(M.CellValue*PUC.PerUnitCost) AS Value ");
//						sql.Replace("$LocationSQL$", "");
//						sql.Replace("$TotalGroupBy$", "GROUP BY M.ElementId, PUC.EntitlementCategoryCode, PUC.FoodGroupId, M.LookupId");
//						sql.Replace("$OrderBy$", "ORDER BY M.ElementId, M.LookupId");
//						break;
//				}
//			}
//			else if (Convert.ToInt32(location) < 0)	//Region
//			{
//				switch(sqlType)
//				{
//					case SQL_STATE_MONTHLY:	 sql = sql1.Append(sql2);
//						sql.Replace("$Columns$", "PUC.EntitlementCategoryCode, PUC.FoodGroupId, PUC.CommodityCode, PUC.PerUnitCost, PUC.CYMonthStart, PUC.CYMonthEnd, M.AgencyId, S.ShortName, A.Name, M.CYMonth, M.ElementId, (M.CellValue*PUC.PerUnitCost) AS Value ");
//						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
//						sql.Replace("$TotalGroupBy$", "");
//						sql.Replace("$OrderBy$", "ORDER BY M.AgencyId, M.CYMonth, M.ElementId, PUC.CommodityCode");
//						break;
//					case SQL_STATE_TOTAL:	 sql = sql1.Append(sql3);
//						sql.Replace("$Columns$", "M.AgencyId, S.ShortName, A.Name, M.ElementId, PUC.EntitlementCategoryCode, PUC.FoodGroupId, M.LookupId, SUM(M.CellValue*PUC.PerUnitCost) AS Value ");
//						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
//						sql.Replace("$TotalGroupBy$", "GROUP BY M.AgencyId, S.ShortName, A.Name, M.ElementId, PUC.EntitlementCategoryCode, PUC.FoodGroupId, M.LookupId");
//						sql.Replace("$OrderBy$", "ORDER BY M.AgencyId, M.ElementId, M.LookupId");
//						break;
//					case SQL_REGION_MONTHLY: sql = sql1.Append(sql3);
//						sql.Replace("$Columns$", "M.CYMonth, M.ElementId, PUC.EntitlementCategoryCode, PUC.FoodGroupId, M.LookupId, SUM(M.CellValue*PUC.PerUnitCost) AS Value ");
//						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
//						sql.Replace("$TotalGroupBy$", "GROUP BY M.CYMonth, M.ElementId, PUC.EntitlementCategoryCode, PUC.FoodGroupId, M.LookupId");
//						sql.Replace("$OrderBy$", "ORDER BY M.CYMonth, M.ElementId, M.LookupId");
//						break;
//					case SQL_REGION_TOTAL:	 sql = sql1.Append(sql3);
//						sql.Replace("$Columns$", "M.ElementId, PUC.EntitlementCategoryCode, PUC.FoodGroupId, M.LookupId, SUM(M.CellValue*PUC.PerUnitCost) AS Value ");
//						sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
//						sql.Replace("$TotalGroupBy$", "GROUP BY M.ElementId, PUC.EntitlementCategoryCode, PUC.FoodGroupId, M.LookupId");
//						sql.Replace("$OrderBy$", "ORDER BY M.ElementId, M.LookupId");
//						break;
//				}
//			}
//			else	//State
//			{
//				switch(sqlType)
//				{
//					case SQL_SA_MONTHLY: sql = sql1.Append(sql2);
//						sql.Replace("$Columns$", "PUC.EntitlementCategoryCode, PUC.FoodGroupId, PUC.CommodityCode, PUC.PerUnitCost, PUC.CYMonthStart, PUC.CYMonthEnd, M.AgencyId, S.ShortName, A.Name, M.CYMonth, M.ElementId, (M.CellValue*PUC.PerUnitCost) AS Value ");
//						sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
//						sql.Replace("$TotalGroupBy$", "");
//						sql.Replace("$OrderBy$", "ORDER BY M.AgencyId, M.CYMonth, M.ElementId, PUC.CommodityCode");
//						break;
//					case SQL_SA_TOTAL:	 sql = sql1.Append(sql3);
//						sql.Replace("$Columns$", "M.AgencyId, S.ShortName, A.Name, M.ElementId, PUC.EntitlementCategoryCode, PUC.FoodGroupId, M.LookupId, SUM(M.CellValue*PUC.PerUnitCost) AS Value ");
//						sql.Replace("$LocationSQL$", " AND S.StateId = " + location.ToString());
//						sql.Replace("$TotalGroupBy$", "GROUP BY M.AgencyId, S.ShortName, A.Name, M.ElementId, PUC.EntitlementCategoryCode, PUC.FoodGroupId, M.LookupId");
//						sql.Replace("$OrderBy$", "ORDER BY M.AgencyId, M.ElementId, M.LookupId");
//						break;
//				}
//			}
//			sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
//			sql.Replace("$CYMonthStart$", CYMonthStart);
//			sql.Replace("$CYMonthEnd$", CYMonthEnd);
//
//			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
//			return ds;
//		}                 
//
//
//		private DataSet GetForm153IsEstimateData(string location)
//		{
//			StringBuilder sql = new StringBuilder(@"
//					SELECT DISTINCT M.CYMonth
//					FROM $DB$..TMeasure08 M
//					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
//					AND M.ElementId IN (8001,8002,8003,8004,8005,8006,8008,8034)
//					AND M.AgencyId IN
//						(SELECT APFW.AgencyId
//						 FROM TAgency_Program_FormWhen APFW
//						      INNER JOIN TAgency A 
//										 ON APFW.AgencyId = A.AgencyId
//										 AND APFW.FormId = '153'
//										 AND APFW.ProgramId = 'CSFP'
//										 AND APFW.CYMonthStart <= $CYMonthEnd$
//										 AND APFW.CYMonthEnd >= $CYMonthStart$
//							  INNER JOIN TState S 
//										 ON A.StateId = S.StateId
//										 $LocationSQL$
//						)
//					AND ((M.IsSystemEstimate = 1) OR (M.IsUserEstimate = 1))
//					ORDER BY M.CYMonth
//			");
//
//
//			if (location == "ALL")
//			{
//				sql.Replace("$LocationSQL$", "");
//			}
//			else if (Convert.ToInt32(location) < 0)	//Region
//			{
//				sql.Replace("$LocationSQL$", " AND S.RegionId = " + location.ToString());
//			}
//			sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
//			sql.Replace("$CYMonthStart$", CYMonthStart);
//			sql.Replace("$CYMonthEnd$", CYMonthEnd);
//
//			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
//			return ds;
//		}                 
	}
}