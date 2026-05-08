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

	public class NdbSNAR023R1 : NdbReport {
		//protected string[] timeArray;
		string FYHeader;
		string CYMonthStart, CYMonthEnd;
		string CYMonthStartPriorFY, CYMonthEndPriorFY;
		string reportDate, reportTime;
		ArrayList StateArray = new ArrayList();
		ArrayList worksheetNameArray = new ArrayList();
		int currentRow;
		SAWorksheet sheetCategory, sheetComparison;

		const int FIRST_DATA_ROW = 10;
		const string FOOTNOTE_1 = "1/  Includes women, infants, children and elderly participants.";

		public NdbSNAR023R1() 
		{
			this.ReportName = "SNAR023R1";
		}

		public override SAExcelApplication GenerateWorkBook() {
			int timeStrYear;

			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));
			CYMonthStart = (timeStrYear-1) + "10";
			CYMonthEnd = timeStr + "09";
			CYMonthStartPriorFY = (timeStrYear-2) + "10";
			CYMonthEndPriorFY = (timeStrYear-1) + "09";
			FYHeader = "APRIL   " + timeStr;

			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR023R1.xlsx", false);
			sheetCategory = xlApp.Worksheets[1];
			sheetComparison = xlApp.Worksheets[2];
			sheetCategory.Cells.PreserveStrings = true;
			sheetComparison.Cells.PreserveStrings = true;

			reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss") + "   ";

			sheetCategory.Cells[4,4].Value = FYHeader + "                    ";
			sheetCategory.Cells[1,10].Value = reportDate;
			sheetCategory.Cells[2,10].Value = reportTime;
			sheetComparison.Cells[4,4].Value = FYHeader;
			sheetComparison.Cells[1,8].Value = reportDate;
			sheetComparison.Cells[2,8].Value = reportTime;
			sheetComparison.Cells[9,6].Value = "April " + timeStrYear;
			sheetComparison.Cells[9,7].Value = "April " + CYMonthEndPriorFY.Substring(0,4);

			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			DataSet ds = GetTMeasure09Data(locationStr);
			if (ds.Tables[3].Rows.Count > 0)
			{
				BindData(locationStr, reportDate, reportTime, ds);
			}
			else
			{
				sheetCategory.Cells[10,1].Value = "No data available for " + timeStr;
				sheetCategory.Cells[10,1].Format.Font.Bold = 1;
				sheetCategory.Cells[10,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;				
				sheetCategory.Cells[13,1].Value = FOOTNOTE_1;
				sheetCategory.Cells[13,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;				
				sheetCategory.Cells[13,1].Format.Font.Bold = 0;

				sheetComparison.Cells[10,1].Value = "No data available for " + timeStr;
				sheetComparison.Cells[10,1].Format.Font.Bold = 1;
				sheetComparison.Cells[10,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;				
			}


			sheetCategory.PageSetup.HeaderMargin = 0.25;
			sheetCategory.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
			sheetCategory.PageSetup.LeftFooter = FOOTER_LEFT;
			sheetCategory.PageSetup.CenterFooter = FOOTER_CENTER;
			sheetComparison.PageSetup.HeaderMargin = 0.25;
			sheetComparison.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
			sheetComparison.PageSetup.LeftFooter = FOOTER_LEFT;
			sheetComparison.PageSetup.CenterFooter = FOOTER_CENTER;

			return xlApp;
		}

		
		private DataSet GetTMeasure09Data(string location)
		{
			StringBuilder sql = new StringBuilder(@"
					SELECT R.RegionId, REPLACE(R.Name, ' Region', ''), 
                           S.StateId, A.State, A.AgencyId, A.Name, 
                           A.Address1, A.Address2, A.Address3, A.Address4, A.City, 
                           M.CYMonth, M.ElementId, M.CellValue
					FROM TAgency A
                         INNER JOIN TState S ON S.StateId = A.StateId
                         INNER JOIN TRegion R ON R.RegionId = S.RegionId
                         LEFT JOIN $DB$..TMeasure009 M
                                   ON M.AgencyId = A.AgencyId
                                   AND M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
                                   AND M.ElementId IN (9027,9028,9029,9030,9031)
					WHERE A.AgencyId IN
						  (SELECT APFW.AgencyId
						   FROM TAgency_Program_FormWhen APFW
						        INNER JOIN TAgency A 
										   ON APFW.AgencyId = A.AgencyId
										   AND APFW.FormId = '191'
										   AND APFW.ProgramId = 'CSFP'
										   AND APFW.CYMonthStart <= $CYMonthEnd$
										   AND APFW.CYMonthEnd >= $CYMonthStart$
							    INNER JOIN TState S 
										   ON A.StateId = S.StateId
										   $StateSQL$
						  )
                    UNION
					SELECT R.RegionId, REPLACE(R.Name, ' Region', ''), 
                           S.StateId, A.State, A.AgencyId, A.Name, 
                           A.Address1, A.Address2, A.Address3, A.Address4, A.City, 
                           M.CYMonth, M.ElementId, M.CellValue
					FROM $DB$..TMeasure009 M
					     INNER JOIN TAgency A ON A.AgencyId = M.AgencyId
                         INNER JOIN TState S ON S.StateId = A.StateId
                         INNER JOIN TRegion R ON R.RegionId = S.RegionId
					WHERE M.CYMonth BETWEEN $CYMonthStartPriorFY$ AND $CYMonthEndPriorFY$
					AND M.ElementId = 9031
					AND M.AgencyId IN
						(SELECT APFW.AgencyId
						 FROM TAgency_Program_FormWhen APFW
						      INNER JOIN TAgency A 
										 ON APFW.AgencyId = A.AgencyId
										 AND APFW.FormId = '191'
										 AND APFW.ProgramId = 'CSFP'
										 AND APFW.CYMonthStart <= $CYMonthEndPriorFY$
										 AND APFW.CYMonthEnd >= $CYMonthStartPriorFY$
							  INNER JOIN TState S 
										 ON A.StateId = S.StateId
										 $StateSQL$
						)


					SELECT S.RegionId, S.StateId, S.Name, M.CYMonth, M.ElementId, SUM(M.CellValue)
					FROM TAgency A
                         INNER JOIN TState S ON S.StateId = A.StateId
                         LEFT JOIN $DB$..TMeasure009 M
                                   ON M.AgencyId = A.AgencyId
                                   AND M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
                                   AND M.ElementId IN (9027,9028,9029,9030,9031)
                    WHERE A.AgencyId IN
						  (SELECT APFW.AgencyId
						   FROM TAgency_Program_FormWhen APFW
						        INNER JOIN TAgency A 
						                   ON APFW.AgencyId = A.AgencyId
										   AND APFW.FormId = '191'
										   AND APFW.ProgramId = 'CSFP'
										   AND APFW.CYMonthStart <= $CYMonthEnd$
										   AND APFW.CYMonthEnd >= $CYMonthStart$
							    INNER JOIN TState S 
							               ON A.StateId = S.StateId
							               $StateSQL$
						  )
                    GROUP BY S.RegionId, S.StateId, S.Name, M.CYMonth, M.ElementId
                    UNION
					SELECT S.RegionId, S.StateId, S.Name, M.CYMonth, M.ElementId, SUM(M.CellValue)
					FROM $DB$..TMeasure009 M
					     INNER JOIN TAgency A ON A.AgencyId = M.AgencyId
                         INNER JOIN TState S ON S.StateId = A.StateId
					WHERE M.CYMonth BETWEEN $CYMonthStartPriorFY$ AND $CYMonthEndPriorFY$
					AND M.ElementId = 9031
					AND M.AgencyId IN
						(SELECT APFW.AgencyId
						 FROM TAgency_Program_FormWhen APFW
						      INNER JOIN TAgency A 
										 ON APFW.AgencyId = A.AgencyId
										 AND APFW.FormId = '191'
										 AND APFW.ProgramId = 'CSFP'
										 AND APFW.CYMonthStart <= $CYMonthEndPriorFY$
										 AND APFW.CYMonthEnd >= $CYMonthStartPriorFY$
							  INNER JOIN TState S 
										 ON A.StateId = S.StateId
										 $StateSQL$
						)
                    GROUP BY S.RegionId, S.StateId, S.Name, M.CYMonth, M.ElementId


					SELECT R.RegionId, REPLACE(R.Name, ' Region', ''), 
                           M.CYMonth, M.ElementId, SUM(M.CellValue)
					FROM TAgency A
                         INNER JOIN TState S ON S.StateId = A.StateId
                         INNER JOIN TRegion R ON R.RegionId = S.RegionId
                         LEFT JOIN $DB$..TMeasure009 M
                                   ON M.AgencyId = A.AgencyId
                                   AND M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
                                   AND M.ElementId IN (9027,9028,9029,9030,9031)
					WHERE A.AgencyId IN
						  (SELECT APFW.AgencyId
						   FROM TAgency_Program_FormWhen APFW
						        INNER JOIN TAgency A 
										   ON APFW.AgencyId = A.AgencyId
										   AND APFW.FormId = '191'
										   AND APFW.ProgramId = 'CSFP'
										   AND APFW.CYMonthStart <= $CYMonthEnd$
										   AND APFW.CYMonthEnd >= $CYMonthStart$
                                $RegionSQL$
						  )
                    GROUP BY R.RegionId, R.Name, M.CYMonth, M.ElementId
                    UNION
					SELECT R.RegionId, REPLACE(R.Name, ' Region', ''), 
                           M.CYMonth, M.ElementId, SUM(M.CellValue)
					FROM $DB$..TMeasure009 M
					     INNER JOIN TAgency A ON A.AgencyId = M.AgencyId
                         INNER JOIN TState S ON S.StateId = A.StateId
                         INNER JOIN TRegion R ON R.RegionId = S.RegionId
					WHERE M.CYMonth BETWEEN $CYMonthStartPriorFY$ AND $CYMonthEndPriorFY$
					AND M.ElementId = 9031
					AND M.AgencyId IN
						(SELECT APFW.AgencyId
						 FROM TAgency_Program_FormWhen APFW
						      INNER JOIN TAgency A 
										 ON APFW.AgencyId = A.AgencyId
										 AND APFW.FormId = '191'
										 AND APFW.ProgramId = 'CSFP'
										 AND APFW.CYMonthStart <= $CYMonthEndPriorFY$
										 AND APFW.CYMonthEnd >= $CYMonthStartPriorFY$
                              $RegionSQL$
						)
                    GROUP BY R.RegionId, R.Name, M.CYMonth, M.ElementId


					SELECT M.CYMonth, M.ElementId, SUM(M.CellValue)
					FROM $DB$..TMeasure009 M
					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
					AND M.ElementId IN (9027,9028,9029,9030,9031)
					AND M.AgencyId IN
						(SELECT APFW.AgencyId
						 FROM TAgency_Program_FormWhen APFW
						      INNER JOIN TAgency A 
										 ON APFW.AgencyId = A.AgencyId
										 AND APFW.FormId = '191'
										 AND APFW.ProgramId = 'CSFP'
										 AND APFW.CYMonthStart <= $CYMonthEnd$
										 AND APFW.CYMonthEnd >= $CYMonthStart$
						)
                    GROUP BY M.CYMonth, M.ElementId
                    UNION
					SELECT M.CYMonth, M.ElementId, SUM(M.CellValue)
					FROM $DB$..TMeasure009 M
					WHERE M.CYMonth BETWEEN $CYMonthStartPriorFY$ AND $CYMonthEndPriorFY$
					AND M.ElementId = 9031
					AND M.AgencyId IN
						(SELECT APFW.AgencyId
						 FROM TAgency_Program_FormWhen APFW
						      INNER JOIN TAgency A 
										 ON APFW.AgencyId = A.AgencyId
										 AND APFW.FormId = '191'
										 AND APFW.ProgramId = 'CSFP'
										 AND APFW.CYMonthStart <= $CYMonthEndPriorFY$
										 AND APFW.CYMonthEnd >= $CYMonthStartPriorFY$
						)
                    GROUP BY M.CYMonth, M.ElementId
			");


			if (location == "X")
			{
				sql.Replace("$StateSQL$", "");
				sql.Replace("$RegionSQL$", "");
			}
			else if (Convert.ToInt32(location) < 0)	//Region
			{
				sql.Replace("$StateSQL$", " AND S.RegionId = " + location.ToString());
				sql.Replace("$RegionSQL$", " INNER JOIN TState S ON S.StateId = A.StateId AND S.RegionId = " + location.ToUpper());
			}
			else	//State
			{
				sql.Replace("$StateSQL$", " AND S.StateId = " + location.ToString());
				sql.Replace("$RegionSQL$", "INNER JOIN TState S ON S.StateId = A.StateId AND S.RegionId = (SELECT RegionId FROM TState WHERE StateId = " + location.ToUpper() + ")");
			}
			sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sql.Replace("$CYMonthStart$", CYMonthStart);
			sql.Replace("$CYMonthEnd$", CYMonthEnd);
			sql.Replace("$CYMonthStartPriorFY$", CYMonthStartPriorFY);
			sql.Replace("$CYMonthEndPriorFY$", CYMonthEndPriorFY);

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
			return ds;
		}                 


		private void CategorizeStateId (DataView dv)
		{
			string stateId;

			StateArray.Clear();

			foreach (DataRowView row in dv)
			{
				stateId = row[2].ToString();
				if (!StateArray.Contains(stateId))
					StateArray.Add(stateId);
			}
		}


		private bool BindData(string location, string reportDate, string reportTime, DataSet ds)
		{
			DataView dvSA, dvStateTotal, dvRegionTotal;

			DataTable dtSA = ds.Tables[0];
			DataTable dtStateTotal = ds.Tables[1];
			DataTable dtRegionTotal = ds.Tables[2];
			DataTable dtNationalTotal = ds.Tables[3];
		
			currentRow = FIRST_DATA_ROW;

			if (location == "X")
			{
				for (int regionId = -8; regionId <= -2; regionId++)
				{
					dtSA.DefaultView.RowFilter = "RegionId = " + regionId.ToString();
					CategorizeStateId(dtSA.DefaultView);
					if (StateArray.Count > 0)
					{
						sheetCategory.Cells[currentRow,1].Value = dtSA.DefaultView[0][1].ToString();
						sheetCategory.Cells[currentRow,1].Format.Font.Bold = 1;
						sheetComparison.Cells[currentRow,1].Value = dtSA.DefaultView[0][1].ToString();
						sheetComparison.Cells[currentRow,1].Format.Font.Bold = 1;
						currentRow++;

						for (int i = 0; i < StateArray.Count; i++)
						{
							dtSA.DefaultView.RowFilter = "StateId = " + StateArray[i].ToString();
							dvSA = dtSA.DefaultView;
							dtStateTotal.DefaultView.RowFilter = "StateId = " + StateArray[i].ToString();
							dvStateTotal = dtStateTotal.DefaultView;
							BindState(dvSA, dvStateTotal);
						}

						dtRegionTotal.DefaultView.RowFilter = "RegionId = " + regionId.ToString();
						dvRegionTotal = dtRegionTotal.DefaultView;
						BindRegionTotal(dvRegionTotal);
					}
				}

				BindNationalTotal(ds.Tables[3].DefaultView);
			}
			else if (Convert.ToInt32(location) < 0)
			{
				if (dtSA.Rows.Count > 0)
				{
					sheetCategory.Cells[currentRow,1].Value = dtSA.Rows[0][1].ToString();
					sheetCategory.Cells[currentRow,1].Format.Font.Bold = 1;
					sheetComparison.Cells[currentRow,1].Value = dtSA.Rows[0][1].ToString();
					sheetComparison.Cells[currentRow,1].Format.Font.Bold = 1;
					currentRow++;

					CategorizeStateId(dtSA.DefaultView);
					for (int i = 0; i < StateArray.Count; i++)
					{
						dtSA.DefaultView.RowFilter = "StateId = " + StateArray[i].ToString();
						dvSA = dtSA.DefaultView;
						dtStateTotal.DefaultView.RowFilter = "StateId = " + StateArray[i].ToString();
						dvStateTotal = dtStateTotal.DefaultView;
						BindState(dvSA, dvStateTotal);
					}

//					dtRegionTotal.DefaultView.RowFilter = "RegionId = " + ds.Tables[0].Rows[0][0].ToString();
//					dvRegionTotal = dtRegionTotal.DefaultView;
					BindRegionTotal(dtRegionTotal.DefaultView);
				}

				BindNationalTotal(ds.Tables[3].DefaultView);
			}
			else
			{
				if (dtSA.Rows.Count > 0)
				{
					BindState(dtSA.DefaultView, dtStateTotal.DefaultView);
				}
				else
				{
					//Dummy code to fix formatting bug in ExcelWriter
					sheetCategory.Cells[currentRow,1].Value = "";
					currentRow++;
				}

				BindRegionTotal(dtRegionTotal.DefaultView);

				BindNationalTotal(ds.Tables[3].DefaultView);
			}

			
			currentRow++;
			sheetComparison.Cells[currentRow,1].Value = FOOTNOTE_1;
			sheetComparison.Cells[currentRow,1].Format.Font.Bold = 0;
			sheetComparison.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;

			return true;
		}

		private void BindState(DataView dvSA, DataView dvStateTotal)
		{
			string agencyId = "";
			double totalCurrentFY = 0, totalPriorFY = 0;

			/*
			 * Row(s) for State Agencies
			 */
			foreach (DataRowView dvRow in dvSA)
			{
				if (agencyId != dvRow[4].ToString())
				{
					if (agencyId != "") 
						currentRow++;
					agencyId = dvRow[4].ToString();
					//Region / State
					sheetCategory.Cells[currentRow,1].Value = dvRow[3].ToString();
					sheetCategory.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
					sheetCategory.Cells[currentRow,1].Format.Font.Bold = 0;
					sheetComparison.Cells[currentRow,1].Value = dvRow[3].ToString();
					sheetComparison.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
					sheetComparison.Cells[currentRow,1].Format.Font.Bold = 0;
					//Agency Code
					sheetCategory.Cells[currentRow,2].Value = dvRow[4].ToString();
					sheetCategory.Cells[currentRow,2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
					sheetCategory.Cells[currentRow,2].Format.Font.Bold = 0;
					sheetComparison.Cells[currentRow,2].Value = dvRow[4].ToString();
					sheetComparison.Cells[currentRow,2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
					sheetComparison.Cells[currentRow,2].Format.Font.Bold = 0;
					//Agency Name
					sheetCategory.Cells[currentRow,3].Value = dvRow[5].ToString();
					sheetCategory.Cells[currentRow,3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetCategory.Cells[currentRow,3].Format.Font.Bold = 0;
					sheetComparison.Cells[currentRow,3].Value = dvRow[5].ToString();
					sheetComparison.Cells[currentRow,3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetComparison.Cells[currentRow,3].Format.Font.Bold = 0;
					//Address
					sheetCategory.Cells[currentRow,4].Value = dvRow[6].ToString();
					sheetCategory.Cells[currentRow,4].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetCategory.Cells[currentRow,4].Format.Font.Bold = 0;
					sheetComparison.Cells[currentRow,4].Value = dvRow[6].ToString();
					sheetComparison.Cells[currentRow,4].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetComparison.Cells[currentRow,4].Format.Font.Bold = 0;
					//City
					sheetCategory.Cells[currentRow,5].Value = dvRow[10].ToString();
					sheetCategory.Cells[currentRow,5].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetCategory.Cells[currentRow,5].Format.Font.Bold = 0;
					sheetComparison.Cells[currentRow,5].Value = dvRow[10].ToString();
					sheetComparison.Cells[currentRow,5].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetComparison.Cells[currentRow,5].Format.Font.Bold = 0;

					for (int col=6; col<=10; col++)
					{
						sheetCategory.Cells[currentRow,col].Value = 0;
						sheetCategory.Cells[currentRow,col].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
						//sheetCategory.Cells[currentRow,col].Format.Number = "3";
						sheetCategory.Cells[currentRow,col].Format.Font.Bold = 0;
					}
					for (int col=6; col<=7; col++)
					{
						sheetComparison.Cells[currentRow,col].Value = 0;
						sheetComparison.Cells[currentRow,col].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                        //sheetComparison.Cells[currentRow, col].Format.Number = "3";
						sheetComparison.Cells[currentRow,col].Format.Font.Bold = 0;
					}
					sheetComparison.Cells[currentRow,8].Value = 0;
                    sheetComparison.Cells[currentRow,8].Format.Number = "0.00%";
					sheetComparison.Cells[currentRow,8].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
					sheetComparison.Cells[currentRow,8].Format.Font.Bold = 0;

					totalCurrentFY = 0; 
					totalPriorFY = 0;
				}

				switch(dvRow[12].ToString())
				{
					case "9027":	sheetCategory.Cells[currentRow,6].Value = Convert.ToInt64(dvRow[13]);
									break;
					case "9028":	sheetCategory.Cells[currentRow,7].Value = Convert.ToInt64(dvRow[13]);
									break;
					case "9029":	sheetCategory.Cells[currentRow,8].Value = Convert.ToInt64(dvRow[13]);
									break;
					case "9030":	sheetCategory.Cells[currentRow,9].Value = Convert.ToInt64(dvRow[13]);
									break;
					case "9031":	int CYMonth = Convert.ToInt32(dvRow[11]);
									if ((Convert.ToInt32(CYMonthStart) <= CYMonth) &&
										(CYMonth <= Convert.ToInt32(CYMonthEnd)))
									{
										sheetCategory.Cells[currentRow,10].Value = Convert.ToInt64(dvRow[13]);
										sheetComparison.Cells[currentRow,6].Value = Convert.ToInt64(dvRow[13]);
										totalCurrentFY = Convert.ToDouble(dvRow[13]);
									}
									else
									{
										sheetComparison.Cells[currentRow,7].Value = Convert.ToInt64(dvRow[13]);
										totalPriorFY = Convert.ToDouble(dvRow[13]);
									}
									if (totalPriorFY == 0)
									{
										if (totalCurrentFY == 0)
											sheetComparison.Cells[currentRow,8].Value = 0;
										else
											sheetComparison.Cells[currentRow,8].Value = 1;
									}
									else
									{
										sheetComparison.Cells[currentRow,8].Value = (totalCurrentFY - totalPriorFY)/totalPriorFY;
									}
									break;
				}
			}


			/*
			 * Single row for State Total
			 */
			currentRow++;
			totalCurrentFY = 0; 
			totalPriorFY = 0;

			for (int i=0; i<dvStateTotal.Count; i++)
			{
				if (i == 0)
				{
					sheetCategory.Cells[currentRow,1].Value = dvStateTotal[i][2].ToString() + " State Total";
					sheetCategory.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetCategory.Cells[currentRow,1].Format.Font.Bold = 0;
					sheetComparison.Cells[currentRow,1].Value = dvStateTotal[i][2].ToString() + " State Total";
					sheetComparison.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetComparison.Cells[currentRow,1].Format.Font.Bold = 0;

					for (int col=6; col<=10; col++)
					{
						sheetCategory.Cells[currentRow,col].Value = 0;
						sheetCategory.Cells[currentRow,col].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                        //sheetCategory.Cells[currentRow, col].Format.Number = "3";
					}
					for (int col=6; col<=7; col++)
					{
						sheetComparison.Cells[currentRow,col].Value = 0;
						sheetComparison.Cells[currentRow,col].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                        //sheetComparison.Cells[currentRow, col].Format.Number = "3";
					}
					sheetComparison.Cells[currentRow,8].Value = 0;
					sheetComparison.Cells[currentRow,8].Format.Number = "0.00%";
					sheetComparison.Cells[currentRow,8].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
					sheetComparison.Cells[currentRow,8].Format.Font.Bold = 0;

					for (int col=1; col<=10; col++)
					{
						sheetCategory.Cells[currentRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgDashed);	
						sheetCategory.Cells[currentRow,col].Format.Font.Bold = 0;
					}
					for (int col=1; col<=8; col++)
					{
						sheetComparison.Cells[currentRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgDashed);	
						sheetComparison.Cells[currentRow,col].Format.Font.Bold = 0;
					}
				}

				switch(dvStateTotal[i][4].ToString())
				{
					case "9027":	sheetCategory.Cells[currentRow,6].Value = Convert.ToInt64(dvStateTotal[i][5]);
									break;
					case "9028":	sheetCategory.Cells[currentRow,7].Value = Convert.ToInt64(dvStateTotal[i][5]);
									break;
					case "9029":	sheetCategory.Cells[currentRow,8].Value = Convert.ToInt64(dvStateTotal[i][5]);
									break;
					case "9030":	sheetCategory.Cells[currentRow,9].Value = Convert.ToInt64(dvStateTotal[i][5]);
									break;
					case "9031":	int CYMonth = Convert.ToInt32(dvStateTotal[i][3]);
									if ((Convert.ToInt32(CYMonthStart) <= CYMonth) &&
										(CYMonth <= Convert.ToInt32(CYMonthEnd)))
									{
										sheetCategory.Cells[currentRow,10].Value = Convert.ToInt64(dvStateTotal[i][5]);
										sheetComparison.Cells[currentRow,6].Value = Convert.ToInt64(dvStateTotal[i][5]);
										totalCurrentFY = Convert.ToDouble(dvStateTotal[i][5]);
									}
									else
									{	
										sheetComparison.Cells[currentRow,7].Value = Convert.ToInt64(dvStateTotal[i][5]);
										totalPriorFY = Convert.ToDouble(dvStateTotal[i][5]);
									}
									if (totalPriorFY == 0)
									{
										if (totalCurrentFY == 0)
											sheetComparison.Cells[currentRow,8].Value = 0;
										else
											sheetComparison.Cells[currentRow,8].Value = 1;
									}
									else
									{
										sheetComparison.Cells[currentRow,8].Value = (totalCurrentFY - totalPriorFY)/totalPriorFY;
									}
									break;
				}
			}

			
			//return row+2;
			currentRow += 2;
		}


		private void BindRegionTotal(DataView dvRegionTotal)
		{
			double totalCurrentFY = 0, totalPriorFY = 0;

			for (int i=0; i<dvRegionTotal.Count; i++)
			{
				if (i == 0)
				{
					sheetCategory.Cells[currentRow,1].Value = dvRegionTotal[i][1].ToString() + " Region Total";
					sheetCategory.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetCategory.Cells[currentRow,1].Format.Font.Bold = 1;
					sheetComparison.Cells[currentRow,1].Value = dvRegionTotal[i][1].ToString() + " Region Total";
					sheetComparison.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetComparison.Cells[currentRow,1].Format.Font.Bold = 1;

					for (int col=6; col<=10; col++)
					{
						sheetCategory.Cells[currentRow,col].Value = 0;
						sheetCategory.Cells[currentRow,col].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                        //sheetCategory.Cells[currentRow, col].Format.Number = "3";
						sheetCategory.Cells[currentRow,col].Format.Font.Bold = 0;
					}
					for (int col=6; col<=7; col++)
					{
						sheetComparison.Cells[currentRow,col].Value = 0;
						sheetComparison.Cells[currentRow,col].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                        //sheetComparison.Cells[currentRow, col].Format.Number = "3";
						sheetComparison.Cells[currentRow,col].Format.Font.Bold = 0;
					}
					sheetComparison.Cells[currentRow,8].Value = 0;
                    sheetComparison.Cells[currentRow,8].Format.Number = "0.00%";
					sheetComparison.Cells[currentRow,8].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
					sheetComparison.Cells[currentRow,8].Format.Font.Bold = 0;
				}

				switch(dvRegionTotal[i][3].ToString())
				{
					case "9027":	sheetCategory.Cells[currentRow,6].Value = Convert.ToInt64(dvRegionTotal[i][4]);
									break;
					case "9028":	sheetCategory.Cells[currentRow,7].Value = Convert.ToInt64(dvRegionTotal[i][4]);
									break;
					case "9029":	sheetCategory.Cells[currentRow,8].Value = Convert.ToInt64(dvRegionTotal[i][4]);
									break;
					case "9030":	sheetCategory.Cells[currentRow,9].Value = Convert.ToInt64(dvRegionTotal[i][4]);
									break;
					case "9031":	int CYMonth = Convert.ToInt32(dvRegionTotal[i][2]);
									if ((Convert.ToInt32(CYMonthStart) <= CYMonth) &&
										(CYMonth <= Convert.ToInt32(CYMonthEnd)))
									{
										sheetCategory.Cells[currentRow,10].Value = Convert.ToInt64(dvRegionTotal[i][4]);
										sheetComparison.Cells[currentRow,6].Value = Convert.ToInt64(dvRegionTotal[i][4]);
										totalCurrentFY = Convert.ToDouble(dvRegionTotal[i][4]);
									}
									else
									{	
										sheetComparison.Cells[currentRow,7].Value = Convert.ToInt64(dvRegionTotal[i][4]);
										totalPriorFY = Convert.ToDouble(dvRegionTotal[i][4]);
									}
									if (totalPriorFY == 0)
									{
										if (totalCurrentFY == 0)
											sheetComparison.Cells[currentRow,8].Value = 0;
										else
											sheetComparison.Cells[currentRow,8].Value = 1;
									}
									else
									{
										sheetComparison.Cells[currentRow,8].Value = (totalCurrentFY - totalPriorFY)/totalPriorFY;
									}
									break;
				}
			}
			for (int col=1; col<=10; col++)
				sheetCategory.Cells[currentRow,col].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);
			for (int col=1; col<=8; col++)
				sheetComparison.Cells[currentRow,col].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);


			//return row+2;
			currentRow += 2;
		}


		private void BindNationalTotal(DataView dvNationalTotal)
		{
			double totalCurrentFY = 0, totalPriorFY = 0;

			for (int i=0; i<dvNationalTotal.Count; i++)
			{
				if (i == 0)
				{
					currentRow++;
					sheetCategory.Cells[currentRow,1].Value = "National Total";
					sheetCategory.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetCategory.Cells[currentRow,1].Format.Font.Bold = 1;
					sheetComparison.Cells[currentRow,1].Value = "National Total";
					sheetComparison.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetComparison.Cells[currentRow,1].Format.Font.Bold = 1;

					for (int col=6; col<=10; col++)
					{
						sheetCategory.Cells[currentRow,col].Value = 0;
						sheetCategory.Cells[currentRow,col].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                        //sheetCategory.Cells[currentRow, col].Format.Number = "3";
						sheetCategory.Cells[currentRow,col].Format.Font.Bold = 0;
					}
					for (int col=6; col<=7; col++)
					{
						sheetComparison.Cells[currentRow,col].Value = 0;
						sheetComparison.Cells[currentRow,col].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
                        //sheetComparison.Cells[currentRow, col].Format.Number = "3";
						sheetComparison.Cells[currentRow,col].Format.Font.Bold = 0;
					}
					sheetComparison.Cells[currentRow,8].Value = 0;
                    sheetComparison.Cells[currentRow,8].Format.Number = "0.00%";
					sheetComparison.Cells[currentRow,8].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
					sheetComparison.Cells[currentRow,8].Format.Font.Bold = 0;
				}

				switch(dvNationalTotal[i][1].ToString())
				{
					case "9027":	sheetCategory.Cells[currentRow,6].Value = Convert.ToInt64(dvNationalTotal[i][2]);
									break;
					case "9028":	sheetCategory.Cells[currentRow,7].Value = Convert.ToInt64(dvNationalTotal[i][2]);
									break;
					case "9029":	sheetCategory.Cells[currentRow,8].Value = Convert.ToInt64(dvNationalTotal[i][2]);
									break;
					case "9030":	sheetCategory.Cells[currentRow,9].Value = Convert.ToInt64(dvNationalTotal[i][2]);
									break;
					case "9031":	int CYMonth = Convert.ToInt32(dvNationalTotal[i][0]);
									if ((Convert.ToInt32(CYMonthStart) <= CYMonth) &&
										(CYMonth <= Convert.ToInt32(CYMonthEnd)))
									{
										sheetCategory.Cells[currentRow,10].Value = Convert.ToInt64(dvNationalTotal[i][2]);
										sheetComparison.Cells[currentRow,6].Value = Convert.ToInt64(dvNationalTotal[i][2]);
										totalCurrentFY = Convert.ToDouble(dvNationalTotal[i][2]);
									}
									else
									{	
										sheetComparison.Cells[currentRow,7].Value = Convert.ToInt64(dvNationalTotal[i][2]);
										totalPriorFY = Convert.ToDouble(dvNationalTotal[i][2]);
									}
									if (totalPriorFY == 0)
									{
										if (totalCurrentFY == 0)
											sheetComparison.Cells[currentRow,8].Value = 0;
										else
											sheetComparison.Cells[currentRow,8].Value = 1;
									}
									else
									{
										sheetComparison.Cells[currentRow,8].Value = (totalCurrentFY - totalPriorFY)/totalPriorFY;
									}
									break;
				}
			}
			if (currentRow != (FIRST_DATA_ROW+1))
			{
				/*
				 * Do not highlight the National Total row for readability if it is the only data row appearing in the report.
				 */
				for (int col=1; col<=10; col++)
				{
					sheetCategory.Cells[currentRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
					sheetCategory.Cells[currentRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
					sheetCategory.Cells[currentRow,col].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);
				}
				for (int col=1; col<=8; col++)
				{
					sheetComparison.Cells[currentRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
					sheetComparison.Cells[currentRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
					sheetComparison.Cells[currentRow,col].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);
				}
			}

			//return row+2;
			currentRow += 2;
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