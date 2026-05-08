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

	public class NdbSNAR021R1 : NdbReport {
		//protected string[] timeArray;
		string CYMonthStart, CYMonthEnd, FYHeader;
		string reportDate, reportTime;
		ArrayList StateArray = new ArrayList();
		ArrayList worksheetNameArray = new ArrayList();
		int currentRow;
		int timeStrYear;
		int ColumnNumberAll;
		int ColumnNumberElderly;
		SAWorksheet sheetAll, sheetElderly;
		string elementsString; //in future, we will assign dynamic elements based on different form version

		const int FIRST_DATA_ROW = 9; //starting row is 9
		const string FOOTNOTE_1 = "1/  Includes women, infants, children and elderly participants.";

		public NdbSNAR021R1() 
		{
			this.ReportName = "SNAR021R1";
		}

		public override SAExcelApplication GenerateWorkBook() {
			

			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));
			CYMonthStart = (timeStrYear-1) + "10";
			CYMonthEnd = timeStr + "09";
			FYHeader = "APRIL   " + timeStr;

			xlApp = new SAExcelApplication();
			/*
			  
			 
			                 *  After 2006
							 *  elementID 9001:  No. OF Clinics
							 *  elementID 9032: American Indian or Alaska Native ((A)Total Number of Participants By Race)
							 *  elementID 9033: American Indian or Alaska Native ((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9034: Asian((A)Total Number of Participants By Race)
							 *  elementID 9035: Asian((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9036: Black or African American((A)Total Number of Participants By Race)
							 *  elementID 9037: Black or African American((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9038: Native Hawaiian or Other Pacific Islander((A)Total Number of Participants By Race)   
							 *  elementID 9039: Native Hawaiian or Other Pacific Islander((B)Number of Hispanic or Latino Participants Reported in column A By Race) 
							 *  elementID 9040: White((A)Total Number of Participants By Race)
							 *  elementID 9041: White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9042: American Indian or Alaska Native and White((A)Total Number of Participants By Race)
							 *  elementID 9043: American Indian or Alaska Native and White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9044: Asian and White((A)Total Number of Participants By Race)
							 *  elementID 9045: Asian and White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9046: Black or African American and White((A)Total Number of Participants By Race)
							 *  elementID 9047: Black or African American and White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9048: American Indian or Alaska Native and Black or African American((A)Total Number of Participants By Race)
							 *  elementID 9049: American Indian or Alaska Native and Black or African American((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9050: Balance Reporting More than One Race((A)Total Number of Participants By Race)
							 *  elementID 9051: Balance Reporting More than One Race((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9031: Totals ((A)Total Number of Participants By Race)
							 *  elementID 9011: Totals ((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 * 
			                 The first Sheet has 15 columns and the second sheet has 17 columns
							
			 * */
			if(timeStrYear>2006)
			{
				elementsString="(9001,9032,9033,9034,9035,9036,9037,9038,9039,9040,9041,9042,9043,9044,9045,9046,9047,9048,9049,9050,9051,9031,9011)";
				ColumnNumberAll=15;
				ColumnNumberElderly=17;
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR021R1after2006.xlsx", false);
			}

				/*
				  
				  
				                 *  During and before 2006
								 *  elementID 9001:  No. OF Clinics
								 *  elementID 9006: Total of Balck, not of Hispanic origin
								 *  elementID 9011: Total of Hispanic
								 *  elementID 9016: Total of Asians or Pacific Islander
								 *  elementID 9021: Total of American Indian or Alaskan Islander
								 *  elementID 9026: Total of White, not of Hispanic origin
								 *  elementID 9031: Totals of All Races
								 *  elementID 9005: Total of Total of Balck, not of Hispanic origin (Elderly)   
								 *  elementID 9010: Total of Hispanic (Elderly)
								 *  elementID 9015: Total of Asians or Pacific Islander (Elderly)
								 *  elementID 9020: Total of American Indian or Alaskan Islander (Elderly)
								 *  elementID 9025: Total of White, not of Hispanic origin (Elderly)
								 *  elementID 9030: Totals of All Races (Elderly)
								 * 
								 The first Sheet has 11 columns and the second sheet has 11 columns
				  */
			else
			{
				elementsString="(9001,9006,9011,9016,9021,9026,9031,9005,9010,9015,9020,9025,9030)";
				ColumnNumberAll=11;
				ColumnNumberElderly=11;
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR021R1.xlsx", false);
			}
			sheetAll = xlApp.Worksheets[1];
			sheetElderly = xlApp.Worksheets[2];
			sheetAll.Cells.PreserveStrings = true;
			sheetElderly.Cells.PreserveStrings = true;

			reportDate = "Date:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			reportTime = "Time:  " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss") + "   ";

			/*
			 * Because after 2006, the template is different from the template before and during 2006
			 * The date and time will be in the different place			 
			 */ 


			/*
			 * * After 2006, I will put report Date in [1,15] and put Report Time in [2,15] in the first sheet 
			 *               I will put report Date in [1,17] and put Report Time in [2,17] in the second sheet
			 
			 * */
			if(timeStrYear>2006)
			{
				sheetAll.Cells[4,5].Value = FYHeader;
				sheetAll.Cells[1,15].Value = reportDate;
				sheetAll.Cells[2,15].Value = reportTime;
				sheetElderly.Cells[4,5].Value = FYHeader;
				sheetElderly.Cells[1,17].Value = reportDate;
				sheetElderly.Cells[2,17].Value = reportTime;
			}

			/*
			 * * Before and during 2006, I will put report Date in [1,11] and put Report Time in [2,11] in the first sheet 
			 *                         I will put report Date in [1,11] and put Report Time in [2,11] in the second sheet 
			 * */
			else
			{
				sheetAll.Cells[4,5].Value = FYHeader;
				sheetAll.Cells[1,11].Value = reportDate;
				sheetAll.Cells[2,11].Value = reportTime;
				sheetElderly.Cells[4,5].Value = FYHeader;
				sheetElderly.Cells[1,11].Value = reportDate;                                                                           
				sheetElderly.Cells[2,11].Value = reportTime;
			}
			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			DataSet ds = GetTMeasure09Data(locationStr);
			if (ds.Tables[3].Rows.Count > 0)
			{
				BindData(locationStr, reportDate, reportTime, ds);
			}
			else
			{
				sheetAll.Cells[10,1].Value = "No data available for " + timeStr;
				sheetAll.Cells[10,1].Format.Font.Bold = 1;
				sheetAll.Cells[10,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;	
				
				/*
				 * during and before 2006, the footnote is set.
				 * */

				if(timeStrYear<=2006)
				{
					sheetAll.Cells[13,1].Value = FOOTNOTE_1;
					sheetAll.Cells[13,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;				
					sheetAll.Cells[13,1].Format.Font.Bold = 0;
				}

				sheetElderly.Cells[10,1].Value = "No data available for " + timeStr;
				sheetElderly.Cells[10,1].Format.Font.Bold = 1;
				sheetElderly.Cells[10,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;				
			}


			sheetAll.PageSetup.HeaderMargin = 0.25;
			sheetAll.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
			sheetAll.PageSetup.LeftFooter = FOOTER_LEFT;
			sheetAll.PageSetup.CenterFooter = FOOTER_CENTER;
			sheetElderly.PageSetup.HeaderMargin = 0.25;
			sheetElderly.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
			sheetElderly.PageSetup.LeftFooter = FOOTER_LEFT;
			sheetElderly.PageSetup.CenterFooter = FOOTER_CENTER;

			return xlApp;
		}

		
		/*
		 * We need to change this function to handle form 191 new version 200610
		 * commented by Shanyu on 03/30/2011
		 */ 

		private DataSet GetTMeasure09Data(string location)
		{
			StringBuilder sql = new StringBuilder(@"
					SELECT R.RegionId, REPLACE(R.Name, ' Region', ''), 
                           S.StateId, A.State, A.AgencyId, A.Name, A.City, M.ElementId, M.CellValue
					FROM TAgency A
                         INNER JOIN TState S ON S.StateId = A.StateId
                         INNER JOIN TRegion R ON R.RegionId = S.RegionId
						 LEFT JOIN $DB$..TMeasure009 M
                                   ON M.AgencyId = A.AgencyId
                                   AND M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
                                   AND M.ElementId IN $ElementsString$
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
                    ORDER BY S.RegionId, A.AgencyId;


					SELECT S.RegionId, S.StateId, S.Name, M.ElementId, SUM(M.CellValue)
					FROM TAgency A
                         INNER JOIN TState S ON S.StateId = A.StateId
						 LEFT JOIN $DB$..TMeasure009 M
                                   ON M.AgencyId = A.AgencyId
                                   AND M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
                                   AND M.ElementId IN $ElementsString$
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
                    GROUP BY S.RegionId, S.StateId, S.Name, M.ElementId
                    ORDER BY S.RegionId, S.StateId;


					SELECT R.RegionId, REPLACE(R.Name, ' Region', ''), M.ElementId, SUM(M.CellValue)
                    FROM TAgency A
                         INNER JOIN TState S ON S.StateId = A.StateId
                         INNER JOIN TRegion R ON R.RegionId = S.RegionId
                         LEFT JOIN $DB$..TMeasure009 M
                                   ON M.AgencyId = A.AgencyId
					               AND M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
					               AND M.ElementId IN $ElementsString$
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
                    GROUP BY R.RegionId, R.Name, M.ElementId
                    ORDER BY R.RegionId;


					SELECT M.ElementId, SUM(M.CellValue)
					FROM $DB$..TMeasure009 M
					WHERE M.CYMonth BETWEEN $CYMonthStart$ AND $CYMonthEnd$
					AND M.ElementId IN $ElementsString$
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
                    GROUP BY M.ElementId
					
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
				sql.Replace("$RegionSQL$", " INNER JOIN TState S ON S.StateId = A.StateId AND S.RegionId = (SELECT RegionId FROM TState WHERE StateId = " + location.ToUpper() + ")");
				
			}
			sql.Replace("$ElementsString$",elementsString);
			sql.Replace("$DB$", SqlAccess.SqlDB_Analysis);
			sql.Replace("$CYMonthStart$", CYMonthStart);
			sql.Replace("$CYMonthEnd$", CYMonthEnd);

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
			DataView dvSA, dvStateTotal;
			//int regionNameRow;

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
						sheetAll.Cells[currentRow,1].Value = dtSA.DefaultView[0][1].ToString();
						sheetAll.Cells[currentRow,1].Format.Font.Bold = 1;
						sheetElderly.Cells[currentRow,1].Value = dtSA.DefaultView[0][1].ToString();
						sheetElderly.Cells[currentRow,1].Format.Font.Bold = 1;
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
						BindRegionTotal(dtRegionTotal.DefaultView);
					}
				}

				BindNationalTotal(ds.Tables[3].DefaultView);
			}
			else if (Convert.ToInt32(location) < 0)
			{
				if (dtSA.Rows.Count > 0)
				{
					sheetAll.Cells[currentRow,1].Value = dtSA.Rows[0][1].ToString();
					sheetAll.Cells[currentRow,1].Format.Font.Bold = 1;
					sheetElderly.Cells[currentRow,1].Value = dtSA.Rows[0][1].ToString();
					sheetElderly.Cells[currentRow,1].Format.Font.Bold = 1;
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
					//Dummy code to fix ExcelWriter formatting bug
					sheetAll.Cells[currentRow,1].Value = "";
					currentRow++;
				}

				BindRegionTotal(dtRegionTotal.DefaultView);

				BindNationalTotal(ds.Tables[3].DefaultView);
			}

			
			currentRow++;

			/*
			 * before and during 2006, the footnote is set.
			 */ 
			if (timeStrYear<=2006)
			{
				sheetAll.Cells[currentRow,1].Value = FOOTNOTE_1;
				sheetAll.Cells[currentRow,1].Format.Font.Bold = 0;
				sheetAll.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
			}

			return true;
		}

		private void BindState(DataView dvSA, DataView dvStateTotal)
		{
			string agencyId = "";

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
					sheetAll.Cells[currentRow,1].Value = dvRow[3].ToString();
					sheetAll.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
					sheetAll.Cells[currentRow,1].Format.Font.Bold = 0;
					sheetElderly.Cells[currentRow,1].Value = dvRow[3].ToString();
					sheetElderly.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
					sheetElderly.Cells[currentRow,1].Format.Font.Bold = 0;
					//Agency Code
					sheetAll.Cells[currentRow,2].Value = dvRow[4].ToString();
					sheetAll.Cells[currentRow,2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
					sheetAll.Cells[currentRow,2].Format.Font.Bold = 0;
					sheetElderly.Cells[currentRow,2].Value = dvRow[4].ToString();
					sheetElderly.Cells[currentRow,2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
					sheetElderly.Cells[currentRow,2].Format.Font.Bold = 0;
					//Agency Name
					sheetAll.Cells[currentRow,3].Value = dvRow[5].ToString();
					sheetAll.Cells[currentRow,3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetAll.Cells[currentRow,3].Format.Font.Bold = 0;
					sheetElderly.Cells[currentRow,3].Value = dvRow[5].ToString();
					sheetElderly.Cells[currentRow,3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetElderly.Cells[currentRow,3].Format.Font.Bold = 0;
					//City
					sheetAll.Cells[currentRow,4].Value = dvRow[6].ToString();
					sheetAll.Cells[currentRow,4].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetAll.Cells[currentRow,4].Format.Font.Bold = 0;
					sheetElderly.Cells[currentRow,4].Value = dvRow[6].ToString();
					sheetElderly.Cells[currentRow,4].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetElderly.Cells[currentRow,4].Format.Font.Bold = 0;

					/* 
					 * we need to create a variable to dynamically handle total column numbers in different versions
			           commented by Shanyu on 03/30/2011
			        */

					/*
					 * Format the cells for the first sheet 
					 */ 
					for (int col=5; col<=ColumnNumberAll; col++)
					{
						sheetAll.Cells[currentRow,col].Value = 0;
						sheetAll.Cells[currentRow,col].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
						//sheetAll.Cells[currentRow,col].Format.Number = "3";
						sheetAll.Cells[currentRow,col].Format.Font.Bold = 0;						
					}
                        
					/*
					 * Format the cells for the second sheet 
					 */ 
					for(int col=5;col<=ColumnNumberElderly; col++)
					{
						sheetElderly.Cells[currentRow,col].Value = 0;
						sheetElderly.Cells[currentRow,col].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
						//sheetElderly.Cells[currentRow,col].Format.Number = "3";
						sheetElderly.Cells[currentRow,col].Format.Font.Bold = 0;
					}
				}
				/*
					  * We need to modify it to handle different elementIDs in different version 
					  * commented by Shanyu on 03/30/2011
				*/ 
				if(timeStrYear<=2006)
				{
					switch(dvRow[7].ToString())
					{
							/*
							 *  During and Before FY 2006
							 *  elementID 9001:  No. OF Clinics
							 *  elementID 9006: Total of Balck, not of Hispanic origin
							 *  elementID 9011: Total of Hispanic
							 *  elementID 9016: Total of Asians or Pacific Islander
							 *  elementID 9021: Total of American Indian or Alaskan Islander
							 *  elementID 9026: Total of White, not of Hispanic origin
							 *  elementID 9031: Totals of All Races
							 *  elementID 9005: Total of Total of Balck, not of Hispanic origin (Elderly)   
							 *  elementID 9010: Total of Hispanic (Elderly)
							 *  elementID 9015: Total of Asians or Pacific Islander (Elderly)
							 *  elementID 9020: Total of American Indian or Alaskan Islander (Elderly)
							 *  elementID 9025: Total of White, not of Hispanic origin (Elderly)
							 *  elementID 9030: Totals of All Races (Elderly)
							 * */

						case "9001":	sheetAll.Cells[currentRow,5].Value = Convert.ToInt64(dvRow[8]);
							sheetElderly.Cells[currentRow,5].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9006":	sheetAll.Cells[currentRow,6].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9011":	sheetAll.Cells[currentRow,7].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9016":	sheetAll.Cells[currentRow,8].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9021":	sheetAll.Cells[currentRow,9].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9026":	sheetAll.Cells[currentRow,10].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9031":	sheetAll.Cells[currentRow,11].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9005":	sheetElderly.Cells[currentRow,6].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9010":	sheetElderly.Cells[currentRow,7].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9015":	sheetElderly.Cells[currentRow,8].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9020":	sheetElderly.Cells[currentRow,9].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9025":	sheetElderly.Cells[currentRow,10].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9030":	sheetElderly.Cells[currentRow,11].Value = Convert.ToInt64(dvRow[8]);
							break;
					}
				}
				else
				{
					switch(dvRow[7].ToString())
					{
							/*
							 *  After FY 2006
							 *  elementID 9001:  No. OF Clinics
							 *  elementID 9032: American Indian or Alaska Native ((A)Total Number of Participants By Race)
							 *  elementID 9033: American Indian or Alaska Native ((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9034: Asian((A)Total Number of Participants By Race)
							 *  elementID 9035: Asian((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9036: Black or African American((A)Total Number of Participants By Race)
							 *  elementID 9037: Black or African American((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9038: Native Hawaiian or Other Pacific Islander((A)Total Number of Participants By Race)   
							 *  elementID 9039: Native Hawaiian or Other Pacific Islander((B)Number of Hispanic or Latino Participants Reported in column A By Race) 
							 *  elementID 9040: White((A)Total Number of Participants By Race)
							 *  elementID 9041: White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9042: American Indian or Alaska Native and White((A)Total Number of Participants By Race)
							 *  elementID 9043: American Indian or Alaska Native and White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9044: Asian and White((A)Total Number of Participants By Race)
							 *  elementID 9045: Asian and White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9046: Black or African American and White((A)Total Number of Participants By Race)
							 *  elementID 9047: Black or African American and White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9048: American Indian or Alaska Native and Black or African American((A)Total Number of Participants By Race)
							 *  elementID 9049: American Indian or Alaska Native and Black or African American((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9050: Balance Reporting More than One Race((A)Total Number of Participants By Race)
							 *  elementID 9051: Balance Reporting More than One Race((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 *  elementID 9031: Totals ((A)Total Number of Participants By Race)
							 *  elementID 9011: Totals ((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 * */
						
						case "9001":	
							sheetAll.Cells[currentRow,5].Value = Convert.ToInt64(dvRow[8]);
							sheetElderly.Cells[currentRow,5].Value = Convert.ToInt64(dvRow[8]);
							break;

                       //for Participants Who Marked only One Race
						case "9032":	sheetAll.Cells[currentRow,6].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9033":	sheetAll.Cells[currentRow,7].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9034":	sheetAll.Cells[currentRow,8].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9035":	sheetAll.Cells[currentRow,9].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9036":	sheetAll.Cells[currentRow,10].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9037":	sheetAll.Cells[currentRow,11].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9038":	sheetAll.Cells[currentRow,12].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9039":	sheetAll.Cells[currentRow,13].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9040":	sheetAll.Cells[currentRow,14].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9041":	sheetAll.Cells[currentRow,15].Value = Convert.ToInt64(dvRow[8]);
							break;


						//for Participants Who Marked Two Races
						case "9042":	sheetElderly.Cells[currentRow,6].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9043":	sheetElderly.Cells[currentRow,7].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9044":	sheetElderly.Cells[currentRow,8].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9045":	sheetElderly.Cells[currentRow,9].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9046":	sheetElderly.Cells[currentRow,10].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9047":	sheetElderly.Cells[currentRow,11].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9048":	sheetElderly.Cells[currentRow,12].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9049":	sheetElderly.Cells[currentRow,13].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9050":	sheetElderly.Cells[currentRow,14].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9051":	sheetElderly.Cells[currentRow,15].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9031":	sheetElderly.Cells[currentRow,16].Value = Convert.ToInt64(dvRow[8]);
							break;
						case "9011":	sheetElderly.Cells[currentRow,17].Value = Convert.ToInt64(dvRow[8]);
							break;
					}
				}
			}


			/*
			 * Single row for State Total
			 */
			currentRow++;

			for (int i=0; i<dvStateTotal.Count; i++)
			{
				if (i == 0)
				{
					sheetAll.Cells[currentRow,1].Value = dvStateTotal[i][2].ToString() + " State Total";
					sheetAll.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetAll.Cells[currentRow,1].Format.Font.Bold = 0;
					sheetElderly.Cells[currentRow,1].Value = dvStateTotal[i][2].ToString() + " State Total";
					sheetElderly.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetElderly.Cells[currentRow,1].Format.Font.Bold = 0;
					/* 
					 * we need to create a variable to dynamically handle total column numbers in different versions
			            commented by Shanyu on 03/30/2011
			        */

                   /*
					* Format the cells in the first sheet
					* */
					for (int col=5; col<=ColumnNumberAll; col++)
					{
						sheetAll.Cells[currentRow,col].Value = 0;
						sheetAll.Cells[currentRow,col].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
						//sheetAll.Cells[currentRow,col].Format.Number = "3";
						sheetAll.Cells[currentRow,col].Format.Font.Bold = 0;
						
					}

					/*
					* Format the cells in the second sheet
					* */

					for(int col=5;col<=ColumnNumberElderly;col++)
					{
						sheetElderly.Cells[currentRow,col].Value = 0;
						sheetElderly.Cells[currentRow,col].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
						//sheetElderly.Cells[currentRow,col].Format.Number = "3";
						sheetElderly.Cells[currentRow,col].Format.Font.Bold = 0;
					}
					/* 
					 * we need to create a variable to dynamically handle total column numbers in different versions
			           commented by Shanyu on 03/30/2011
			        */


					/*
					* Format the cells in the first sheet
					* */
					for (int col=1; col<=ColumnNumberAll; col++)
					{
						sheetAll.Cells[currentRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgDashed);	
						
					}

					/*
					 * Format the cells in the second sheet
					 * */
					for(int col=1;col<=ColumnNumberElderly;col++)
					{
						sheetElderly.Cells[currentRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgDashed);	
					}
				}

				/*
					 * We need to modify it to handle different elementIDs in different version 
					 * commented by Shanyu on 03/30/2011
				*/
				if(timeStrYear<=2006)
				{

					switch(dvStateTotal[i][3].ToString())
					{

							/*
							 * During and Before FY2006 
							*  elementID 9001:  No. OF Clinics
							*  elementID 9006: Total of Balck, not of Hispanic origin
							*  elementID 9011: Total of Hispanic
							*  elementID 9016: Total of Asians or Pacific Islander
							*  elementID 9021: Total of American Indian or Alaskan Islander
							*  elementID 9026: Total of White, not of Hispanic origin
							*  elementID 9031: Totals of All Races
							*  elementID 9005: Total of Total of Balck, not of Hispanic origin (Elderly)   
							*  elementID 9010: Total of Hispanic (Elderly)
							*  elementID 9015: Total of Asians or Pacific Islander (Elderly)
							*  elementID 9020: Total of American Indian or Alaskan Islander (Elderly)
							*  elementID 9025: Total of White, not of Hispanic origin (Elderly)
							*  elementID 9030: Totals of All Races (Elderly)
							* */

						case "9001":	sheetAll.Cells[currentRow,5].Value = Convert.ToInt64(dvStateTotal[i][4]);
							sheetElderly.Cells[currentRow,5].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9006":	sheetAll.Cells[currentRow,6].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9011":	sheetAll.Cells[currentRow,7].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9016":	sheetAll.Cells[currentRow,8].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;	
						case "9021":	sheetAll.Cells[currentRow,9].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9026":	sheetAll.Cells[currentRow,10].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9031":	sheetAll.Cells[currentRow,11].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9005":	sheetElderly.Cells[currentRow,6].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9010":	sheetElderly.Cells[currentRow,7].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9015":	sheetElderly.Cells[currentRow,8].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;	
						case "9020":	sheetElderly.Cells[currentRow,9].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9025":	sheetElderly.Cells[currentRow,10].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9030":	sheetElderly.Cells[currentRow,11].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
					}
				}
				else
				{
					switch(dvStateTotal[i][3].ToString())
					{
							/*
							      * After FY 2006
								  *  elementID 9001:  No. OF Clinics
								  *  elementID 9032: American Indian or Alaska Native ((A)Total Number of Participants By Race)
								  *  elementID 9033: American Indian or Alaska Native ((B)Number of Hispanic or Latino Participants Reported in column A By Race)
								  *  elementID 9034: Asian((A)Total Number of Participants By Race)
								  *  elementID 9035: Asian((B)Number of Hispanic or Latino Participants Reported in column A By Race)
								  *  elementID 9036: Black or African American((A)Total Number of Participants By Race)
								  *  elementID 9037: Black or African American((B)Number of Hispanic or Latino Participants Reported in column A By Race)
								  *  elementID 9038: Native Hawaiian or Other Pacific Islander((A)Total Number of Participants By Race)   
								  *  elementID 9039: Native Hawaiian or Other Pacific Islander((B)Number of Hispanic or Latino Participants Reported in column A By Race) 
								  *  elementID 9040: White((A)Total Number of Participants By Race)
								  *  elementID 9041: White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
								  *  elementID 9042: American Indian or Alaska Native and White((A)Total Number of Participants By Race)
								  *  elementID 9043: American Indian or Alaska Native and White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
								  *  elementID 9044: Asian and White((A)Total Number of Participants By Race)
								  *  elementID 9045: Asian and White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
								  *  elementID 9046: Black or African American and White((A)Total Number of Participants By Race)
								  *  elementID 9047: Black or African American and White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
								  *  elementID 9048: American Indian or Alaska Native and Black or African American((A)Total Number of Participants By Race)
								  *  elementID 9049: American Indian or Alaska Native and Black or African American((B)Number of Hispanic or Latino Participants Reported in column A By Race)
								  *  elementID 9050: Balance Reporting More than One Race((A)Total Number of Participants By Race)
								  *  elementID 9051: Balance Reporting More than One Race((B)Number of Hispanic or Latino Participants Reported in column A By Race)
								  *  elementID 9031: Totals ((A)Total Number of Participants By Race)
								  *  elementID 9011: Totals ((B)Number of Hispanic or Latino Participants Reported in column A By Race)
								  * 
							 */
						
						case "9001":	
							sheetAll.Cells[currentRow,5].Value = Convert.ToInt64(dvStateTotal[i][4]);
							sheetElderly.Cells[currentRow,5].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;

							//for Participants Who Marked only One Race
						case "9032":	sheetAll.Cells[currentRow,6].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9033":	sheetAll.Cells[currentRow,7].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9034":	sheetAll.Cells[currentRow,8].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9035":	sheetAll.Cells[currentRow,9].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9036":	sheetAll.Cells[currentRow,10].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9037":	sheetAll.Cells[currentRow,11].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9038":	sheetAll.Cells[currentRow,12].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9039":	sheetAll.Cells[currentRow,13].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9040":	sheetAll.Cells[currentRow,14].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9041":	sheetAll.Cells[currentRow,15].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;


							//for Participants Who Marked Two Races
						case "9042":	sheetElderly.Cells[currentRow,6].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9043":	sheetElderly.Cells[currentRow,7].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9044":	sheetElderly.Cells[currentRow,8].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9045":	sheetElderly.Cells[currentRow,9].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9046":	sheetElderly.Cells[currentRow,10].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9047":	sheetElderly.Cells[currentRow,11].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9048":	sheetElderly.Cells[currentRow,12].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9049":	sheetElderly.Cells[currentRow,13].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9050":	sheetElderly.Cells[currentRow,14].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9051":	sheetElderly.Cells[currentRow,15].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9031":	sheetElderly.Cells[currentRow,16].Value = Convert.ToInt64(dvStateTotal[i][4]);
							break;
						case "9011":	sheetElderly.Cells[currentRow,17].Value = Convert.ToInt64(dvStateTotal[i][4]);
						break;
					}
				}
			}

			
			currentRow += 2;
		}


		//private void BindRegionTotal(DataView dvRegionTotal, DataView dvRegionInfo)
		private void BindRegionTotal(DataView dvRegionTotal)
		{
			if (dvRegionTotal.Count > 0)
			{
				for (int i=0; i<dvRegionTotal.Count; i++)
				{
					if (i == 0)
					{
						sheetAll.Cells[currentRow,1].Value = dvRegionTotal[i][1].ToString() + " Region Total";
						sheetAll.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
						sheetAll.Cells[currentRow,1].Format.Font.Bold = 1;
						sheetElderly.Cells[currentRow,1].Value = dvRegionTotal[i][1].ToString() + " Region Total";
						sheetElderly.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
						sheetElderly.Cells[currentRow,1].Format.Font.Bold = 1;

						/* 
						 * we need to create a variable to dynamically handle total column numbers in different versions
			               commented by Shanyu on 03/30/2011
			            */

						/*
					      * Format the cells in the first sheet
					    * */
						for (int col=5; col<=ColumnNumberAll; col++)
						{
							sheetAll.Cells[currentRow,col].Value = 0;
							sheetAll.Cells[currentRow,col].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
							//sheetAll.Cells[currentRow,col].Format.Number = "3";
							sheetAll.Cells[currentRow,col].Format.Font.Bold = 0;
							
						}

						/*
						  * Format the cells in the second sheet
						* */
						for(int col=5;col<=ColumnNumberElderly;col++)
						{
							sheetElderly.Cells[currentRow,col].Value = 0;
							sheetElderly.Cells[currentRow,col].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
							//sheetElderly.Cells[currentRow,col].Format.Number = "3";
							sheetElderly.Cells[currentRow,col].Format.Font.Bold = 0;
						}
					}

					/*
					 * We need to modify it to handle different elementIDs in different version 
					 * commented by Shanyu on 03/30/2011
					 */ 

					if(timeStrYear<=2006)
					{
						switch(dvRegionTotal[i][2].ToString())
						{
								/*
								*  During and Before FY 2006
								*  elementID 9001:  No. OF Clinics
								*  elementID 9006: Total of Balck, not of Hispanic origin
								*  elementID 9011: Total of Hispanic
								*  elementID 9016: Total of Asians or Pacific Islander
								*  elementID 9021: Total of American Indian or Alaskan Islander
								*  elementID 9026: Total of White, not of Hispanic origin
								*  elementID 9031: Totals of All Races
								*  elementID 9005: Total of Total of Balck, not of Hispanic origin (Elderly)   
								*  elementID 9010: Total of Hispanic (Elderly)
								*  elementID 9015: Total of Asians or Pacific Islander (Elderly)
								*  elementID 9020: Total of American Indian or Alaskan Islander (Elderly)
								*  elementID 9025: Total of White, not of Hispanic origin (Elderly)
								*  elementID 9030: Totals of All Races (Elderly)
								* */

							case "9001":	sheetAll.Cells[currentRow,5].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								sheetElderly.Cells[currentRow,5].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9006":	sheetAll.Cells[currentRow,6].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9011":	sheetAll.Cells[currentRow,7].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9016":	sheetAll.Cells[currentRow,8].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;	
							case "9021":	sheetAll.Cells[currentRow,9].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9026":	sheetAll.Cells[currentRow,10].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9031":	sheetAll.Cells[currentRow,11].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9005":	sheetElderly.Cells[currentRow,6].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9010":	sheetElderly.Cells[currentRow,7].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9015":	sheetElderly.Cells[currentRow,8].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;	
							case "9020":	sheetElderly.Cells[currentRow,9].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9025":	sheetElderly.Cells[currentRow,10].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9030":	sheetElderly.Cells[currentRow,11].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
						}
					}
					else
					{
						switch(dvRegionTotal[i][2].ToString())
						{
								/*
								      *  After FY 2006
									  *  elementID 9001:  No. OF Clinics
									  *  elementID 9032: American Indian or Alaska Native ((A)Total Number of Participants By Race)
									  *  elementID 9033: American Indian or Alaska Native ((B)Number of Hispanic or Latino Participants Reported in column A By Race)
									  *  elementID 9034: Asian((A)Total Number of Participants By Race)
									  *  elementID 9035: Asian((B)Number of Hispanic or Latino Participants Reported in column A By Race)
									  *  elementID 9036: Black or African American((A)Total Number of Participants By Race)
									  *  elementID 9037: Black or African American((B)Number of Hispanic or Latino Participants Reported in column A By Race)
									  *  elementID 9038: Native Hawaiian or Other Pacific Islander((A)Total Number of Participants By Race)   
									  *  elementID 9039: Native Hawaiian or Other Pacific Islander((B)Number of Hispanic or Latino Participants Reported in column A By Race) 
									  *  elementID 9040: White((A)Total Number of Participants By Race)
									  *  elementID 9041: White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
									  *  elementID 9042: American Indian or Alaska Native and White((A)Total Number of Participants By Race)
									  *  elementID 9043: American Indian or Alaska Native and White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
									  *  elementID 9044: Asian and White((A)Total Number of Participants By Race)
									  *  elementID 9045: Asian and White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
									  *  elementID 9046: Black or African American and White((A)Total Number of Participants By Race)
									  *  elementID 9047: Black or African American and White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
									  *  elementID 9048: American Indian or Alaska Native and Black or African American((A)Total Number of Participants By Race)
									  *  elementID 9049: American Indian or Alaska Native and Black or African American((B)Number of Hispanic or Latino Participants Reported in column A By Race)
									  *  elementID 9050: Balance Reporting More than One Race((A)Total Number of Participants By Race)
									  *  elementID 9051: Balance Reporting More than One Race((B)Number of Hispanic or Latino Participants Reported in column A By Race)
									  *  elementID 9031: Totals ((A)Total Number of Participants By Race)
									  *  elementID 9011: Totals ((B)Number of Hispanic or Latino Participants Reported in column A By Race)
									  * 
								 */
						
							case "9001":	
								sheetAll.Cells[currentRow,5].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								sheetElderly.Cells[currentRow,5].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;

								//for Participants Who Marked only One Race
							case "9032":	sheetAll.Cells[currentRow,6].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9033":	sheetAll.Cells[currentRow,7].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9034":	sheetAll.Cells[currentRow,8].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9035":	sheetAll.Cells[currentRow,9].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9036":	sheetAll.Cells[currentRow,10].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9037":	sheetAll.Cells[currentRow,11].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9038":	sheetAll.Cells[currentRow,12].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9039":	sheetAll.Cells[currentRow,13].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9040":	sheetAll.Cells[currentRow,14].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9041":	sheetAll.Cells[currentRow,15].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;


								//for Participants Who Marked Two Races
							case "9042":	sheetElderly.Cells[currentRow,6].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9043":	sheetElderly.Cells[currentRow,7].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9044":	sheetElderly.Cells[currentRow,8].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9045":	sheetElderly.Cells[currentRow,9].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9046":	sheetElderly.Cells[currentRow,10].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9047":	sheetElderly.Cells[currentRow,11].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9048":	sheetElderly.Cells[currentRow,12].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9049":	sheetElderly.Cells[currentRow,13].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9050":	sheetElderly.Cells[currentRow,14].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9051":	sheetElderly.Cells[currentRow,15].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9031":	sheetElderly.Cells[currentRow,16].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;
							case "9011":	sheetElderly.Cells[currentRow,17].Value = Convert.ToInt64(dvRegionTotal[i][3]);
								break;

						}

					}
				}
			}

            /* 
			 * we need to create a variable to dynamically handle total column numbers in different versions
			  commented by Shanyu on 03/30/2011
			 */

			/*
			 * Format the cells in the first sheet
		    * */
			for (int col=1; col<=ColumnNumberAll; col++)
			{
				//sheet.Cells[row,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgDotted);
				sheetAll.Cells[currentRow,col].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);
				
			}
			/*
			 * Format the cells in the second sheet
		    * */
			for(int col=1;col<=ColumnNumberElderly;col++)
			{
				sheetElderly.Cells[currentRow,col].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);
			}


			currentRow += 2;
		}


		private void BindNationalTotal(DataView dvNationalTotal)
		{
			for (int i=0; i<dvNationalTotal.Count; i++)
			{
				if (i == 0)
				{
					currentRow++;
					sheetAll.Cells[currentRow,1].Value = "National Total";
					sheetAll.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetAll.Cells[currentRow,1].Format.Font.Bold = 1;
					sheetElderly.Cells[currentRow,1].Value = "National Total";
					sheetElderly.Cells[currentRow,1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
					sheetElderly.Cells[currentRow,1].Format.Font.Bold = 1;

					/* 
					 * we need to create a variable to dynamically handle total column numbers in different versions
					   commented by Shanyu on 03/30/2011
					*/

					/*
					 * Format the cells in the first sheet
					* */
					for (int col=5; col<=ColumnNumberAll; col++)
					{
						sheetAll.Cells[currentRow,col].Value = 0;
						sheetAll.Cells[currentRow,col].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
						//sheetAll.Cells[currentRow,col].Format.Number = "3";
						sheetAll.Cells[currentRow,col].Format.Font.Bold = 0;
						
					}
					/*
					 * Format the cells in the second sheet
					* */
					for(int col=5;col<=ColumnNumberElderly;col++)
					{
						sheetElderly.Cells[currentRow,col].Value = 0;
						sheetElderly.Cells[currentRow,col].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
						//sheetElderly.Cells[currentRow,col].Format.Number = "3";
						sheetElderly.Cells[currentRow,col].Format.Font.Bold = 0;
					}
				}

				/*
					 * We need to modify it to handle different elementIDs in different version 
					 * commented by Shanyu on 03/30/2011
					 */ 
				if(timeStrYear<=2006)
				{
					switch(dvNationalTotal[i][0].ToString())
					{
							/*
							*  During and Before FY 2006
							*  elementID 9001:  No. OF Clinics
							*  elementID 9006: Total of Balck, not of Hispanic origin
							*  elementID 9011: Total of Hispanic
							*  elementID 9016: Total of Asians or Pacific Islander
							*  elementID 9021: Total of American Indian or Alaskan Islander
							*  elementID 9026: Total of White, not of Hispanic origin
							*  elementID 9031: Totals of All Races
							*  elementID 9005: Total of Total of Balck, not of Hispanic origin (Elderly)   
							*  elementID 9010: Total of Hispanic (Elderly)
							*  elementID 9015: Total of Asians or Pacific Islander (Elderly)
							*  elementID 9020: Total of American Indian or Alaskan Islander (Elderly)
							*  elementID 9025: Total of White, not of Hispanic origin (Elderly)
							*  elementID 9030: Totals of All Races (Elderly)
							* */

						case "9001":	sheetAll.Cells[currentRow,5].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							sheetElderly.Cells[currentRow,5].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9006":	sheetAll.Cells[currentRow,6].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9011":	sheetAll.Cells[currentRow,7].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9016":	sheetAll.Cells[currentRow,8].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;	
						case "9021":	sheetAll.Cells[currentRow,9].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9026":	sheetAll.Cells[currentRow,10].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9031":	sheetAll.Cells[currentRow,11].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9005":	sheetElderly.Cells[currentRow,6].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9010":	sheetElderly.Cells[currentRow,7].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9015":	sheetElderly.Cells[currentRow,8].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;	
						case "9020":	sheetElderly.Cells[currentRow,9].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9025":	sheetElderly.Cells[currentRow,10].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9030":	sheetElderly.Cells[currentRow,11].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
					}
				}
				else
				{
					switch(dvNationalTotal[i][0].ToString())
					{
							/*
							               * After FY 2006 
										   *  elementID 9001:  No. OF Clinics
										   *  elementID 9032: American Indian or Alaska Native ((A)Total Number of Participants By Race)
										   *  elementID 9033: American Indian or Alaska Native ((B)Number of Hispanic or Latino Participants Reported in column A By Race)
										   *  elementID 9034: Asian((A)Total Number of Participants By Race)
										   *  elementID 9035: Asian((B)Number of Hispanic or Latino Participants Reported in column A By Race)
										   *  elementID 9036: Black or African American((A)Total Number of Participants By Race)
										   *  elementID 9037: Black or African American((B)Number of Hispanic or Latino Participants Reported in column A By Race)
										   *  elementID 9038: Native Hawaiian or Other Pacific Islander((A)Total Number of Participants By Race)   
										   *  elementID 9039: Native Hawaiian or Other Pacific Islander((B)Number of Hispanic or Latino Participants Reported in column A By Race) 
										   *  elementID 9040: White((A)Total Number of Participants By Race)
										   *  elementID 9041: White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
										   *  elementID 9042: American Indian or Alaska Native and White((A)Total Number of Participants By Race)
										   *  elementID 9043: American Indian or Alaska Native and White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
										   *  elementID 9044: Asian and White((A)Total Number of Participants By Race)
										   *  elementID 9045: Asian and White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
										   *  elementID 9046: Black or African American and White((A)Total Number of Participants By Race)
										   *  elementID 9047: Black or African American and White((B)Number of Hispanic or Latino Participants Reported in column A By Race)
										   *  elementID 9048: American Indian or Alaska Native and Black or African American((A)Total Number of Participants By Race)
										   *  elementID 9049: American Indian or Alaska Native and Black or African American((B)Number of Hispanic or Latino Participants Reported in column A By Race)
										   *  elementID 9050: Balance Reporting More than One Race((A)Total Number of Participants By Race)
										   *  elementID 9051: Balance Reporting More than One Race((B)Number of Hispanic or Latino Participants Reported in column A By Race)
										   *  elementID 9031: Totals ((A)Total Number of Participants By Race)
										   *  elementID 9011: Totals ((B)Number of Hispanic or Latino Participants Reported in column A By Race)
							 * */
						
						case "9001":	
							sheetAll.Cells[currentRow,5].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							sheetElderly.Cells[currentRow,5].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;

							//for Participants Who Marked only One Race
						case "9032":	sheetAll.Cells[currentRow,6].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9033":	sheetAll.Cells[currentRow,7].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9034":	sheetAll.Cells[currentRow,8].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9035":	sheetAll.Cells[currentRow,9].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9036":	sheetAll.Cells[currentRow,10].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9037":	sheetAll.Cells[currentRow,11].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9038":	sheetAll.Cells[currentRow,12].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9039":	sheetAll.Cells[currentRow,13].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9040":	sheetAll.Cells[currentRow,14].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9041":	sheetAll.Cells[currentRow,15].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;


							//for Participants Who Marked Two Races
						case "9042":	sheetElderly.Cells[currentRow,6].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9043":	sheetElderly.Cells[currentRow,7].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9044":	sheetElderly.Cells[currentRow,8].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9045":	sheetElderly.Cells[currentRow,9].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9046":	sheetElderly.Cells[currentRow,10].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9047":	sheetElderly.Cells[currentRow,11].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9048":	sheetElderly.Cells[currentRow,12].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9049":	sheetElderly.Cells[currentRow,13].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9050":	sheetElderly.Cells[currentRow,14].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9051":	sheetElderly.Cells[currentRow,15].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9031":	sheetElderly.Cells[currentRow,16].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;
						case "9011":	sheetElderly.Cells[currentRow,17].Value = Convert.ToInt64(dvNationalTotal[i][1]);
							break;

					}
				}
			}
			if (currentRow != (FIRST_DATA_ROW+1))
			{
				/*
				 * Do not highlight the National Total row for readability if it is the only data row appearing in the report.
				 */


				/* 
				 * we need to create a variable to dynamically handle total column numbers in different versions
			      commented by Shanyu on 03/30/2011
			    */

				/*
				 * Format the cells in the first sheet
				* */
				for (int col=1; col<=ColumnNumberAll; col++)
				{
					sheetAll.Cells[currentRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
					sheetAll.Cells[currentRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
					sheetAll.Cells[currentRow,col].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);					
				}
				/*
				 * Format the cells in the second sheet
				* */
				for(int col=1;col<=ColumnNumberElderly;col++)
				{
					sheetElderly.Cells[currentRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
					sheetElderly.Cells[currentRow,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
					sheetElderly.Cells[currentRow,col].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);
				}
			}

			currentRow += 2;
		}

	

		protected override void GetTimeList() 
		{
		
		}


		protected override void GetLocationList() {

		}
	}
}