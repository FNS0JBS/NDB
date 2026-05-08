/*
 * EARSR5
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbEARSR5.cs 2     6/05/13 12:14p Jshi $
 * EARS-R5: Expenditures: Relationship Between Number of SNAP-ED Delivery Sites and Administrative Costs
 */
using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;
using System.Text;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Common;
using Ndb8.Business;
using Ndb8.DataAccess;
using System.Timers;

namespace Ndb8.Business 
{
	public class NdbEARSR5 : NdbReport 
	{		
		ArrayList agencyIDArray = new ArrayList();
		ArrayList stateArray = new ArrayList();
		Hashtable stateAgencyHT = new Hashtable();
		ArrayList worksheetNameArray = new ArrayList();			
		const int SELECTED_TYPE_ALL = 0;
		const int SELECTED_TYPE_US = 1;
		const int SELECTED_TYPE_REGION = 2;
		const int SELECTED_TYPE_STATE = 3;
		const int PRINTAREA_FIRSTROW = 1;
		const int PRINTAREA_FIRSTCOL = 1;
		const int PRINTAREA_ROWNUM = 16;
		const int PRINTAREA_COLNUM = 8;

		public NdbEARSR5() 
		{
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			ReportWorksheet rptws = new ReportWorksheet();
			#region define variables
			rptws.timeStr = this.TimeIn.Split(new Char[]{','})[0];
			rptws.reportLocation = this.LocationIn.Split(new Char[]{','})[0];
			rptws.SetReport();					
			#endregion
			
			xlApp = new SAExcelApplication();
			xlApp.Open(getTemplateFile(rptws.templateName), false);
			GenerateWorksheet(rptws);

			return xlApp;
		}


		#region functions to get and present data in worksheet 
		private void GenerateWorksheet(ReportWorksheet rptws)
		{							
			rptws.GenerateReportSql();
			rptws.ds1 = GetReportData(rptws.SQL01);
			rptws.ds2 = GetReportData(rptws.SQL02);
			GenerateUS(rptws);			

			GenerateWSName();
			
			if (worksheetNameArray.Count == 0)
			{
				GenerateWorksheetWithNoData(rptws);				
			}
			else
			{
				GenerateWorksheetNameAndStyle();
			}
		}

		private DataSet GetReportData(string Sql)
		{
			DataSet ds = getReportDataSet(Sql);
			return ds;
		}

		private bool PresentData(ReportWorksheet rptws)
		{
			SAWorksheet sheet;						
			worksheetNameArray.Add(rptws.worksheetName);
			sheet = CreateOneGenericSheet(rptws);

			// Report Header			
			FillReportHeader(sheet, rptws);			
			
			// fill data in the first half table
			for(int i =0; i< rptws.ds1.Tables[0].Rows.Count; i++)
			{
				
				sheet.Cells[rptws.firstHalfStartRow +i, rptws.firstHalfColumn].Value = rptws.ds1.Tables[0].Rows[i]["ReportData"];
			}
			// fill data in the second half table
			int adjustCounter = 0;
			for(int j =0; j< rptws.ds2.Tables[0].Rows.Count; j++)
			{
				if (j==10 || j == 20 || j==30 || j==40) 
				{
					adjustCounter = adjustCounter + 1;
				}
				sheet.Cells[rptws.secondHalfStartRow+j+adjustCounter, rptws.secondHalfSiteColumn].Value = rptws.ds2.Tables[0].Rows[j]["TotalSite"];
				sheet.Cells[rptws.secondHalfStartRow+j+adjustCounter, rptws.secondHalfStateColumn].Value = rptws.ds2.Tables[0].Rows[j]["Name"].ToString();
				sheet.Cells[rptws.secondHalfStartRow+j+adjustCounter, rptws.secondHalfTotalFSNEColumn].Value = rptws.ds2.Tables[0].Rows[j]["TotalFSNE"];
				sheet.Cells[rptws.secondHalfStartRow+j+adjustCounter, rptws.secondHalfTotalAdminColumn].Value = rptws.ds2.Tables[0].Rows[j]["TotalAdmin"];
			}
			return true;
		}

		private void FillReportHeader(SAWorksheet sheet, ReportWorksheet rptws)
		{
			/*sheet.Cells[2,1].Value = rptws.regionLabel;
			sheet.Cells[3,1].Value = rptws.stateName;
			sheet.Cells[4,1].Value = rptws.reportingUnit;*/
			sheet.Cells[4,2].Value = rptws.fyHeader;
			sheet.Cells[1,6].Value = rptws.reportDate;
			sheet.Cells[2,6].Value = rptws.reportTime;
		}

		private void GenerateWorksheetWithNoData(ReportWorksheet rptws)
		{
			SAWorksheet sheet = xlApp.Worksheets[1];
			sheet.Cells[2,1].Value = "";
			sheet.Cells[3,1].Value = "";
			sheet.Cells[4,1].Value = "";
			sheet.Cells[4,4].Value = rptws.fyHeader;
			sheet.Cells[1,11].Value = rptws.reportDate;
			sheet.Cells[2,11].Value = rptws.reportTime;
			for (int row=11; row<=24; row++)
				for (int col=1; col<=11; col++)
				{
					sheet.Cells[row, col].ClearContents();
				}
			for (int col=3; col<=11; col++)
			{
				sheet.Cells[25, col].ClearContents();
			}
			sheet.Cells[12,1].Value = "  No data found for the selected criteria";
			sheet.Cells[12,1].Format.Font.Bold = 1;
			sheet.Cells[12,1].Format.WrapText = 0;

			GenerateWorksheetStyle(sheet);
		}

		private SAWorksheet CreateOneGenericSheet(ReportWorksheet rptws) 
		{
			if (worksheetNameArray.Count > 1 ) 
				xlApp.Worksheets[worksheetNameArray.Count-1].Copy(); 
			
			SAWorksheet sheet = xlApp.Worksheets[worksheetNameArray.Count]; 
			//sheet.PageSetup.PrintArea = sheet.Cells.get_Range(PRINTAREA_FIRSTROW,PRINTAREA_FIRSTCOL,PRINTAREA_ROWNUM,PRINTAREA_COLNUM);
			sheet.ShowGridlines = 0;
			/* * Re-initialize new worksheet */			
			CleanWSCell(sheet,2,1);
			CleanWSCell(sheet,3,1);
			CleanWSCell(sheet,4,1);
			CleanWSCell(sheet,4,2);
			CleanWSCell(sheet,5,2);
            //CleanWSCell(sheet,8,3);
            //CleanWSCell(sheet,7,2);
			rptws.cellRangeFirstRow = 10;
			rptws.cellRangeFirstCol = 3;
			rptws.cellRangeRowNum = 2;
			rptws.cellRangeColNum = 4;
			CleanWSRange(sheet,rptws.cellRangeFirstRow,rptws.cellRangeFirstCol,rptws.cellRangeRowNum,rptws.cellRangeColNum);
			rptws.cellRangeFirstRow = 14;
			rptws.cellRangeFirstCol = 3;
			rptws.cellRangeRowNum = 1;
			rptws.cellRangeColNum = 4;
			CleanWSRange(sheet,rptws.cellRangeFirstRow,rptws.cellRangeFirstCol,rptws.cellRangeRowNum,rptws.cellRangeColNum);
				
			return sheet; 
		}

		#endregion

		#region functions to generate State, Region or National level worksheets
		
		
		private void GenerateUS(ReportWorksheet rptws)
		{			
			//rptws.regionLabel = "National Total" ;
			rptws.worksheetName = "U.S.";
			PresentData(rptws);		
		}

		
		#endregion

		#region Worksheet related utility functions
		private void GenerateSquentialWSName()
		{
			/*
			 * Assign sequential numbers (1)...(n) to Excel worksheets having the location 
			 * (i.e. region or state) name
			 */
			
			int index = 0;
			for (int i = 0; i < worksheetNameArray.Count-1; i++)
			{
				string test1 = worksheetNameArray[i].ToString() ;
				string test2 = worksheetNameArray[i+1].ToString();
				if (worksheetNameArray[i].ToString() == worksheetNameArray[i+1].ToString())
				{
					index++;
					worksheetNameArray[i] += " (" + index.ToString() + ")";
					string testname = worksheetNameArray[i].ToString();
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
		}

		private void GenerateWSName()
		{
			/*
			 * if state having only one agency, remove the agency id from the sheet name, else keep it
			 */
			
			for (int i = 0; i < worksheetNameArray.Count-1; i++)
			{				
				if (worksheetNameArray[i].ToString().IndexOf("(")>0)
				{
					if (worksheetNameArray[i].ToString().Substring(0,2) == worksheetNameArray[i+1].ToString().Substring(0,2))
					{
						
						worksheetNameArray[i] = worksheetNameArray[i].ToString();
						if ((i+1) == (worksheetNameArray.Count-1))
						{							
							worksheetNameArray[i+1] = worksheetNameArray[i+1].ToString();
						}
					
					}
					else
					{
					
						if ((i > 0) && (worksheetNameArray[i-1].ToString().IndexOf(worksheetNameArray[i].ToString().Substring(0,2)) >= 0))
						{
							worksheetNameArray[i] = worksheetNameArray[i].ToString();
						}
						else 
						{
							worksheetNameArray[i] = worksheetNameArray[i].ToString().Substring(0,2);
						}						
					}
					
				}
				
				
			}
		}

		private void GenerateWorksheetNameAndStyle()
		{
			for (int i = 0; i < worksheetNameArray.Count; i++)
			{
				SAWorksheet sheet = xlApp.Worksheets[i+1];
				sheet.Name = worksheetNameArray[i].ToString();
				GenerateWorksheetStyle(sheet);				
			}
		}
		private void CleanWSCell(SAWorksheet sheet,int row, int col)
		{
			sheet.Cells[row,col].Value="";

		}
		private void CleanWSRange(SAWorksheet sheet,int firstRow, int firstCol, int rowNum, int colNum)
		{
			object[,] cleanRangeArray = new object[rowNum,colNum];
			
			for(int i = 0; i < rowNum; i++)
			{
				for(int j = 0;j < colNum; j++)
				{
					cleanRangeArray[i,j]="";					
				}
			}
			SARange range = sheet.Cells.get_Range(firstRow, firstCol, rowNum, colNum);
			range.Value = cleanRangeArray;
		}
	
		private void GenerateWorksheetStyle(SAWorksheet sheet)
		{
			sheet.PageSetup.HeaderMargin = 0.25;
			sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
//			sheet.PageSetup.LeftFooter = FOOTER_LEFT;
//			sheet.PageSetup.CenterFooter = FOOTER_CENTER;
		}

		#endregion

		#region Utility Functions
		private DataSet getReportDataSet(string SQL)
		{
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, SQL);
		}
		private DataSet getReportDataSetFromSP(string SQL)
		{
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.StoredProcedure, SQL);
		}
		private string getTemplateFile(string fileName)
		{
			return HttpContext.Current.Request.MapPath(".") + "/template/" + fileName;
		}

		private void CategorizeAgencyIdHashtable (DataView dv)
		{
			//DataTable dt = ds.Tables[0];
			string agencyId, stateName;

			stateAgencyHT.Clear();
			foreach (DataRowView row in dv)
			{
				agencyId = row["AgencyID"].ToString().Trim();
				stateName = row["StateShortName"].ToString().Trim();
				if (agencyId!="00" && Convert.ToInt64(agencyId)>0)
				{
					if (!stateAgencyHT.ContainsKey(agencyId))
					{
						stateAgencyHT.Add(agencyId,stateName);
					}
				}
			}
		}

		private void CategorizeAgencyIdWithStateName (DataView dv)
		{
			string agencyId, stateName;

			agencyIDArray.Clear();
			stateArray.Clear();
			foreach (DataRowView row in dv)
			{
				agencyId = row["AgencyID"].ToString().Trim();
				stateName = row["StateShortName"].ToString().Trim();
				if (agencyId!="00" && Convert.ToInt64(agencyId)>0)
				{
					if (!agencyIDArray.Contains(agencyId))
					{
						agencyIDArray.Add(agencyId);
						stateArray.Add(stateName);
					}
				}
			}			
		}
		
		private void CategorizeAgencyId (DataSet ds)
		{
			DataTable dt = ds.Tables[0];
			string agencyId;

			agencyIDArray.Clear();

			for (int i = 0; i < dt.Rows.Count; i++)
			{
				agencyId = dt.Rows[i][0].ToString().Trim();
				if (agencyId!="00" || agencyId!="")
				{
					if (!agencyIDArray.Contains(agencyId))
					{
						agencyIDArray.Add(agencyId);
					}
				}
			}
		}

		private void CategorizeGPP (DataSet ds)
		{
			DataTable dt = ds.Tables[0];
			string agencyId, mappingid;

			agencyIDArray.Clear();

			for (int i = 0; i < dt.Rows.Count; i++)
			{
				agencyId = dt.Rows[i][0].ToString().Trim();
				mappingid = dt.Rows[i][2].ToString().Trim();
				if (mappingid=="TotalPeople" || mappingid=="TotalGrant")
				{
					if (!agencyIDArray.Contains(agencyId))
					{
						agencyIDArray.Add(agencyId);
					}
				}
			}
		}
		private string GetStateAbbr(DataSet dsState, string stateId)
		{
			for (int i = 0; i < dsState.Tables[0].Rows.Count; i++)
			{
				string stateId1 = dsState.Tables[0].Rows[i][3].ToString();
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
		
		protected override void GetTimeList() 
		{			
		}

		protected override void GetLocationList() 
		{			
		}
		#endregion

		struct ReportWorksheet 
		{   
			#region declare variables
			public int firstHalfStartRow, secondHalfStartRow; 
			public int firstHalfColumn, secondHalfStateColumn, secondHalfSiteColumn, secondHalfTotalFSNEColumn, secondHalfTotalAdminColumn;
			public int reportYear;
			public int cellRangeFirstRow, cellRangeFirstCol, cellRangeRowNum, cellRangeColNum;
			public string worksheetName, templateName, reportName, reportDate, reportTime, reportLocation; 
			/*
			 * Unused so comment it to avoid compiling warning 
			 * Commented by SZheng 
			//reportingUnit;	
			*/		
			public string fyHeader, cyMonthStart, cyMonthEnd, timeStr;
			public string SQL01, SQL02;		
			public string formID, programID, elementID, elementID2, elementID3, elementID4, databaseName;
			/*
			 * Unused so comment it to avoid compiling warning 
			 * Commented by SZheng 
			// stateName;
			*/
			public DataSet ds1, ds2;
			#endregion

			#region functions to set report variables
			public void SetReport()
			{
				reportName = "EARSR5";
				SetReportCYTime(reportName);
				templateName = "EARSR5.xlsx";
				databaseName = "s1..tmeasure075";
				formID = "759";
				programID = "SNAP-ED";				
				reportDate = "DATE: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				reportTime = "TIME: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");
				fyHeader = "Fiscal Year " + reportYear.ToString();
				firstHalfStartRow = 6;
				secondHalfStartRow = 13;
				firstHalfColumn = 4;
				secondHalfStateColumn = 2;
				secondHalfSiteColumn = 3;
				secondHalfTotalFSNEColumn = 4; 
				secondHalfTotalAdminColumn = 5;									
			}

			public void SetReportCYTime(string reportName)
			{	
				int timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));
				//int monthCount;
				if (timeStr.Length == 4)
				{
					Ndb8.Business.Lookup lookup = new Ndb8.Business.Lookup();
					string cutoff = lookup.GetReportCutOffTime(reportName, NdbConstant.DB_ANALYSIS).ToString();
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
						cyMonthStart = (reportYear-1) + "10";
                        if (cutoffMonth < 4)
                        {
                            cyMonthEnd = reportYear + "03";
                        }
                        else if (cutoffMonth < 7)
                        {
                            cyMonthEnd = reportYear + "06";
                        }
                        else if (cutoffMonth < 10)
                        {
                            cyMonthEnd = reportYear + "09";
                        }
                        else
                            cyMonthEnd = cutoff;
                          	
					}
					else
					{
						/*
						 * If the report year is prior to the current fiscal year,
						 * then run report for all 12 months.
						 */
						cyMonthStart = (reportYear-1) + "10";
						cyMonthEnd = reportYear + "09";					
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
						cyMonthStart = timeStrYear + "10";
					}
					else
					{
						reportYear = timeStrYear;
						cyMonthStart = (reportYear-1) + "10";
					}
					cyMonthEnd = timeStr;
				}
			}
			#endregion
			
			#region functions to generate SQL
			
			public void GenerateReportSql()
			{				
				elementID = "75178,75179,75180";
				SQL01 = GetUSADataSql().ToString();
				
				elementID = "75179";
				elementID2 = "75180";
				elementID3 = "75078";
				elementID4 = "75101";

				SQL02 = GetUSAStateDataSql().ToString();				
			}

			public StringBuilder GetUSADataSql()
			{
				/*StringBuilder EARSR4Sql01 = new StringBuilder(@"
					select  sum(cellvalue) as ReportData 
					from $DATABASENAME$ M  where elementid in ($ELEMENTID$)   
					and cymonth between $CYMONTHSTART$ and $CYMONTHEND$  AND AgencyId IN  ( 
					SELECT APFW.AgencyId  FROM TAgency_Program_FormWhen APFW  
					INNER JOIN TAgency A  ON APFW.AgencyId = A.AgencyId  AND 
					APFW.FormId = '$FORMID$' AND APFW.ProgramId = '$PROGRAMID$'  
					AND (APFW.CYMonthStart <= $CYMONTHEND$  AND APFW.CYMonthEnd >= $CYMONTHSTART$))  
					group by CYMonth, ElementID order by elementid
				");
				*/
				StringBuilder EARSR4Sql01 = new StringBuilder(@"
					select  sum(cellvalue) as ReportData 
					from $DATABASENAME$ M  where elementid in ($ELEMENTID$)   
					and cymonth between $CYMONTHSTART$ and $CYMONTHEND$  AND AgencyId IN  ( 
					SELECT APFW.AgencyId  FROM TAgency_Program_FormWhen APFW  
					INNER JOIN TAgency A  ON APFW.AgencyId = A.AgencyId  AND 
					APFW.FormId = '$FORMID$' AND APFW.ProgramId = '$PROGRAMID$'  
					)  
					group by CYMonth, ElementID order by elementid
				");
								
				EARSR4Sql01.Replace("$DATABASENAME$", databaseName);
				EARSR4Sql01.Replace("$CYMONTHSTART$", cyMonthStart);
				EARSR4Sql01.Replace("$CYMONTHEND$", cyMonthEnd);
				EARSR4Sql01.Replace("$ELEMENTID$", elementID);
				EARSR4Sql01.Replace("$FORMID$", formID);
				EARSR4Sql01.Replace("$PROGRAMID$", programID);
				
				return EARSR4Sql01;				
			}

			public StringBuilder GetUSAStateDataSql()
			{
				StringBuilder EARSR4Sql02 = new StringBuilder(@"
					select S.Name, div3 as TotalSite, div1 as TotalAdmin, div2 as TotalFSNE 
					from ( 
					select sum(cellvalue) as div1, StateID  
					from $DATABASENAME$ M  where elementid in ($ELEMENTID1$) 
					and cymonth between $CYMONTHSTART$ and $CYMONTHEND$ 
					and M.agencyid IN  
					(SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW 
					INNER JOIN TAgency A  
					ON APFW.AgencyId = A.AgencyId AND 
					APFW.FormId = '$FORMID$' AND APFW.ProgramId = '$PROGRAMID$'  
					)   
					group by StateId ) 
					as T1  full outer join ( 
					select sum(cellvalue) as div2, stateid from $DATABASENAME$  
					where elementid in ($ELEMENTID2$) 
					and cymonth between $CYMONTHSTART$ and $CYMONTHEND$ 
					and agencyid IN (SELECT APFW.AgencyId  FROM TAgency_Program_FormWhen APFW 
					INNER JOIN TAgency A ON  APFW.AgencyId = A.AgencyId AND 
					APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$'  
					) 
					group by stateid 
					) as T2  on T1.StateID = T2.StateID  full outer join (
					select sum(cellvalue) as div3, stateid from $DATABASENAME$  
					where elementid between $ELEMENTID3$ and  $ELEMENTID4$
					and cymonth between $CYMONTHSTART$ and $CYMONTHEND$ 
					and agencyid IN (SELECT APFW.AgencyId  FROM TAgency_Program_FormWhen APFW 
					INNER JOIN TAgency A ON  APFW.AgencyId = A.AgencyId AND 
					APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$'  
					) 
					group by stateid 
					) as T3 on T2.StateID = T3.StateID
					right outer join TState S on T2.StateID = S.StateID 
					where S.stateid < 57 and S.stateid not in (14,3) 
					order by TotalSite desc, TotalFSNE desc, S.StateID"
					);
				/*
				StringBuilder EARSR4Sql02 = new StringBuilder(@"
					select S.Name, div3 as TotalSite, div1 as TotalAdmin, div2 as TotalFSNE 
					from ( 
					select sum(cellvalue) as div1, StateID  
					from $DATABASENAME$ M  where elementid in ($ELEMENTID1$) 
					and cymonth between $CYMONTHSTART$ and $CYMONTHEND$ 
					and M.agencyid IN  
					(SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW 
					INNER JOIN TAgency A  
					ON APFW.AgencyId = A.AgencyId AND 
					APFW.FormId = '$FORMID$' AND APFW.ProgramId = '$PROGRAMID$'  
					AND (APFW.CYMonthStart <= $CYMONTHEND$  AND APFW.CYMonthEnd >= $CYMONTHSTART$))   
					group by StateId ) 
					as T1  full outer join ( 
					select sum(cellvalue) as div2, stateid from $DATABASENAME$  
					where elementid in ($ELEMENTID2$) 
					and cymonth between $CYMONTHSTART$ and $CYMONTHEND$ 
					and agencyid IN (SELECT APFW.AgencyId  FROM TAgency_Program_FormWhen APFW 
					INNER JOIN TAgency A ON  APFW.AgencyId = A.AgencyId AND 
					APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$'  
					AND (APFW.CYMonthStart <= $CYMONTHEND$  AND APFW.CYMonthEnd >= $CYMONTHSTART$)) 
					group by stateid 
					) as T2  on T1.StateID = T2.StateID  full outer join (
					select sum(cellvalue) as div3, stateid from $DATABASENAME$  
					where elementid between $ELEMENTID3$ and  $ELEMENTID4$
					and cymonth between $CYMONTHSTART$ and $CYMONTHEND$ 
					and agencyid IN (SELECT APFW.AgencyId  FROM TAgency_Program_FormWhen APFW 
					INNER JOIN TAgency A ON  APFW.AgencyId = A.AgencyId AND 
					APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$'  
					AND (APFW.CYMonthStart <= $CYMONTHEND$  AND APFW.CYMonthEnd >= $CYMONTHSTART$)) 
					group by stateid 
					) as T3 on T2.StateID = T3.StateID
					right outer join TState S on T2.StateID = S.StateID 
					where S.stateid < 57 and S.stateid not in (14,3) 
					order by TotalSite desc, TotalFSNE desc, S.StateID"
					);
				*/				
				EARSR4Sql02.Replace("$DATABASENAME$", databaseName);
				EARSR4Sql02.Replace("$CYMONTHSTART$", cyMonthStart);
				EARSR4Sql02.Replace("$CYMONTHEND$", cyMonthEnd);
				EARSR4Sql02.Replace("$ELEMENTID1$", elementID);
				EARSR4Sql02.Replace("$ELEMENTID2$", elementID2);
				EARSR4Sql02.Replace("$ELEMENTID3$", elementID3);
				EARSR4Sql02.Replace("$ELEMENTID4$", elementID4);
				EARSR4Sql02.Replace("$FORMID$", formID);
				EARSR4Sql02.Replace("$PROGRAMID$", programID);
				
				return EARSR4Sql02;				
			}
			
			
			#endregion
			
		}
	}
}