/*
 * SNAR004R2
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSNAR004R2.cs 5     6/09/13 4:02p Jshi $
 * FDPIR Racial Household Participation on Indian Reservations (FNS-101) (SNAR004-R2) 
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

namespace Ndb8.Business 
{
	public class NdbSNAR004R2 : NdbReport 
	{
		ArrayList SAArray = new ArrayList();
		ArrayList worksheetNameArray = new ArrayList();			
		ArrayList StyleList = new ArrayList();
		const int SELECTED_TYPE_ALL = 0;
		const int SELECTED_TYPE_US = 1;
		const int SELECTED_TYPE_REGION = 2;
		const int SELECTED_TYPE_STATE = 3;

		public NdbSNAR004R2() 
		{
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			ReportWorksheet rptws = new ReportWorksheet();
			#region set variables
			rptws.timeStr = this.TimeIn.Split(new Char[]{','})[0];
			rptws.reportLocation = this.LocationIn.Split(new Char[]{','})[0];
			rptws.reportName = "SNAR004R2";
			rptws.templateName = "SNAR004R2.xlsx";
			// give parameter for sql query
			rptws.databaseName = "s1..tmeasure015";
			rptws.formID = "101";
			rptws.programID = "FDPIR";
			//rptws.elementID = "15001,15002,15003,15004,15005,15006";
			rptws.elementID = "15007,15008,15009,15010,15011,15012,15013,15014,15015,15016,15017,15018," +
							  "15019,15020,15021,15022,15023,15024,15025,15026,15027,15006,15002";
			// Add element id, row and col number for mapping array
			rptws.elementRowColList = new ArrayList();
			/*rptws.elementRowColList.Add("15004,9,3");
			rptws.elementRowColList.Add("15003,10,3");
			rptws.elementRowColList.Add("15001,11,3");
			rptws.elementRowColList.Add("15002,12,3");
			rptws.elementRowColList.Add("15005,13,3");
			*/
			
			rptws.elementRowColList.Add("15007,9,3");
			rptws.elementRowColList.Add("15008,9,4");
			rptws.elementRowColList.Add("15009,10,3");
			rptws.elementRowColList.Add("15010,10,4");
			rptws.elementRowColList.Add("15011,11,3");
			rptws.elementRowColList.Add("15012,11,4");
			rptws.elementRowColList.Add("15013,12,3");
			rptws.elementRowColList.Add("15014,12,4");
			rptws.elementRowColList.Add("15015,13,3");
			rptws.elementRowColList.Add("15016,13,4");
			rptws.elementRowColList.Add("15017,14,3");
			rptws.elementRowColList.Add("15018,14,4");
			rptws.elementRowColList.Add("15019,15,3");
			rptws.elementRowColList.Add("15020,15,4");
			rptws.elementRowColList.Add("15021,16,3");
			rptws.elementRowColList.Add("15022,16,4");
			rptws.elementRowColList.Add("15023,17,3");
			rptws.elementRowColList.Add("15024,17,4");
			rptws.elementRowColList.Add("15025,18,3");
			rptws.elementRowColList.Add("15026,18,4");
			rptws.elementRowColList.Add("15027,19,4");
			rptws.elementRowColList.Add("15006,20,3");
			rptws.elementRowColList.Add("15002,20,4");
						
			rptws.SetReport();
			
			rptws.counter = 0;
			
			xlApp = new SAExcelApplication();
			xlApp.Open(getTemplateFile(rptws.templateName), false);
			
			GenerateStyleList(xlApp);

			if (rptws.reportLocation == "X")
			{
				rptws.selectedType = SELECTED_TYPE_ALL;
			}
			else if (rptws.reportLocation == "0")
			{
				rptws.selectedType = SELECTED_TYPE_US;
			}			
			else if (Convert.ToInt32(rptws.reportLocation) < 0) 
			{
				rptws.selectedType = SELECTED_TYPE_REGION;				
			}
			else if (Convert.ToInt32(rptws.reportLocation) > 0) 
			{
				rptws.selectedType = SELECTED_TYPE_STATE;
			}
			#endregion
			GenerateWorksheet(rptws);
			return xlApp;
		}


		#region functions to get and present data in worksheet 
		private void GenerateWorksheet(ReportWorksheet rptws)
		{
			if (rptws.selectedType == SELECTED_TYPE_ALL)
			{
				/******************************************
				 * ALL - include States, Regions, and US
				 *****************************************/
							
				// Loop through each region and individual states within region
				for (int regionIndex = -8; regionIndex <= -2; regionIndex++)
				{					
					rptws.regionId = regionIndex;
					//rptws.sqlLocation = rptws.regionId.ToString();
					rptws.stateDS = getReportDataSet(rptws.GetStateSql());
					rptws.regionName = rptws.stateDS.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
					rptws.regionLabel = "Region: " + rptws.regionName;
					rptws.regionShortName = rptws.stateDS.Tables[0].Rows[0][2].ToString();
					
					rptws.sqlType = SELECTED_TYPE_STATE;
					rptws.sqlString = rptws.GenerateReportSql().ToString();
					rptws.stateId = 0;					
					GenerateStateWorksheet(rptws);
					
					rptws.sqlType = SELECTED_TYPE_REGION;
					rptws.sqlString = rptws.GenerateReportSql().ToString();
					GenerateRegionTotals(rptws);
				}
				rptws.regionId = 0;
				rptws.sqlString = rptws.GenerateReportSql().ToString();
				GenerateUSTotals(rptws);
			}
			else if (rptws.selectedType == SELECTED_TYPE_US)
			{
				/**********
				 * US
				 *********/
				rptws.sqlType = SELECTED_TYPE_REGION;
				rptws.regionId = 0;
				rptws.sqlString = rptws.GenerateReportSql().ToString();
				GenerateUSTotals(rptws);
			}			
			else if (rptws.selectedType == SELECTED_TYPE_REGION) 
			{
				/**********
				 * Region
				 *********/					
				rptws.regionId = Convert.ToInt32(rptws.reportLocation);
				//rptws.sqlLocation = rptws.reportLocation;
				rptws.stateDS = getReportDataSet(rptws.GetStateSql());
				rptws.regionName = rptws.stateDS.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
				rptws.regionLabel = "Region: " + rptws.regionName;
				rptws.regionShortName = rptws.stateDS.Tables[0].Rows[0][2].ToString();
				
				rptws.sqlType = SELECTED_TYPE_STATE;
				rptws.sqlString = rptws.GenerateReportSql().ToString();
				rptws.stateId = 0;
				GenerateStateWorksheet(rptws);

				rptws.sqlType = SELECTED_TYPE_REGION;
				rptws.sqlString = rptws.GenerateReportSql().ToString();
				GenerateRegionTotals(rptws);

				rptws.regionId = 0;
				rptws.sqlString = rptws.GenerateReportSql().ToString();
				GenerateUSTotals(rptws);
				
			}
			else if (rptws.selectedType == SELECTED_TYPE_STATE) 
			{
				/**********
				 * State
				 *********/
				
				//rptws.sqlLocation = rptws.reportLocation;
				rptws.stateId = Convert.ToInt32(rptws.reportLocation);				
				rptws.stateDS = getReportDataSet(rptws.GetStateSqlforStateOnly());				
				rptws.regionId = Convert.ToInt32(rptws.stateDS.Tables[0].Rows[0][0].ToString());
				rptws.regionName = rptws.stateDS.Tables[0].Rows[0][1].ToString().Replace(" Region", "");
				rptws.regionLabel = "Region: " + rptws.regionName;
				rptws.regionShortName = rptws.stateDS.Tables[0].Rows[0][2].ToString();
				
				rptws.sqlType = SELECTED_TYPE_STATE;
				rptws.sqlString = rptws.GenerateReportSql().ToString();
				GenerateStateWorksheet(rptws);
				
				rptws.sqlType = SELECTED_TYPE_REGION;
				rptws.stateId = 0;
				rptws.sqlString = rptws.GenerateReportSql().ToString();
				GenerateRegionTotals(rptws);

				rptws.stateId = 0;
				rptws.regionId = 0;
				rptws.sqlString = rptws.GenerateReportSql().ToString();
				GenerateUSTotals(rptws);
			}

			GenerateSquentialWSName();
			
			if (worksheetNameArray.Count == 0)
			{
				GenerateWorksheetWithNoData(rptws);				
			}
			else
			{
				GenerateWorksheetNameAndStyle();
			}
		}

		
		private DataSet GetReportData(ReportWorksheet rptws)
		{
			string sqlString = rptws.sqlString;
			DataSet ds = getReportDataSet(rptws.sqlString);
			return ds;
		}

		private bool PresentStateData(ReportWorksheet rptws, DataView dv)
		{
			bool newPage = false;
			string stateAgencyName;
			
			SAWorksheet sheet;
			string agencyID = rptws.combinedAgencyID.ToString();
			if (!worksheetNameArray.Contains(rptws.worksheetName))
			{			
				worksheetNameArray.Add(rptws.worksheetName);
				sheet = CreateOneGenericSheet(rptws);
				rptws.counter = 0;
				newPage = true;
			}
			else 
			{				
				sheet = xlApp.Worksheets[xlApp.Worksheets.Count];
			}			
				
			dv.RowFilter = "AgencyId = '" + agencyID.Substring(2,agencyID.Length - 2) + "'";
			if (dv.Count>0)
			{
				rptws.stateName = "State: " + dv[0]["StateName"].ToString();
				stateAgencyName = dv[0]["AgencyName"].ToString();

				if (stateAgencyName != "State Total Agency: ")
				{
					rptws.agencyName = "Agency: " + dv[0]["AgencyID"].ToString() + " " + dv[0]["AgencyName"].ToString();
					rptws.stateTotal = "TOTAL";
				}
				else
				{
					rptws.agencyName = "State Total Agency: " + rptws.counter;
					rptws.stateTotal = "STATE TOTAL";
				}
			
				rptws.cellRangeFirstRow = 5;
				rptws.cellRangeFirstCol = 1;
				rptws.cellRangeRowNum = 16;
				rptws.cellRangeColNum = 6;
				// Copy Agency Block
				CopyWSRange(sheet, rptws, StyleList);
			
				// Report Body
				FillData(sheet, rptws, dv);	
						
				// Report Header			
				FillReportHeader(sheet, rptws);
			
				sheet.PageSetup.SetPrintTitleRows(1,3);
				int firstRowOffsetted = rptws.cellRangeFirstRow +(rptws.cellRangeRowNum+2)*(rptws.counter+1)-2;
				sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1, 1, firstRowOffsetted, 6);
			}
			return newPage;
		}		

		private bool PresentData(ReportWorksheet rptws, DataView dv)
		{
			SAWorksheet sheet;						
			worksheetNameArray.Add(rptws.worksheetName);
			sheet = CreateOneGenericSheet(rptws);

			// Report Header			
			FillReportHeader(sheet, rptws);

			// Report Body
			foreach (DataRowView row in dv)
			{					
				if (row["MappingRow"]!=DBNull.Value && row["MappingCol"]!=DBNull.Value)
				{
					//string x= row["ReportData"].ToString();
					//string y = row["MappingRow"].ToString();
					//string z = row["MappingCol"].ToString();
					sheet.Cells[Convert.ToInt32(row["MappingRow"]),Convert.ToInt32(row["MappingCol"])].Value = row["ReportData"];
				}				
			}
			return true;
		}		
		
		private void FillReportHeader(SAWorksheet sheet, ReportWorksheet rptws)
		{
			sheet.Cells[2,1].Value = rptws.regionLabel;
			sheet.Cells[3,1].Value = rptws.stateName;
			sheet.Cells[3,2].Value = rptws.fyHeader;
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
            for (int row = 11; row <= 24; row++)
                for (int col = 1; col <= 11; col++)
                {
                    sheet.Cells[row, col].ClearContents();
                }
            for (int col = 3; col <= 11; col++)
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
			//if (worksheetNameArray.Count > 1 ) 
			//	xlApp.Worksheets[worksheetNameArray.Count-1].Copy(); 
			if (worksheetNameArray.Count > 1 )
                xlApp.Worksheets[1].Copy(); 
			
			SAWorksheet sheet = xlApp.Worksheets[worksheetNameArray.Count]; 
			sheet.ShowGridlines = 0;
			/* * Re-initialize new worksheet */			
			CleanWSCell(sheet,2,1);
			CleanWSCell(sheet,3,1);
			CleanWSCell(sheet,4,1);
			CleanWSCell(sheet,4,2);
			CleanWSCell(sheet,5,2);
			//CleanWSCell(sheet,8,3);
			CleanWSCell(sheet,8,1);
			rptws.cellRangeFirstRow = 9;
			rptws.cellRangeFirstCol = 3;
            //rptws.cellRangeRowNum = 10;
            rptws.cellRangeRowNum = 12;
            rptws.cellRangeColNum = 2;
			CleanWSRange(sheet,rptws.cellRangeFirstRow,rptws.cellRangeFirstCol,rptws.cellRangeRowNum,rptws.cellRangeColNum);
            sheet.DeleteRows(21, 400);  //CR 2599
            //rptws.cellRangeFirstRow = 21;
            //rptws.cellRangeFirstCol = 1;
            //rptws.cellRangeRowNum = 1000;
            //rptws.cellRangeColNum = 6;
            //CleanWSRangeWithStyle(sheet,rptws.cellRangeFirstRow,rptws.cellRangeFirstCol,rptws.cellRangeRowNum,rptws.cellRangeColNum);
			
			/*
			 * rptws.cellRangeFirstRow = 7;
			rptws.cellRangeFirstCol = 1;
			rptws.cellRangeRowNum = 9;
			rptws.cellRangeColNum = 8;
			CopyWSRange(sheet,rptws.cellRangeFirstRow,rptws.cellRangeFirstCol,rptws.cellRangeRowNum,rptws.cellRangeColNum);
			*/
			return sheet; 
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

            for (int i = 0; i < rowNum; i++)
            {
                for (int j = 0; j < colNum; j++)
                {
                    //cleanRangeArray[i,j]="";
                    sheet.Cells[firstRow + i, firstCol + j].ClearContents();

                }
            }
			SARange range = sheet.Cells.get_Range(firstRow, firstCol, rowNum, colNum);
			range.Value = cleanRangeArray;		
			
		}
		private void CleanWSRangeWithStyle(SAWorksheet sheet,int firstRow, int firstCol, int rowNum, int colNum)
		{
			object[,] cleanRangeArray = new object[rowNum,colNum];
			
			for(int i = 0; i < rowNum; i++)
			{
				for(int j = 0;j < colNum; j++)
				{
                    cleanRangeArray[i, j] = "";
                    sheet.Cells[firstRow + i, firstCol + j].ClearContents();
					
					sheet.Cells[firstRow+i, firstCol+j].Format.set_BorderLineStyle(SACellBorderIndex.sabpAll, SABorderLineStyle.sadgNone);
				}
			}
			SARange range = sheet.Cells.get_Range(firstRow, firstCol, rowNum, colNum);
			range.Value = cleanRangeArray;		
			
		}

		public ArrayList GenerateStyleList(SAExcelApplication xlApp)
		{
			
			// (SAStyle)stList[0] Center Text, Bottom Line, Font Size 8, Wrap Text
			SAStyle rangeStyle1 = xlApp.CreateStyle();
			rangeStyle1.WrapText = 1;
			rangeStyle1.Font.Size = 8;
			rangeStyle1.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
			rangeStyle1.set_BorderColor(SACellBorderIndex.sabpBottom, System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Silver));
			rangeStyle1.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThick);
			// (SAStyle)stList[1] Center Text, Font Size 8, Wrap Text
			SAStyle rangeStyle2 = xlApp.CreateStyle();
			rangeStyle2.WrapText = 1;
			rangeStyle2.Font.Size = 8;
			rangeStyle2.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
			// (SAStyle)stList[2] Left Text, Font Size 8, Wrap Text, Bottom Line
			SAStyle rangeStyle3 = xlApp.CreateStyle();
			rangeStyle3.WrapText = 1;
			rangeStyle3.Font.Size = 8;
			rangeStyle3.set_BorderColor(SACellBorderIndex.sabpBottom, System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Silver));
			rangeStyle3.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThick);
			// (SAStyle)stList[3] Center Text, Font Size 8, Wrap Text, Bottom Line, Left Line
			SAStyle rangeStyle4 = xlApp.CreateStyle();
			rangeStyle4.WrapText = 1;
			rangeStyle4.Font.Size = 8;
			rangeStyle4.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
			rangeStyle4.VerticalAlignment = SACellVerticalAlignment.savaCenter;
			rangeStyle4.set_BorderColor(SACellBorderIndex.sabpBottom, System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Silver));
			rangeStyle4.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThick);
			rangeStyle4.set_BorderColor(SACellBorderIndex.sabpLeft, System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Silver));
			rangeStyle4.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThick);
			
			// (SAStyle)stList[4] Left Text, Font Size 8, Wrap Text, Top Line
			SAStyle rangeStyle5 = xlApp.CreateStyle();
			rangeStyle5.WrapText = 1;
			rangeStyle5.Font.Size = 8;
			rangeStyle5.set_BorderColor(SACellBorderIndex.sabpTop, System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Silver));
			rangeStyle5.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThick);
			
			// (SAStyle)stList[5] Left Text, Font Size 8, Wrap Text, Bottom Line
			SAStyle rangeStyle6 = xlApp.CreateStyle();
			rangeStyle6.WrapText = 1;
			rangeStyle6.Font.Size = 8;
			rangeStyle6.set_BorderColor(SACellBorderIndex.sabpBottom, System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Silver));
			rangeStyle6.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThick);
			
			// (SAStyle)stList[6] Left Text, Font Size 8, Wrap Text
			SAStyle rangeStyle7 = xlApp.CreateStyle();
			rangeStyle7.WrapText = 1;
			rangeStyle7.Font.Size = 8;

			// (SAStyle)stList[7] Right Text, Font Size 8, Wrap Text, Top Line
			SAStyle rangeStyle8 = xlApp.CreateStyle();
			rangeStyle8.WrapText = 1;
			rangeStyle8.Font.Size = 8;
			rangeStyle8.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			rangeStyle8.set_BorderColor(SACellBorderIndex.sabpTop, System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Silver));
			rangeStyle8.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThick);
			rangeStyle8.Number = 3;

			// (SAStyle)stList[8] Right Text, Font Size 8, Wrap Text, Bottom Line
			SAStyle rangeStyle9 = xlApp.CreateStyle();
			rangeStyle9.WrapText = 1;
			rangeStyle9.Font.Size = 8;
			rangeStyle9.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			rangeStyle9.set_BorderColor(SACellBorderIndex.sabpBottom, System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Silver));
			rangeStyle9.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThick);
			rangeStyle9.Number = 3;

			// (SAStyle)stList[9] Right Text, Font Size 8, Wrap Text
			SAStyle rangeStyle10 = xlApp.CreateStyle();
			rangeStyle10.WrapText = 1;
			rangeStyle10.Font.Size = 8;
			rangeStyle10.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			rangeStyle10.Number = 3;

			// (SAStyle)stList[10] Right Text, Font Size 8, Wrap Text, Top Line, Right Line, Percentage
			SAStyle rangeStyle11 = xlApp.CreateStyle();
			rangeStyle11.WrapText = 1;
			rangeStyle11.Font.Size = 8;
			rangeStyle11.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			rangeStyle11.set_BorderColor(SACellBorderIndex.sabpTop, System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Silver));
			rangeStyle11.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThick);
			rangeStyle11.set_BorderColor(SACellBorderIndex.sabpRight, System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Silver));
			rangeStyle11.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThick);
			rangeStyle11.Number = 9;

			// (SAStyle)stList[11] Right Text, Font Size 8, Wrap Text, Bottom Line, Right Line, Percentage
			SAStyle rangeStyle12 = xlApp.CreateStyle();
			rangeStyle12.WrapText = 1;
			rangeStyle12.Font.Size = 8;
			rangeStyle12.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			rangeStyle12.set_BorderColor(SACellBorderIndex.sabpBottom, System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Silver));
			rangeStyle12.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThick);
			rangeStyle12.set_BorderColor(SACellBorderIndex.sabpRight, System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Silver));
			rangeStyle12.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThick);
			rangeStyle12.Number = 9;

			// (SAStyle)stList[12] Right Text, Font Size 8, Wrap Text, Right Line, percentage
			SAStyle rangeStyle13 = xlApp.CreateStyle();
			rangeStyle13.WrapText = 1;
			rangeStyle13.Font.Size = 8;
			rangeStyle13.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			rangeStyle13.set_BorderColor(SACellBorderIndex.sabpRight, System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Silver));
			rangeStyle13.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThick);
			rangeStyle13.Number = 9;


			// (SAStyle)stList[13] Center Text, Font Size 8, Wrap Text, Top Line
			SAStyle rangeStyle14 = xlApp.CreateStyle();
			rangeStyle14.WrapText = 1;
			rangeStyle14.Font.Size = 8;
			rangeStyle14.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
			rangeStyle14.set_BorderColor(SACellBorderIndex.sabpTop, System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Silver));
			rangeStyle14.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThick);
			
			// (SAStyle)stList[14] Right Text, Font Size 8, Wrap Text, Top Line
			SAStyle rangeStyle15 = xlApp.CreateStyle();
			rangeStyle15.WrapText = 1;
			rangeStyle15.Font.Size = 8;
			rangeStyle15.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			rangeStyle15.set_BorderColor(SACellBorderIndex.sabpTop, System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Silver));
			rangeStyle15.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThick);
			rangeStyle15.Number = 3;

			// (SAStyle)stList[15] Right Text, Font Size 8, Wrap Text, Top Line, Percentage
			SAStyle rangeStyle16 = xlApp.CreateStyle();
			rangeStyle16.WrapText = 1;
			rangeStyle16.Font.Size = 8;
			rangeStyle16.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			rangeStyle16.set_BorderColor(SACellBorderIndex.sabpTop, System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Silver));
			rangeStyle16.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThick);
			rangeStyle16.Number = 9;

			// (SAStyle)stList[16] Right Text, Font Size 8, Wrap Text, Bottom Line, Percentage
			SAStyle rangeStyle17 = xlApp.CreateStyle();
			rangeStyle17.WrapText = 1;
			rangeStyle17.Font.Size = 8;
			rangeStyle17.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			rangeStyle17.set_BorderColor(SACellBorderIndex.sabpBottom, System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Silver));
			rangeStyle17.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThick);
			rangeStyle17.Number = 9;

			// (SAStyle)stList[17] Right Text, Font Size 8, Wrap Text, Percentage
			SAStyle rangeStyle18 = xlApp.CreateStyle();
			rangeStyle18.WrapText = 1;
			rangeStyle18.Font.Size = 8;
			rangeStyle18.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			rangeStyle18.Number = 9;

			StyleList.Add(rangeStyle1);
			StyleList.Add(rangeStyle2);
			StyleList.Add(rangeStyle3);
			StyleList.Add(rangeStyle4);
			StyleList.Add(rangeStyle5);
			StyleList.Add(rangeStyle6);
			StyleList.Add(rangeStyle7);
			StyleList.Add(rangeStyle8);
			StyleList.Add(rangeStyle9);
			StyleList.Add(rangeStyle10);
			StyleList.Add(rangeStyle11);
			StyleList.Add(rangeStyle12);
			StyleList.Add(rangeStyle13);
			StyleList.Add(rangeStyle14);
			StyleList.Add(rangeStyle15);
			StyleList.Add(rangeStyle16);
			StyleList.Add(rangeStyle17);
			StyleList.Add(rangeStyle18);
			return StyleList;
		}
		
		private void CopyWSRange(SAWorksheet sheet, ReportWorksheet rptws, ArrayList stList)
		{
			string numerator, denominator;//, fromCell, toCell;
			
			int firstRow = rptws.cellRangeFirstRow;
			int firstCol = rptws.cellRangeFirstCol;
			int rowNum = rptws.cellRangeRowNum;
			int colNum = rptws.cellRangeColNum;
			int templateCounter = rptws.counter;
			
			int firstRowOffsetted = firstRow+(rowNum+2)*templateCounter;

			SARange rangeOriginal = sheet.Cells.get_Range(firstRow, firstCol, rowNum, colNum);
			SARange rangeDestination = sheet.Cells.get_Range(firstRowOffsetted, firstCol, rowNum, colNum);
			rangeDestination.Value = rangeOriginal.Value;

            if (!sheet.Cells[firstRowOffsetted, firstCol + 2].theCell.IsMerged)
            {
                sheet.Cells.get_Range(firstRowOffsetted, firstCol + 2, 1, 2).MergeCells();
                sheet.Cells.get_Range(firstRowOffsetted, firstCol + 4, 1, 2).MergeCells();

                sheet.Cells.get_Range(firstRowOffsetted + 1, firstCol + 2, 3, 1).MergeCells();
                sheet.Cells.get_Range(firstRowOffsetted + 1, firstCol + 3, 3, 1).MergeCells();
                sheet.Cells.get_Range(firstRowOffsetted + 1, firstCol + 4, 3, 1).MergeCells();
                sheet.Cells.get_Range(firstRowOffsetted + 1, firstCol + 5, 3, 1).MergeCells();
                sheet.Cells.get_Range(firstRowOffsetted + 3, firstCol, 1, 2).MergeCells();
                sheet.Cells.get_Range(firstRowOffsetted + 4, firstCol, 5, 1).MergeCells();
                sheet.Cells.get_Range(firstRowOffsetted + 9, firstCol, 5, 1).MergeCells();
            }
			sheet.Cells.get_Range(firstRowOffsetted + 14, firstCol, 1, 1).RowHeight = 25;

			sheet.Cells.get_Range(firstRowOffsetted, firstCol+2, 1, 4).Style = (SAStyle)stList[1];	
			sheet.Cells.get_Range(firstRowOffsetted + 1, firstCol+2, 3, 4).Style = (SAStyle)stList[0];	
			sheet.Cells.get_Range(firstRowOffsetted + 3, firstCol, 1, 2).Style = (SAStyle)stList[2];	
			sheet.Cells.get_Range(firstRowOffsetted + 4, firstCol, 5, 1).Style = (SAStyle)stList[3];	
			sheet.Cells.get_Range(firstRowOffsetted + 9, firstCol, 5, 1).Style = (SAStyle)stList[3];	
			
			sheet.Cells.get_Range(firstRowOffsetted + 14, firstCol, 1, 1).Style = (SAStyle)stList[3];
			
			sheet.Cells.get_Range(firstRowOffsetted + 4, firstCol+1, 1, 1).Style = (SAStyle)stList[4];	
			sheet.Cells.get_Range(firstRowOffsetted + 8, firstCol+1, 1, 1).Style = (SAStyle)stList[5];
			sheet.Cells.get_Range(firstRowOffsetted + 5, firstCol+1, 3, 1).Style = (SAStyle)stList[6];

			sheet.Cells.get_Range(firstRowOffsetted + 9, firstCol+1, 1, 1).Style = (SAStyle)stList[4];	
			sheet.Cells.get_Range(firstRowOffsetted + 13, firstCol+1, 2, 1).Style = (SAStyle)stList[5];
			sheet.Cells.get_Range(firstRowOffsetted + 10, firstCol+1, 3, 1).Style = (SAStyle)stList[6];


			sheet.Cells.get_Range(firstRowOffsetted + 4, firstCol+2, 1, 2).Style = (SAStyle)stList[7];	
			sheet.Cells.get_Range(firstRowOffsetted + 8, firstCol+2, 1, 2).Style = (SAStyle)stList[8];
			sheet.Cells.get_Range(firstRowOffsetted + 5, firstCol+2, 3, 2).Style = (SAStyle)stList[9];

			sheet.Cells.get_Range(firstRowOffsetted + 9, firstCol+2, 1, 2).Style = (SAStyle)stList[7];	
			sheet.Cells.get_Range(firstRowOffsetted + 13, firstCol+2, 2, 2).Style = (SAStyle)stList[8];
			sheet.Cells.get_Range(firstRowOffsetted + 10, firstCol+2, 3, 2).Style = (SAStyle)stList[9];

			sheet.Cells.get_Range(firstRowOffsetted + 4, firstCol+5, 1, 1).Style = (SAStyle)stList[10];	
			sheet.Cells.get_Range(firstRowOffsetted + 8, firstCol+5, 1, 1).Style = (SAStyle)stList[11];
			sheet.Cells.get_Range(firstRowOffsetted + 5, firstCol+5, 3, 1).Style = (SAStyle)stList[12];

			sheet.Cells.get_Range(firstRowOffsetted + 9, firstCol+5, 1, 1).Style = (SAStyle)stList[10];	
			sheet.Cells.get_Range(firstRowOffsetted + 13, firstCol+5, 2, 1).Style = (SAStyle)stList[11];
			sheet.Cells.get_Range(firstRowOffsetted + 10, firstCol+5, 3, 1).Style = (SAStyle)stList[12];

			sheet.Cells.get_Range(firstRowOffsetted + 4, firstCol+4, 1, 1).Style = (SAStyle)stList[15];	
			sheet.Cells.get_Range(firstRowOffsetted + 8, firstCol+4, 1, 1).Style = (SAStyle)stList[16];
			sheet.Cells.get_Range(firstRowOffsetted + 5, firstCol+4, 3, 1).Style = (SAStyle)stList[17];

			sheet.Cells.get_Range(firstRowOffsetted + 9, firstCol+4, 1, 1).Style = (SAStyle)stList[15];	
			sheet.Cells.get_Range(firstRowOffsetted + 13, firstCol+4, 2, 1).Style = (SAStyle)stList[16];
			sheet.Cells.get_Range(firstRowOffsetted + 10, firstCol+4, 3, 1).Style = (SAStyle)stList[17];
			
			sheet.Cells.get_Range(firstRowOffsetted + 15, firstCol+1, 1, 1).Style = (SAStyle)stList[13];
			sheet.Cells.get_Range(firstRowOffsetted + 15, firstCol+2, 1, 4).Style = (SAStyle)stList[14];
			sheet.Cells.get_Range(firstRowOffsetted + 15, firstCol+4, 1, 2).Style = (SAStyle)stList[15];	
						
			// copy formula for total
			//fromCell = Convert.ToString(firstRowOffsetted + 4);
			//toCell = Convert.ToString(firstRowOffsetted + 14); 
			//sheet.Cells[firstRowOffsetted + 15,firstCol+2].Formula = "=SUM(C" + fromCell + ":C" + toCell + ")";
			//sheet.Cells[firstRowOffsetted + 15,firstCol+3].Formula = "=SUM(D" + fromCell + ":D" + toCell + ")";
			
			
			// copy formula for percentage at column E
            for (int i = 0; i < 12; i++)
            {
                numerator = Convert.ToString(firstRowOffsetted + 4 + i);
                denominator = Convert.ToString(firstRowOffsetted + 15);
                if (i!=10)
                {
                    sheet.Cells[firstRowOffsetted + 4 + i,firstCol+4].Formula = "=IF(C" + denominator + "=0, 0, IF(ISNUMBER(C" + numerator+ "), C" + numerator+ "/C" + denominator + ", C"+numerator+"))";
                }	
            }

           //  copy formula for percentage at column F
            for (int i = 0; i < 12; i++)
            {
                numerator = Convert.ToString(firstRowOffsetted + 4 + i);
                denominator = Convert.ToString(firstRowOffsetted + 15);
                sheet.Cells[firstRowOffsetted + 4 + i,firstCol+5].Formula = "=IF(D" + denominator + "=0, 0, IF(ISNUMBER(D" + numerator+ "), D" + numerator+ "/D" + denominator + ", D" + numerator+"))";
            }			
			CleanWSRange(sheet,firstRowOffsetted+4,firstCol+2, 10, 2);
			
		}

		private void FillData(SAWorksheet sheet, ReportWorksheet rptws, DataView dv)
		{					
			sheet.Cells[rptws.cellRangeFirstRow+(rptws.cellRangeRowNum+2)*rptws.counter+3,1].Value = rptws.agencyName;
			sheet.Cells[rptws.cellRangeFirstRow+(rptws.cellRangeRowNum+2)*rptws.counter+15,2].Value = rptws.stateTotal;
			
			foreach (DataRowView row in dv)
			{					
				if (row["MappingRow"]!=DBNull.Value && row["MappingCol"]!=DBNull.Value)
				{
					string x= row["ReportData"].ToString();
					string y = row["MappingRow"].ToString();
					string z = row["MappingCol"].ToString();
					
					sheet.Cells[Convert.ToInt32(row["MappingRow"])+(rptws.cellRangeRowNum+2)*rptws.counter,Convert.ToInt32(row["MappingCol"])].Value = row["ReportData"];
				}				
			}
		}

		private void GenerateWorksheetStyle(SAWorksheet sheet)
		{
			sheet.PageSetup.HeaderMargin = 0.25;
			sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only.  Not Authorized For Release.";
			sheet.PageSetup.LeftFooter = FOOTER_LEFT;
			sheet.PageSetup.CenterFooter = FOOTER_CENTER;
		}

		#endregion

		#region functions to generate State, Region and National level worksheets
		private void GenerateStateWorksheet(ReportWorksheet rptws)
		{
			DataSet ds;
			DataView dv;
			
			ds = GetReportData(rptws);

			
			CategorizeAgencyId(ds);

			// Inner join the mappingid ds with the above ds with data to associate data with column and row
						
			DataTable MappedDT = rptws.InnerJoinDataTable(ds.Tables[0], rptws.mappingDT,"MappingID","MappingID");
						

			for (int i = 0; i < SAArray.Count; i++)
			{
				rptws.worksheetName = GetStateAbbr(rptws.stateDS, SAArray[i].ToString().Substring(0,2));
								
				dv = MappedDT.DefaultView;				
				
				rptws.combinedAgencyID = SAArray[i].ToString();
				
				if (PresentStateData(rptws, dv))
				{
					rptws.counter = 0;
				}
				
				rptws.counter = rptws.counter + 1;
				
			}
			
		}

		private void GenerateRegionTotals(ReportWorksheet rptws)
		{			
			DataSet	ds = GetReportData(rptws);
			DataTable MappedDT = rptws.InnerJoinDataTable(ds.Tables[0], rptws.mappingDT,"MappingID","MappingID");
			DataView dv = MappedDT.DefaultView;
			rptws.regionLabel = "Region: " + rptws.regionName ;
			rptws.worksheetName = rptws.regionShortName + " Total";
			PresentData(rptws, dv);

		}				
		private void GenerateUSTotals(ReportWorksheet rptws)
		{
			//rptws.sqlLocation = "ALL";
			DataSet ds = GetReportData(rptws);
			DataTable MappedDT = rptws.InnerJoinDataTable(ds.Tables[0], rptws.mappingDT, "MappingID","MappingID");
			DataView dv = MappedDT.DefaultView;
			rptws.regionLabel = "National Total" ;
			rptws.worksheetName = "U.S. Total";
			PresentData(rptws, dv);			
		}
		#endregion

		#region Utility Functions
		private DataSet getReportDataSet(string SQL)
		{
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, SQL);
		}
		private string getTemplateFile(string fileName)
		{
			return HttpContext.Current.Request.MapPath(".") + "/template/" + fileName;
		}
		
		private void CategorizeAgencyId (DataSet ds)
		{
			DataTable dt = ds.Tables[0];
			string agencyId;
			string stateId;
			string combinedAgencyId;
            
			SAArray.Clear();			

			for (int i = 0; i < dt.Rows.Count; i++)
			{
				agencyId = dt.Rows[i][0].ToString().Trim();
				stateId = dt.Rows[i][0].ToString().Substring(0,2).Trim();
				combinedAgencyId = stateId + agencyId;
				if (!SAArray.Contains(combinedAgencyId))
					SAArray.Add(combinedAgencyId);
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
			public int regionId, stateId, counter, reportYear, sqlType, selectedType;
			public int cellRangeFirstRow, cellRangeFirstCol, cellRangeRowNum, cellRangeColNum;
			public string regionName, regionLabel, regionShortName, worksheetName;
			public string templateName, reportName, reportDate, reportTime, reportLocation, fyHeader;
			public string mappingTime, cyMonthStart, cyMonthEnd, formID, programID, elementID, databaseName;
			public string sqlString, timeStr, stateName, agencyName, combinedAgencyID, stateTotal;
			public DataTable mappingDT;
			public DataSet stateDS;
			public ArrayList elementRowColList;
			#endregion

			#region functions to set report variables
			public void SetReport()
			{
				SetReportCYTime(reportName);
				reportDate = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				reportTime = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");
				fyHeader = "July " + reportYear.ToString();
				mappingTime = reportYear.ToString()+ "07";
				// Generate Mapping DataSet with Column and Row associated with combination of time and element id
				mappingDT = new DataTable();
				mappingDT = GenerateMappingDataTable(PopulateMappingIDArray(mappingTime, elementRowColList));
																		
			}

			public void SetReportCYTime(string reportName)
			{	
				int timeStrYear = Convert.ToInt32(timeStr.Substring(0,4));
				//int monthCount;
				if (timeStr.Length == 4)
				{
					Lookup lookup = new Lookup();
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
			public string GetStateSql()
			{
				return "SELECT R.RegionId, R.Name, R.Shortname, S.StateId, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND R.RegionId = " + regionId;
			}
					
			public string GetStateSqlforStateOnly()
			{
				return "SELECT R.RegionId, R.Name, R.Shortname, S.StateID, S.Shortname FROM TRegion R INNER JOIN TState S ON R.RegionId = S.RegionId AND S.StateId = " +  stateId;
			}

			public StringBuilder GetStateDataSql()
			{
				StringBuilder stateDataSql = new StringBuilder(@"select M.agencyid, cellvalue as ReportData, 
								(Cast(CYMonth as varchar) + Cast(ElementID as varchar)) as MappingID, 
								S.Name as StateName, A.Name as AgencyName from " + databaseName +   
								@" M 
								inner join TAgency A 
								on A.AgencyID = M.AgencyID 
								inner join TState S 
								on A.StateID = S.StateID 
								where elementid in (" + elementID + @")  
								and cymonth between " + cyMonthStart + @" and " + cyMonthEnd + @" 
								AND M.AgencyId IN 
								(SELECT APFW.AgencyId 
								FROM TAgency_Program_FormWhen APFW 
								INNER JOIN TAgency A 
								ON APFW.AgencyId = A.AgencyId 
								AND APFW.FormId = '" + formID + @"' 
								AND APFW.ProgramId = '" + programID + @"' 
								INNER JOIN TState S 
								ON A.StateId = S.StateId 
								AND (nullif(" + stateId.ToString() + @",0) is null or S.StateId = " + stateId.ToString() + @") 
								AND (nullif(" + regionId.ToString() + @",0) is null or S.RegionId = " + regionId.ToString() + @") 
								AND (APFW.CYMonthStart <= " + cyMonthEnd + @" 
								AND APFW.CYMonthEnd >= " + cyMonthStart + @"
								 ) 
								) 
								UNION 
								select Left(M.agencyid,2)+'99999' as agencyid, sum(cellvalue) as ReportData, 
								(Cast(CYMonth as varchar) + Cast(ElementID as varchar)) as MappingID, 
								S.Name as StateName, 'State Total Agency: ' as AgencyName from " + databaseName +   
								@" M 
								inner join TAgency A 
								on A.AgencyID = M.AgencyID 
								inner join TState S 
								on A.StateID = S.StateID 
								where elementid in (" + elementID + @")  
								and cymonth between " + cyMonthStart + @" and " + cyMonthEnd + @"  
								AND M.AgencyId IN 
								(SELECT APFW.AgencyId 
								FROM TAgency_Program_FormWhen APFW 
								INNER JOIN TAgency A 
								ON APFW.AgencyId = A.AgencyId 
								AND APFW.FormId = '" + formID + @"' 
								AND APFW.ProgramId = '" + programID + @"' 
								INNER JOIN TState S 
								ON A.StateId = S.StateId 
								AND (nullif(" + stateId.ToString() + @",0) is null or S.StateId = " + stateId.ToString() + @") 
								AND (nullif(" + regionId.ToString() + @",0) is null or S.RegionId = " + regionId.ToString() + @") 
								AND (APFW.CYMonthStart <= " + cyMonthEnd + @"  
								AND APFW.CYMonthEnd >= " + cyMonthStart + @"
								 ) 
								) 
								group by Left(M.agencyid,2)+'99999', 
								(Cast(CYMonth as varchar) + Cast(ElementID as varchar)),S.Name 
								order by M.agencyid							
								");
				/*stateDataSql.Replace("$DATABASENAME$", databaseName);
				stateDataSql.Replace("$CYMONTHSTART$", cyMonthStart);
				stateDataSql.Replace("$CYMONTHEND$", cyMonthEnd);
				stateDataSql.Replace("$ELEMENTID$", elementID);
				stateDataSql.Replace("$FORMID$", formID);
				stateDataSql.Replace("$PROGRAMID$", programID);
				stateDataSql.Replace("$STATEID$", stateId.ToString());
				stateDataSql.Replace("$REGIONID$", regionId.ToString());*/
				return stateDataSql;
			}
			
			public StringBuilder GetRegionUSADataSql()
			{
				StringBuilder regionUSASql = new StringBuilder(@"select  
								sum(cellvalue) as ReportData, 
								(Cast(CYMonth as varchar) + Cast(ElementID as varchar)) as MappingID 
								from " + databaseName +   
								@" where elementid in (" + elementID + @")   
								and cymonth between " + cyMonthStart + @" and " + cyMonthEnd + @"  
								AND AgencyId IN 
								(SELECT APFW.AgencyId 
								FROM TAgency_Program_FormWhen APFW 
								INNER JOIN TAgency A 
								ON APFW.AgencyId = A.AgencyId 
								AND APFW.FormId = '" + formID + @"' 
								AND APFW.ProgramId = '" + programID + @"' 
								INNER JOIN TState S 
								ON A.StateId = S.StateId 
								AND (nullif(" + regionId.ToString() + @",0) is null or S.RegionId = " + regionId.ToString() + @") 
								AND (APFW.CYMonthStart <= " + cyMonthEnd + @" 
								AND APFW.CYMonthEnd >= " + cyMonthStart + @") 
								) 
								group by CYMonth, ElementID");
				/*regionUSASql.Replace("$DATABASENAME$", databaseName);
				regionUSASql.Replace("$CYMONTHSTART$", cyMonthStart);
				regionUSASql.Replace("$CYMONTHEND$", cyMonthEnd);
				regionUSASql.Replace("$ELEMENTID$", elementID);
				regionUSASql.Replace("$FORMID$", formID);
				regionUSASql.Replace("$PROGRAMID$", programID);
				regionUSASql.Replace("$REGIONID$", regionId.ToString());*/
				return regionUSASql;
			}
					
			public StringBuilder GenerateReportSql()
			{
				
				StringBuilder applicationSql = new StringBuilder();
				if (sqlType == SELECTED_TYPE_STATE)
				{					
					applicationSql.Append(GetStateDataSql());					
				}
				else 
				{ 					
					applicationSql.Append(GetRegionUSADataSql());
				}
				return applicationSql;
			}

			#endregion

			#region functions to generate mapping datatable with element id associated with row and col
			private ArrayList mappingIDCellArray(string intervalTime, string elementID, int row, int col)
			{
				ArrayList mappingIDCellArray = new ArrayList();
				string mappingID = intervalTime + elementID;
				mappingIDCellArray.Add(mappingID);
				mappingIDCellArray.Add(row);
				mappingIDCellArray.Add(col);
				return mappingIDCellArray;			
			}

			private ArrayList PopulateMappingIDArray(ArrayList timeArray, string elementID, int row, int col)
			{
				ArrayList PopulateMappingIDArray = new ArrayList();

				for (int i = 0; i < timeArray.Count; i++)
				{
					PopulateMappingIDArray.Add(mappingIDCellArray(timeArray[i].ToString(),elementID,row,col+i));
				
				}
				return PopulateMappingIDArray;

			}

			private ArrayList PopulateMappingIDArray(string timeString, ArrayList ElementRowColList)
			{			
				ArrayList PMappingIDArray = new ArrayList();
				char[] splitter  = {','};
				string elementID;
				int row, col;
				for (int i = 0; i < ElementRowColList.Count; i++)
				{					
					elementID = ElementRowColList[i].ToString().Split(splitter)[0];
					row = Convert.ToInt16(ElementRowColList[i].ToString().Split(splitter)[1]);
					col = Convert.ToInt16(ElementRowColList[i].ToString().Split(splitter)[2]);
					PMappingIDArray.Add(mappingIDCellArray(timeString,elementID,row,col));
				}				
				return PMappingIDArray;
			}

			private void PopulateMappingIDArray(ArrayList thisList, ArrayList timeArray, string elementID, int firstrow, int firstcol, int rowNum, int colNum)
			{
				ArrayList PopulateMappingIDArray = new ArrayList();

				for (int i = 0; i < timeArray.Count; i++)
				{
					for (int j = 0; j < rowNum; j++)
					{					
						thisList.Add(mappingIDCellArray(timeArray[i].ToString(),elementID,firstrow+j,firstcol+i));
					}
				}
			
			}
						
			private DataTable GenerateMappingDataTable(ArrayList MappingIDArray)
			{
				DataTable mappingDT = new DataTable("MappingTable");
			
				mappingDT.Columns.Add(new DataColumn("MappingID", Type.GetType("System.String")));
				mappingDT.Columns.Add(new DataColumn("MappingCol", Type.GetType("System.Int32")));
				mappingDT.Columns.Add(new DataColumn("MappingRow", Type.GetType("System.Int32")));
				

				foreach (ArrayList innerList in MappingIDArray)
				{
						DataRow dr = mappingDT.NewRow();
					
						dr["MappingID"] = innerList[0].ToString();
						dr["MappingRow"] = Convert.ToInt32(innerList[1].ToString());
						dr["MappingCol"] = Convert.ToInt32(innerList[2].ToString());
				
						mappingDT.Rows.Add(dr);     
					     			
				}
				return mappingDT;
			}

			#endregion
		
			#region utility functions to join datatable
			//FJC = First Join Column

			//SJC = Second Join Column

			public DataTable InnerJoin (DataTable First, DataTable Second, DataColumn[] FJC, DataColumn[] SJC)
			{
				//Create Empty Table
				DataTable table = new DataTable("Join");

				// Use a DataSet to leverage DataRelation
				using(DataSet ds = new DataSet())
				{
					//Add Copy of Tables
					ds.Tables.AddRange(new DataTable[]{First.Copy(),Second.Copy()});

					//Identify Joining Columns from First
					DataColumn[] parentcolumns = new DataColumn[FJC.Length];
					for(int i = 0; i < parentcolumns.Length; i++)
					{
						parentcolumns[i] = ds.Tables[0].Columns[FJC[i].ColumnName];
					}

					//Identify Joining Columns from Second
					DataColumn[] childcolumns = new DataColumn[SJC.Length];

					for(int i = 0; i < childcolumns.Length; i++)
					{
						childcolumns[i] = ds.Tables[1].Columns[SJC[i].ColumnName];
					}

					//Create DataRelation
					DataRelation r = new DataRelation(string.Empty,parentcolumns,childcolumns,false);
					ds.Relations.Add(r);

					//Create Columns for JOIN table
					for(int i = 0; i < First.Columns.Count; i++)
					{
						table.Columns.Add(First.Columns[i].ColumnName, First.Columns[i].DataType);
					}

					for(int i = 0; i < Second.Columns.Count; i++)
					{
						//Beware Duplicates
						if(!table.Columns.Contains(Second.Columns[i].ColumnName))
							table.Columns.Add(Second.Columns[i].ColumnName, Second.Columns[i].DataType);
						else
							table.Columns.Add(Second.Columns[i].ColumnName + "_Second", Second.Columns[i].DataType);
					}
					//Loop through First table
					table.BeginLoadData();
					foreach(DataRow firstrow in ds.Tables[0].Rows)
					{
						//Get "joined" rows
						DataRow[] childrows = firstrow.GetChildRows(r);
						if(childrows != null && childrows.Length > 0)
						{
							object[] parentarray = firstrow.ItemArray; 
							foreach(DataRow secondrow in childrows)
							{
								object[] secondarray = secondrow.ItemArray;
								object[] joinarray = new object[parentarray.Length+secondarray.Length];
								Array.Copy(parentarray,0,joinarray,0,parentarray.Length);
								Array.Copy(secondarray,0,joinarray,parentarray.Length,secondarray.Length);
								table.LoadDataRow(joinarray,true);
							}
						}
					}
					table.EndLoadData();
				}
				return table;
			}
		

			public DataTable InnerJoinDataTable (DataTable First, DataTable Second, DataColumn FJC, DataColumn SJC)
			{
				return InnerJoin(First, Second, new DataColumn[]{FJC}, new DataColumn[]{SJC});
			}
			public DataTable InnerJoinDataTable (DataTable First, DataTable Second, string FJC, string SJC)
			{
				return InnerJoin(First, Second, new DataColumn[]{First.Columns[FJC]}, new DataColumn[]{Second.Columns[SJC]});
			}
			
			//left outer join

			//FJC = First Join Column 

			//SJC = Second Join Column 

			public DataTable LeftJoin (DataTable First, DataTable Second, DataColumn[] FJC, DataColumn[] SJC) 
			{ 
				//Create Empty Table 
				DataTable table = new DataTable("Join"); 

				// Use a DataSet to leverage DataRelation 
				using(DataSet ds = new DataSet()) 
				{ 
					//Add Copy of Tables 
					ds.Tables.AddRange(new DataTable[]{First.Copy(),Second.Copy()}); 

					//Identify Joining Columns from First 
					DataColumn[] parentcolumns = new DataColumn[FJC.Length]; 

					for(int i = 0; i < parentcolumns.Length; i++) 
					{ 
						parentcolumns[i] = ds.Tables[0].Columns[FJC[i].ColumnName]; 
					} 

					//Identify Joining Columns from Second 
					DataColumn[] childcolumns = new DataColumn[SJC.Length]; 

					for(int i = 0; i < childcolumns.Length; i++) 
					{ 
						childcolumns[i] = ds.Tables[1].Columns[SJC[i].ColumnName]; 
					} 

					//Create DataRelation 
					DataRelation r = new DataRelation(string.Empty,parentcolumns,childcolumns,false); 
					ds.Relations.Add(r); 

					//Create Columns for JOIN table 
					for(int i = 0; i < First.Columns.Count; i++) 
					{ 
						table.Columns.Add(First.Columns[i].ColumnName, First.Columns[i].DataType); 
					} 

					for(int i = 0; i < Second.Columns.Count; i++) 
					{ 
						//Beware Duplicates 
						if(!table.Columns.Contains(Second.Columns[i].ColumnName)) 
							table.Columns.Add(Second.Columns[i].ColumnName, Second.Columns[i].DataType); 
						else 
							table.Columns.Add(Second.Columns[i].ColumnName + "_Second", Second.Columns[i].DataType); 
					} 


					//Loop through First table 
					table.BeginLoadData(); 

					foreach(DataRow firstrow in ds.Tables[0].Rows) 
					{ 
						//Get "joined" rows 
						DataRow[] childrows = firstrow.GetChildRows(r); 
						if(childrows != null && childrows.Length > 0) 
						{ 
							object[] parentarray = firstrow.ItemArray; 
							foreach(DataRow secondrow in childrows) 
							{ 
								object[] secondarray = secondrow.ItemArray; 
								object[] joinarray = new object[parentarray.Length+secondarray.Length]; 
								Array.Copy(parentarray,0,joinarray,0,parentarray.Length); 
								Array.Copy(secondarray,0,joinarray,parentarray.Length,secondarray.Length); 
								table.LoadDataRow(joinarray,true); 
							} 
						} 
						else 
						{ 
							object[] parentarray = firstrow.ItemArray; 
							object[] joinarray = new object[parentarray.Length]; 
							Array.Copy(parentarray,0,joinarray,0,parentarray.Length); 
							table.LoadDataRow(joinarray,true); 
						} 
					} 
					table.EndLoadData(); 
				} 

				return table; 
			} 
			
			public DataTable LeftJoinDataTable (DataTable First, DataTable Second, string FJC, string SJC) 
			{ 
				return LeftJoin(First, Second, new DataColumn[]{First.Columns[FJC]}, new DataColumn[]{First.Columns[SJC]}); 
			} 
			#endregion
		}
	}
}