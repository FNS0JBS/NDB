/*
 * NDBEARSR3
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbEARSR3.cs 2     6/05/13 12:11p Jshi $
 * EARS-R3: Expenditures: Average Administrative Costs by Type of Implementing Agency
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
using System.Collections.Generic;

namespace Ndb8.Business 
{
	public class NdbEARSR3 : NdbReport 
	{		
		ArrayList agencyIDArray = new ArrayList();
		ArrayList stateArray = new ArrayList();
		Hashtable stateAgencyHT = new Hashtable();
		ArrayList worksheetNameArray = new ArrayList();			
		const int SELECTED_TYPE_ALL = 0;
		const int SELECTED_TYPE_US = 1;
		const int SELECTED_TYPE_REGION = 2;
		const int SELECTED_TYPE_STATE = 3;
		const int SELECTED_TYPE_IA = 4;
		const int PRINTAREA_FIRSTROW = 1;
		const int PRINTAREA_FIRSTCOL = 1;
		const int PRINTAREA_ROWNUM = 30;
		const int PRINTAREA_COLNUM = 8;
		

		public NdbEARSR3() 
		{
		}

		public override SAExcelApplication GenerateWorkBook() 
		{
			
			ReportWorksheet rptws = new ReportWorksheet();
			#region define variables
			rptws.timeStr = this.TimeIn.Split(new Char[]{','})[0];
			rptws.reportLocation = this.LocationIn.Split(new Char[]{','})[0];
			
			// give parameters to mapping datatable with element id associated with col, row
			rptws.elementRowColList = new ArrayList();
			rptws.elementRowColList.Add("75178,27,3,1,6");
			rptws.elementRowColList.Add("75179,28,3,1,6");
			rptws.elementRowColList.Add("75180,29,3,1,6");
			
			rptws.SetReport();		
			
			if (rptws.reportLocation == "X")
			{
				rptws.selectedType = SELECTED_TYPE_ALL;
			}
			else if (rptws.reportLocation == "0")
			{
				rptws.selectedType = SELECTED_TYPE_US;
			}			
			else if (Convert.ToInt64(rptws.reportLocation) < 0) 
			{
				rptws.selectedType = SELECTED_TYPE_REGION;				
			}
			else if (Convert.ToInt64(rptws.reportLocation) > 0 && Convert.ToInt64(rptws.reportLocation.Length) < 4) 
			{
				rptws.selectedType = SELECTED_TYPE_STATE;
			}
			else if (Convert.ToInt64(rptws.reportLocation) > 0 && Convert.ToInt64(rptws.reportLocation.Length) > 4) 
			{
				rptws.selectedType = SELECTED_TYPE_IA;
			}
			
			
			#endregion
			
			xlApp = new SAExcelApplication();
            xlApp.wb = xlApp.xla.Create(ExcelApplication.FileFormat.Xlsx);
            
           	xlApp.Open(getTemplateFile(rptws.templateName), false);
            
            GenerateWorksheet(rptws);
			
			return xlApp;
		}


		#region functions to get and present data in worksheet 
		private void GenerateWorksheet(ReportWorksheet rptws)
		{
			DataSet ds;
			DataView dv;
			if (rptws.selectedType == SELECTED_TYPE_ALL)
			{
				/******************************************
				 * ALL - include States, Regions, and US
				 *****************************************/								
				rptws.stateId = 0;	
				rptws.regionId = 0;							
				rptws.sqlString = rptws.GenerateReportSql().ToString();				
				GenerateALL(rptws);
			}
			else if (rptws.selectedType == SELECTED_TYPE_US)
			{
				
				/******************************************
				 * ALL - include States, Regions, and US
				 *****************************************/								
				rptws.stateId = 0;	
				rptws.regionId = 0;							
				rptws.sqlString = rptws.GenerateReportSql().ToString();				
				GenerateALL(rptws);

				//GenerateBarChart();
				
				/**********
				 * US
				 *********/
				/*
				rptws.stateId = 0;	
				rptws.regionId = 0;					
				rptws.sqlString = rptws.GenerateReportSql().ToString();
				ds = GetReportData(rptws);					
				DataTable MappedDT = rptws.InnerJoinDataTable(ds.Tables[0], rptws.mappingDT,"MappingID","MappingID");
				MappedDT.DefaultView.RowFilter = "AgencyID='00'";
				dv = MappedDT.DefaultView;				
				GenerateUS(rptws,dv);*/
			}			
			else if (rptws.selectedType == SELECTED_TYPE_REGION) 
			{
				/**********
				 * Region
				 *********/					
						
				rptws.stateId = 0;	
				rptws.regionId = 0;					
				rptws.sqlString = rptws.GenerateReportSql().ToString();
				ds = GetReportData(rptws);					
				DataTable MappedDT = rptws.LeftJoinDataTable(ds.Tables[0], rptws.mappingDT,"MappingID","MappingID");
				//int dtc = MappedDT.Rows.Count;
				
				MappedDT.DefaultView.RowFilter = "RegionID='" + rptws.reportLocation + "' and (len(AgencyID)< 4 or AgencyID is null)";
				dv = MappedDT.DefaultView;
				
				//int dvc = dv.Count;
				GenerateState(rptws,dv);
				dv.RowFilter = "RegionID='" + rptws.reportLocation + "'";	
				GenerateRegion(rptws,dv);
				//for (int i=0; i<3; i++){
				//	GenerateBarChart();
				//}
				//dv.RowFilter = "AgencyID='00'";
				//GenerateUS(rptws,dv);
			}
			else if (rptws.selectedType == SELECTED_TYPE_STATE) 
			{
				/**********
				 * State
				 *********/
				
				rptws.stateId = 0;	
				rptws.regionId = 0;					
				rptws.sqlString = rptws.GenerateReportSql().ToString();
				ds = GetReportData(rptws);					
				DataTable MappedDT = rptws.LeftJoinDataTable(ds.Tables[0], rptws.mappingDT,"MappingID","MappingID");
				MappedDT.DefaultView.RowFilter = "StateID='" + rptws.reportLocation + "' and len(AgencyID)> 4";
				dv = MappedDT.DefaultView;	
				GenerateIA(rptws,dv);
				//rptws.regionId = GenerateIA(rptws,dv);
				dv.RowFilter = "AgencyID='" + rptws.reportLocation + "'";
				GenerateState(rptws,dv);

				//GenerateBarChart();

				//GenerateRegion(rptws,dv);
				//dv.RowFilter = "AgencyID='00'";
				//GenerateUS(rptws,dv);
			}

			else if (rptws.selectedType == SELECTED_TYPE_IA) 
			{
				/**********
				 * IA
				 *********/
				
				rptws.stateId = 0;	
				rptws.regionId = 0;					
				rptws.sqlString = rptws.GenerateReportSql().ToString();
				ds = GetReportData(rptws);					
				DataTable MappedDT = rptws.InnerJoinDataTable(ds.Tables[0], rptws.mappingDT,"MappingID","MappingID");
				MappedDT.DefaultView.RowFilter = "AgencyID='" + rptws.reportLocation + "' and len(AgencyID)> 4";
				dv = MappedDT.DefaultView;	
				GenerateIA(rptws,dv);
				
			}
			
			GenerateWSName();
			//GenerateBarChart(worksheetNameArray,rptws);
			if (worksheetNameArray.Count == 0)
			{
				GenerateWorksheetWithNoData(rptws);				
			}
			else
			{
				GenerateWorksheetNameAndStyle();
			}
			
			GenerateBarChart(worksheetNameArray,rptws);
		}

		private DataSet GetReportData(ReportWorksheet rptws)
		{
			DataSet ds = getReportDataSet(rptws.sqlString);
			return ds;
		}

		private bool PresentData(ReportWorksheet rptws, DataView dv)
		{
			SAWorksheet sheet;						
			worksheetNameArray.Add(rptws.worksheetName);
			sheet = CreateOneGenericSheet(rptws);

            Anchor anch = sheet.worksheet.CreateAnchor(rptws.chartTopRow, rptws.chartLeftCol, 0, 0);
            Chart chrt = sheet.worksheet.Charts.CreateChart(ChartType.Column.Clustered, anch);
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

		private void GenerateBarChart(ArrayList wsnAL, ReportWorksheet rptws)
		{
            for (int i = 0; i < wsnAL.Count; i++)
            
            {
                GenerateEARSR3Chart(rptws, i);
            }
			
		}

		private void GenerateEARSR3Chart(ReportWorksheet rptws, int wsNum)
		{
            Chart EARSR3Chart = xlApp.Worksheets[wsNum+1].worksheet.Charts[wsNum];
              
            SeriesCollection sc = EARSR3Chart.SeriesCollection;
            sc.CategoryData = rptws.chartTitleRange;
            Series s = sc.CreateSeries("C30:G30");
            Series s2 = sc.CreateSeries("C31:G31");
            s.DataLabels.ContainsValue = true;
            s2.DataLabels.ContainsValue = true;
            s.Name = "Administrative Costs";
            s2.Name = "Program Delivery Costs";

            //// set autoscale to fals
            //EARSR3Chart.AutoScale = 0;

            // define chart axis label font
            SoftArtisans.OfficeWriter.ExcelWriter.Style styl = xlApp.Worksheets[wsNum+1].worksheet.Workbook.CreateStyle();
            SoftArtisans.OfficeWriter.ExcelWriter.Font chartAxisFont = styl.Font;
            chartAxisFont.Name = "Arial";
            chartAxisFont.Bold = true;
            chartAxisFont.Size = 8;
            chartAxisFont.Color = SoftArtisans.OfficeWriter.ExcelWriter.Color.SystemColor.Black;

            // define chart title font
            //SAFont chartTitleFont = xlApp.CreateFont();
            SoftArtisans.OfficeWriter.ExcelWriter.Style stylb = xlApp.Worksheets[wsNum + 1].worksheet.Workbook.CreateStyle();
            SoftArtisans.OfficeWriter.ExcelWriter.Font chartTitleFont = stylb.Font;
            chartTitleFont.Name = "Arial";
            chartTitleFont.Bold = true;
            chartTitleFont.Size = 9;

            // assign font to X category axis and Y value axis

            EARSR3Chart.CategoryAxis.LabelFont.Bold = true;;
            EARSR3Chart.ValueAxis.LabelFont.Bold = true;
            // assign text content and font to chart title
            EARSR3Chart.Title.Text = "Average Administrative Costs (%) by Type of Implementing Agency";
            EARSR3Chart.Title.Font.Bold = true;
            // assign text content to title of Y value axis value axis
            EARSR3Chart.ValueAxis.Title.Text = "Administrative Costs(%)";
            EARSR3Chart.ValueAxis.Title.Font.Bold = true;
            // make the number of Y axis to be percentage
            EARSR3Chart.ValueAxis.NumberFormat = xlApp.wb.NumberFormat.CreatePercentage(2);
            // hide the gridline of Y axis
            EARSR3Chart.ValueAxis.MajorGridline.Visible = false;
            // show legend
            Legend lgnd = EARSR3Chart.Legend;
            lgnd.Visible = true;

            // put legend at the bottom
            lgnd.Location = Legend.LegendLocation.Bottom;

            //EARSR3Chart.Legend.Width = 5000;
            //EARSR3Chart.Legend.Height = 300;

            //lgnd.Width = 5000;
            //lgnd.Height = 300;

            // set plot area color to be white
            EARSR3Chart.PlotArea.Interior.ForegroundColor = SoftArtisans.OfficeWriter.ExcelWriter.Color.SystemColor.White;
            ////EARSR3Chart.PlotArea.Area.BackgroundColor = ColorTranslator.ToOle(Color.White);
            ////EARSR3Chart.PlotArea.Area.ForegroundColor = ColorTranslator.ToOle(Color.White);

            ////EARSR3Chart.PlotArea.Number = 10;
            ////EARSR3Chart.PlotArea.TextFont = chartAxisFont;
            EARSR3Chart.PlotArea.BorderLine.Visible = false;
            EARSR3Chart.ChartArea.BorderLine.Visible = false;
            //EARSR3Chart.ValueAxis.MinorGridLine.LineFormatting = ASXCreationType.saxlsCreationNone;
           

		}

		private void FillReportHeader(SAWorksheet sheet, ReportWorksheet rptws)
		{
			sheet.Cells[2,1].Value = rptws.regionLabel;
			sheet.Cells[3,1].Value = rptws.stateName;
			sheet.Cells[4,1].Value = rptws.reportingUnit;
			sheet.Cells[4,4].Value = rptws.fyHeader;
			sheet.Cells[1,8].Value = rptws.reportDate;
			sheet.Cells[2,8].Value = rptws.reportTime;
		}

		private void GenerateWorksheetWithNoData(ReportWorksheet rptws)
		{
			SAWorksheet sheet = xlApp.Worksheets[1];
			sheet.Cells[2,1].Value = "";
			sheet.Cells[3,1].Value = "";
			sheet.Cells[4,1].Value = "";
			sheet.Cells[4,4].Value = rptws.fyHeader;
			sheet.Cells[1,8].Value = rptws.reportDate;
			sheet.Cells[2,8].Value = rptws.reportTime;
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
			sheet.PageSetup.PrintArea = sheet.Cells.get_Range(PRINTAREA_FIRSTROW,PRINTAREA_FIRSTCOL,PRINTAREA_ROWNUM,PRINTAREA_COLNUM);
			sheet.ShowGridlines = 0;
			/* * Re-initialize new worksheet */			
			CleanWSCell(sheet,2,1);
			CleanWSCell(sheet,3,1);
			CleanWSCell(sheet,4,1);
			CleanWSCell(sheet,4,2);
			CleanWSCell(sheet,5,2);
			CleanWSCell(sheet,8,3);
			CleanWSCell(sheet,7,2);
			rptws.cellRangeFirstRow = 27;
			rptws.cellRangeFirstCol = 3;
			rptws.cellRangeRowNum = 3;
			rptws.cellRangeColNum = 6;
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
		
		private void GenerateALL(ReportWorksheet rptws)
		{
			DataSet ds;
			DataView dv;
											
			ds = GetReportData(rptws);
			
			// Inner join the mappingid ds with the above ds with data to associate data with column and row
			DataTable MappedDT = rptws.LeftJoinDataTable(ds.Tables[0], rptws.mappingDT,"MappingID","MappingID");

			for (int regionIndex = -8; regionIndex <= -1; regionIndex++)
			{					
				rptws.regionId = regionIndex;								
				//MappedDT.DefaultView.RowFilter = "RegionID='" + regionIndex + "'";
				MappedDT.DefaultView.RowFilter = "RegionID='" + regionIndex + "' and (len(AgencyID)< 4 or AgencyID is null)";
				dv = MappedDT.DefaultView;
				GenerateState(rptws,dv);
				MappedDT.DefaultView.RowFilter = "RegionID='" + regionIndex + "'";
				GenerateRegion(rptws,dv);				
			}
			MappedDT.DefaultView.RowFilter = "AgencyID='00'";
			dv = MappedDT.DefaultView;
			GenerateUS(rptws,dv);			
		}

		private void GenerateIA(ReportWorksheet rptws, DataView dv)
		{
			CategorizeAgencyIdWithStateName(dv);			

			for (int i = 0; i < agencyIDArray.Count; i++)
            {					
				dv.RowFilter = "AgencyId = '" + agencyIDArray[i].ToString() + "'";	
				//rptws.worksheetName = stateArray[i].ToString() + "(" + dv[0]["agencyid"].ToString().Trim() + ")";
				// for chart purpose, can't use parenthesis
				rptws.worksheetName = stateArray[i].ToString() + "_" + dv[0]["agencyid"].ToString().Trim();
				//rptws.worksheetName = dv[0]["agencyid"].ToString().Trim();
				
				rptws.regionLabel = "REGION:  " + dv[0]["RegionName"].ToString().Replace(" Region", "");
				rptws.stateName = "STATE: " + dv[0]["StateShortName"].ToString();
				rptws.regionId = Convert.ToInt16(dv[0]["RegionID"].ToString());
				//rptws.reportingUnit = "IA: " + dv[0]["agencyid"].ToString().Trim() + " " + dv[0]["AgencyName"].ToString().Trim();
				rptws.reportingUnit = "IA: " + dv[0]["agencyid"].ToString().Trim();

				PresentData(rptws, dv);
			}
			//return rptws.regionId;
		}

		private int GenerateState(ReportWorksheet rptws, DataView dv)
		{
			CategorizeAgencyIdWithStateName(dv);			

			for (int i = 0; i < agencyIDArray.Count; i++)
            {					
				dv.RowFilter = "StateId = '" + agencyIDArray[i].ToString() + "'";	
				//rptws.worksheetName = stateArray[i].ToString() + "(" + dv[0]["agencyid"].ToString().Trim() + ")";
				rptws.worksheetName = stateArray[i].ToString();
				
				rptws.regionLabel = "REGION:  " + dv[0]["RegionName"].ToString().Replace(" Region", "");
				rptws.stateName = "STATE: " + dv[0]["StateShortName"].ToString();
				rptws.regionId = Convert.ToInt16(dv[0]["RegionID"].ToString());
				//rptws.reportingUnit = "IA: " + dv[0]["agencyid"].ToString().Trim() + " " + dv[0]["AgencyName"].ToString().Trim();

				PresentData(rptws, dv);
			}
			return rptws.regionId;
		}
		
		private void GenerateRegion(ReportWorksheet rptws, DataView dv)
		{					
			if (dv.Count>0)
			{
				rptws.regionLabel = "REGION:  " + dv[0]["RegionName"].ToString().Replace(" Region", "");
				rptws.worksheetName = dv[0]["RegionName"].ToString();
				PresentData(rptws, dv);
			}
		}	

		private void GenerateUS(ReportWorksheet rptws, DataView dv)
		{			
			rptws.regionLabel = "U.S." ;
			rptws.worksheetName = "U.S.";
			PresentData(rptws, dv);		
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
				string test = worksheetNameArray[i].ToString();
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
			int dvcc = dv.Count;
			foreach (DataRowView row in dv)
			{
				agencyId = row["AgencyID"].ToString().Trim();
				stateName = row["StateShortName"].ToString().Trim();
				if (agencyId == "")
				{
					agencyId = row["StateID"].ToString().Trim();;
				}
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
				if (Convert.ToInt64(dsState.Tables[0].Rows[i][3].ToString()) ==
					Convert.ToInt64(stateId))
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
			public int stateId, regionId, reportYear, sqlFromCYMonth, sqlToCYMonth, selectedType;
			public int cellRangeFirstRow, cellRangeFirstCol, cellRangeRowNum, cellRangeColNum;
			public int chartTopRow, chartBottomRow, chartLeftCol, chartRightCol;
			public string chartDataRange, chartTitleRange;

			/*
			 * Unused so comment it to avoid compiling warning
			 * Commented by SZheng 
			//public bool chartLabel;
            */
			public string regionLabel;
			public string worksheetName, templateName, reportName, reportDate, reportTime, reportLocation, reportingUnit;			
			public string fyHeader, cyMonthStart, cyMonthEnd, timeStr;
			public string sqlString;		
			public string formID, programID, elementID, agencyTypeString, databaseName, stateName;
			public DataTable mappingDT;
			public ArrayList elementRowColList, iaTypeArray; 
			/*
			 * Unused so comment it to avoid compiling warning
			 * Commented by SZheng 
			//qtrArray;			
			*/
			#endregion

			#region functions to set report variables
			public void SetReport()
			{
				reportName = "EARSR3";
				SetReportCYTime(reportName);
				templateName = "EARSR3.xlsx";
				// give parameters for sql query
				databaseName = "s1..tmeasure075";
				formID = "759";
				programID = "SNAP-ED";					
				reportDate = "DATE: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				reportTime = "TIME: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");
				fyHeader = "Fiscal Year " + reportYear.ToString();
				//agencyTypeString = "'SA','LA','RPTPT','RECON','TOTAL'";
				agencyTypeString = "'IACESWON','IACESWN','IAINN','IAOIPWP','IAOIPWOP','TOTAL'";
				chartTopRow = 5;
				chartBottomRow = 22;
				chartLeftCol = 1;
				chartRightCol = 8;

				chartDataRange = "C30:G31";
				chartTitleRange = "C26:G26";



				//PopulateQtrArray();
				PopulateIATypeArray();

				// Generate Mapping DataSet with Column and Row associated with combination of time and element id
				mappingDT = new DataTable();
				
				mappingDT = GenerateMappingDataTable(PopulateMappingIDArray(iaTypeArray, elementRowColList));				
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
                        cyMonthStart = (reportYear - 1) + "10";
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
			
			public StringBuilder GenerateReportSql()
			{
				//databaseName = "s1..tmeasure08" + cyMonthEnd.Substring(0,4);
							
				StringBuilder applicationSql = new StringBuilder();
				elementID = "75178,75179,75180";

				//elementID = "8530,8031";
				applicationSql.Append(GetIASql());
				applicationSql.Append(" UNION ALL " + GetStateSql());
				applicationSql.Append(" UNION ALL " + GetRegionSql());
				applicationSql.Append(" UNION ALL " + GetUSASql());
				/**/	
				//elementID = "75178,75179,75180";
				
				//applicationSql.Append(GetGPPUnionSqlForAll());

				/*databaseName = "s1..tmeasure55";
				elementID = "55012";
				applicationSql.Append(" UNION ALL " + GetStateGrantSqlForAll());
				applicationSql.Append(" UNION ALL " + GetRegionGrantSqlForAll());
				applicationSql.Append(" UNION ALL " + GetUSAGrantSqlForAll());
				*/
				//applicationSql.Append(" order by T1.Regionid, T1.StateShortName, T1.agencyid");

				
				string testsql = applicationSql.ToString();

				return applicationSql;
			}
			/*
			public StringBuilder GetStateGPPSingleSqlForAll()
			{
				StringBuilder Item20CSql = new StringBuilder(@" UNION ALL select T1.agencyid, 
					T1.div1/T2.div2 as ReportData, (Cast(CYMonth as varchar) + Cast(ElementID as varchar)) as MappingID, 
					T1.StateName, T1.StateID, T1.StateShortName, T1.RegionName, T1.RegionID, T1.AgencyName, T1.RegionLongName 
					from 
					(select sum(cellvalue) as div1, 
					M.agencyid, cymonth, elementid, 
					S.Name as StateName, S.StateID, S.ShortName as StateShortName, R.ShortName as RegionName, R.RegionID,  A.Name as AgencyName, R.Name as RegionLongName 
					from $DATABASENAME$ M 
					inner join TAgency A 
					on A.AgencyID = M.AgencyID 
					inner join TState S 
					on A.StateID = S.StateID 
					INNER JOIN TRegion R ON R.RegionID = S.RegionID 
					where elementid in ($ELEMENTID1$) and M.agencyid IN 
					(SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A 
					ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$' AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($STATEID$,0) is null or S.StateId = $STATEID$) 
					AND (nullif($REGIONID$,0) is null or S.RegionId = $REGIONID$)  
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$
					 )  )  
					group by M.agencyid, cymonth, elementid, R.Name, S.Name, S.StateId, A.Name, R.ShortName, R.RegionID, S.ShortName  ) as T1 
					inner join (select count(agencyid) as div2, A.stateid from TAgency A 
					where A.agencyid IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TAgency_AgencyType AAT on A.AgencyID = AAT.AgencyID and AAT.AgencyTypeID = '$AGENCYTYPEID$' 
					INNER JOIN TState S ON A.StateId = S.StateId  
					AND (nullif($STATEID$,0) is null or S.StateId = $STATEID$) 
					AND (nullif($REGIONID$,0) is null or S.RegionId = $REGIONID$) 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$
					 )  
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					)  group by A.agencyid, A.stateid) as T2 
					on T1.stateid = T2.stateid
					");
				
				return Item20CSql;				
			}

			
			public StringBuilder GetRegionGPPSingleSqlForAll()
			{
				StringBuilder Item20CSql = new StringBuilder(@" UNION ALL select  
					T1.agencyid, T1.div1/T2.div2 as ReportData, (Cast(T1.CYMonth as varchar) + Cast(ElementID as varchar)) as MappingID,  
					T1.StateName, T1.StateID, T1.StateShortName, T1.RegionName, T1.RegionID, T1.AgencyName, T1.RegionLongName  
					from 
					(select sum(cellvalue) as div1, Cast(R.Regionid as varchar) as agencyid, cymonth, elementid, 

					'' as StateName, 0 as StateID, '' as StateShortName, R.ShortName as RegionName, R.RegionID,  '' as AgencyName, R.Name as RegionLongName  
					from $DATABASENAME$ M
					
					INNER JOIN TRegion R ON R.RegionID = M.RegionID 
					where elementid in ($ELEMENTID1$) and agencyid IN 
					(SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A 
					ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$' AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($REGIONID$,0) is null or S.RegionId = $REGIONID$) 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$
					 ) )  
					group by cymonth, elementid, R.Name, R.ShortName, R.RegionID ) as T1 
					inner join (select count(agencyid) as div2, RegionID from TAgency A 
					where A.agencyid IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TAgency_AgencyType AAT on A.AgencyID = AAT.AgencyID and AAT.AgencyTypeID = '$AGENCYTYPEID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($REGIONID$,0) is null or S.RegionId = $REGIONID$) 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$
					 ) 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					) group by regionid) as T2 
					on T1.regionid = T2.regionid
					");
				
				return Item20CSql;				
			}

			public StringBuilder GetUSAGPPSingleSqlForAll()
			{
				StringBuilder Item20CSql = new StringBuilder(@" UNION ALL select  
					T1.agencyid, T1.div1/T2.div2 as ReportData, (Cast(T1.CYMonth as varchar) + Cast(ElementID as varchar)) as MappingID,  
					T1.StateName, T1.StateID, T1.StateShortName, T1.RegionName, T1.RegionID, T1.AgencyName, T1.RegionLongName  
					from 
					(select sum(cellvalue) as div1, '00' as agencyid, cymonth, elementid, 

					'' as StateName, 0 as StateID, '' as StateShortName, '' as RegionName, '' as RegionID,  '' as AgencyName, '' as RegionLongName  
					from $DATABASENAME$ 
					
					
					where elementid in ($ELEMENTID1$) and agencyid IN 
					(SELECT APFW.AgencyId FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A 
					ON APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$' AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($REGIONID$,0) is null or S.RegionId = $REGIONID$) 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$
					 ) ) group by cymonth, elementid) as T1 
					inner join (select count(agencyid) as div2 from $DATABASENAME$ 
					where A.agencyid IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TAgency_AgencyType AAT on A.AgencyID = AAT.AgencyID and AAT.AgencyTypeID = '$AGENCYTYPEID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($REGIONID$,0) is null or S.RegionId = $REGIONID$) 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$
					 ) 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					) ) as T2 
					");
				
				return Item20CSql;				
			}

						
			public StringBuilder GetGPPUnionSqlForAll()
			{
				StringBuilder unionSql = new StringBuilder("");
				int sqlCounter = 0;

				for (int i = 0; i < 4; i++)
				{
					if (sqlCounter == 0)
					{
						sqlFromCYMonth = Convert.ToInt32(cyMonthStart);
						sqlToCYMonth = sqlFromCYMonth + 2;						
					}
					else
					{						
						sqlFromCYMonth = (Convert.ToInt32(cyMonthStart.Substring(0,4))+1)*100 + (i-1)*3 + 1 ;
						sqlToCYMonth = sqlFromCYMonth + 2;
					}
					
					sqlCounter++;
					
					unionSql.Append(GetStateGPPSingleSqlForAll());
					unionSql.Append(GetRegionGPPSingleSqlForAll());
					unionSql.Append(GetUSAGPPSingleSqlForAll());
										
				}
									
				unionSql.Replace("$DATABASENAME$", databaseName);
				unionSql.Replace("$CYMONTHSTART$", cyMonthStart);
				unionSql.Replace("$CYMONTHEND$", cyMonthEnd);
				unionSql.Replace("$ELEMENTID1$", elementID);
				unionSql.Replace("$ELEMENTID2$", elementID2);
				unionSql.Replace("$FORMID$", formID);
				unionSql.Replace("$PROGRAMID$", programID);
				unionSql.Replace("$STATEID$", stateId.ToString());
				unionSql.Replace("$REGIONID$", regionId.ToString());

				return unionSql.Remove(0,10);				
			}
			*/

			public StringBuilder GetIASql()
			{
				/*StringBuilder getIASqlString = new StringBuilder(@"select T.agencyid, 
					T1.div1/T2.div2 as ReportData, (RTrim (AAT.InventoryTypeID) + Cast(ElementID as varchar)) as MappingID, 
					T1.StateName, T.StateID, T.StateShortName, T.RegionName, T.RegionID, T.AgencyName 
					from 
					(select sum(cellvalue) as div1, 
					M.agencyid, cymonth, elementid, 
					S.Name as StateName, S.StateID, S.ShortName as StateShortName, R.ShortName as RegionName, R.RegionID,  A.Name as AgencyName, R.Name as RegionLongName 
					from $DATABASENAME$ M 
					inner join TAgency A 
					on A.AgencyID = M.AgencyID 
					inner join TState S 
					on A.StateID = S.StateID 
					INNER JOIN TRegion R ON R.RegionID = S.RegionID 
					where Elementid in ($ELEMENTID$) 
					and CYMonth between $CYMONTHSTART$ and $CYMONTHEND$ 
					group by M.agencyid, cymonth, elementid, R.Name, S.Name, S.StateId, A.Name, R.ShortName, R.RegionID, S.ShortName) as T1 
					inner join (select count(agencyid) as div2, A.AgencyID from TAgency A 
					group by A.agencyid) as T2 
					on T1.AgencyID = T2.AgencyID 
					inner join TAgency_AgencyType AAT on T1.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					right outer join (SELECT APFW.AgencyId, A.Name as AgencyName, S.StateID, 
					S.ShortName as StateShortName, R.RegionID, R.ShortName as RegionName    
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$
					 ) 
					INNER JOIN TState S ON A.StateId = S.StateId  inner join TRegion R on R.RegionID = S.RegionID 
					)  as T on T.agencyid = T1.agencyid 
					UNION ALL 
					select T.agencyid, 
					T1.div1/T2.div2 as ReportData, ('TOTAL' + Cast(ElementID as varchar)) as MappingID, 
					T1.StateName, T.StateID, T.StateShortName, T.RegionName, T.RegionID, T.AgencyName 
					from 
					(select sum(cellvalue) as div1, 
					M.agencyid, cymonth, elementid, 
					S.Name as StateName, S.StateID, S.ShortName as StateShortName, R.ShortName as RegionName, R.RegionID,  A.Name as AgencyName, R.Name as RegionLongName 
					from $DATABASENAME$ M 
					inner join TAgency A 
					on A.AgencyID = M.AgencyID 
					inner join TState S 
					on A.StateID = S.StateID 
					INNER JOIN TRegion R ON R.RegionID = S.RegionID 
					where Elementid in ($ELEMENTID$) 
					and CYMonth between $CYMONTHSTART$ and $CYMONTHEND$ 
					group by M.agencyid, cymonth, elementid, R.Name, S.Name, S.StateId, A.Name, R.ShortName, R.RegionID, S.ShortName) as T1 
					inner join (select count(agencyid) as div2, A.AgencyID from TAgency A 
					group by A.agencyid) as T2 
					on T1.AgencyID = T2.AgencyID 
					inner join TAgency_AgencyType AAT on T1.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					right outer join (SELECT APFW.AgencyId, A.Name as AgencyName, S.StateID, 
					S.ShortName as StateShortName, R.RegionID, R.ShortName as RegionName  
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$
					 ) 
					INNER JOIN TState S ON A.StateId = S.StateId  inner join TRegion R on R.RegionID = S.RegionID  
					) as T on T.agencyid = T1.agencyid
					");
				*/
				StringBuilder getIASqlString = new StringBuilder(@"select T.agencyid, 
					T1.div1/T2.div2 as ReportData, (RTrim (AAT.InventoryTypeID) + Cast(ElementID as varchar)) as MappingID, 
					T1.StateName, T.StateID, T.StateShortName, T.RegionName, T.RegionID, T.AgencyName 
					from 
					(select sum(cellvalue) as div1, 
					M.agencyid, cymonth, elementid, 
					S.Name as StateName, S.StateID, S.ShortName as StateShortName, R.ShortName as RegionName, R.RegionID,  A.Name as AgencyName, R.Name as RegionLongName 
					from $DATABASENAME$ M 
					inner join TAgency A 
					on A.AgencyID = M.AgencyID 
					inner join TState S 
					on A.StateID = S.StateID 
					INNER JOIN TRegion R ON R.RegionID = S.RegionID 
					where Elementid in ($ELEMENTID$) 
					and CYMonth between $CYMONTHSTART$ and $CYMONTHEND$ 
					group by M.agencyid, cymonth, elementid, R.Name, S.Name, S.StateId, A.Name, R.ShortName, R.RegionID, S.ShortName) as T1 
					inner join (select count(agencyid) as div2, A.AgencyID from TAgency A 
					group by A.agencyid) as T2 
					on T1.AgencyID = T2.AgencyID 
					inner join TAgency_AgencyType AAT on T1.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					right outer join (SELECT APFW.AgencyId, A.Name as AgencyName, S.StateID, 
					S.ShortName as StateShortName, R.RegionID, R.ShortName as RegionName    
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId  inner join TRegion R on R.RegionID = S.RegionID 
					)  as T on T.agencyid = T1.agencyid 
					UNION ALL 
					select T.agencyid, 
					T1.div1/T2.div2 as ReportData, ('TOTAL' + Cast(ElementID as varchar)) as MappingID, 
					T1.StateName, T.StateID, T.StateShortName, T.RegionName, T.RegionID, T.AgencyName 
					from 
					(select sum(cellvalue) as div1, 
					M.agencyid, cymonth, elementid, 
					S.Name as StateName, S.StateID, S.ShortName as StateShortName, R.ShortName as RegionName, R.RegionID,  A.Name as AgencyName, R.Name as RegionLongName 
					from $DATABASENAME$ M 
					inner join TAgency A 
					on A.AgencyID = M.AgencyID 
					inner join TState S 
					on A.StateID = S.StateID 
					INNER JOIN TRegion R ON R.RegionID = S.RegionID 
					where Elementid in ($ELEMENTID$) 
					and CYMonth between $CYMONTHSTART$ and $CYMONTHEND$ 
					group by M.agencyid, cymonth, elementid, R.Name, S.Name, S.StateId, A.Name, R.ShortName, R.RegionID, S.ShortName) as T1 
					inner join (select count(agencyid) as div2, A.AgencyID from TAgency A 
					group by A.agencyid) as T2 
					on T1.AgencyID = T2.AgencyID 
					inner join TAgency_AgencyType AAT on T1.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					right outer join (SELECT APFW.AgencyId, A.Name as AgencyName, S.StateID, 
					S.ShortName as StateShortName, R.RegionID, R.ShortName as RegionName  
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId  inner join TRegion R on R.RegionID = S.RegionID  
					) as T on T.agencyid = T1.agencyid
					");
				getIASqlString.Replace("$DATABASENAME$", databaseName);
				getIASqlString.Replace("$CYMONTHSTART$", cyMonthStart);
				getIASqlString.Replace("$CYMONTHEND$", cyMonthEnd);
				getIASqlString.Replace("$ELEMENTID$", elementID);
				getIASqlString.Replace("$AGENCYTYPE$", agencyTypeString);
				getIASqlString.Replace("$FORMID$", formID);
				getIASqlString.Replace("$PROGRAMID$", programID);
				getIASqlString.Replace("$STATEID$", stateId.ToString());
				getIASqlString.Replace("$REGIONID$", regionId.ToString());
				return getIASqlString;
			}
			
			public StringBuilder GetStateSql()
			{
				/*StringBuilder getStateSqlString = new StringBuilder(@" select Cast(S.Stateid as varchar) as AgencyID, 
					ReportData, MappingID, S.Name as StateName, S.StateID, 
					S.ShortName as StateShortName, R.ShortName as RegionName, R.RegionID, 
					T.AgencyName from (select  
					T1.div1/T2.div2 as ReportData, (RTrim (T1.InventoryTypeID) + Cast(ElementID as varchar)) as MappingID,  
					T1.StateName, T1.StateID, T1.StateShortName, T1.RegionName, T1.RegionID, T1.AgencyName  
					from 
					(select sum(cellvalue) as div1, AAT.InventoryTypeID, elementid, 
					S.Name as StateName, S.StateID, S.ShortName as StateShortName, R.ShortName as RegionName, R.RegionID,  '' as AgencyName, R.Name as RegionLongName  
					from $DATABASENAME$ M 
					INNER JOIN TAgency_AgencyType AAT on M.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and M.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($STATEID$,0) is null or S.StateId = $STATEID$) 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$))  
					inner join TState S  on M.StateID = S.StateID  
					INNER JOIN TRegion R ON R.RegionID = S.RegionID 
					where elementid in ($ELEMENTID$) 
					and CYMonth between $CYMONTHSTART$ and $CYMONTHEND$ 					
					group by AAT.InventoryTypeID, cymonth, elementid, S.Name, S.StateID, S.ShortName, R.Name, R.ShortName, R.RegionID ) as T1 
					inner join ( 
					select count(A.agencyid) as div2, InventoryTypeID, A.StateID from TAgency A 
					INNER JOIN TState S ON A.StateId = S.StateId 
					INNER JOIN TAgency_AgencyType AAT on A.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and A.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($STATEID$,0) is null or S.StateId = $STATEID$) 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$)) 
					group by InventoryTypeID, A.stateid) as T2 
					on T1.stateid = T2.stateid and T1.InventoryTypeID = T2.InventoryTypeID ) as T 
					right outer join TState S on S.StateID = T.StateID inner join TRegion R on R.RegionID = S.RegionID  
					where S.stateid < 57 
					and S.stateid not in (14,3)  
					UNION ALL 
					select  
					T1.agencyid, T1.div1/T2.div2 as ReportData, ('TOTAL' + Cast(ElementID as varchar)) as MappingID,  
					T1.StateName, T1.StateID, T1.StateShortName, T1.RegionName, T1.RegionID, T1.AgencyName  
					from 
					(select sum(cellvalue) as div1, Cast(S.Stateid as varchar) as agencyid, cymonth, elementid, 
					S.Name as StateName, S.StateID, S.ShortName as StateShortName, R.ShortName as RegionName, R.RegionID,  '' as AgencyName, R.Name as RegionLongName  
					from $DATABASENAME$ M 
					INNER JOIN TAgency_AgencyType AAT on M.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and M.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($STATEID$,0) is null or S.StateId = $STATEID$) 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$))  
					inner join TState S  on M.StateID = S.StateID  
					INNER JOIN TRegion R ON R.RegionID = S.RegionID 
					where elementid in ($ELEMENTID$) 
					and CYMonth between $CYMONTHSTART$ and $CYMONTHEND$ 					
					group by cymonth, elementid, S.Name, S.StateID, S.ShortName, R.Name, R.ShortName, R.RegionID ) as T1 
					inner join ( 
					select count(A.agencyid) as div2, A.StateID from TAgency A 
					INNER JOIN TState S ON A.StateId = S.StateId 
					INNER JOIN TAgency_AgencyType AAT on A.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and A.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($STATEID$,0) is null or S.StateId = $STATEID$) 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$)) 
					group by A.stateid) as T2 
					on T1.stateid = T2.stateid 
					");
				*/
				StringBuilder getStateSqlString = new StringBuilder(@" select Cast(S.Stateid as varchar) as AgencyID, 
					ReportData, MappingID, S.Name as StateName, S.StateID, 
					S.ShortName as StateShortName, R.ShortName as RegionName, R.RegionID, 
					T.AgencyName from (select  
					T1.div1/T2.div2 as ReportData, (RTrim (T1.InventoryTypeID) + Cast(ElementID as varchar)) as MappingID,  
					T1.StateName, T1.StateID, T1.StateShortName, T1.RegionName, T1.RegionID, T1.AgencyName  
					from 
					(select sum(cellvalue) as div1, AAT.InventoryTypeID, elementid, 
					S.Name as StateName, S.StateID, S.ShortName as StateShortName, R.ShortName as RegionName, R.RegionID,  '' as AgencyName, R.Name as RegionLongName  
					from $DATABASENAME$ M 
					INNER JOIN TAgency_AgencyType AAT on M.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and M.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($STATEID$,0) is null or S.StateId = $STATEID$) 
					)  
					inner join TState S  on M.StateID = S.StateID  
					INNER JOIN TRegion R ON R.RegionID = S.RegionID 
					where elementid in ($ELEMENTID$) 
					and CYMonth between $CYMONTHSTART$ and $CYMONTHEND$ 					
					group by AAT.InventoryTypeID, cymonth, elementid, S.Name, S.StateID, S.ShortName, R.Name, R.ShortName, R.RegionID ) as T1 
					inner join ( 
					select count(A.agencyid) as div2, InventoryTypeID, A.StateID from TAgency A 
					INNER JOIN TState S ON A.StateId = S.StateId 
					INNER JOIN TAgency_AgencyType AAT on A.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and A.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($STATEID$,0) is null or S.StateId = $STATEID$) 
					) 
					group by InventoryTypeID, A.stateid) as T2 
					on T1.stateid = T2.stateid and T1.InventoryTypeID = T2.InventoryTypeID ) as T 
					right outer join TState S on S.StateID = T.StateID inner join TRegion R on R.RegionID = S.RegionID  
					where S.stateid < 57 
					and S.stateid not in (14,3)  
					UNION ALL 
					select  
					T1.agencyid, T1.div1/T2.div2 as ReportData, ('TOTAL' + Cast(ElementID as varchar)) as MappingID,  
					T1.StateName, T1.StateID, T1.StateShortName, T1.RegionName, T1.RegionID, T1.AgencyName  
					from 
					(select sum(cellvalue) as div1, Cast(S.Stateid as varchar) as agencyid, cymonth, elementid, 
					S.Name as StateName, S.StateID, S.ShortName as StateShortName, R.ShortName as RegionName, R.RegionID,  '' as AgencyName, R.Name as RegionLongName  
					from $DATABASENAME$ M 
					INNER JOIN TAgency_AgencyType AAT on M.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and M.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($STATEID$,0) is null or S.StateId = $STATEID$) 
					)  
					inner join TState S  on M.StateID = S.StateID  
					INNER JOIN TRegion R ON R.RegionID = S.RegionID 
					where elementid in ($ELEMENTID$) 
					and CYMonth between $CYMONTHSTART$ and $CYMONTHEND$ 					
					group by cymonth, elementid, S.Name, S.StateID, S.ShortName, R.Name, R.ShortName, R.RegionID ) as T1 
					inner join ( 
					select count(A.agencyid) as div2, A.StateID from TAgency A 
					INNER JOIN TState S ON A.StateId = S.StateId 
					INNER JOIN TAgency_AgencyType AAT on A.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and A.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($STATEID$,0) is null or S.StateId = $STATEID$) 
					) 
					group by A.stateid) as T2 
					on T1.stateid = T2.stateid 
					");
				getStateSqlString.Replace("$DATABASENAME$", databaseName);
				getStateSqlString.Replace("$CYMONTHSTART$", cyMonthStart);
				getStateSqlString.Replace("$CYMONTHEND$", cyMonthEnd);
				getStateSqlString.Replace("$ELEMENTID$", elementID);
				getStateSqlString.Replace("$AGENCYTYPE$", agencyTypeString);
				getStateSqlString.Replace("$FORMID$", formID);
				getStateSqlString.Replace("$PROGRAMID$", programID);
				getStateSqlString.Replace("$STATEID$", stateId.ToString());
				return getStateSqlString;
			}

			public StringBuilder GetRegionSql()
			{
				/*StringBuilder getRegionSqlString = new StringBuilder(@" select  
					T1.agencyid, T1.div1/T2.div2 as ReportData, (RTrim (T1.InventoryTypeID) + Cast(ElementID as varchar)) as MappingID,  
					T1.StateName, T1.StateID, T1.StateShortName, T1.RegionName, T1.RegionID, T1.AgencyName  
					from 
					(select sum(cellvalue) as div1, AAT.InventoryTypeID, Cast(R.Regionid as varchar) as agencyid, cymonth, elementid, 
					'' as StateName, 0 as StateID, '' as StateShortName, R.ShortName as RegionName, R.RegionID,  '' as AgencyName, R.Name as RegionLongName  
					from $DATABASENAME$ M 
					INNER JOIN TAgency_AgencyType AAT on M.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and M.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($REGIONID$,0) is null or S.RegionId = $REGIONID$) 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$))  
					INNER JOIN TRegion R ON R.RegionID = M.RegionID 
					where elementid in ($ELEMENTID$) 
					and CYMonth between $CYMONTHSTART$ and $CYMONTHEND$ 					
					group by AAT.InventoryTypeID, cymonth, elementid, R.Name, R.ShortName, R.RegionID ) as T1 
					inner join ( 
					select count(A.agencyid) as div2, InventoryTypeID, RegionID from TAgency A 
					INNER JOIN TState S ON A.StateId = S.StateId 
					INNER JOIN TAgency_AgencyType AAT on A.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and A.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($REGIONID$,0) is null or S.RegionId = $REGIONID$) 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$)) 
					group by InventoryTypeID, regionid) as T2 
					on T1.regionid = T2.regionid and T1.InventoryTypeID = T2.InventoryTypeID 
					UNION ALL 
					 select  
					T1.agencyid, T1.div1/T2.div2 as ReportData, ('TOTAL' + Cast(ElementID as varchar)) as MappingID,  
					T1.StateName, T1.StateID, T1.StateShortName, T1.RegionName, T1.RegionID, T1.AgencyName  
					from 
					(select sum(cellvalue) as div1, Cast(R.Regionid as varchar) as agencyid, cymonth, elementid, 
					'' as StateName, 0 as StateID, '' as StateShortName, R.ShortName as RegionName, R.RegionID,  '' as AgencyName, R.Name as RegionLongName  
					from $DATABASENAME$ M 
					INNER JOIN TAgency_AgencyType AAT on M.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and M.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($REGIONID$,0) is null or S.RegionId = $REGIONID$) 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$))  
					INNER JOIN TRegion R ON R.RegionID = M.RegionID 
					where elementid in ($ELEMENTID$) 
					and CYMonth between $CYMONTHSTART$ and $CYMONTHEND$ 					
					group by cymonth, elementid, R.Name, R.ShortName, R.RegionID ) as T1 
					inner join ( 
					select count(A.agencyid) as div2, RegionID from TAgency A 
					INNER JOIN TState S ON A.StateId = S.StateId 
					INNER JOIN TAgency_AgencyType AAT on A.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and A.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($REGIONID$,0) is null or S.RegionId = $REGIONID$) 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$)) 
					group by regionid) as T2 
					on T1.regionid = T2.regionid
					");
				*/
				StringBuilder getRegionSqlString = new StringBuilder(@" select  
					T1.agencyid, T1.div1/T2.div2 as ReportData, (RTrim (T1.InventoryTypeID) + Cast(ElementID as varchar)) as MappingID,  
					T1.StateName, T1.StateID, T1.StateShortName, T1.RegionName, T1.RegionID, T1.AgencyName  
					from 
					(select sum(cellvalue) as div1, AAT.InventoryTypeID, Cast(R.Regionid as varchar) as agencyid, cymonth, elementid, 
					'' as StateName, 0 as StateID, '' as StateShortName, R.ShortName as RegionName, R.RegionID,  '' as AgencyName, R.Name as RegionLongName  
					from $DATABASENAME$ M 
					INNER JOIN TAgency_AgencyType AAT on M.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and M.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($REGIONID$,0) is null or S.RegionId = $REGIONID$) 
					)  
					INNER JOIN TRegion R ON R.RegionID = M.RegionID 
					where elementid in ($ELEMENTID$) 
					and CYMonth between $CYMONTHSTART$ and $CYMONTHEND$ 					
					group by AAT.InventoryTypeID, cymonth, elementid, R.Name, R.ShortName, R.RegionID ) as T1 
					inner join ( 
					select count(A.agencyid) as div2, InventoryTypeID, RegionID from TAgency A 
					INNER JOIN TState S ON A.StateId = S.StateId 
					INNER JOIN TAgency_AgencyType AAT on A.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and A.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($REGIONID$,0) is null or S.RegionId = $REGIONID$) 
					) 
					group by InventoryTypeID, regionid) as T2 
					on T1.regionid = T2.regionid and T1.InventoryTypeID = T2.InventoryTypeID 
					UNION ALL 
					 select  
					T1.agencyid, T1.div1/T2.div2 as ReportData, ('TOTAL' + Cast(ElementID as varchar)) as MappingID,  
					T1.StateName, T1.StateID, T1.StateShortName, T1.RegionName, T1.RegionID, T1.AgencyName  
					from 
					(select sum(cellvalue) as div1, Cast(R.Regionid as varchar) as agencyid, cymonth, elementid, 
					'' as StateName, 0 as StateID, '' as StateShortName, R.ShortName as RegionName, R.RegionID,  '' as AgencyName, R.Name as RegionLongName  
					from $DATABASENAME$ M 
					INNER JOIN TAgency_AgencyType AAT on M.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and M.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($REGIONID$,0) is null or S.RegionId = $REGIONID$) 
					)  
					INNER JOIN TRegion R ON R.RegionID = M.RegionID 
					where elementid in ($ELEMENTID$) 
					and CYMonth between $CYMONTHSTART$ and $CYMONTHEND$ 					
					group by cymonth, elementid, R.Name, R.ShortName, R.RegionID ) as T1 
					inner join ( 
					select count(A.agencyid) as div2, RegionID from TAgency A 
					INNER JOIN TState S ON A.StateId = S.StateId 
					INNER JOIN TAgency_AgencyType AAT on A.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and A.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					INNER JOIN TState S ON A.StateId = S.StateId 
					AND (nullif($REGIONID$,0) is null or S.RegionId = $REGIONID$) 
					) 
					group by regionid) as T2 
					on T1.regionid = T2.regionid
					");
				getRegionSqlString.Replace("$DATABASENAME$", databaseName);
				getRegionSqlString.Replace("$CYMONTHSTART$", cyMonthStart);
				getRegionSqlString.Replace("$CYMONTHEND$", cyMonthEnd);
				getRegionSqlString.Replace("$ELEMENTID$", elementID);
				getRegionSqlString.Replace("$AGENCYTYPE$", agencyTypeString);
				getRegionSqlString.Replace("$FORMID$", formID);
				getRegionSqlString.Replace("$PROGRAMID$", programID);
				getRegionSqlString.Replace("$REGIONID$", regionId.ToString());
				return getRegionSqlString;
			}

			public StringBuilder GetUSASql()
			{
				/*StringBuilder getUSASqlString = new StringBuilder(@" select  
					T1.agencyid, T1.div1/T2.div2 as ReportData, (RTrim (T1.InventoryTypeID) + Cast(ElementID as varchar)) as MappingID,  
					T1.StateName, T1.StateID, T1.StateShortName, T1.RegionName, T1.RegionID, T1.AgencyName  
					from 
					(select sum(cellvalue) as div1, AAT.InventoryTypeID, '00' as agencyid, elementid, 
					'' as StateName, 0 as StateID, '' as StateShortName, '' as RegionName, '' as RegionID, 
					'' as AgencyName, '' as RegionLongName   
					from $DATABASENAME$ M 
					INNER JOIN TAgency_AgencyType AAT on M.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and M.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$))  
					where elementid in ($ELEMENTID$) 
					and CYMonth between $CYMONTHSTART$ and $CYMONTHEND$ 					
					group by AAT.InventoryTypeID, elementid ) as T1 
					inner join ( 
					select count(A.agencyid) as div2, InventoryTypeID from TAgency A 
					INNER JOIN TAgency_AgencyType AAT on A.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and A.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$)) 
					group by InventoryTypeID) as T2 
					on T1.InventoryTypeID = T2.InventoryTypeID 
					UNION ALL 
					 select  
					T1.agencyid, T1.div1/T2.div2 as ReportData, ('TOTAL' + Cast(ElementID as varchar)) as MappingID,  
					T1.StateName, T1.StateID, T1.StateShortName, T1.RegionName, T1.RegionID, T1.AgencyName  
					from 
					(select sum(cellvalue) as div1, '00' as agencyid, elementid, 
					'' as StateName, 0 as StateID, '' as StateShortName, '' as RegionName, '' as RegionID, 
					'' as AgencyName, '' as RegionLongName   
					from $DATABASENAME$ M 
					INNER JOIN TAgency_AgencyType AAT on M.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and M.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$))  
					where elementid in ($ELEMENTID$) 
					and CYMonth between $CYMONTHSTART$ and $CYMONTHEND$ 					
					group by elementid ) as T1 
					inner join ( 
					select count(A.agencyid) as div2, '00' as AgencyID from TAgency A 
					INNER JOIN TAgency_AgencyType AAT on A.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and A.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					AND (APFW.CYMonthStart <= $CYMONTHEND$ 
					AND APFW.CYMonthEnd >= $CYMONTHSTART$))) as T2 
					on T1.AgencyID = T2.AgencyID 
					");
				*/
				StringBuilder getUSASqlString = new StringBuilder(@" select  
					T1.agencyid, T1.div1/T2.div2 as ReportData, (RTrim (T1.InventoryTypeID) + Cast(ElementID as varchar)) as MappingID,  
					T1.StateName, T1.StateID, T1.StateShortName, T1.RegionName, T1.RegionID, T1.AgencyName  
					from 
					(select sum(cellvalue) as div1, AAT.InventoryTypeID, '00' as agencyid, elementid, 
					'' as StateName, 0 as StateID, '' as StateShortName, '' as RegionName, '' as RegionID, 
					'' as AgencyName, '' as RegionLongName   
					from $DATABASENAME$ M 
					INNER JOIN TAgency_AgencyType AAT on M.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and M.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					)  
					where elementid in ($ELEMENTID$) 
					and CYMonth between $CYMONTHSTART$ and $CYMONTHEND$ 					
					group by AAT.InventoryTypeID, elementid ) as T1 
					inner join ( 
					select count(A.agencyid) as div2, InventoryTypeID from TAgency A 
					INNER JOIN TAgency_AgencyType AAT on A.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and A.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					) 
					group by InventoryTypeID) as T2 
					on T1.InventoryTypeID = T2.InventoryTypeID 
					UNION ALL 
					 select  
					T1.agencyid, T1.div1/T2.div2 as ReportData, ('TOTAL' + Cast(ElementID as varchar)) as MappingID,  
					T1.StateName, T1.StateID, T1.StateShortName, T1.RegionName, T1.RegionID, T1.AgencyName  
					from 
					(select sum(cellvalue) as div1, '00' as agencyid, elementid, 
					'' as StateName, 0 as StateID, '' as StateShortName, '' as RegionName, '' as RegionID, 
					'' as AgencyName, '' as RegionLongName   
					from $DATABASENAME$ M 
					INNER JOIN TAgency_AgencyType AAT on M.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and M.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					)  
					where elementid in ($ELEMENTID$) 
					and CYMonth between $CYMONTHSTART$ and $CYMONTHEND$ 					
					group by elementid ) as T1 
					inner join ( 
					select count(A.agencyid) as div2, '00' as AgencyID from TAgency A 
					INNER JOIN TAgency_AgencyType AAT on A.AgencyID = AAT.AgencyID 
					AND (AAT.CYMonthStart <= $CYMONTHEND$  AND AAT.CYMonthEnd >= $CYMONTHSTART$) 
					and AAT.InventoryTypeID in ($AGENCYTYPE$) 
					and A.AgencyID IN (SELECT APFW.AgencyId 
					FROM TAgency_Program_FormWhen APFW INNER JOIN TAgency A ON 
					APFW.AgencyId = A.AgencyId AND APFW.FormId = '$FORMID$'  AND APFW.ProgramId = '$PROGRAMID$' 
					)) as T2 
					on T1.AgencyID = T2.AgencyID 
					");
				getUSASqlString.Replace("$DATABASENAME$", databaseName);
				getUSASqlString.Replace("$CYMONTHSTART$", cyMonthStart);
				getUSASqlString.Replace("$CYMONTHEND$", cyMonthEnd);
				getUSASqlString.Replace("$ELEMENTID$", elementID);
				getUSASqlString.Replace("$AGENCYTYPE$", agencyTypeString);
				getUSASqlString.Replace("$FORMID$", formID);
				getUSASqlString.Replace("$PROGRAMID$", programID);
				return getUSASqlString;
			}

			
			public StringBuilder GetUnionSql()
			{
				StringBuilder unionSql = new StringBuilder("");
				int sqlCounter = 0;

				for (int i = 0; i < 4; i++)
				{
					if (sqlCounter == 0)
					{
						sqlFromCYMonth = Convert.ToInt32(cyMonthStart);
						sqlToCYMonth = sqlFromCYMonth + 2;						
					}
					else
					{						
						sqlFromCYMonth = (Convert.ToInt32(cyMonthStart.Substring(0,4))+1)*100 + (i-1)*3 + 1 ;
						sqlToCYMonth = sqlFromCYMonth + 2;
					}
					
					sqlCounter++;
					
					//unionSql.Append(GetStateGPPSingleSqlForAll());
					//unionSql.Append(GetRegionGPPSingleSqlForAll());
					//unionSql.Append(GetUSAGPPSingleSqlForAll());
										
				}
									
				unionSql.Replace("$DATABASENAME$", databaseName);
				unionSql.Replace("$CYMONTHSTART$", cyMonthStart);
				unionSql.Replace("$CYMONTHEND$", cyMonthEnd);
				unionSql.Replace("$ELEMENTID1$", elementID);
				//unionSql.Replace("$ELEMENTID2$", elementID2);
				unionSql.Replace("$FORMID$", formID);
				unionSql.Replace("$PROGRAMID$", programID);
				unionSql.Replace("$STATEID$", stateId.ToString());
				unionSql.Replace("$REGIONID$", regionId.ToString());

				return unionSql.Remove(0,10);				
			}
			public StringBuilder GetStateGrantSqlForAll()
			{
				StringBuilder ItemGrantSql = new StringBuilder(@"select 
								M.agencyid, sum(cellvalue) as ReportData, 
								(Cast(left($CYMONTHEND$,4) as varchar) + Cast(ElementID as varchar)) as MappingID, 
								S.Name as StateName,  S.StateID, S.ShortName as StateShortName, R.ShortName as RegionName, R.RegionID, A.Name as AgencyName, 
								R.Name as RegionLongName  
								from $DATABASENAME$ M 
								inner join TAgency A 
								on A.AgencyID = M.AgencyID 
								inner join TState S 
								on A.StateID = S.StateID
								INNER JOIN TRegion R 
								ON R.RegionID = S.RegionID    
								where elementid in ($ELEMENTID$) 
								and cymonth between $CYMONTHSTART$ and $CYMONTHEND$  
								AND M.AgencyId IN 
								(SELECT APFW.AgencyId 
								FROM TAgency_Program_FormWhen APFW 
								INNER JOIN TAgency A 
								ON APFW.AgencyId = A.AgencyId 
								AND APFW.FormId = '$FORMID$' 
								AND APFW.ProgramId = '$PROGRAMID$' 
								INNER JOIN TState S 
								ON A.StateId = S.StateId 
								AND (nullif($STATEID$,0) is null or S.StateId = $STATEID$) 
								AND (nullif($REGIONID$,0) is null or S.RegionId = $REGIONID$) 
								AND (APFW.CYMonthStart <= $CYMONTHEND$ 
								AND APFW.CYMonthEnd >= $CYMONTHSTART$
								 )  
								) 
								group by M.agencyid, S.Name, S.StateID, A.Name, R.ShortName, elementid, R.RegionID, S.ShortName, R.Name  
								");
				ItemGrantSql.Replace("$DATABASENAME$", databaseName);
				ItemGrantSql.Replace("$CYMONTHSTART$", cyMonthStart);
				ItemGrantSql.Replace("$CYMONTHEND$", cyMonthEnd);
				ItemGrantSql.Replace("$ELEMENTID$", elementID);
				ItemGrantSql.Replace("$FORMID$", formID);
				ItemGrantSql.Replace("$PROGRAMID$", programID);
				ItemGrantSql.Replace("$STATEID$", stateId.ToString());
				ItemGrantSql.Replace("$REGIONID$", regionId.ToString());
				string test = ItemGrantSql.ToString();
				return ItemGrantSql;
			}

			public StringBuilder GetRegionGrantSqlForAll()
			{
				StringBuilder ItemGrantSql = new StringBuilder(@"select  Cast(R.Regionid as varchar) as AgencyID,  
								sum(cellvalue) as ReportData, 
								(Cast(left($CYMONTHEND$,4) as varchar) + Cast(ElementID as varchar)) as MappingID, 
								'' as StateName, 0 as StateID, '' as StateShortName, R.ShortName as RegionName, R.RegionID, '' as AgencyName, R.Name as RegionLongName  
								from $DATABASENAME$ M 
								inner join TRegion R 
								on R.RegionID = M.RegionID	
								where elementid in ($ELEMENTID$)  
								and cymonth between $CYMONTHSTART$ and $CYMONTHEND$ 
								AND AgencyId IN 
								(SELECT APFW.AgencyId 
								FROM TAgency_Program_FormWhen APFW 
								INNER JOIN TAgency A 
								ON APFW.AgencyId = A.AgencyId 
								AND APFW.FormId = '$FORMID$' 
								AND APFW.ProgramId = '$PROGRAMID$' 
								INNER JOIN TState S 
								ON A.StateId = S.StateId 
								AND (nullif($REGIONID$,0) is null or S.RegionId = $REGIONID$) 
								AND (APFW.CYMonthStart <= $CYMONTHEND$ 
								AND APFW.CYMonthEnd >= $CYMONTHSTART$
								 )  
								) 
								group by R.ShortName, ElementID, R.RegionID, R.Name");
				ItemGrantSql.Replace("$DATABASENAME$", databaseName);
				ItemGrantSql.Replace("$CYMONTHSTART$", cyMonthStart);
				ItemGrantSql.Replace("$CYMONTHEND$", cyMonthEnd);
				ItemGrantSql.Replace("$ELEMENTID$", elementID);
				ItemGrantSql.Replace("$FORMID$", formID);
				ItemGrantSql.Replace("$PROGRAMID$", programID);
				ItemGrantSql.Replace("$REGIONID$", regionId.ToString());
				return ItemGrantSql;
			}
			public StringBuilder GetUSAGrantSqlForAll()
			{
				StringBuilder ItemGrantSql = new StringBuilder(@"select  '00' as AgencyID, 
								sum(cellvalue) as ReportData, 
								(Cast(left($CYMONTHEND$,4) as varchar) + Cast(ElementID as varchar)) as MappingID, 
								'' as StateName, 0 as StateID, '' as StateShortName, 'USA' as RegionName, 0 as RegionID, '' as AgencyName, '' as RegionLongName 
								from $DATABASENAME$ M 
								where elementid in ($ELEMENTID$) 
								and cymonth between $CYMONTHSTART$ and $CYMONTHEND$ 								
								AND AgencyId IN 
								(SELECT APFW.AgencyId 
								FROM TAgency_Program_FormWhen APFW 
								INNER JOIN TAgency A 
								ON APFW.AgencyId = A.AgencyId 
								AND APFW.FormId = '$FORMID$' 
								AND APFW.ProgramId = '$PROGRAMID$' 
								INNER JOIN TState S 
								ON A.StateId = S.StateId 
								AND (nullif($REGIONID$,0) is null or S.RegionId = $REGIONID$) 
								AND (APFW.CYMonthStart <= $CYMONTHEND$ 
								AND APFW.CYMonthEnd >= $CYMONTHSTART$
								 )  
								) 
								group by ElementID");
				ItemGrantSql.Replace("$DATABASENAME$", databaseName);
				ItemGrantSql.Replace("$CYMONTHSTART$", cyMonthStart);
				ItemGrantSql.Replace("$CYMONTHEND$", cyMonthEnd);
				ItemGrantSql.Replace("$ELEMENTID$", elementID);
				ItemGrantSql.Replace("$FORMID$", formID);
				ItemGrantSql.Replace("$PROGRAMID$", programID);
				ItemGrantSql.Replace("$REGIONID$", regionId.ToString());
				return ItemGrantSql;
			}
			
			#endregion
			
			#region functions to generate mapping datatable with element id associated with row and col
			
			private void PopulateIATypeArray()
			{
				string[]  agencyTypeArray = agencyTypeString.Split(new char[] {','});
				iaTypeArray = new ArrayList();
				foreach(string agencyType in agencyTypeArray)
				{
					string newagencyType = agencyType.Replace("'","").ToString();
					iaTypeArray.Add(agencyType.Replace("'","")+","+"true");
				}				
			}

			private ArrayList mappingIDCellArray(string intervalTime, string elementID, int row, int col)
			{
				ArrayList mappingIDCellArray = new ArrayList();
				string mappingID = intervalTime + elementID;
				mappingIDCellArray.Add(mappingID);
				mappingIDCellArray.Add(row);
				mappingIDCellArray.Add(col);
				return mappingIDCellArray;			
			}

			private ArrayList PopulateMappingIDArray(ArrayList timeArray, ArrayList ElementRowColList)
			{
				ArrayList PMappingIDArray = new ArrayList();
				char[] splitter  = {','};
				string elementID, timeString, loadToRange;
				int row, col;
				int rowNum, colNum;
				string [] ElementString, TimeArrayString;
                
				for (int i = 0; i < ElementRowColList.Count; i++)
				{			
					ElementString =ElementRowColList[i].ToString().Split(splitter);
					elementID = ElementRowColList[i].ToString().Split(splitter)[0];
					row = Convert.ToInt16(ElementRowColList[i].ToString().Split(splitter)[1]);
					col = Convert.ToInt16(ElementRowColList[i].ToString().Split(splitter)[2]);


					if (ElementString.Length<=3)
					{  
						for (int j = 0; j < timeArray.Count; j++)
						{	
							TimeArrayString =timeArray[j].ToString().Split(splitter);
							timeString = timeArray[j].ToString().Split(splitter)[0];
							loadToRange = timeArray[j].ToString().Split(splitter)[1];
							if (loadToRange=="false")
							{
								//PMappingIDArray.Add(mappingIDCellArray(timeString,elementID,row,col));
								PMappingIDArray.Add(mappingIDCellArray(cyMonthEnd.Substring(0,4).ToString(),elementID,row,col));
							}
						}
					}
					else 
					{
						rowNum = Convert.ToInt16(ElementRowColList[i].ToString().Split(splitter)[3]);
						colNum = Convert.ToInt16(ElementRowColList[i].ToString().Split(splitter)[4]);
						//for (int j = 0; j < timeArray.Count; j++)
						//{							
						for (int a = 0; a < rowNum; a++)
						{
							for (int b = 0; b < colNum ; b++)
							{
								string ttest = timeArray[b].ToString();
								string elementIDtest = ElementRowColList[i].ToString().Split(splitter)[0];
								int rowtest = Convert.ToInt16(ElementRowColList[i].ToString().Split(splitter)[1])+a;
								int coltest = Convert.ToInt16(ElementRowColList[i].ToString().Split(splitter)[2])+b;
								TimeArrayString =timeArray[b].ToString().Split(splitter);
								timeString = timeArray[b].ToString().Split(splitter)[0];
								loadToRange = timeArray[b].ToString().Split(splitter)[1];
								if (loadToRange=="true")
								{
									PMappingIDArray.Add(mappingIDCellArray(timeString,elementID,row+a,col+b));
								}
							}
						}
						//}

					}
					
					//PopulateMappingIDArray.Add(mappingIDCellArray(timeArray[i].ToString(),elementID,row,col+i));
				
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