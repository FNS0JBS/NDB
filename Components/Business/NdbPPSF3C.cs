/*
 * SNAR004R2
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbPPSF3C.cs 3     6/07/13 11:32a Jshi $
 * Preload and Public SF-3 Comparison Report (PPSF3C) 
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
using Ndb8.Business.Query;

namespace Ndb8.Business
{
	/// <summary>
	/// Summary description for NdbPPSF3C.
	/// </summary>
	public class NdbPPSF3C : NdbReport 
	{
		const int SELECTED_PRELOAD = 1;
		const int SELECTED_PUBLIC = 2;

		public NdbPPSF3C()
		{	//
			// TODO: Add constructor logic here
		}
		
		public override SAExcelApplication GenerateWorkBook() 
		{
			ReportWorksheet rptws = new ReportWorksheet();
			#region define variables
			rptws.reportName = "PPSF3C";
			rptws.templateName = "PPSF3C.xlsx";
			rptws.elementRowColList = new ArrayList();
			SetMappingElementID(rptws);			
			rptws.SetReport();
			rptws.elementID=SetElementIDList();
			//SetElementIDList(rptws);

			#endregion
			
			xlApp = new SAExcelApplication();
			xlApp.Open(getTemplateFile(rptws.templateName), false);			

			rptws.selectedType = SELECTED_PRELOAD;
			GenerateWorksheet(rptws);

			rptws.selectedType = SELECTED_PUBLIC;
			GenerateWorksheet(rptws);

			return xlApp;
		}

		private void SetMappingElementID(ReportWorksheet rptws)
		{
			// give parameters to mapping datatable with element id associated with col, row
			rptws.elementID = "30706,59004,30708,60023,30702,30703,27560,55002,60002";
			rptws.cellRangeFirstRow = 7;
			rptws.cellRangeFirstCol = 2;
			rptws.cellRangeRowNum = 1;
			rptws.cellRangeColNum = 6;
			generateElementIDMappingList(rptws);

			rptws.elementID = "1015,1715,1713,1014,1012,1013,1011,59029,59030,1044,1723,60004,1726";
			rptws.cellRangeFirstRow = 18;
			generateElementIDMappingList(rptws);

			rptws.elementID = "1075,1739,1743,1074,1072,1073,1071,59025,59026,60005";
			rptws.cellRangeFirstRow = 33;
			generateElementIDMappingList(rptws);

			rptws.elementID = "1703,1701,1702,1704";
			rptws.cellRangeFirstRow = 45;
			generateElementIDMappingList(rptws);

			rptws.elementID = "5713,5711,5705,5737,5710,59027,59028,5712,60010,3702,60012";
			rptws.cellRangeFirstRow = 51;
			generateElementIDMappingList(rptws);

			rptws.elementID = "4067,4073,4085,4704,4029,4030,60015,4902,3701,60016";
			rptws.cellRangeFirstRow = 64;
			generateElementIDMappingList(rptws);
			
			rptws.elementID = "3629,34042,55003";
			rptws.cellRangeFirstRow = 76;
			generateElementIDMappingList(rptws);

			rptws.elementID = "48755,48752,48753,48754,48026,48549,48711,48707";
			rptws.cellRangeFirstRow = 81;
			generateElementIDMappingList(rptws);
			
			rptws.elementID = "8703,8705,10021,55006,8706";
			rptws.cellRangeFirstRow = 91;
			generateElementIDMappingList(rptws);

			rptws.elementID = "16003,16702,17542,18021,55005,60008";
			rptws.cellRangeFirstRow = 98;
			generateElementIDMappingList(rptws);

			rptws.elementID = "60019,60009";
			rptws.cellRangeFirstRow = 106;
			generateElementIDMappingList(rptws);

			rptws.elementID = "50167,50161,41544,50733";
			rptws.cellRangeFirstRow = 111;
			generateElementIDMappingList(rptws);

			rptws.elementID = "50728,50727,50729,50731,50732,50730";
			rptws.cellRangeFirstRow = 117;
			generateElementIDMappingList(rptws);

			rptws.elementID = "55001,51004,51005,51003,51007,51006";
			rptws.cellRangeFirstRow = 125;
			generateElementIDMappingList(rptws);


			rptws.elementID = "87560,80521,79521,86544,81521,82521,83521,60028";
			rptws.cellRangeFirstRow = 133;
			generateElementIDMappingList(rptws);

			rptws.elementID = "60022";
			rptws.cellRangeFirstRow = 143;
			generateElementIDMappingList(rptws);

			rptws.elementID = "59117,59118";
			rptws.cellRangeFirstRow = 146;
			generateElementIDMappingList(rptws);
		}

		private string SetElementIDList()
		{
			string reportElementID;
			reportElementID = "30706,59004,30708,60023,30702,30703,27560,55002,60002,";
			reportElementID = reportElementID + "1015,1715,1713,1014,1012,1013,1011,59029,59030,1044,1723,60004,1726,";
			reportElementID = reportElementID + "1075,1739,1743,1074,1072,1073,1071,59025,59026,60005,";
			reportElementID = reportElementID + "1703,1701,1702,1704,";
			reportElementID = reportElementID + "5713,5711,5705,5737,5710,59027,59028,5712,60010,3702,60012,";
			reportElementID = reportElementID + "4067,4073,4085,4704,4029,4030,60015,4902,3701,60016,";
			reportElementID = reportElementID + "3629,34042,55003,";
			reportElementID = reportElementID + "48755,48752,48753,48754,48026,48549,48711,48707,";
			reportElementID = reportElementID + "8703,8705,10021,55006,8706,";
			reportElementID = reportElementID + "16003,16702,17542,18021,55005,60008,";
			reportElementID = reportElementID + "60019,60009,";
			reportElementID = reportElementID + "50167,50161,41544,50733,";
			reportElementID = reportElementID + "50728,50727,50729,50731,50732,50730,";
			reportElementID = reportElementID + "55001,51004,51005,51003,51007,51006,";
			reportElementID = reportElementID + "87560,80521,79521,86544,81521,82521,83521,60028,";
			reportElementID = reportElementID + "60022,";
			reportElementID = reportElementID + "59117,59118";
			return reportElementID;
		}
		#region functions to get and present data in worksheet 
		private void GenerateWorksheet(ReportWorksheet rptws)
		{
			if (rptws.selectedType == SELECTED_PRELOAD)
			{
				rptws.databaseName = "PRELOAD";
				rptws.wsNumber = 1;
				rptws.sqlString = rptws.GenerateReportSql().ToString();
				GenerateWS(rptws);
			}
			else if (rptws.selectedType == SELECTED_PUBLIC)
			{
				rptws.databaseName = "PUBLIC";
				rptws.wsNumber = 2;
				rptws.sqlString = rptws.GenerateReportSql().ToString();
				GenerateWS(rptws);
			}
			//GenerateWorksheetNameAndStyle();
		}

		private DataSet GetReportData(ReportWorksheet rptws)
		{
			string sqlString = rptws.sqlString;
			DataSet ds = getReportDataSet(rptws.sqlString);
			return ds;
		}

		private bool PresentData(ReportWorksheet rptws, DataView dv)
		{
			SAWorksheet sheet;						
			sheet = OpenExistingSheet(rptws.wsNumber);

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
			GenerateWorksheetStyle(sheet);
			return true;
		}

		private void FillReportHeader(SAWorksheet sheet, ReportWorksheet rptws)
		{
			sheet.Cells[1,7].Value = rptws.reportDate;
			sheet.Cells[2,7].Value = rptws.reportTime;
			for (int i = 0; i < rptws.timeArray.Count; i++)
			{
				sheet.Cells[4,2+i].Value="FY " + rptws.timeArray[i].ToString().Substring(0,4);				
			}
		}
		private SAWorksheet OpenExistingSheet(int sheetNumber) 
		{
			SAWorksheet sheet = xlApp.Worksheets[sheetNumber]; 
			sheet.ShowGridlines = 0;			
			return sheet; 
		}
		#endregion

		#region functions to generate worksheets

		private void GenerateWS(ReportWorksheet rptws)
		{			
			DataSet	ds = GetReportData(rptws);			
			DataTable MappedDT = rptws.InnerJoinDataTable(ds.Tables[0], rptws.mappingDT,"MappingID","MappingID");
			DataView dv = MappedDT.DefaultView;			
			PresentData(rptws, dv);
		}
		#endregion

		#region Worksheet related utility functions
		
		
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
			sheet.PageSetup.LeftFooter = FOOTER_LEFT;
			sheet.PageSetup.CenterFooter = FOOTER_CENTER;
		}

		#endregion

		#region Utility Functions
		private void generateElementIDMappingList(ReportWorksheet rptws)
		{
			char[] splitter  = {','};
			string [] elementIDArray = rptws.elementID.Split(splitter);
			string elementID;
			for (int i = 0; i < elementIDArray.Length; i++)
			{					
				elementID = elementIDArray[i].ToString().Split(splitter)[0]+","+(rptws.cellRangeFirstRow+i)+","+rptws.cellRangeFirstCol+","+rptws.cellRangeRowNum+","+rptws.cellRangeColNum;
				rptws.elementRowColList.Add(elementID);				
			}				
		}
		
		
		private DataSet getReportDataSet(string SQL)
		{
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, SQL);
		}
		private string getTemplateFile(string fileName)
		{
			return HttpContext.Current.Request.MapPath(".") + "/template/" + fileName;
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
			public int wsNumber, reportYear, selectedType;
			public int cellRangeFirstRow, cellRangeFirstCol, cellRangeRowNum, cellRangeColNum;
			public string templateName, reportName, reportDate, reportTime;			
			public string sqlString;		
			public string elementID, databaseName;
			public DataTable mappingDT;
			public ArrayList elementRowColList, timeArray;			
			#endregion

			#region functions to set report variables
			public void SetReport()
			{
				reportDate = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
				reportTime = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");
				
				GenerateTimeArray();
				// Generate Mapping DataSet with Column and Row associated with combination of time and element id
				mappingDT = new DataTable();
				mappingDT = GenerateMappingDataTable(PopulateMappingIDArray(timeArray, elementRowColList));				
			}			
			#endregion
			
			#region functions to generate SQL
			public StringBuilder GenerateReportSql()
			{
				NdbQuery ndbQuery = new NdbQuery(databaseName, elementID, GenerateTimeArray(), "0,");
				StringBuilder applicationSql = new StringBuilder();
				applicationSql.Append(ndbQuery.Sql);
				applicationSql.Append(GetDataSql());
				string sqltest = applicationSql.ToString();
				return applicationSql;
			}
			
			public StringBuilder GetDataSql()
			{
				StringBuilder getDataSql = new StringBuilder(@" Select Cellvalue as ReportData, 
						(Cast(FiscalYear as varchar) + Cast(NN.ElementID as varchar)) as MappingID 
						FROM (SELECT * FROM @MeasureTime) MM RIGHT JOIN 
						(SELECT * FROM FSplitElement('$ELEMENTID$')) NN 
						ON MM.ElementId = NN.ElementId");
				getDataSql.Replace("$ELEMENTID$", elementID);
				return getDataSql;
			}
		
			#endregion
			
			#region functions to generate mapping datatable with element id associated with row and col
			private string GenerateTimeArray()
			{
				timeArray = new ArrayList();
				string timeList="";
				string datenow = System.DateTime.Today.Date.ToString("yyyyMMdd"); //the date of generated report
			
				reportYear = Convert.ToInt32(datenow.Substring(0,4)); //report year
				int mmdd = Convert.ToInt32(datenow.Substring(4,4)); //mmdd
				
				if (mmdd<1125)
				{
					reportYear = reportYear -1;
				}				
				for (int i = 0; i < 6; i++)
				{
					timeArray.Add(reportYear-5+i + ",true");					
				}				
				for (int j = 0; j < timeArray.Count; j++)
				{
					timeList = timeList + timeArray[j].ToString();					
				}
				timeList = timeList.Replace("true","");
				timeList = timeList.Replace("false","");
				timeList = timeList.Substring(0,timeList.Length-1);
				return timeList;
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
								PMappingIDArray.Add(mappingIDCellArray(timeString,elementID,row,col));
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
								//int realcol = col+b*2;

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
