#region File_Summary
	///<summary>
	///#####################################################################
	///
	/// File Name:			NdbSS2.cs
	/// Goal:				Implement CER 1404 to develop a new report for 
	///						generating SS2 RawData
	/// Summary:			Add ability to generate SS2 Raw Data
	/// Aurthor:			Xiuping Xu add some code to handle SS2 Raw Data
	/// Date:				08/15/2007
	/// Category:			Apply where any SS2 appear in the system
	/// Related Form:		
	/// Related Elements:	
	///	Element Details:	
	///	Descrption:			If the user select "Get Report", run report
	///						If the "Get RawData" selected, run new report
	///						implement CER 1414
	///	Action:				Add more code to handle the case for generating
	///						SS2 RawData report					
	///	
	/// History:			First Version: 08/15/2007
	/// 
	///####################################################################
	///</summary>
#endregion File_Summary

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

using System.Web;

namespace Ndb8.Business 
{
	/// <summary>
	/// Summary description for FSP17.
	/// </summary>
	public class NdbSS2 : NdbSS
	{

		protected int rowCounter = 0, elementCounter = 0;

		public NdbSS2()
		{
			this.reportId = "SS2";
		}

		public override void openTemplate()
		{
			if (Int32.Parse(this.LocationList) == 0)
				GenerateTemplate(true);
			else
            	GenerateTemplate(false);
			return;
		}

		public override void setDataSource()
		{
			DataSet[] dsTable = new DataSet[17];

			//new definitions
			SAWorksheet sheet;
			int rowInt = 2, columnInt = 1, columnNum = 0, rowNum = 0, offsetInt = 0, 
				EIDInt = 0, ENUM = 0, counterInt = 0;
			string SS2RawDataString = "", showDateString = "";
			string[] elementArray = this.ElementList.Split(new Char[] {','});
			string [] elementNameArray = new string [elementArray.Length];
			bool hasDataBool = false;

			//get element number
			elementCounter = elementArray.Length - 1; 

			//SS2RawDataString = System.Web.HttpContext.Current.Session["SS2RawData"].ToString();
			SS2RawDataString = (System.Web.HttpContext.Current.Session["SS2RawData"]==null)?"false":System.Web.HttpContext.Current.Session["SS2RawData"].ToString();

			//for SS2 Raw Data, retrieving data and generating spreadsheet here
			if (SS2RawDataString == "true")
			{
				xlApp = new SAExcelApplication();
				xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SS2RawData.xlsx", false);

				sheet = xlApp.Worksheets[1];
				
				//convert quarterly month
				if (this._timeIn.ToString().IndexOf("Q") > 0)
				{
					if (this._timeIn.ToString().IndexOf("Q1") > 0)
						showDateString = Convert.ToString(Convert.ToInt32(_timeIn.ToString().Substring(0, 4)) - 1) + "12";
					else if (this._timeIn.ToString().IndexOf("Q2") > 0)
						showDateString = (this._timeIn.ToString().Replace(",", "")).Replace("Q2", "03").Trim();
					else if (this._timeIn.ToString().IndexOf("Q3") > 0)
						showDateString = (this._timeIn.ToString().Replace(",", "")).Replace("Q3", "06").Trim();
					else if (this._timeIn.ToString().IndexOf("Q4") > 0)
						showDateString = (this._timeIn.ToString().Replace(",", "")).Replace("Q4", "09").Trim();
				}
				else
					showDateString = this._timeIn.ToString().Replace(",", "").Trim();

				//get all the element names and save into the array for later use
				for (int i = 0; i < elementArray.Length - 1; i++)
					if (elementArray[i].ToString().Trim().Length > 0 )
					{
						ENUM++;
						elementNameArray[i] = lookup.displayElement(elementArray[i]);
					}
				sheet.PageSetup.SetPrintTitleRows(1, 1);  
			}
			else
				sheet = null;

			if (Int32.Parse(this.LocationList) == 0)
			{
				for ( int i = -8 ; i <= -1; i++)
				{
					if (this.reportId.Equals("SS2"))
						dsTable[(8+i)*2] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDynamicElements(i, true));
					else
						dsTable[(8+i)*2] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDynamicElements(i, true,true));

					addDataSource(dsTable[(8+i)*2]);
					dsTable[1+(8+i)*2] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDynamicElements(i, false));
					addDataSource(dsTable[1+(8+i)*2]);
					
					//count how many line used on the sheet
					if (dsTable[(8 + i)* 2].Tables[0].Rows.Count > 0)
						rowCounter = rowCounter + dsTable[(8 + i)* 2].Tables[0].Rows.Count + 1; 
					else
						rowCounter = rowCounter + dsTable[(8 + i)* 2].Tables[0].Rows.Count + 2; 

					//handle SS2 Raw Data
					if (SS2RawDataString == "true")
					{
						columnNum = dsTable[(8+i)*2].Tables[0].Columns.Count;
						rowNum = dsTable[(8+i)*2].Tables[0].Rows.Count;
						counterInt = 0;
					
//						if (rowNum == 0)
//						{
//							sheet.Cells.MergeCells(3, 1, 1, 2);
//							sheet.Cells[3, 1].Format.Font.Bold = 1;
//							sheet.Cells[3, 1].Format.Font.Color = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Red);
//							sheet.Cells[3, 1].Value  = "No data found for this criteria"; 
//						}

						//presenting data to worksheet
						for (int ROW = 0; ROW < rowNum; ROW++)
						{
							for (int COLUMN = 1; COLUMN < columnNum; COLUMN+=2)
							{
								if (!hasDataBool)
									hasDataBool = true;

								if ((counterInt % ENUM) == 0)		
									EIDInt = 0;

								counterInt++;

								offsetInt = dsTable[(8 + i) * 2].Tables[0].Rows[ROW][0].ToString().IndexOf(" "); 
								sheet.Cells [rowInt, columnInt].Value = dsTable[(8 + i) * 2].Tables[0].Rows[ROW][0].ToString().Substring(0, offsetInt).ToString();
								sheet.Cells [rowInt, columnInt + 1].Value = dsTable[(8 + i ) * 2].Tables[0].Rows[ROW][0].ToString().Substring(offsetInt).Trim();
								sheet.Cells [rowInt, columnInt + 2].Value = showDateString;
								sheet.Cells [rowInt, columnInt + 3].Value = elementNameArray[EIDInt];
								sheet.Cells [rowInt++, columnInt + 4].Value = dsTable[(8 + i) * 2].Tables[0].Rows[ROW][COLUMN].ToString();

								EIDInt++;
							}
						}
					}
				}
				if (SS2RawDataString == "true")
				{
					if (!hasDataBool)
					{
						sheet.Cells.MergeCells(3, 1, 1, 2);
						sheet.Cells[3, 1].Format.Font.Bold = 1;
						sheet.Cells[3, 1].Format.Font.Color = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Red);
						sheet.Cells[3, 1].Value  = "No data found for this criteria"; 
					}
				}

				rowCounter = rowCounter + dsTable[1].Tables[0].Rows.Count;

				dsTable[16] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDynamicElements(0, false));
				addDataSource(dsTable[16]);
			}
			else 
			{
				if (this.reportId.Equals("SS2"))
				{
					string Id;
					dsTable[0] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDynamicRS(true));
					addDataSource(dsTable[0]);
					dsTable[1] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDynamicRS(false));
													
					if (dsTable[1].Tables[0].Rows.Count > 0)
					{
						Id = Convert.ToString(dsTable[1].Tables[0].Rows[0][0]);
						string name = lookup.GetName(Int32.Parse(Id));
						dsTable[1].Tables[0].Rows[0][0] = name;
					}
					addDataSource(dsTable[1]);
                    rowCounter = rowCounter + dsTable[0].Tables[0].Rows.Count;
					if (SS2RawDataString == "false")
					{
						if (dsTable[0].Tables[0].Rows.Count < 1 && dsTable[1].Tables[0].Rows.Count < 1)
							xlw.set_DataSource("None", 10, "No data found for this criteria");
						else 
							xlw.set_DataSource("None", 10, "");
					}
					else	//handle SS2 Raw Data
					{
						columnNum = dsTable[0].Tables[0].Columns.Count;
						rowNum = dsTable[0].Tables[0].Rows.Count;

						if (rowNum == 0)
						{
							sheet.Cells.MergeCells(3, 1, 1, 2);
							sheet.Cells[3, 1].Format.Font.Bold = 1;
							sheet.Cells[3, 1].Format.Font.Color = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.Red);
							sheet.Cells[3, 1].Value  = "No data found for this criteria"; 
						}

						//presenting the data
						for (int ROW = 0; ROW < rowNum; ROW++)
							for (int COLUMN = 1; COLUMN < columnNum; COLUMN+=2)
							{
								if ((counterInt % ENUM) == 0)		
									EIDInt = 0;

								counterInt++;

								offsetInt = dsTable[0].Tables[0].Rows[ROW][0].ToString().IndexOf(" "); 
								sheet.Cells [rowInt, columnInt].Value = dsTable[0].Tables[0].Rows[ROW][0].ToString().Substring(0, offsetInt).Trim();
								sheet.Cells [rowInt, columnInt + 1].Value = dsTable[0].Tables[0].Rows[ROW][0].ToString().Substring(offsetInt).Trim();
								sheet.Cells [rowInt, columnInt + 2].Value = showDateString;	
								sheet.Cells [rowInt, columnInt + 3].Value = elementNameArray[EIDInt];
								sheet.Cells [rowInt++, columnInt + 4].Value = dsTable[0].Tables[0].Rows[ROW][COLUMN].ToString();

								EIDInt++;
							}
					}

					//dsTable[16] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDynamicRS(false));
					//addDataSource(dsTable[16]);
				}
			}

			if (SS2RawDataString == "false")	//for non-SS2 Raw Data
			{
				xlw.set_DataSource("TIME",10,"Printed: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString());
				xlw.set_DataSource("TITLE", 10, getTimeDescription(this.TimeList));

				xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
				xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

				setElementsColumn();
			}
			else	//for SS2 Raw Data
			{
                
                // sheet.Cells.MergeCells(++rowInt, columnInt, 2, 5);
                
				sheet.Cells[rowInt, columnInt].Format.VerticalAlignment = SACellVerticalAlignment.savaTop;;
				sheet.Cells[rowInt, columnInt].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaJustify;
//				sheet.Cells[rowInt, columnInt].Value = "* Yearly is YYYY (FY), and quarterly or monthly is YYYYMM where YYYY is the calendar year and MM is the ending month of the period. Notice you wont be able to tell quarterly from month data based on the value of this field."; 
			}

			return;
		}
		
		public override void outputReport() 
		{
			xlApp = xlw.Process("out.xlsx", SAProcessMethod.saProcessOpenForScripting, 0);
			SAWorksheet sheet = xlApp.Worksheets[1];
			sheet.Cells[1,1].Value = sheet.Cells[1,1].Value.ToString().Replace("$DATABASENAME$",lookup.GetDatabaseDisplayText(DataBaseName));
			sheet.PageSetup.RightFooter = "&6Generated: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString();

			//Adjust the height of the 4th row to display column headings completely
			SARange rangeData = sheet.Cells.get_Rows(4, 1);
			rangeData.AutofitHeight();
			//Set the width of first column so names of States are displayed completely
			rangeData = sheet.Cells.get_Columns(1, 1);
			//*** ExcelWriter's AutofitWidth() method overestimates width and doesn't quite work
			//rangeData.AutofitWidth();   
			rangeData.ColumnWidth = 38;

			int printAreaLastCol = (((this.elementCount-1)*2)+1 < 8) ? 8 : ((this.elementCount-1)*2)+1;
			SAPageSetup pageSetup = sheet.PageSetup;
            if (reportId == "SS2w")
                rowCounter = 65;
            pageSetup.PrintArea = sheet.Cells.get_Range(1, 1, rowCounter+ 15, printAreaLastCol);
            //pageSetup.PrintArea = sheet.Cells.get_Columns(1, printAreaLastCol);
            //pageSetup.PrintArea = sheet.PageSetup.PrintArea.;

			formatDecimalElements();
		}
	
	
		protected override void GetTimeList() 
		{
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			this.TimeList = timeIn[0];
		}

		protected override void GetLocationList() 
		{
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
		}

		protected override void formatElementCol(int elementIndex, string formatString)
		{
			formatDecimalColumn( elementColStart+2*elementIndex, xlApp.Worksheets[1], formatString);
		}
	}

	/*public class NdbSS2w : NdbSS2 
	{
		public NdbSS2w() 
		{
			this.reportId = "SS2w";
		}
	}*/
}