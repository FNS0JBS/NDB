#region File_Summary
	///<summary>
	///########################################################################
	///
	/// File Name:			NdbSS2A.cs
	/// Goal:				Implement CER 1441 for Steve Issacsson's  
	///						reports automation
    /// Description:        Automation for report NdbSS2. Adding total 
    ///                     automated system generated estimate and Percentage
	/// Aurthor:			Xiuping Xu 
    /// History:			First Version: 12/10/2007
	/// 
	///########################################################################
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
	/// Summary description.
	/// </summary>
	public class NdbSS2A : NdbSS
	{

		protected int rowCounter = 0, elementCounter = 0;

		public NdbSS2A()
		{
			this.reportId = "SS2A";

			//set location to US anyway
			System.Web.HttpContext.Current.Session["LocationIn"] = "0,";
		}

		public override void openTemplate()
		{
            GenerateTemplate(true);

			return;
		}

		public override void setDataSource()
		{
			DataSet[] dsTable = new DataSet[17];

			//new definitions
			string[] elementArray = this.ElementList.Split(new Char[] {','});
			string [] elementNameArray = new string [elementArray.Length];

			//get element number
			elementCounter = elementArray.Length - 1; 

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
				}

				rowCounter = rowCounter + dsTable[1].Tables[0].Rows.Count;

				dsTable[16] = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetDynamicElements(0, false));
				addDataSource(dsTable[16]);
			}
			
			xlw.set_DataSource("TIME",10,"Printed: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString());
			xlw.set_DataSource("TITLE", 10, getTimeDescription(this.TimeList));

			xlw.set_DataSource("generationTime", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
			xlw.set_DataSource("Time", 65000, DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm tt"));

			setElementsColumn();

			return;
		}
		
		public override void outputReport() 
		{
			int offset = 0;
			double percentageNumberDouble = 0.0;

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
			pageSetup.PrintArea = sheet.Cells.get_Range(1, 1, 80, printAreaLastCol);
            //pageSetup.PrintArea = sheet.Cells.get_Columns(1, printAreaLastCol);

	
			//-----------------------------------
			//Added stuffs for ending of report Summary
			//show new added stuffs/Title
            //CR 2243
			sheet.Cells[rowCounter + 9, 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
			sheet.Cells[rowCounter + 9, 1].Format.Font.Bold = 1;
			sheet.Cells[rowCounter + 9, 1].Format.Font.Size = 8;
			sheet.Cells[rowCounter + 9, 1].Value = "Total Estimate";  

			sheet.Cells[rowCounter + 10, 1].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaLeft;
			sheet.Cells[rowCounter + 10, 1].Format.Font.Bold = 1;
			sheet.Cells[rowCounter + 10, 1].Format.Font.Size = 8;
			sheet.Cells[rowCounter + 10, 1].Value = "Estimate Percentage of US Total";  

			//assign values for displaying
			for (int i = 0 ; i < elementCounter; i++)
			{
				double totalValue = 0.0;

				//clear warnung message from template 
				if (rowCounter == 16)
					sheet.Cells[rowCounter + 9 + offset, 2].Value = "";
				else
					sheet.Cells[rowCounter + 7 + offset, 2].Value = "";
                
                //sheet.Cells[rowCounter + 8 + offset, 2].Value = "";
				totalValue = SumUpAValue(sheet, 2 + i * 2);

				//show number
                if (totalValue != 0.0)
                {
                    sheet.Cells[rowCounter + 9 + offset, 2 + i * 2].Value = totalValue;
                    sheet.Cells[rowCounter + 9 + offset, 2 + i * 2].Format.Number = "###,###,###,###,###";
                }
                else
                {
                    //totalValue = 0.0;
                    sheet.Cells[rowCounter + 9 + offset, 2 + i * 2].Value = "0";
                    sheet.Cells[rowCounter + 9 + offset, 2 + i * 2].Format.Number = "0";
                }

                
				sheet.Cells[rowCounter + 9 + offset, 2 + i * 2].Format.Font.Size = 8;
				sheet.Cells[rowCounter + 9 + offset, 2 + i * 2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;

				//show percentage
				if (totalValue != 0)
				{
					percentageNumberDouble = Math.Round(Math.Round(Convert.ToDouble(sheet.Cells[rowCounter + 9, 2 + i * 2].Value.ToString()), 0) / Math.Round(Convert.ToDouble(sheet.Cells[rowCounter + 4, 2 + i * 2].Value.ToString()), 0) * 100, 1); 

					sheet.Cells[rowCounter + 10 + offset, 2 + i * 2].Value = percentageNumberDouble.ToString() + "%"; 
				}
				else
					sheet.Cells[rowCounter + 10 + offset, 2 + i * 2].Value = "0.0%";

				sheet.Cells[rowCounter + 10 + offset, 2 + i * 2].Format.Font.Size = 8;
				sheet.Cells[rowCounter + 10 + offset, 2 + i * 2].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			}

			//clear warnung message from template 
            if (rowCounter == 16)
            {
                for (int i = 2; i < 100; i++)
                {
                    sheet.Cells[rowCounter + 10 + offset, i].Value = "";
                    sheet.Cells[rowCounter + 8 + offset, i].Value = "";
                    sheet.Cells[rowCounter + 9 + offset, i].Value = "";

                    sheet.Cells[rowCounter + 10 + offset, i].Format.Number = "1";
                    sheet.Cells[rowCounter + 9 + offset, i].Format.Number = "1";
                }
            }
            else
            {
                sheet.Cells[rowCounter + 7 + offset, 2].Value = "";
                sheet.Cells[rowCounter + 7 + offset, 2].Format.Number = "1";
            }
			//remove the space for previous warning message lines
			sheet.Cells.set_RowHeight(rowCounter + 6, 0);
			sheet.Cells.set_RowHeight(rowCounter + 7, 0);
            

			sheet.Cells[2, 1].Value = sheet.Cells[2, 1].Value.ToString().Replace("SS2", "SS2A");

			//--------------------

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

		//sum up a's (estimate) values
		private double SumUpAValue(SAWorksheet sheet, int ColumnNum)
		{
			double totalValue = 0;

			for(int i = 5; i < rowCounter + 5; i++)
				if ((Convert.ToString(sheet.Cells[i, ColumnNum + 1].Value).Trim() == "a") && checkAgency(sheet, i))
					totalValue = totalValue + Convert.ToDouble(sheet.Cells[i, ColumnNum].Value); 
	
			return totalValue;
		}

		//check if the row is not a summary one
		private bool checkAgency(SAWorksheet sheet, int rowNum)
		{
			int i;
			bool returnBool = true;

			try
			{
				 i = int.Parse(sheet.Cells[rowNum, 1].Value.ToString().Substring(0, 7));
			}
			catch
			{
				returnBool = false;
			}

			return returnBool;
		}
	}
}