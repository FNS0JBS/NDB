using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbEARSR8 : NdbEARSR178 {

		protected int rankCount = 4;
		protected string othersCode = "Others";

		protected override void Init(){
			this.ReportName = "EARS R8";
			this.TemplateFileName="EARSR8.xlsx";
			timeTitleColumnIndex=9;
			yearTitleColumnIndex=3;
			noDataNoteRow = 5;
		}


		protected override void BuildMap(){
			base.BuildMap();
			formColumnMap.Add("6", 4); formRowMap.Add("6",7);
			formColumnMap.Add("7", 8); formRowMap.Add("7",7);
		}



		protected override void BindData(SAWorksheet sheet, string locationId){

			if ((BindSubData(sheet, locationId, "6" ) + BindSubData(sheet, locationId, "7"))<1) 
			{
				sheet.Cells[noDataNoteRow,1].Value  = "No data found.";
				sheet.Cells[noDataNoteRow,1].Format.Font.Bold = 2;
				sheet.Cells[noDataNoteRow,1].Format.Font.Color = 255;
				sheet.Cells[39,3].Value="";
				sheet.Cells[40,1].Value="";
			}
			else if(BindSubData(sheet,locationId,"7")<1)
			{
				sheet.Cells[39,3].Value="";
				sheet.Cells[40,1].Value="";
			}

		}



		private int BindSubData(SAWorksheet sheet,string locationString, string elementid){
			allData.RowFilter = "";
			allData.RowFilter = "locationId ='" + locationString+ "' AND ElementId = " + elementid;
			int countIndex = 0;
			Decimal theRest = 0;
			StringBuilder dataArray= new StringBuilder("{");
			foreach (DataRowView row in allData){
				string elementId = row["ElementId"].ToString();
				string codeName = (countIndex > rankCount-1)? othersCode:row["CodeName"].ToString();
				string cellValue = row["CellValue"].ToString();
				if(!formRowMap.ContainsKey(elementId)||!formColumnMap.ContainsKey(elementId)) continue;
				int colIndex = Convert.ToInt32(formColumnMap[elementId].ToString());
				int rowIndex = Convert.ToInt32(formRowMap[elementId].ToString()) + countIndex;
				sheet.Cells[rowIndex,colIndex].Value = codeName;
				if (countIndex < rankCount){
					dataArray.Append(cellValue + ",");
					countIndex++;
				}else{
					theRest += Convert.ToDecimal(cellValue);
				}
			}

			if (theRest>0) dataArray.Append(theRest.ToString() + ",");

			if (countIndex>0) {
				dataArray.Append("}");
				ProcessEachChart(sheet, dataArray.Replace(",}","}").ToString(), elementid, countIndex);
			}

			return countIndex;
		}



		protected void ProcessEachChart(SAWorksheet sheet, string dataArray, string elementId, int countIndex){

			int upperLeftRow, upperLeftColumn, lowerRightRow, lowerRightColumn;
			string chartTitle, categoryCellRange;
            

			int dataStartRow = 7; 
			if (elementId.Equals("6")){
				chartTitle= "Primary Content of Direct Education \n (% of agencies addressing)";
				upperLeftRow = 12; upperLeftColumn = 1; lowerRightRow = 36; lowerRightColumn=6;
				categoryCellRange = "C" + dataStartRow.ToString()+ ":C"+ Convert.ToString(dataStartRow+countIndex);
                
			}
			else{
				chartTitle= "Primary Content of Social Marketing \n (% of agencies addressing)";
				upperLeftRow = 45; upperLeftColumn = 1; lowerRightRow =69; lowerRightColumn=6;
				categoryCellRange = "C" + dataStartRow.ToString()+ ":C"+ Convert.ToString(dataStartRow+countIndex);
               
			}

            Anchor anch = sheet.worksheet.CreateAnchor(upperLeftRow, upperLeftColumn, 0, 0);
            Chart chrt = sheet.worksheet.Charts.CreateChart(ChartType.Pie.StandardPie, anch);
            SeriesCollection sc = chrt.SeriesCollection;
            sc.CategoryData = categoryCellRange;
            Series s = sc.CreateSeries(dataArray);
            //s.DataLabels.ContainsValue = true;
            s.DataLabels.ContainsValueAsPercentage =true;
          
            //s.DataLabels.ContainsValue = true;
            //s2.DataLabels.ContainsValue = true;
            //s.Name = "Administrative Costs";
            //s2.Name = "Program Delivery Costs";

            //IChart dataChart = sheet.Charts.Add(ASXChartType.saxlsPieChart, 0, upperLeftRow, upperLeftColumn, lowerRightRow, upperLeftRow);
			//ISeriesCollection dataCollection = dataChart.SeriesCollection;
			//dataChart.SeriesCollection.CategoryData = categoryCellRange;
			//dataChart.SeriesCollection.Add(dataArray,null,1);
			//dataChart.AutoScale = 0;

            

            SoftArtisans.OfficeWriter.ExcelWriter.Style stylb = sheet.worksheet.Workbook.CreateStyle();
            SoftArtisans.OfficeWriter.ExcelWriter.Font lableFont = stylb.Font;
            SoftArtisans.OfficeWriter.ExcelWriter.Font captionFont = stylb.Font;
			
			lableFont.Name ="Arial";
			lableFont.Size =10;
	
			
			captionFont.Size = 10;
			captionFont.Bold = true;

            //dataChart.Title.Text = chartTitle;
            //dataChart.Title.X = -750;
            chrt.Title.Text = chartTitle;
            chrt.Title.X = -750;
            //dataChart.ShowLegend = 1;

            //dataChart.Legend.TextFont = lableFont;
            //dataChart.Legend.Width =4000;
            //dataChart.Legend.Height =2000;
            //dataChart.Title.TextFont = captionFont;
            //dataChart.ChartArea.TextFont = lableFont;
            //dataChart.PlotArea.TextFont = lableFont;
            //dataChart.SeriesCollection[1].LabelShowValueAsPercent  = 1;

            Legend lgnd = chrt.Legend;
            lgnd.Visible = true;
            lgnd.Font = lableFont;
            lgnd.Width = 4000;
            lgnd.Height = 2000;
            chrt.Title.Font = captionFont;
            chrt.ChartArea.Font = lableFont;
            chrt.PlotArea.Font = lableFont;
            
            
		}


		protected override DataSet GetAllData(){

			string sql = GetFinalSql()
				+ @"    SELECT ElementId, LocationId, LookupId, CellValue, Substring(CodeName, 5, Len(CodeName)-3) As CodeName
						FROM @MeasureTime M INNER JOIN TProgram_Form_Code PFC ON M.LookupId = PFC.CodeId 
						WHERE CodeGroupId = '6'
						ORDER BY CellValue DESC
					"; 


			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}



		protected override string GetTempDataSql(){
			StringBuilder sql = new StringBuilder(@"
				 DECLARE @TEMP table (
                AgencyId varchar(10) NOT NULL,
                ForCYMonth int NOT NULL,
                SubmissionId decimal(14, 0) NOT NULL
                )

                INSERT INTO @TEMP
                SELECT Distinct AgencyId, ForCYMonth, SubmissionId FROM FGetRecentSubmission('759','$CYMonth$','$CYMonth$')

				DECLARE @MeasureTime table (
					ElementId int NOT NULL, LocationId varchar(10) NOT NULL, AgencyId varchar(10) NULL, StateId smallint NULL, RegionId smallint NULL, 
					TimeId varchar(6) NOT NULL, FiscalYear smallint NOT NULL, FiscalQuarter tinyint NULL, FiscalMonth tinyint NULL, 
					ProgramGroupType char(1) NULL, ProgramGroup varchar(12) NULL,  LookupId varchar(30) NULL, 
					CellValue decimal(22,4) NULL, 
					IsSystemEstimate tinyint NOT NULL, IsUserEstimate tinyint NOT NULL, IsBlend tinyint NOT NULL)

				DECLARE @MeasureTemp table (
					ElementId int NOT NULL, LocationId varchar(10) NOT NULL, AgencyId varchar(10) NULL, StateId smallint NULL, RegionId smallint NULL, 
					TimeId varchar(6) NOT NULL, FiscalYear smallint NOT NULL, FiscalQuarter tinyint NULL, FiscalMonth tinyint NULL, 
					ProgramGroupType char(1) NULL, ProgramGroup varchar(12) NULL,  LookupId varchar(30) NULL, 
					CellValue decimal(22,4) NULL, 
					IsSystemEstimate tinyint NOT NULL, IsUserEstimate tinyint NOT NULL, IsBlend tinyint NOT NULL)
				");


			sql.Append(@"INSERT INTO @MeasureTemp");
			sql.Append(GetMessageSql());
			sql.Replace("$E$", "6");sql.Replace("$R$", "");
            if(Convert.ToInt32(this.TimeIn.Substring(0,4))>2009)
			   sql.Replace("$FormCellId$", "759.200812.6.1"); 
			else 
               sql.Replace("$FormCellId$", "759.200708.6.1"); 
			

			sql.Append("  UNION ");
			sql.Append(GetMessageSql());
			sql.Replace("$E$", "7"); sql.Replace("$R$", "Row");
			 if(Convert.ToInt32(this.TimeIn.Substring(0,4))>2009)
			    sql.Replace("$FormCellId$", "759.200812.7.I"); 
			else 
                sql.Replace("$FormCellId$", "759.200708.7.I");  

			sql.Replace("$CYMonth$", this.TimeList.Substring(0,6));
			return sql.ToString();
			}


		protected string GetMessageSql(){

			 return @"
				SELECT $E$ As ElementId, S.AgencyId As LocationId, S.AgencyId, ST.StateId As StateId,
                       ST.RegionId AS RegionId,  S.ForCYMonth As TimeId, CY.FiscalYear, CY.FiscalQuarter, CY.FiscalMonth,
					   NULL As ProgramGroupType, NULL As ProgramGroup, C.CodeId AS LookupId,
					   COUNT(C.CodeId) As CellValue, 0 As IsSystemEstimated, 0 AS IsUserEstimate, 0 AS IsBlend
				FROM @TEMP S
					INNER JOIN TSubmissionDataText$R$759 SD ON S.SubmissionId = SD.SubmissionId
					INNER JOIN TProgram_Form_Code C ON CHARINDEX(C.CodeId , SD.CellValue) > 0 
                    INNER JOIN TAgency A ON S.AgencyId = A.AgencyId
                    INNER JOIN TState ST ON A.StateId = ST.StateId
                    INNER JOIN TRegion R ON ST.RegionId = R.RegionId
					INNER JOIN TCYMonth CY ON CY.CYMonth = S.ForCYMonth
				WHERE SD.FormCellID = '$FormCellId$' AND CodeGroupId = '6'
				GROUP BY S.AgencyId, ST.StateId, ST.RegionId, S.ForCYMonth, CY.Fiscalyear, CY.FiscalQuarter, CY.FiscalMonth, C.CodeId
			";
		}


	}
}
