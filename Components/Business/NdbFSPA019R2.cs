using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Collections;
using System.Diagnostics;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbFSPA019R2: NdbReport{

		#region Report data member 
		
		string FYHeader=""; string dateStr=""; string timeStr="";
		int    timeId=0; int workSheetCount=1; 
		double[] nullArray;

		string prevProgram, prevState, prevRegion, prevLookupId;
		string curProgram, curState, curRegion, curLookupId;
		string[] regionName = new string[] {"Northeast Region","Mid-Atlantic Region","Southeast Region","Midwest Region","Southwest Region","Mountain Plains","Western Region"};
		string[] regionShortName = new string[] {"NERO","MARO","SERO","MWRO","SWRO","MPRO","WRO"};


		Double[,] regionColumnValue = new Double[10,6];//starts [0,0]
		string[]    regionProgram = new string[10];
		int  regionProgramCount;

		Double[,] usColumnValue = new Double[10,6];//starts [0,0]
		string[]   usProgram = new string[10];
		int  usProgramCount;

		Double[,] stateColumnValue = new Double[10,6];//starts [0,0]
		string[]    stateProgram = new string[10];
		int  stateProgramCount, stateRowIndex, lookupIdCount;
		double prevTotal;

		#endregion
		public NdbFSPA019R2() {
			this.ReportName = "FSPA019R2";
		}

		protected void Init(){
			xlApp = new SAExcelApplication();
			lookup = new Lookup();
			GetLocationList();
			GetTimeList();
			prevProgram=""; prevState=""; prevRegion="";
			dateStr = "DATE: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			timeStr = "TIME: "+ DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("HH:mm:ss");
			usProgramCount=0;
		}

		public override SAExcelApplication GenerateWorkBook(){
			Init();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA019R2.xlsx",false);
			Process();
            //xlApp.wb.Worksheets[0].Visibility = SoftArtisans.OfficeWriter.ExcelWriter.Worksheet.SheetVisibility.Hidden;
			return xlApp;
		}

		protected void Process(){

			DataSet dsAll = getAllData();
			int     rowCount = dsAll.Tables[0].Rows.Count;
			if (rowCount < 1) {
				xlApp.Worksheets[1].Cells[11,1].Value ="There is no data.";
				xlApp.Worksheets[1].Cells[11,1].Format.Font.Bold = 1;
				return;
			}

			for (int i =0; i<rowCount; i++){

				DataRow dr = dsAll.Tables[0].Rows[i];
				curRegion = dr[7].ToString();
				curState = dr[6].ToString();
				curProgram = dr[1].ToString().Substring(4,3);

				if(curRegion!=prevRegion){
					summarizePrevRegion();
					resetRegionData();
				}
				if(curState!=prevState){
					summarizePrevState();
					createNewSheet(Convert.ToInt32(curRegion),dr[5].ToString());
					resetStateData();
				}
				if(curProgram!=prevProgram){
					summarizePrevProgram();
					resetProgramData();
				}
				populateStateDataRow(xlApp.Worksheets[workSheetCount], dr, ref stateColumnValue);
			}

			summarizePrevRegion();
			createNewSheet(0,"");
			writeBlock(usColumnValue,usProgram, usProgramCount, "NATIONAL TOTAL");
			if (rowCount >1) 
				xlApp.Worksheets.workSheets.Delete(0);
		}

		protected void populateDataRow(SAWorksheet sheet, int row, string colString, double[] colData, ref double[] colTotal){

			double total1 = colData[0] + colData[1];
			double total2 = colData[2] + colData[3];
//			sheet.Cells[row,1].Value = colString;
			sheet.Cells[row,1].Value = ConvertDisplay.SwitchDisplay(colString, 0, "");

			sheet.Cells[row,3].Value=colData[0];
			sheet.Cells[row,4].Value=colData[1];
			sheet.Cells[row,5].Value=total1;
			sheet.Cells[row,6].Value = (colData[5]>0)?((total1-colData[5])*100/colData[5]):0;
			sheet.Cells[row,7].Value=colData[2];
			sheet.Cells[row,8].Value=colData[3];
			sheet.Cells[row,9].Value=total2;
			sheet.Cells[row,10].Value=colData[4];
			sheet.Cells[row,11].Value=(total1>0)?colData[4]/total1:0;
			sheet.Cells[row,12].Value=(total2>0)?colData[4]/total2:0;

			if(colTotal != null)
				for (int i=0; i<6; i++)
					colTotal[i]+=colData[i];
			formatRow(sheet, row, (colTotal !=null)?false:true);
		}

		protected void populateStateDataRow(SAWorksheet sheet, DataRow dr, ref double[,] colTotal){

			curLookupId = dr[3].ToString();
			if(curLookupId != prevLookupId) {stateRowIndex ++; prevLookupId = curLookupId;prevTotal=0;lookupIdCount++;}

			double tmp;
			sheet.Cells[stateRowIndex,1].Value=dr[4].ToString();
			switch (dr[2].ToString().Substring(14)){
				case "4_1": 
							tmp= Convert.ToDouble(dr[8].ToString());colTotal[stateProgramCount-1,0]+=tmp; 
							sheet.Cells[stateRowIndex,3].Value=tmp;  
							tmp = Convert.ToDouble(dr[9].ToString());
							colTotal[stateProgramCount-1,5]+=tmp; prevTotal+=tmp;
							updateCalculatedCell(sheet, stateRowIndex, prevTotal);
							break;
				case "4_2":  
							tmp= Convert.ToDouble(dr[8].ToString());colTotal[stateProgramCount-1,1]+=tmp; 
							sheet.Cells[stateRowIndex,4].Value=tmp; 
							tmp = Convert.ToDouble(dr[9].ToString());
							colTotal[stateProgramCount-1,5]+=tmp;prevTotal+=tmp;
							updateCalculatedCell(sheet, stateRowIndex, prevTotal);
							break;
				case "5_1":  
							tmp= Convert.ToDouble(dr[8].ToString());colTotal[stateProgramCount-1,2]+=tmp; 
							sheet.Cells[stateRowIndex,7].Value=tmp;  
							updateCalculatedCell(sheet, stateRowIndex, prevTotal);
							break;
				case "5_2":   
							tmp= Convert.ToDouble(dr[8].ToString());colTotal[stateProgramCount-1,3]+=tmp; 
							sheet.Cells[stateRowIndex,8].Value=tmp;  
							updateCalculatedCell(sheet, stateRowIndex,prevTotal);
							break;
				case "6":     
							tmp= Convert.ToDouble(dr[8].ToString());colTotal[stateProgramCount-1,4]+=tmp; 
							sheet.Cells[stateRowIndex,10].Value=tmp;  
							updateCalculatedCell(sheet, stateRowIndex, prevTotal);
							break;
				default: break;
			}
			formatRow(sheet, stateRowIndex, false);
		}

		protected void updateCalculatedCell(SAWorksheet sheet, int row, double prevData){

			double tmp3, tmp4, tmp7, tmp8, tmp10, tmp5, tmp9;
	
			tmp3 = convertDouble((sheet.Cells[row,3].Value !=null)?(sheet.Cells[row,3].Value.ToString()):"0");
			tmp4 = convertDouble((sheet.Cells[row,4].Value !=null)?(sheet.Cells[row,4].Value.ToString()):"0");
			tmp7 = convertDouble((sheet.Cells[row,7].Value !=null)?(sheet.Cells[row,7].Value.ToString()):"0");
			tmp8 = convertDouble((sheet.Cells[row,8].Value !=null)?(sheet.Cells[row,8].Value.ToString()):"0");
			tmp10 = convertDouble((sheet.Cells[row,10].Value !=null)?(sheet.Cells[row,10].Value.ToString()):"0");
			tmp5 = tmp3 + tmp4;
			tmp9 = tmp7 + tmp8;

			sheet.Cells[row,5].Value = tmp5;
			sheet.Cells[row,6].Value =  (prevData>0)?((tmp5-prevData)*100/prevData):0;
			sheet.Cells[row,9].Value = tmp9;
			sheet.Cells[row,11].Value = (tmp5>0)?(tmp10/tmp5):0;
			sheet.Cells[row,12].Value = (tmp9>0)?(tmp10/tmp9):0;
		}

		protected void summarizePrevRegion(){

			summarizePrevState();
			if (prevRegion.Length==0) return;
			SAWorksheet regionSheet = createNewSheet(Convert.ToInt32(prevRegion), "");
			writeBlock(regionColumnValue,regionProgram, regionProgramCount,"REGIONAL TOTAL");
			updateLocationColumnData(ref usColumnValue, ref usProgram, ref usProgramCount, regionColumnValue,regionProgram, regionProgramCount);
		}

		protected void writeBlock(double[,] columnData, string[] program, int programCount, string summaryText){
			Double[] TotalColumnValue = new Double[6];
			SAWorksheet sheet = xlApp.Worksheets[workSheetCount];
			int row = 10;
			string[] programOrder={"EBT","FPK", "FSP", "GRH", "PCO", "SSI","WRI"};
			for (int j=0; j<7;j++){
				int programIndex=-1;
				for(int i= 0; i< programCount; i++)
					if(program[i]==programOrder[j]){programIndex=i; break;}
				if (programIndex >=0){
					row++;
					populateDataRow(sheet, row, program[programIndex], convertOneDimensionalArray(columnData,programIndex), ref TotalColumnValue);
				}
			}

			populateDataRow(sheet,11+programCount, summaryText, TotalColumnValue, ref nullArray);
			sheet.Cells[11+programCount,2].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);
		}

		protected void summarizePrevState(){

			summarizePrevProgram();
			if (prevState.Length==0) return;
			updateLocationColumnData(ref regionColumnValue, ref regionProgram, ref regionProgramCount, stateColumnValue, stateProgram, stateProgramCount);
			if (stateProgramCount < 2) return;
			                                                                                                                                   
			Double[] stateTotalColumnValue = new Double[6];
			string programTitle="";
			SAWorksheet stateSheet = xlApp.Worksheets[workSheetCount];
			addNewColumnHeading(xlApp.Worksheets[workSheetCount]);
			
			for(int i= 0; i< stateProgramCount; i++){
				programTitle += (","+stateProgram[i]);
				stateRowIndex++;
				populateDataRow(stateSheet, stateRowIndex, stateProgram[i], convertOneDimensionalArray(stateColumnValue,i), ref stateTotalColumnValue);
			}
			stateRowIndex++;
			if(stateProgramCount > 1)
			{
//				stateSheet.Cells[5,1].Value="Program: "+ programTitle.Substring(1);	
				stateSheet.Cells[5,1].Value="Program: "+ ConvertDisplay.SwitchDisplay(programTitle.Substring(1), 0, "");	
				stateSheet.Cells[5,1].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);
			}
			stateSheet.Cells[stateRowIndex-4-stateProgramCount,1].Value="STATE SUMMARY TOTAL of ALL PROGRAMS";
			setBoldText(stateSheet,stateRowIndex-4-stateProgramCount,1);
			populateDataRow(stateSheet, stateRowIndex, "STATE TOTAL", stateTotalColumnValue, ref nullArray);
			stateSheet.Cells[stateRowIndex,2].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);
			stateSheet.Cells[stateRowIndex-4-stateProgramCount,2].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);
			stateSheet.Cells[stateRowIndex-4-stateProgramCount,3].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);
			stateSheet.Cells[stateRowIndex-4-stateProgramCount,4].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);
		}

		protected void summarizePrevProgram(){

			if (prevProgram.Length==0) return;

			stateRowIndex++;
			SAWorksheet stateSheet = xlApp.Worksheets[workSheetCount];
//			stateSheet.Cells[stateRowIndex-4-lookupIdCount,1].Value=stateProgram[stateProgramCount-1];
			stateSheet.Cells[stateRowIndex-4-lookupIdCount,1].Value = ConvertDisplay.SwitchDisplay(stateProgram[stateProgramCount-1], 0, "");

			setBoldText(stateSheet, stateRowIndex-4-lookupIdCount,1);
			populateDataRow(stateSheet, stateRowIndex, stateProgram[stateProgramCount-1]+ " TOTAL", convertOneDimensionalArray(stateColumnValue,stateProgramCount-1), ref nullArray);
		}

		protected void resetRegionData(){
			prevRegion = curRegion;
			regionProgramCount = 0;
			resetArray(ref regionColumnValue);
			prevState="";
			prevProgram="";
		}

		protected void resetStateData(){
			prevState = curState;
			stateProgramCount = 0;
			resetArray(ref stateColumnValue);
			stateRowIndex=10;
			prevProgram="";
			prevLookupId="";
			lookupIdCount=0;
		}

		protected void resetProgramData(){
			prevProgram = curProgram;
			stateProgramCount++;
//			stateProgram[stateProgramCount-1]=curProgram;
			stateProgram[stateProgramCount-1] =ConvertDisplay.SwitchDisplay(curProgram, 0, "");

			if (stateProgramCount > 1)
				addNewColumnHeading(xlApp.Worksheets[workSheetCount]);
			prevLookupId="";
			lookupIdCount=0;
		}

		protected DataSet getAllData(){

			StringBuilder allData = new StringBuilder(@" 
				SELECT AgencyId, ProgramId, FormCellId,LookupId,ProjectArea, StateName, StateId, RegionId,
					SUM(CASE ForCYMonth WHEN $CurTime$ THEN CellValue ELSE 0 END) CurrYear,
					SUM(CASE ForCYMonth WHEN $PrevTime$ THEN CellValue ELSE 0 END) PrevYear
				FROM  DBO.FGetRecentSubmissionRow388A('388A', $PrevTime$,$CurTime$ )
				WHERE (RegionId BETWEEN -8 AND -2) 
					  AND (FormCellid like '%4[_]%' OR FormCellid like '%5[_]%' OR FormCellid like '%.6')
				GROUP BY AgencyId, ProgramId, FormCellId, LookupId, ProjectArea,StateName, StateId, RegionId
				ORDER BY RegionId, StateId ASC, ProgramId, LookupId
			");

			int prevTime = ((timeId % 100)==7)?(timeId-6):(timeId-94);
			allData.Replace("$PrevTime$", Convert.ToString(prevTime));
			allData.Replace("$CurTime$", Convert.ToString(timeId));
			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, allData.ToString());
		}

		protected override void GetTimeList() {

			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			timeId = Convert.ToInt32(timeStr);
			FYHeader = ((timeStr.Substring(4,2) == "07")?"JULY ":"JANUARY ")+timeStr.Substring(0,4);
		}

		protected override void GetLocationList() {
		}


		#region Utility 
		protected void formatRow(SAWorksheet sheet, int row, bool summaryLine) {

			sheet.Cells[row,3].Format.Number = "#,##0";
			sheet.Cells[row,3].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			sheet.Cells[row,4].Format.Number = "#,##0";
			sheet.Cells[row,4].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			sheet.Cells[row,5].Format.Number = "#,##0";
			sheet.Cells[row,6].Format.Number = "0.00";
			sheet.Cells[row,7].Format.Number = "#,##0";
			sheet.Cells[row,7].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			sheet.Cells[row,8].Format.Number = "#,##0";
			sheet.Cells[row,8].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaRight;
			sheet.Cells[row,9].Format.Number = "#,##0";
			sheet.Cells[row,10].Format.Number = "$#,##0";
			sheet.Cells[row,11].Format.Number = "$#,##0.00";
			sheet.Cells[row,12].Format.Number = "$#,##0.00";

			if(summaryLine){
				setBoldText(sheet, row, 1);
				setBorderLine(sheet, row);
			}
		}

		protected void setBoldText(SAWorksheet sheet, int row, int column){
			sheet.Cells[row,column].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightGray);
			sheet.Cells[row,column].Format.Font.Bold = 1;
		}

		protected void setBoldCenterText(SAWorksheet sheet, int row, int column, string text, int high, int width){
			sheet.Cells[row,column].Value = text;
			sheet.Cells[row,column].Format.HorizontalAlignment = SACellHorizontalAlignment.sahaCenter;
			sheet.Cells[row,column].Format.VerticalAlignment  = SACellVerticalAlignment.savaCenter;
			sheet.Cells[row,column].Format.Font.Bold = 1;
			sheet.Cells[row,column].Format.WrapText = 1;
			for (int i=0; i<high; i++)
				for (int j= 0; j< width; j++){
					if (j==0)			sheet.Cells[row+i,column+j].Format.set_BorderLineStyle(SACellBorderIndex.sabpLeft, SABorderLineStyle.sadgThin);
					if (j==(width-1))	sheet.Cells[row+i,column+j].Format.set_BorderLineStyle(SACellBorderIndex.sabpRight, SABorderLineStyle.sadgThin);
					if (i==0)			sheet.Cells[row+i,column+j].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
					if (i==(high-1))    sheet.Cells[row+i,column+j].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
				}

		}

		protected void setBorderLine(SAWorksheet sheet, int row){
			for (int col=1; col<=12; col++) {
				sheet.Cells[row,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgThin);
				sheet.Cells[row,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgThin);
			}
		}

		protected void resetArray( ref double[,] _source){
			int _height = _source.GetUpperBound(0) + 1;
			int _width = _source.GetUpperBound(1) + 1;
			for(int i =0; i< _height; i++)
				for (int j =0; j< _width; j++)
					 _source[i,j]=0;
		}

		protected double[] convertOneDimensionalArray(double[,] _source, int line ) {
			int _height = _source.GetUpperBound(0) + 1;
			int _width = _source.GetUpperBound(1) + 1;
			double[] Destination = new double[6];
             
			for (int i = 0; i < 6; i++) {                                
				Destination[i] = _source[line, i ];                
			}
			return Destination;
		}

		protected SAWorksheet createNewSheet(int regionId, string stateName){

			//if (!(prevState.Length == 0 && regionId == -8)) 
			xlApp.Worksheets[1].Copy();
			workSheetCount++;
			SAWorksheet sheet = xlApp.Worksheets[workSheetCount];
			sheet.ShowGridlines = 0;
			sheet.Cells[1,12].Value = dateStr;
			sheet.Cells[2,12].Value = timeStr;
			sheet.Cells[4,5].Value = FYHeader;
			sheet.Cells[4,1].Value = "";
			sheet.Cells[5,1].Value = "";
			sheet.Cells[7,1].Value = "";

			if (regionId < 0){
				sheet.Cells[3,1].Value = "Region: "+regionName[regionId+8];
				if ( stateName.Length>0) {
					sheet.Cells[4,1].Value = "State: "+stateName; 
					sheet.Name= lookup.GetStateShortName(stateName);
				}else
					sheet.Name = regionShortName[regionId+8];
			}else{
				sheet.Cells[3,1].Value = "National";
				sheet.Name="US";
			}

            //for ( int row = 11; row<300;row++)
            //    for (int col=1;col<=12;col++) {
            //        sheet.Cells[row,col].Value = "";
            //        sheet.Cells[row,col].Format.Font.Bold = 0;
            //        sheet.Cells[row,col].Format.BackgroundColor = sheet.Cells[1,1].Format.BackgroundColor;
            //        sheet.Cells[row,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, SABorderLineStyle.sadgNone);
            //        sheet.Cells[row,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpBottom, SABorderLineStyle.sadgNone);
            //    }

			sheet.Cells[5,1].Format.BackgroundColor = sheet.Cells[1,1].Format.BackgroundColor;
			sheet.Cells[7,1].Format.BackgroundColor = sheet.Cells[1,1].Format.BackgroundColor;
			sheet.PageSetup.SetPrintTitleRows(1,10);
			return sheet;
		}

		protected double convertDouble(string str){
			if (str.Length>0) return Convert.ToDouble(str); else return 0;
		}
		protected void addNewColumnHeading(SAWorksheet sheet){

			if (stateProgramCount ==0) return;

			int startLine = stateRowIndex +4;

			sheet.Cells.MergeCells(startLine, 10, 1, 3);
			setBoldCenterText(sheet,startLine,10, "ISSUANCE DATA",1,3);
			sheet.Cells.MergeCells(startLine, 3, 1, 7);
			setBoldCenterText(sheet,startLine,3, "PARTICIPATION DATA", 1, 7);


			startLine++;
			sheet.Cells.set_RowHeight(startLine, 18);
			sheet.Cells.set_RowHeight(startLine+1, 18);
			sheet.Cells.MergeCells(startLine,11,1,2);
			setBoldCenterText(sheet,startLine,11, "AVERAGE ISSUANCE",1,2);
			sheet.Cells.MergeCells(startLine,10,2,1);
			setBoldCenterText(sheet,startLine,10,  "VALUE OF ISSUANCE",2,1);
			sheet.Cells.MergeCells(startLine,7,1,3);
			setBoldCenterText(sheet,startLine,7, "NUMBER OF HOUSEHOLDS",1,3);
			sheet.Cells.MergeCells(startLine,6,2,1);
			setBoldCenterText(sheet,startLine,6, "PERSONS PRIOR/CUR % Change",2,1);
			sheet.Cells.MergeCells(startLine, 3, 1, 3);
			setBoldCenterText(sheet,startLine,3, "NUMBER OF PERSONS", 1, 3);
			sheet.Cells.MergeCells(startLine-1,1,3,2);
			setBoldCenterText(sheet,startLine-1,1, "PROJECT AREA",3,2);





			startLine++;;
			setBoldCenterText(sheet,startLine,3, "P.A.",1,1);
			setBoldCenterText(sheet,startLine,4, "NON - P.A.",1,1);
			setBoldCenterText(sheet,startLine,5, "TOTAL",1,1);
			setBoldCenterText(sheet,startLine,7, "P.A.",1,1);
			setBoldCenterText(sheet,startLine,8, "NON - P.A.",1,1);
			setBoldCenterText(sheet,startLine,9, "TOTAL",1,1);
			setBoldCenterText(sheet,startLine,11, "PERSONS",1,1);
			setBoldCenterText(sheet,startLine,12, "HOUSEHOLDS",1,1);

			stateRowIndex = startLine;
		}

		protected void updateLocationColumnData(ref double[,] locationData, ref string[] locationProgram, ref int locationCount, double[,] sourceData, string[] sourceProgram, int sourceCount){

			for(int i = 0; i<sourceCount; i++){
				int programIndex = updateProgram(ref locationProgram, ref locationCount, sourceProgram[i]);
				for (int j= 0; j < 6; j++)
					locationData[programIndex,j] += sourceData[i,j];
			}
		}

		protected int updateProgram(ref string[] locationProgram, ref int programCount, string programId){

			for(int i =0; i< programCount; i++)
				if (locationProgram[i]==programId) return i;

			programCount++;

			locationProgram[programCount-1]=programId;

			return (programCount-1);
		}

		#endregion
	}
}
