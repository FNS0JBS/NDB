/*
 * SNAR131R2
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbSNAR131R2.cs 2     6/06/13 1:23p Jshi $
 */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {

	public class NdbSNAR131R2: NdbReport {
		protected int cyMonth, startmonth;
		protected string locationId;
		int sheetNumber;
		private const int AGENCY = 0;
		private const int REGION = 1;
		private const int US = 2;

		private const int SA = 1; 
		private const int INDIAN = 2;
		private const int ALL = 3; 
		DataSet ds;DataSet dsPartA,dsPartA1,dsPartA2,dsPartC1,dsPartC2;
		DataSet dsPartB, dsPartC ;

		private string[] regionName = {"Northeast", "Mid-Atlantic", "Southeast", "Midwest","Southwest","Mountain","Western","US"};
		string con = NdbConfiguration.ConnectionString;

	
		public NdbSNAR131R2() {
			sheetNumber = 0;
		}


		public override SAExcelApplication GenerateWorkBook() {
			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR131R2.xlsx",false);

			locationId = LocationIn.Replace(",","");
			long type = Convert.ToInt64(locationId);
			if(type == 0)
				PutUS();
			else if (type < 0) 
				PutRegion(xlApp,locationId, cyMonth); 
			else if (type < 100)
				PutState(xlApp,locationId, cyMonth);
			else
				PutAgency(xlApp, locationId,locationId, cyMonth);

			return xlApp;
		}


		private void PutUS() { 
			PutTotal(xlApp, US, SA, "0", cyMonth);
			PutTotal(xlApp, US, INDIAN, "0",  cyMonth);
			PutTotal(xlApp, US, ALL,"0", cyMonth);

			for (int i = -8; i<= -2; i++) 
				PutRegion(xlApp,i.ToString(), cyMonth); 
		} 


		private void PutRegion(SAExcelApplication xl, string regionId, int cyMonth) {	
			PutTotal(xl, REGION,SA, regionId,cyMonth);
			PutTotal(xl, REGION, INDIAN, regionId,cyMonth );
			PutTotal(xl, REGION, ALL, regionId,cyMonth); 
			PutGroup(xl, SA, regionId,cyMonth); 
			PutGroup(xl, INDIAN, regionId,cyMonth); 
		} 

		private void PutTotal(SAExcelApplication xl, int location, int flag, string regionId, int cyMonth) { 
	
			SAWorksheet sheet = createOneSheet(true);

			string sheetName;

			if (location == US)
				sheetName = "U.S.";
			else
				sheetName = regionName[Convert.ToInt32(regionId)+8];

			if ( flag == SA)
				sheet.Name = sheetName +" SA"; 
			else if (flag == INDIAN )
				sheet.Name = sheetName +" ITO"; 
			else 
				sheet.Name = sheetName  + " TOTAL";
			if (cyMonth > 200009)
			dsPartA = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPartA(location,regionId,cyMonth,flag));
			else 
            {dsPartA1 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPartA1(location,regionId,cyMonth,flag));
			 dsPartA2 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPartA2(location,regionId,cyMonth,flag));}

			DataSet dsPartB = SqlAccess.ExecuteDataset(con, CommandType.Text,GetPartB(location,regionId,cyMonth,flag)); 
			DataSet dsPartC = null;
			if (cyMonth > 200009) putData(sheet, dsPartA, dsPartB, dsPartC);
			else putDataBackyears(sheet, dsPartA1, dsPartA2, dsPartB, dsPartC1, dsPartC2);

		} 


		private void PutGroup(SAExcelApplication xl, int flag, string locationId, int cyMonth) { 
	
			//if (cyMonth > 200009)
			ds = SqlAccess.ExecuteDataset(con, CommandType.Text, GetAgencyList(locationId,cyMonth,flag)); 
			DataTable table1 = ds.Tables[0];
		 
			string stName;
			string agencyId; 
			int nRowCount = table1.Rows.Count; 
			for(int index = 0; 	index < nRowCount; index ++) {
				agencyId = (string) table1.Rows[index].ItemArray.GetValue(3); 
				if (flag==SA)
					stName = (string) table1.Rows[index].ItemArray.GetValue(2); 
				else
					stName = agencyId;

				PutAgency(xl, stName, agencyId, cyMonth);
			} 
		} 
	

		private void PutAgency(SAExcelApplication xl, string sheetName, string locationId, int cyMonth) { 
			SAWorksheet sheet = createOneSheet(false);
			try{
				sheet.Name = sheetName; 
			}catch{ sheet.Name = locationId;}
		
			if (cyMonth > 200009)
				dsPartA = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPartA(AGENCY, locationId,cyMonth, AGENCY)); 
			else
			{	dsPartA1 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPartA1(AGENCY, locationId,cyMonth, AGENCY)); 
				dsPartA2 = SqlAccess.ExecuteDataset(con, CommandType.Text, GetPartA2(AGENCY, locationId,cyMonth, AGENCY)); 
			}
			
			if (cyMonth > 200009 && dsPartA.Tables[0].Rows.Count ==0) // || (dsPartA1.Tables[0].Rows.Count==0 && dsPartA2.Tables[0].Rows.Count==0))
			{
				dsPartB = SqlAccess.ExecuteDataset(con, CommandType.Text,GetPartB(AGENCY,locationId,cyMonth, AGENCY)); 
				dsPartC = SqlAccess.ExecuteDataset(con, CommandType.Text,GetPartC(locationId,cyMonth.ToString())); 
			}
			else if (cyMonth > 200009 && dsPartA.Tables[0].Rows.Count != 0){
				dsPartB = SqlAccess.ExecuteDataset(con, CommandType.Text,GetPartB(dsPartA.Tables[0].Rows[0].ItemArray.GetValue(4).ToString(), cyMonth)); 
				dsPartC = SqlAccess.ExecuteDataset(con, CommandType.Text,GetPartC(locationId,dsPartA.Tables[0].Rows[0].ItemArray.GetValue(3).ToString())); 
			}

			//For 227&498
			if (cyMonth < 200010 && (dsPartA1.Tables[0].Rows.Count==0 && dsPartA2.Tables[0].Rows.Count==0)) 
			{
				dsPartB = SqlAccess.ExecuteDataset(con, CommandType.Text,GetPartB(AGENCY,locationId,cyMonth, AGENCY)); 
				dsPartC1 = SqlAccess.ExecuteDataset(con, CommandType.Text,GetPartC1(locationId,cyMonth.ToString()));//Remarks498
				dsPartC2 = SqlAccess.ExecuteDataset(con, CommandType.Text,GetPartC2(locationId,cyMonth.ToString())); //Remarks227
			}
			else if (cyMonth < 200010 && (dsPartA1.Tables[0].Rows.Count!=0 && dsPartA2.Tables[0].Rows.Count==0)) 
			{
				dsPartB = SqlAccess.ExecuteDataset(con, CommandType.Text,GetPartB(AGENCY,locationId,cyMonth, AGENCY)); 
				dsPartC1 = SqlAccess.ExecuteDataset(con, CommandType.Text,GetPartC1(locationId,cyMonth.ToString()));//Remarks498
				dsPartC2 = SqlAccess.ExecuteDataset(con, CommandType.Text,GetPartC2(locationId,cyMonth.ToString())); //Remarks227
			}
			else if (cyMonth < 200010 && (dsPartA1.Tables[0].Rows.Count!=0 && dsPartA2.Tables[0].Rows.Count!=0)) 
			{
				dsPartB = SqlAccess.ExecuteDataset(con, CommandType.Text,GetPartB(dsPartA2.Tables[0].Rows[0].ItemArray.GetValue(4).ToString(), cyMonth)); 
				dsPartC1 = SqlAccess.ExecuteDataset(con, CommandType.Text,GetPartC1(locationId,dsPartA2.Tables[0].Rows[0].ItemArray.GetValue(3).ToString()));
				dsPartC2 = SqlAccess.ExecuteDataset(con, CommandType.Text,GetPartC2(locationId,dsPartA2.Tables[0].Rows[0].ItemArray.GetValue(3).ToString())); 
			}
			else if (cyMonth < 200010 && (dsPartA1.Tables[0].Rows.Count==0 && dsPartA2.Tables[0].Rows.Count!=0)) 
			{
				dsPartB = SqlAccess.ExecuteDataset(con, CommandType.Text,GetPartB(dsPartA2.Tables[0].Rows[0].ItemArray.GetValue(4).ToString(), cyMonth)); 
				dsPartC1 = SqlAccess.ExecuteDataset(con, CommandType.Text,GetPartC1(locationId,dsPartA2.Tables[0].Rows[0].ItemArray.GetValue(3).ToString()));
				dsPartC2 = SqlAccess.ExecuteDataset(con, CommandType.Text,GetPartC2(locationId,dsPartA2.Tables[0].Rows[0].ItemArray.GetValue(3).ToString())); 
			}
			if (cyMonth > 200009) putData(sheet, dsPartA, dsPartB, dsPartC); 
			else putDataBackyears(sheet, dsPartA1,dsPartA2,dsPartB, dsPartC1, dsPartC2); 		
		} 

	
		private void PutState(SAExcelApplication xl, string stateId, int cyMonth) {	
			PutGroup(xl, SA, stateId,cyMonth); 
			PutGroup(xl, INDIAN, stateId,cyMonth); 
		} 
	

		private SAWorksheet createOneSheet(bool IsSummaryPage) {

		if (sheetNumber > 0 ) 
				xlApp.Worksheets[sheetNumber].Copy(); 
			
			sheetNumber++; 
			SAWorksheet sheet = xlApp.Worksheets[sheetNumber]; 
            //sheet.ShowGridlines = 0;

			//Added now to clear the whole sheet before populating the next sheet.
            //int start = 5; 
            //for ( int row = start; row <= start+15; row++) 
            //{ 
            //    if( (row ==(start+1)) || (row ==(start+6))	||(row ==(start+7)) ||(row ==(start+8)) ||(row ==(start+13)) ||(row ==(start+14)) )
            //        continue; 
            //    sheet.Cells[row,3].ClearContents();
            //    sheet.Cells[row,4].ClearContents();
            //} 		
			
            //for ( int row = start+21; row <= start+32; row++) 
            //{ 
            //    sheet.Cells[row,2].ClearContents();
            //    sheet.Cells[row,3].ClearContents();
            //    sheet.Cells[row,4].ClearContents(); 
            //    sheet.Cells[row,7].ClearContents();
            //    sheet.Cells[row,8].ClearContents();
            //} 
            //sheet.Cells[start+39,3].ClearContents();
            //sheet.Cells[start+15,7].ClearContents();
            //sheet.Cells[start+15,8].ClearContents();
            ////end here to clear sheet.

			return sheet; 
		}	
		
		private void putData(SAWorksheet sheet, DataSet dsPartA, DataSet dsPartB, DataSet dsPartC) {
			if ( dsPartA.Tables[0].Rows.Count > 0 && dsPartB.Tables[0].Rows.Count > 0)
				populateData(sheet, dsPartA, dsPartB, dsPartC); 
			else
				clear(sheet);
		}
		private void putDataBackyears(SAWorksheet sheet, DataSet dsPartA1, DataSet dsPartA2, DataSet dsPartB, DataSet dsPartC1, DataSet dsPartC2) 
		{
			//if ( dsPartA1.Tables[0].Rows.Count > 0 || dsPartA2.Tables[0].Rows.Count > 0 || dsPartB.Tables[0].Rows.Count >0)
           if ( (dsPartA1.Tables[0].Rows.Count > 0 || dsPartA2.Tables[0].Rows.Count > 0) && dsPartB.Tables[0].Rows.Count >0) 
				populateDataBackyears(sheet, dsPartA1, dsPartA2, dsPartB, dsPartC1, dsPartC2); 
			else
				clear(sheet);
		}
	
		private void populateDataBackyears(SAWorksheet sheet, DataSet ds1, DataSet ds2, DataSet ds3, DataSet ds4, DataSet ds5) 
		{
			DataTable table1 = ds1.Tables[0];//Top section 227 form
			DataTable table2 = ds2.Tables[0];//Top section 498 form
			DataTable table3 = ds3.Tables[0];//Bottom section 498 form
			object[,] part2 = new 	Object[12,6];

			int nRowCount1 = table1.Rows.Count;
			int nRowCount2 = table2.Rows.Count;
			int nRowCount3 = table3.Rows.Count;
			if (nRowCount1==0 && nRowCount2==0)//check whether if top section do not have data, does it mean the bottom will not have?
				return;
			// PUT PAGE HEADER
			sheet.Cells[1,5].Value = "Date:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
			sheet.Cells[2,5].Value = "Time:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();
			//Need to work on this since related to line 217 on deciding rowcount1, 2 or 3
			//Added now to fix
			if (nRowCount1 != 0 && table1.Rows[0]["Max_Oncymonth"] != DBNull.Value) 
			{
				sheet.Cells[2,1].Value = table1.Rows[0].ItemArray.GetValue(1);
				sheet.Cells[2,3].Value = "FOR " + getTitle(table1.Rows[0].ItemArray.GetValue(2).ToString(),table1.Rows[0].ItemArray.GetValue(3).ToString());
			}
			else if ((nRowCount1 == 0) && (nRowCount2 != 0) )
			{
				sheet.Cells[2,1].Value = table2.Rows[0].ItemArray.GetValue(1);
				sheet.Cells[2,3].Value = "FOR " + getTitle(table2.Rows[0].ItemArray.GetValue(2).ToString(),table2.Rows[0].ItemArray.GetValue(3).ToString());
			}
			else if ((nRowCount1 != 0 && table1.Rows[0]["Max_Oncymonth"] == DBNull.Value) && (nRowCount2 != 0) )
			{
				sheet.Cells[2,1].Value = table2.Rows[0].ItemArray.GetValue(1);
				sheet.Cells[2,3].Value = "FOR " + getTitle(table2.Rows[0].ItemArray.GetValue(2).ToString(),table2.Rows[0].ItemArray.GetValue(3).ToString());
			}

			else {sheet.Cells[2,1].Value = "";sheet.Cells[2,3].Value = "";}

			//sheet.Cells[2,3].Value = "FOR " + getTitle(table2.Rows[0].ItemArray.GetValue(2).ToString(),table2.Rows[0].ItemArray.GetValue(3).ToString());
			
			sheet.PageSetup.RightFooter = "&6Generated: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString();
///////////////////////////////////Header over//////////////////////////////////////////////////
			if (nRowCount1 != 0)
			{
				sheet.Cells[5,3].Value = table1.Rows[0]["Food1"];
				sheet.Cells[5,4].Value = table1.Rows[0]["Nsa1"];
				sheet.Cells[7,3].Value = table1.Rows[0]["Food2a"];
				sheet.Cells[7,4].Value = table1.Rows[0]["Nsa2a"];
				sheet.Cells[8,3].Value = table1.Rows[0]["Food2b"];
				sheet.Cells[8,4].Value = table1.Rows[0]["Nsa2b"];
				sheet.Cells[9,3].Value = table1.Rows[0]["Food2c"];
				sheet.Cells[9,4].Value = table1.Rows[0]["Nsa2c"];
				sheet.Cells[10,3].Value = table1.Rows[0]["Food2d"];
				sheet.Cells[10,4].Value = table1.Rows[0]["Nsa2d"];

				sheet.Cells[14,3].Value = table1.Rows[0]["Food4a"];
				sheet.Cells[14,4].Value = table1.Rows[0]["Nsa4a"];
				sheet.Cells[15,3].Value = table1.Rows[0]["Food4b"];
				sheet.Cells[15,4].Value = table1.Rows[0]["Nsa4b"];
				sheet.Cells[16,3].Value = table1.Rows[0]["Food4c"];
				sheet.Cells[16,4].Value = table1.Rows[0]["Nsa4c"];
				sheet.Cells[17,3].Value = table1.Rows[0]["Food4d"];
				sheet.Cells[17,4].Value = table1.Rows[0]["Nsa4d"];
			}
			if (nRowCount2 != 0)
			{
				sheet.Cells[20,3].Value = table2.Rows[0]["Food6"];
				sheet.Cells[20,4].Value = table2.Rows[0]["Nsa6"];

				sheet.Cells[44,3].Value = table2.Rows[0]["FoodK"];

				sheet.Cells[20,7].Value = table2.Rows[0]["Food7and8"];
				sheet.Cells[20,8].Value = table2.Rows[0]["Nsa7and8"];
			}
			// BOTTOM SECTION
			for(int i=0; i<= 11; i++) 
				for (int j = 0; j<=5; j++) 
					part2[i,j] = table3.Rows[i].ItemArray.GetValue(j+1); 

			//Top section to get cells 21D and 22D:
            sheet.Cells[21, 4].Formula = "=IF(D19>D20,D19-D20,\"\")";
            sheet.Cells[22, 4].Formula = "=IF(D20>D19,D20-D19,\"\")";
		
			// NOTE SECTION
			object[]  part3 = new Object[12];
			int count1 = (ds4==null)?0:ds4.Tables[0].Rows.Count;
			int count2 = (ds5==null)?0:ds5.Tables[0].Rows.Count;
			int count = (ds4==null)?0:ds4.Tables[0].Rows.Count;
			
			for( int i = 0; i< count ; i++)				
			{
				if (ds4.Tables[0].Rows[i].ItemArray.GetValue(1).ToString() != "")
				{
				  part3[i] = ds4.Tables[0].Rows[i].ItemArray.GetValue(1).ToString();
					if (ds5.Tables[0].Rows[i].ItemArray.GetValue(1).ToString() !="")
				  part3[i] += "; " + ds5.Tables[0].Rows[i].ItemArray.GetValue(1).ToString();
				}                					  
			    else part3[i] = ds5.Tables[0].Rows[i].ItemArray.GetValue(1).ToString();
			}
				 					
				for ( int i = count1; i <=11; i++)
				part3[i] = ""; 

			//Bottom part to show data:
			int start=26;
			for ( int row = start; row <= start+11; row++) 
			{ 
				sheet.Cells[row,2].Value = part2[row-start,1]; 
				sheet.Cells[row,3].Value = part2[row-start,2]; 
				sheet.Cells[row,4].Value = part2[row-start,3]; 
				sheet.Cells[row,7].Value = part2[row-start,4];//col G used by col F 
				sheet.Cells[row,8].Value = part2[row-start,5]; //col H used by row 41 (I)
			} 
			//Remarks part:
			start=49;
			int strLength=0;
			for ( int row = start; row <= start+11; row++) 
			{
				sheet.Cells[row,2].Value = part3[row-start];
				strLength = part3[row-start].ToString().Length;
				if (strLength > 1)
					sheet.Cells.get_Rows(row,1).RowHeight = 12*(1+ strLength/106);
			}

		}

		private void populateData(SAWorksheet sheet, DataSet ds1, DataSet ds2, DataSet ds3) {	
			DataTable table1 = 	ds1.Tables[0]; 
			DataTable table2 = ds2.Tables[0]; 
			int nRowCount = table1.Rows.Count; 
			object[,] part1 = new Object[12, 2];
			object[,] part2 = new 	Object[12,6]; 

			if (nRowCount==0)
				return;

			// PUT PAGE HEADER
			sheet.Cells[1,5].Value = "Date:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();
			sheet.Cells[2,5].Value = "Time:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString();

			sheet.Cells[2,1].Value = table1.Rows[0].ItemArray.GetValue(1);
			sheet.Cells[2,3].Value = "FOR " + getTitle(table1.Rows[0].ItemArray.GetValue(2).ToString(),table1.Rows[0].ItemArray.GetValue(3).ToString());
            //sheet.PageSetup.RightFooter = "&6Generated: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString();

			// TOP SECTION
			for(int i = 0; i<12;i++) { 
				part1[i,0] = table1.Rows[0].ItemArray.GetValue(i*2+5); 
				part1[i,1] = table1.Rows[0].ItemArray.GetValue(i*2+6); 
			} 			
		
			// BOTTOM SECTION
			for(int i=0; i<= 11; i++) 
				for (int j = 0; j<=5; j++) 
					part2[i,j] = table2.Rows[i].ItemArray.GetValue(j+1); 
		
			// NOTE SECTION
			object[]  part3 = new Object[12];
			int count = (ds3==null)?0:ds3.Tables[0].Rows.Count;	

			for( int i = 0; i< count ; i++)
				part3[i] = ds3.Tables[0].Rows[i].ItemArray.GetValue(1); 
			for ( int i = count; i <=11; i++)
				part3[i] = ""; 

     //To display data:
			int start = 5; 
			int recordStart = 0;
			for ( int row = start; row <= start+15; row++) { 
				if( (row ==(start+1)) || (row ==(start+6))	||(row ==(start+7)) ||(row ==(start+8)) ||(row ==(start+13)) ||(row ==(start+14)) )
					continue; 
				
				sheet.Cells[row,3].Value = part1[recordStart,0]; 
				sheet.Cells[row,4].Value = 	part1[recordStart,1]; recordStart++; 
			} 

			
			sheet.Cells[start+39,3].Value = part1[recordStart,0];//(row k(44), Avg Mig part)
			sheet.Cells[start+15,7].Value = part1[recordStart+1,0];//col G used for calculation
			sheet.Cells[start+15,8].Value = part1[recordStart+1,1];//col H used for calculation
		//Bottom part to show data:
			start=26;
			for ( int row = start; row <= start+11; row++) { 
				sheet.Cells[row,2].Value = part2[row-start,1]; 
				sheet.Cells[row,3].Value = part2[row-start,2]; 
				sheet.Cells[row,4].Value = part2[row-start,3]; 
				sheet.Cells[row,7].Value = part2[row-start,4];//col G used by col F 
				sheet.Cells[row,8].Value = part2[row-start,5]; //col H used by row 41 (I)
			} 
			//Top Section: Add here for rows 21D and 22D:
            sheet.Cells[21, 4].Formula = "=IF(D19>H20,D19-H20, \"\")";
            sheet.Cells[22, 4].Formula = "=IF(H20>D19,H20-D19,\"\")";
			
		 //Remarks part:
			start=49;
			int strLength=0;
			for ( int row = start; row <= start+11; row++) {
				sheet.Cells[row,2].Value = part3[row-start];
				strLength = part3[row-start].ToString().Length;
				if (strLength > 1)
					sheet.Cells.get_Rows(row,1).RowHeight = 12*(1+ strLength/106);									
			}

//			SARange rangeData = sheet.Cells.get_Range(49,1,12,3);
//			rangeData.AutofitHeight();
		} 
	

		private void clear(SAWorksheet sheet) {
			int start = 5; 
			for ( int row = start; row <= start+15; row++) { 
				if( (row ==(start+1)) || (row ==(start+6))	||(row ==(start+7)) ||(row ==(start+8)) ||(row ==(start+13)) ||(row ==(start+14)) )
					continue; 
				sheet.Cells[row,3].ClearContents();
				sheet.Cells[row,4].ClearContents();
			} 		
			
			for ( int row = start+21; row <= start+32; row++) { 
				sheet.Cells[row,2].ClearContents();
				sheet.Cells[row,3].ClearContents();
				sheet.Cells[row,4].ClearContents(); 
				sheet.Cells[row,7].ClearContents();
				sheet.Cells[row,8].ClearContents();
			} 
			sheet.Cells[start+39,3].ClearContents();
			sheet.Cells[start+15,7].ClearContents();
			sheet.Cells[start+15,8].ClearContents();
			for ( int row = 49; row <= 60; row++) 
				sheet.Cells[row,2].ClearContents();
			
			StringBuilder tmp = new StringBuilder(sheet.Name);
			tmp.Replace("ITO", "Region INDIAN Total");
			string Name1="";
			if ((tmp.ToString().IndexOf("Region INDIAN Total") < 0) && (tmp.ToString().Length == 7))
					Name1 = GetName(sheet.Name);	
			sheet.Cells[2,1].Value =tmp.ToString() + Name1;
		}

		private string GetName(string Name)
		{
         string sql = @"select Name from tagency TA1 inner join TAgency_Program_FormWhen TA2 
on TA1.agencyid = TA2.agencyid AND TA1.agencyid = '$Name$'  and TA2.programid = 'WIC' AND (TA2.FORMID = '227' OR TA2.FORMID = '498' OR TA2.FORMID = '798') ";
			sql= sql.Replace("$Name$",Name);
			DataSet ds = SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
			string Name2 = "";
			return Name2+ds.Tables[0].Rows[0]["Name"];
		}

		//updated on Feb 15, 2006 -- JB
		private string GetPartA(int location, string locationId, int cyMonth, int flag) {
            
			StringBuilder sql;			
			sql = new StringBuilder(@" 
				SELECT $SELECTLOCATION$, 
					Max(S.OnCYMonth) Max_OnCYMonth,    
					Max(S.ForCYMonth) Max_ForCYMonth, 
					Max(S.SubmissionId) Max_SubmissionId,
					SUM(CASE WHEN (ElementId = $E1$ ) THEN CellValue ELSE NULL END),    
					SUM(CASE WHEN (ElementId = $E2$ ) THEN CellValue ELSE NULL END) ,    
					0,     
					SUM(CASE WHEN (ElementId = $E3$ )THEN CellValue ELSE NULL END) ,     
					SUM(CASE WHEN (ElementId = $E4$ ) THEN  CellValue ELSE NULL END) ,     
					SUM(CASE WHEN (ElementId = $E5$ ) THEN CellValue ELSE NULL END) ,     
					0,     
					SUM(CASE WHEN (ElementId = $E6$ ) THEN CellValue ELSE NULL END) ,     
					SUM(CASE WHEN (ElementId = $E7$ ) THEN CellValue ELSE NULL END) ,     
					SUM(CASE WHEN (ElementId = $E8$ ) THEN CellValue ELSE NULL END) ,     
					SUM(CASE WHEN (ElementId = $E9$ ) THEN CellValue ELSE NULL END) ,     
					SUM(CASE WHEN (ElementId = $E10$ ) THEN CellValue ELSE NULL END) ,     
					0,     
					SUM(CASE WHEN (ElementId = $E11$ ) THEN CellValue ELSE NULL END) ,     
					SUM(CASE WHEN (ElementId = $E12$ ) THEN CellValue ELSE NULL END) ,     
					0,     
					SUM(CASE WHEN (ElementId = $E13$ ) THEN CellValue ELSE NULL END) ,     
					SUM(CASE WHEN (ElementId = $E14$ ) THEN CellValue ELSE NULL END) ,     
					SUM(CASE WHEN (ElementId = $E15$ AND dbo.FGetCYMonth(S.ForCYMonth, PFFC.PointOfTimeId) <= S.ForCYMonth) THEN CellValue ELSE NULL END) ,     
					SUM(CASE WHEN (ElementId = $E16$ ) THEN CellValue ELSE NULL END) ,    
					SUM(CASE WHEN (ElementId = $E21$ ) THEN CellValue ELSE NULL END) , 
					0,    
					SUM(CASE WHEN (ElementId = $E19$ ) THEN CellValue ELSE NULL END) ,    
					SUM(CASE WHEN (ElementId = $E24$ ) THEN CellValue ELSE NULL END)   		
				FROM 
(
Select S1.Agencyid,S1.Programid, S1.Mostrecent,Max(S2.Revision) MaxRevision from 
(SELECT AgencyId, ProgramId, 
MAX(ForCYMonth*10000 + OnCYMonth * 100  +  CASE WHEN SUBMISSIONTYPEID = 'Close' then 1 else 0 end) MostRecent 
FROM TSubmission798 S WHERE FORCYMonth <= $CM$ and forcymonth >= $PM$ AND S.StatusId= 'P' 
GROUP BY S.AgencyId, S.ProgramId )  S1 
left outer join TSubmission798 S2 on 
S1.AGENCYID=S2.AGENCYID AND 
(S2.ForCYMonth*10000 + S2.OnCYMonth * 100 + CASE WHEN S2.SUBMISSIONTYPEID = 'Close' then 1 else 0 end) = S1.MostRecent 
and S2.StatusId='P' 
group by S1.agencyid,S1.programid, S1.Mostrecent
) 
S1 
INNER JOIN  TSubmission798 S ON S1.AgencyId = S.AgencyId 
AND S1.ProgramId = S.ProgramId AND 
(S.ForCYMonth*10000+S.OnCYMonth*100+ CASE WHEN S.SUBMISSIONTYPEID = 'Close' then 1 else 0 end ) = S1.MostRecent 
and S.Revision=S1.MaxRevision 
					INNER JOIN  TSubmissionData798 SD ON S.SubmissionId = SD.SubmissionId
					INNER JOIN TProgram_Form_FormCell PFFC ON PFFC.FormCellId = SD.FormCellId
					INNER JOIN TAgency TA ON S.AgencyId = TA.AgencyId
					INNER JOIN TState ST ON TA.StateId = ST.StateId 
					INNER JOIN TRegion R ON ST.RegionId = R.RegionId
					INNER JOIN TAgency_Program_FormWhen APFW ON TA.AgencyId = APFW.AgencyId
WHERE APFW.FormId = '798' AND PFFC.ProgramId = S.ProgramId 
AND PFFC.FormId = S.FormId AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $CM$ 
AND PFFC.ELEMENTID IN ($E1$, $E2$, $E3$,$E4$, $E5$, $E6$, $E7$, $E8$, $E9$, $E10$, $E11$, $E12$, $E13$, $E14$, $E15$, $E16$, $E19$,$E21$, $E24$) 
$CONDITION$   $WHERELOCAION$ $GROUPLOCATION$  
			"); 
					
				sql.Replace("$CM$", cyMonth.ToString());
			    sql.Replace("$PM$", startmonth.ToString());
				replaceElement(sql);
				replaceLocation(sql, location,flag,locationId);			
			
			return sql.ToString();
		} 

		private string GetPartA1(int location, string locationId, int cyMonth, int flag) 
		{            
			StringBuilder sql;
			sql = new StringBuilder(@" 
				SELECT $SELECTLOCATION$, 
					Max(S.OnCYMonth) Max_OnCYMonth,    
					Max(S.ForCYMonth) Max_ForCYMonth, 
					Max(S.SubmissionId) Max_SubmissionId,
                   SUM(CASE WHEN (ElementId = 48052 ) THEN CellValue ELSE NULL END) Food1,    
					SUM(CASE WHEN (ElementId = 48053 ) THEN CellValue ELSE NULL END) Nsa1,    
					0 Food2a,     
					SUM(CASE WHEN (ElementId = 48056 )THEN CellValue ELSE NULL END) Nsa2a,     
					SUM(CASE WHEN (ElementId = 48088 ) THEN  CellValue ELSE NULL END) Food2b ,     
					SUM(CASE WHEN (ElementId = 48089 ) THEN CellValue ELSE NULL END) Nsa2b,     
					0 Food2c,     	
					SUM(CASE WHEN (ElementId = 0 ) THEN CellValue ELSE NULL END) Nsa2c, --43006changed    
					SUM(CASE WHEN (ElementId = 48080 ) THEN -1*CellValue ELSE NULL END) Food2d,--changed
					SUM(CASE WHEN (ElementId = 43014 ) THEN -1*CellValue ELSE NULL END) Nsa2d,--changed      
					SUM(CASE WHEN (ElementId = 48058 ) THEN CellValue ELSE NULL END) Food4a,     
					SUM(CASE WHEN (ElementId = 48059 ) THEN CellValue ELSE NULL END) Nsa4a,     
					0 Food4b,     
					SUM(CASE WHEN (ElementId = 48086 ) THEN CellValue ELSE NULL END) Nsa4b,     
					SUM(CASE WHEN (ElementId = 0 ) THEN CellValue ELSE NULL END)Food4c , --43005changed    
					0 Nsa4c,     
					SUM(CASE WHEN (ElementId = 43014 ) THEN CellValue ELSE NULL END) Food4d, --changed    
					SUM(CASE WHEN (ElementId = 48080 ) THEN CellValue ELSE NULL END)  Nsa4d 									
				FROM 
(
Select S1.Agencyid,S1.Programid, S1.Mostrecent,Max(S2.Revision) MaxRevision from 
(SELECT AgencyId, ProgramId, 
MAX(ForCYMonth*10000 + OnCYMonth * 100  +  CASE WHEN SUBMISSIONTYPEID = 'Close' then 1 else 0 end) MostRecent 
FROM TSubmission227 S WHERE FORCYMonth <= $CM$ and forcymonth >= $PM$ AND S.StatusId= 'P' 
GROUP BY S.AgencyId, S.ProgramId )  S1 
left outer join TSubmission227 S2 on 
S1.AGENCYID=S2.AGENCYID AND 
(S2.ForCYMonth*10000 + S2.OnCYMonth * 100 + CASE WHEN S2.SUBMISSIONTYPEID = 'Close' then 1 else 0 end) = S1.MostRecent 
and S2.StatusId='P' 
group by S1.agencyid,S1.programid, S1.Mostrecent
) 
S1 
INNER JOIN  TSubmission227 S ON S1.AgencyId = S.AgencyId 
AND S1.ProgramId = S.ProgramId AND 
(S.ForCYMonth*10000+S.OnCYMonth*100+ CASE WHEN S.SUBMISSIONTYPEID = 'Close' then 1 else 0 end ) = S1.MostRecent 
and S.Revision=S1.MaxRevision 
					INNER JOIN  TSubmissionData227 SD ON S.SubmissionId = SD.SubmissionId
					INNER JOIN TProgram_Form_FormCell PFFC ON PFFC.FormCellId = SD.FormCellId
					INNER JOIN TAgency TA ON S.AgencyId = TA.AgencyId
					INNER JOIN TState ST ON TA.StateId = ST.StateId 
					INNER JOIN TRegion R ON ST.RegionId = R.RegionId
					INNER JOIN TAgency_Program_FormWhen APFW ON TA.AgencyId = APFW.AgencyId
WHERE APFW.FormId = '227' AND PFFC.ProgramId = S.ProgramId 
AND PFFC.FormId = S.FormId AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $CM$ 
AND PFFC.ELEMENTID IN (48052, 48053, 48056,48088, 48089, 48080, 43014, 48058, 48059, 48086)  
$CONDITION$   $WHERELOCAION$ $GROUPLOCATION$  
			"); 
			
			sql.Replace("$PM$", startmonth.ToString());
		
			sql.Replace("$CM$", cyMonth.ToString());
			//replaceElement(sql);
			replaceLocation(sql, location,flag,locationId);			
			
			return sql.ToString();
		} 

		private string GetPartA2(int location, string locationId, int cyMonth, int flag) 
		{            
			StringBuilder sql;
			sql = new StringBuilder(@" 
				SELECT $SELECTLOCATION$, 
Max(S.OnCYMonth) Max_OnCYMonth,    
Max(S.ForCYMonth) Max_ForCYMonth, 
Max(S.SubmissionId) Max_SubmissionId,
SUM(CASE WHEN (ElementId = 48026 AND dbo.FGetCYMonth(S.ForCYMonth, PFFC.PointOfTimeId) <= S.ForCYMonth) THEN CellValue ELSE NULL END) Food6,     
SUM(CASE WHEN (ElementId = 48049 ) THEN CellValue ELSE NULL END) Nsa6,     
SUM(CASE WHEN (ElementId = 0 ) THEN CellValue ELSE NULL END) FoodK, --48112 changed
0    
,SUM(CASE WHEN (ElementId = 48027 ) THEN CellValue ELSE NULL END) Food7and8,    
SUM(CASE WHEN (ElementId = 48051 ) THEN CellValue ELSE NULL END) Nsa7and8  					
FROM 
(
Select S1.Agencyid,S1.Programid, S1.Mostrecent,Max(S2.Revision) MaxRevision from 
(SELECT AgencyId, ProgramId, 
MAX(ForCYMonth*10000 + OnCYMonth * 100  +  CASE WHEN SUBMISSIONTYPEID = 'Close' then 1 else 0 end) MostRecent 
FROM TSubmission498 S WHERE FORCYMonth <= $CM$ and forcymonth >= $PM$ AND S.StatusId= 'P' 
GROUP BY S.AgencyId, S.ProgramId )  S1 
left outer join TSubmission498 S2 on 
S1.AGENCYID=S2.AGENCYID AND 
(S2.ForCYMonth*10000 + S2.OnCYMonth * 100 + CASE WHEN S2.SUBMISSIONTYPEID = 'Close' then 1 else 0 end) = S1.MostRecent 
and S2.StatusId='P' 
group by S1.agencyid,S1.programid, S1.Mostrecent
) 
S1 
INNER JOIN  TSubmission498 S ON S1.AgencyId = S.AgencyId 
AND S1.ProgramId = S.ProgramId AND 
(S.ForCYMonth*10000+S.OnCYMonth*100+ CASE WHEN S.SUBMISSIONTYPEID = 'Close' then 1 else 0 end ) = S1.MostRecent 
and S.Revision=S1.MaxRevision 
					INNER JOIN  TSubmissionData498 SD ON S.SubmissionId = SD.SubmissionId
					INNER JOIN TProgram_Form_FormCell PFFC ON PFFC.FormCellId = SD.FormCellId
					INNER JOIN TAgency TA ON S.AgencyId = TA.AgencyId
					INNER JOIN TState ST ON TA.StateId = ST.StateId 
					INNER JOIN TRegion R ON ST.RegionId = R.RegionId
					INNER JOIN TAgency_Program_FormWhen APFW ON TA.AgencyId = APFW.AgencyId
WHERE APFW.FormId = '498' AND PFFC.ProgramId = S.ProgramId 
AND PFFC.FormId = S.FormId AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $CM$ AND 
PFFC.ELEMENTID IN (48026, 48049,48027,48051)  
$CONDITION$   $WHERELOCAION$ 
$GROUPLOCATION$  
			"); 
			
			sql.Replace("$PM$", startmonth.ToString());		
			sql.Replace("$CM$", cyMonth.ToString());
			//replaceElement(sql);
			replaceLocation(sql, location,flag,locationId);			
			
			return sql.ToString();
		} 

		//updated on Feb 15, 2006 -- JB
		//Updated on Jan 24 08 by Kavitha to pick the latest revision of Close if there is Close.
		private string GetPartB(int location, string locationId, int cyMonth, int flag) 
		{
			StringBuilder sql;
           if (cyMonth > 200009)
			sql = new StringBuilder(@" 
					
				SELECT T.CYMonth, T.CYMonthDescription,  
					SUM(ColD),  
					SUM( CASE WHEN ISNULL(ColH,-1) = 0  THEN ColE1 ELSE ColE2 END ) ,  
					SUM( ColF),  
					CASE WHEN SUM( ColH) = 0 THEN 1 ELSE 0 END , 
					SUM(ColG)
				FROM (SELECT TC1.CYMonth CYMonth, TC1.Description CYMonthDescription    
					FROM TCYMonth TC1     
					INNER JOIN TCYMonth TC2 ON TC1.FiscalYear = TC2.FiscalYear    
					WHERE TC2.CYMonth = $CM$
					)T    LEFT OUTER JOIN 
						(SELECT TA.AgencyId,ST.StateId, R.RegionId, dbo.FGetCYMonth(S.ForCYMonth, PFFC.PointOfTimeId) CYMonth, S.ProgramId, 
							SUM(CASE WHEN (ElementId = $E17$) THEN CellValue ELSE NULL END)  ColD,  
							SUM(CASE WHEN (ElementId = $E18$) THEN CellValue ELSE NULL END)  ColE1,  
							SUM(CASE WHEN (ElementId = $E22$) THEN CellValue ELSE NULL END)  ColE2 ,
							SUM(CASE WHEN (ElementId = $E23$) THEN CellValue ELSE NULL END)  ColF,  
							SUM(CASE WHEN (ElementId = $E20$) THEN (CellValue-1) ELSE NULL END)  ColH,
							SUM(CASE WHEN (dbo.FGetCYMonth(S.ForCYMonth, PFFC.PointOfTimeId) <= S.ForCYMonth  AND ElementId = $E17$ )THEN CellValue ELSE NULL END ) ColG
								FROM 	
(
Select S1.Agencyid,S1.Programid, S1.Mostrecent,Max(S2.Revision) MaxRevision from 
(SELECT AgencyId, ProgramId, 
MAX(ForCYMonth*10000 + OnCYMonth * 100  +  CASE WHEN SUBMISSIONTYPEID = 'Close' then 1 else 0 end) MostRecent 
FROM TSubmission798 S WHERE FORCYMonth <= $CM$ and forcymonth >= $PM$ AND S.StatusId= 'P' 
GROUP BY S.AgencyId, S.ProgramId )  S1 
left outer join TSubmission798 S2 on 
S1.AGENCYID=S2.AGENCYID AND 
(S2.ForCYMonth*10000 + S2.OnCYMonth * 100 + CASE WHEN S2.SUBMISSIONTYPEID = 'Close' then 1 else 0 end) = S1.MostRecent 
and S2.StatusId='P' 
group by S1.agencyid,S1.programid, S1.Mostrecent
)  S1
									INNER JOIN  TSubmission798 S ON S1.AgencyId = S.AgencyId AND 
S1.ProgramId = S.ProgramId 
AND (S.ForCYMonth*10000+S.OnCYMonth*100+ CASE WHEN S.SUBMISSIONTYPEID = 'Close' then 1 else 0 end) = S1.MostRecent 
and S.Revision=S1.MaxRevision 
									INNER JOIN  TSubmissionData798 SD ON S.SubmissionId = SD.SubmissionId
									INNER JOIN TProgram_Form_FormCell PFFC ON PFFC.FormCellId = SD.FormCellId
									INNER JOIN TAgency TA ON S.AgencyId = TA.AgencyId
									INNER JOIN TState ST ON TA.StateId = ST.StateId 
									INNER JOIN TRegion R ON ST.RegionId = R.RegionId
									INNER JOIN TAgency_Program_FormWhen APFW ON TA.AgencyId = APFW.AgencyId
								WHERE PFFC.ProgramId= S.ProgramId AND PFFC.FormId = S.FormId AND APFW.FormId = '798' AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $CM$ AND  PFFC.ElementId IN ( $E17$, $E18$, $E23$,$E20$, $E22$) $CONDITION$ $WHERELOCAION$ 
						GROUP BY TA.AgencyId,ST.StateId, R.RegionId, dbo.FGetCYMonth(S.ForCYMonth, PFFC.PointOfTimeId), S.ProgramId
					) TM ON (TM.CYMonth % 100)= (T.CYMonth  %100)
				GROUP BY  T.CYMonth, T.CYMonthDescription 
				ORDER BY T.CYMonth
				"); 
			else 
			   sql = new StringBuilder(@" 
					
				SELECT T.CYMonth, T.CYMonthDescription,  
					SUM(ColD),  
					SUM( CASE WHEN ISNULL(ColH,-1) = 0  THEN ColE1 ELSE ColE2 END ) ,  
					SUM( ColF),  
					CASE WHEN SUM( ColH) = 0 THEN 1 ELSE 0 END , 
					SUM(ColG)
				FROM (SELECT TC1.CYMonth CYMonth, TC1.Description CYMonthDescription    
					FROM TCYMonth TC1     
					INNER JOIN TCYMonth TC2 ON TC1.FiscalYear = TC2.FiscalYear    
					WHERE TC2.CYMonth = $CM$
					)T    LEFT OUTER JOIN 
						(SELECT TA.AgencyId,ST.StateId, R.RegionId, dbo.FGetCYMonth(S.ForCYMonth, PFFC.PointOfTimeId) CYMonth, S.ProgramId, 
							SUM(CASE WHEN (ElementId = $E17$) THEN CellValue ELSE NULL END)  ColD,  
							SUM(CASE WHEN (ElementId = $E18$) THEN CellValue ELSE NULL END)  ColE1,  
							SUM(CASE WHEN (ElementId = $E22$) THEN CellValue ELSE NULL END)  ColE2 ,
							SUM(CASE WHEN (ElementId = $E23$) THEN CellValue ELSE NULL END)  ColF,  
							SUM(CASE WHEN (ElementId = $E20$) THEN (CellValue-1) ELSE NULL END)  ColH,
							SUM(CASE WHEN (dbo.FGetCYMonth(S.ForCYMonth, PFFC.PointOfTimeId) <= S.ForCYMonth  AND ElementId = $E17$ )THEN CellValue ELSE NULL END ) ColG
								FROM 	
(
Select S1.Agencyid,S1.Programid, S1.Mostrecent,Max(S2.Revision) MaxRevision from 
(SELECT AgencyId, ProgramId, 
MAX(ForCYMonth*10000 + OnCYMonth * 100  +  CASE WHEN SUBMISSIONTYPEID = 'Close' then 1 else 0 end) MostRecent 
FROM TSubmission498 S WHERE FORCYMonth <= $CM$ and forcymonth >= $PM$ AND S.StatusId= 'P' 
GROUP BY S.AgencyId, S.ProgramId )  S1 
left outer join TSubmission498 S2 on 
S1.AGENCYID=S2.AGENCYID AND 
(S2.ForCYMonth*10000 + S2.OnCYMonth * 100 + CASE WHEN S2.SUBMISSIONTYPEID = 'Close' then 1 else 0 end) = S1.MostRecent 
and S2.StatusId='P' 
group by S1.agencyid,S1.programid, S1.Mostrecent
)  S1
INNER JOIN  TSubmission498 S ON S1.AgencyId = S.AgencyId AND S1.ProgramId = S.ProgramId 
AND (S.ForCYMonth*10000+S.OnCYMonth*100+ CASE WHEN S.SUBMISSIONTYPEID = 'Close' then 1 else 0 end) = S1.MostRecent  
and S.Revision=S1.MaxRevision  
INNER JOIN  TSubmissionData498 SD ON S.SubmissionId = SD.SubmissionId
INNER JOIN TProgram_Form_FormCell PFFC ON PFFC.FormCellId = SD.FormCellId
INNER JOIN TAgency TA ON S.AgencyId = TA.AgencyId
									INNER JOIN TState ST ON TA.StateId = ST.StateId 
									INNER JOIN TRegion R ON ST.RegionId = R.RegionId
									INNER JOIN TAgency_Program_FormWhen APFW ON TA.AgencyId = APFW.AgencyId
								WHERE PFFC.ProgramId= S.ProgramId AND PFFC.FormId = S.FormId AND APFW.FormId = '498' AND APFW.CYMonthStart <= $CM$ AND APFW.CYMonthEnd >= $CM$ AND  PFFC.ElementId IN ( $E17$, $E18$, $E23$,$E20$, $E22$) $CONDITION$ $WHERELOCAION$ 
						GROUP BY TA.AgencyId,ST.StateId, R.RegionId, dbo.FGetCYMonth(S.ForCYMonth, PFFC.PointOfTimeId), S.ProgramId
					) TM ON (TM.CYMonth % 100)= (T.CYMonth  %100)
				GROUP BY  T.CYMonth, T.CYMonthDescription 
				ORDER BY T.CYMonth
				"); 

			replaceElement(sql);
			sql.Replace("$CM$", cyMonth.ToString()); 
			sql.Replace("$PM$", startmonth.ToString());
			replaceLocation(sql, location,flag,locationId);

			return sql.ToString();
		} 
	

		private string GetPartB(string submissionId, int cyMonth) {

			StringBuilder sql;
			if (cyMonth > 200009)
			sql = new StringBuilder(@" 					
				SELECT T.CYMonth, T.CYMonthDescription,  
					SUM(ColD),  
					SUM( CASE WHEN ISNULL(ColH,-1) = 0  THEN ColE1 ELSE ColE2 END ) ,  
					SUM( ColF),  
					CASE WHEN SUM( ColH) = 0 THEN 1 ELSE 0 END , 
					SUM(ColG)
				FROM (SELECT TC1.CYMonth CYMonth, TC1.Description CYMonthDescription    
					FROM TCYMonth TC1     
					INNER JOIN TCYMonth TC2 ON TC1.FiscalYear = TC2.FiscalYear    
					WHERE TC2.CYMonth = $CM$
					)T    LEFT OUTER JOIN 
						(SELECT S.AgencyId,dbo.FGetCYMonth(S.ForCYMonth, PFFC.PointOfTimeId) CYMonth, S.ProgramId, 
							SUM(CASE WHEN (ElementId = $E17$) THEN CellValue ELSE NULL END)  ColD,  
							SUM(CASE WHEN (ElementId = $E18$) THEN CellValue ELSE NULL END)  ColE1,  
							SUM(CASE WHEN (ElementId = $E22$) THEN CellValue ELSE NULL END)  ColE2 ,
							SUM(CASE WHEN (ElementId = $E23$) THEN CellValue ELSE NULL END)  ColF,  
							SUM(CASE WHEN (ElementId = $E20$) THEN (CellValue-1) ELSE NULL END)  ColH,
							SUM(CASE WHEN (dbo.FGetCYMonth(S.ForCYMonth, PFFC.PointOfTimeId) <= S.ForCYMonth  AND ElementId = $E17$ )THEN CellValue ELSE NULL END ) ColG
								FROM TSubmission798 S INNER JOIN  TSubmissionData798 SD ON S.SubmissionId = SD.SubmissionId
									INNER JOIN TProgram_Form_FormCell PFFC ON PFFC.FormCellId = SD.FormCellId
							WHERE PFFC.ElementId IN ( $E17$, $E18$, $E23$,$E20$, $E22$) AND S.SubmissionId = $SUBMISSIONID$ AND PFFC.ProgramId = S.ProgramId AND PFFC.FormId = S.FormId
						GROUP BY S.AgencyId, dbo.FGetCYMonth(S.ForCYMonth, PFFC.PointOfTimeId), S.ProgramId
					) TM ON (TM.CYMonth % 100)= (T.CYMonth  %100)
				GROUP BY  T.CYMonth, T.CYMonthDescription 
				ORDER BY T.CYMonth
				"); 
			else 
				sql = new StringBuilder(@" 					
				SELECT T.CYMonth, T.CYMonthDescription,  
					SUM(ColD),  
					SUM( CASE WHEN ISNULL(ColH,-1) = 0  THEN ColE1 ELSE ColE2 END ) ,  
					SUM( ColF),  
					CASE WHEN SUM( ColH) = 0 THEN 1 ELSE 0 END , 
					SUM(ColG)
				FROM (SELECT TC1.CYMonth CYMonth, TC1.Description CYMonthDescription    
					FROM TCYMonth TC1     
					INNER JOIN TCYMonth TC2 ON TC1.FiscalYear = TC2.FiscalYear    
					WHERE TC2.CYMonth = $CM$
					)T    LEFT OUTER JOIN 
						(SELECT S.AgencyId,dbo.FGetCYMonth(S.ForCYMonth, PFFC.PointOfTimeId) CYMonth, S.ProgramId, 
							SUM(CASE WHEN (ElementId = $E17$) THEN CellValue ELSE NULL END)  ColD,  
							SUM(CASE WHEN (ElementId = $E18$) THEN CellValue ELSE NULL END)  ColE1,  
							SUM(CASE WHEN (ElementId = $E22$) THEN CellValue ELSE NULL END)  ColE2 ,
							SUM(CASE WHEN (ElementId = $E23$) THEN CellValue ELSE NULL END)  ColF,  
							SUM(CASE WHEN (ElementId = $E20$) THEN (CellValue-1) ELSE NULL END)  ColH,
							SUM(CASE WHEN (dbo.FGetCYMonth(S.ForCYMonth, PFFC.PointOfTimeId) <= S.ForCYMonth  AND ElementId = $E17$ )THEN CellValue ELSE NULL END ) ColG
								FROM TSubmission498 S INNER JOIN  TSubmissionData498 SD ON S.SubmissionId = SD.SubmissionId
									INNER JOIN TProgram_Form_FormCell PFFC ON PFFC.FormCellId = SD.FormCellId
							WHERE PFFC.ElementId IN ( $E17$, $E18$, $E23$,$E20$, $E22$) AND S.SubmissionId = $SUBMISSIONID$ AND PFFC.ProgramId = S.ProgramId AND PFFC.FormId = S.FormId
						GROUP BY S.AgencyId, dbo.FGetCYMonth(S.ForCYMonth, PFFC.PointOfTimeId), S.ProgramId
					) TM ON (TM.CYMonth % 100)= (T.CYMonth  %100)
				GROUP BY  T.CYMonth, T.CYMonthDescription 
				ORDER BY T.CYMonth
				"); 

		
			replaceElement(sql);
			sql.Replace("$CM$", cyMonth.ToString()); 
			sql.Replace("$SUBMISSIONID$", submissionId); 

			return sql.ToString();
		} 
	

		//updated on Feb 15, 2006 -- JB
		//CHANGED on jan 22 2008 for fixing the problem to pick the latest revision of close
		private string GetPartC(string agencyId, string cyMonth) {

			StringBuilder sql = new StringBuilder(@" 
	select T.CYMONTH,LOWER(S.NOTE) FROM 
(
SELECT A1.CYMONTH,A2.AGENCYID,A2.WEIGHT ,A2.MAXREVISION  
FROM 
(SELECT TC1.CYMonth CYMonth, TC1.Description CYMonthDescription    
FROM TCYMonth TC1     
INNER JOIN TCYMonth TC2 ON TC1.FiscalYear = TC2.FiscalYear    
WHERE TC2.CYMonth = $CM$ 
) A1  
LEFT OUTER JOIN 
(
SELECT T.CYMONTH,T.AGENCYID,T.WEIGHT,MAX(T2.REVISION) MAXREVISION FROM 
(
SELECT T.CYMonth,AgencyId, 
Max(OnCYMonth*100+CASE WHEN SUBMISSIONTYPEID = 'Close' then 1 else 0 end) Weight
FROM   TCYMonth T INNER JOIN TCYMonth T2 ON T.FiscalYear = T2.FiscalYear 
LEFT OUTER JOIN TSubmission798 S ON T.CYMonth = S.ForCYMonth AND  S.AgencyId = '$AGENCYID$' AND S.StatusId = 'P' 
WHERE  T2.CYMonth = $CM$   
GROUP BY T.CYMonth, AgencyId 
) T  
--ON A1.CYMONTH=T.CYMONTH 
LEFT OUTER JOIN 
TSUBMISSION798 T2 ON  T.CYMONTH=T2.FORCYMONTH AND T.AGENCYID=T2.AGENCYID 
WHERE (T2.OnCYMonth*100+CASE WHEN T2.SUBMISSIONTYPEID = 'Close' then 1 else 0 end) = T.WEIGHT and 
T2.statusid = 'P' 
GROUP BY T.CYMONTH,T.AGENCYID,T.WEIGHT
) A2 
ON A1.CYMONTH=A2.CYMONTH  
) 
T  
LEFT OUTER JOIN TSUBMISSION798 S ON  T.AGENCYID=S.AGENCYID 
AND  (S.OnCYMonth*100+CASE WHEN S.SUBMISSIONTYPEID = 'Close' then 1 else 0 end) = T.WEIGHT 
AND T.MAXREVISION=S.REVISION and T.CYMONTH=S.FORCYMONTH AND 
S.StatusId = 'P' 
ORDER BY T.CYMONTH
");
			
			sql.Replace("$CM$", cyMonth);
			sql.Replace("$AGENCYID$", 	agencyId); 
			return sql.ToString();                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               
		} 

		private string GetPartC1(string agencyId, string cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
	select T.CYMONTH,LOWER(S.NOTE) FROM 
(
SELECT A1.CYMONTH,A2.AGENCYID,A2.WEIGHT ,A2.MAXREVISION  
FROM 
(SELECT TC1.CYMonth CYMonth, TC1.Description CYMonthDescription    
FROM TCYMonth TC1     
INNER JOIN TCYMonth TC2 ON TC1.FiscalYear = TC2.FiscalYear    
WHERE TC2.CYMonth = $CM$ 
) A1  
LEFT OUTER JOIN 
(
SELECT T.CYMONTH,T.AGENCYID,T.WEIGHT,MAX(T2.REVISION) MAXREVISION FROM 
(
SELECT T.CYMonth,AgencyId, 
Max(OnCYMonth*100+CASE WHEN SUBMISSIONTYPEID = 'Close' then 1 else 0 end) Weight
FROM   TCYMonth T INNER JOIN TCYMonth T2 ON T.FiscalYear = T2.FiscalYear 
LEFT OUTER JOIN TSubmission498 S ON T.CYMonth = S.ForCYMonth AND  S.AgencyId = '$AGENCYID$' AND S.StatusId = 'P' 
WHERE  T2.CYMonth = $CM$   
GROUP BY T.CYMonth, AgencyId 
) T  
--ON A1.CYMONTH=T.CYMONTH 
LEFT OUTER JOIN 
TSUBMISSION498 T2 ON  T.CYMONTH=T2.FORCYMONTH AND T.AGENCYID=T2.AGENCYID 
WHERE (T2.OnCYMonth*100+CASE WHEN T2.SUBMISSIONTYPEID = 'Close' then 1 else 0 end) = T.WEIGHT and 
T2.statusid = 'P' 
GROUP BY T.CYMONTH,T.AGENCYID,T.WEIGHT
) A2 
ON A1.CYMONTH=A2.CYMONTH  
) 
T  
LEFT OUTER JOIN TSUBMISSION498 S ON  T.AGENCYID=S.AGENCYID 
AND  (S.OnCYMonth*100+CASE WHEN S.SUBMISSIONTYPEID = 'Close' then 1 else 0 end) = T.WEIGHT 
AND T.MAXREVISION=S.REVISION and T.CYMONTH=S.FORCYMONTH AND 
S.StatusId = 'P' 
ORDER BY T.CYMONTH
");
			
			sql.Replace("$CM$", cyMonth);
			sql.Replace("$AGENCYID$", 	agencyId); 
			return sql.ToString();                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               
		} 
		private string GetPartC2(string agencyId, string cyMonth) 
		{
			StringBuilder sql = new StringBuilder(@" 
	select T.CYMONTH,LOWER(S.NOTE) FROM 
(
SELECT A1.CYMONTH,A2.AGENCYID,A2.WEIGHT ,A2.MAXREVISION  
FROM 
(SELECT TC1.CYMonth CYMonth, TC1.Description CYMonthDescription    
FROM TCYMonth TC1     
INNER JOIN TCYMonth TC2 ON TC1.FiscalYear = TC2.FiscalYear    
WHERE TC2.CYMonth = $CM$ 
) A1  
LEFT OUTER JOIN 
(
SELECT T.CYMONTH,T.AGENCYID,T.WEIGHT,MAX(T2.REVISION) MAXREVISION FROM 
(
SELECT T.CYMonth,AgencyId, 
Max(OnCYMonth*100+CASE WHEN SUBMISSIONTYPEID = 'Close' then 1 else 0 end) Weight
FROM   TCYMonth T INNER JOIN TCYMonth T2 ON T.FiscalYear = T2.FiscalYear 
LEFT OUTER JOIN TSubmission227 S ON T.CYMonth = S.ForCYMonth AND  S.AgencyId = '$AGENCYID$' AND S.StatusId = 'P' 
WHERE  T2.CYMonth = $CM$   
GROUP BY T.CYMonth, AgencyId 
) T  
--ON A1.CYMONTH=T.CYMONTH 
LEFT OUTER JOIN 
TSUBMISSION227 T2 ON  T.CYMONTH=T2.FORCYMONTH AND T.AGENCYID=T2.AGENCYID 
WHERE (T2.OnCYMonth*100+CASE WHEN T2.SUBMISSIONTYPEID = 'Close' then 1 else 0 end) = T.WEIGHT and 
T2.statusid = 'P' 
GROUP BY T.CYMONTH,T.AGENCYID,T.WEIGHT
) A2 
ON A1.CYMONTH=A2.CYMONTH  
) 
T  
LEFT OUTER JOIN TSUBMISSION227 S ON  T.AGENCYID=S.AGENCYID 
AND  (S.OnCYMonth*100+CASE WHEN S.SUBMISSIONTYPEID = 'Close' then 1 else 0 end) = T.WEIGHT 
AND T.MAXREVISION=S.REVISION and T.CYMONTH=S.FORCYMONTH AND 
S.StatusId = 'P' 
ORDER BY T.CYMONTH
");
			
			sql.Replace("$CM$", cyMonth);
			sql.Replace("$AGENCYID$", 	agencyId); 
			return sql.ToString();                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               
		} 

	
    private string GetAgencyList(string locationId, int cyMonth, int flag) {
          StringBuilder sql;
		if (cyMonth > 200009)
			 sql = new StringBuilder(@" 
				SELECT R.REGIONID,R.Name, ST.ShortName, TA.AgencyId 
					FROM ( SELECT AGENCYID FROM TAgency_Program_FormWhen 
							WHERE FormId = '798' AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd
					) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
						 INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
						INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
				WHERE M.AGENCYID $FLAG$ '__99%' AND $LOCATION$ 
				ORDER BY R.REGIONID, TA.AgencyId, ST.Name "); 
	   else 
			sql = new StringBuilder(@" 
				SELECT R.REGIONID,R.Name, ST.ShortName, TA.AgencyId 
					FROM ( SELECT AGENCYID FROM TAgency_Program_FormWhen 
							WHERE FormId = '227' AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd
					) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
						 INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
						INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
				WHERE M.AGENCYID $FLAG$ '__99%' AND $LOCATION$ 
                union 
                SELECT R.REGIONID,R.Name, ST.ShortName, TA.AgencyId 
					FROM ( SELECT AGENCYID FROM TAgency_Program_FormWhen 
							WHERE FormId = '498' AND $CYMONTH$ BETWEEN CYMonthStart AND CYMonthEnd
					) M  INNER JOIN TAGENCY TA ON M.AGENCYID = TA.AGENCYID 
						 INNER JOIN TSTATE ST ON TA.STATEID = ST.STATEID 
						INNER JOIN TREGION R ON ST.REGIONID = R.REGIONID 
				WHERE M.AGENCYID $FLAG$ '__99%' AND $LOCATION$ 
				--ORDER BY R.REGIONID, TA.AgencyId, ST.Name 
                                "); 

			sql.Replace("$CYMONTH$", cyMonth.ToString()); 
		
			if (flag== SA) 
				sql.Replace("$FLAG$", "NOT LIKE"); 
			else 
				sql.Replace("$FLAG$" ,"LIKE");

			if (Convert.ToInt32(locationId)> 0)
				sql.Replace("$LOCATION$","ST.STATEID = " + locationId.ToString()); 
			else
				sql.Replace("$LOCATION$","R.REGIONID = " + locationId.ToString()); 
		
			return sql.ToString();   
		} 
	

		private void replaceLocation(StringBuilder sql, int location, int type, string locationId) {
			if (location == AGENCY) {
				sql.Replace("$SELECTLOCATION$","ST.Name, ( TA.agencyId + ' ' + RTrim(TA.Name) )");   
				sql.Replace("$WHERELOCAION$", " AND TA.AgencyId = '$AGENCYID$' ");
				sql.Replace("$GROUPLOCATION$", "GROUP BY ST.Name, TA.Name, TA.AgencyId ");
				sql.Replace("$CONDITION$", " ");
				sql.Replace("$AGENCYID$", locationId);
				return;
			}
			else if (location == REGION) {
				sql.Replace("$SELECTLOCATION$","R.RegionId, RTrim(R.Name)+ $FLAG$");   
				sql.Replace("$WHERELOCAION$", " AND R.RegionId = $REGIONID$ ");
				sql.Replace("$GROUPLOCATION$", " GROUP BY  R.RegionId, R.Name ");
				sql.Replace("$REGIONID$", locationId);
			}
			else if (location == US) {
				sql.Replace("$SELECTLOCATION$","'U.S.' , 'U.S. '+ $FLAG$");   
				sql.Replace("$WHERELOCAION$", " ");
				sql.Replace("$GROUPLOCATION$", " ");
			}

			if ( type == SA) {
				sql.Replace("$CONDITION$", " AND TA.AGENCYID NOT LIKE '__99%' ");
				sql.Replace("$FLAG$", "' SA Total' ");
			}
			else if (type == INDIAN ) {
				sql.Replace("$CONDITION$", " AND TA.AGENCYID LIKE '__99%' ");
				sql.Replace("$FLAG$", "' INDIAN Total' ");
			}
			else {
				sql.Replace("$CONDITION$", " ");
				sql.Replace("$FLAG$", "'Total' ");
			}

			return;

		}


		private string getTitle(string Max_OnCYMonth, string Max_ForCYMonth) {
			
			int onCYMonth = Convert.ToInt32(Max_OnCYMonth==""?"0":Max_OnCYMonth);
			int forCYMonth = Convert.ToInt32(Max_ForCYMonth=="" ? "0":Max_ForCYMonth);
			
			int n = onCYMonth % 100;
			int year = onCYMonth/100;
			int fiscalyear= (forCYMonth%100 > 9)?(forCYMonth/100 +1):(forCYMonth)/100;

			string rStr = (new DateTime(1900,n,1)).ToString("MMMM").ToUpper() + " " + year.ToString() + ", FISCAL YEAR "+ fiscalyear.ToString();
			return rStr;
		}


		private void replaceElement(StringBuilder sql) {
			sql.Replace("$E1$","48052");   
			sql.Replace("$E2$","48053");   
			sql.Replace("$E3$","48056");   
			sql.Replace("$E4$","48088");  
			sql.Replace("$E5$","48089");   
			sql.Replace("$E6$","48071");  
			sql.Replace("$E7$","48079");
			sql.Replace("$E8$","48077");
			sql.Replace("$E9$","48058");  
			sql.Replace("$E10$","48059");
			sql.Replace("$E11$","48086");
			sql.Replace("$E12$","48070");
			sql.Replace("$E13$","48076");
			sql.Replace("$E14$","48080");
			sql.Replace("$E15$","48026");
			sql.Replace("$E16$","48049");
			sql.Replace("$E17$","48040");
			sql.Replace("$E18$","48013");
			sql.Replace("$E19$","48027");
			sql.Replace("$E20$","48025");
			sql.Replace("$E21$","48112");
			sql.Replace("$E22$","48003");
			sql.Replace("$E23$","48026");
			sql.Replace("$E24$","48051");
		}


		protected override void GetTimeList() {
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			int cm = Convert.ToInt32(timeIn[0]);
			int pm = lookup.GetCYMonth(cm, -1);
			int pfy = lookup.GetFiscalYear(cm) - 1;
			string pfycy = pfy + "10";
			int pfym = lookup.GetCYMonth(cm, -12);
			this.TimeList = cm.ToString() + "," + pm.ToString() + "," + pfy.ToString() + "," + pfym.ToString();
			this.TimeArray = new int[4] {cm, pm, pfy, pfym};
			cyMonth = cm;
			startmonth = Int32.Parse(pfycy);
		}


		protected override void GetLocationList() {
			//this.LocationList = "0";
			string[] locationIn = this.LocationIn.Split(new Char[] {','});
			this.LocationList = locationIn[0].ToString();
			locationId = locationIn[0].ToString();
		}



	}
}
