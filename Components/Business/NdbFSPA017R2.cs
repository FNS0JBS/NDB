/*
 * FSPA017R2
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Components/Business/NdbFSPA017R2.cs 2     6/05/13 2:24p Jshi $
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
	/// <summary>
	/// Summary description for FSPA017R2.
	/// </summary>
	public class NdbFSPA017R2 : NdbReport {

		new protected double _ratio;
		protected int cyMonth;
		protected bool isAnalysis;
        protected int splitYear;
        protected int FiscalYear;

		public NdbFSPA017R2() {
			_ratio = 0.1;
			this.isAnalysis = false;
            splitYear = 2015;
		}


		public override SAExcelApplication GenerateWorkBook() {
			//xlw.Open(Page.Request.MapPath("template/FSP17_4.xls"));
            if (FiscalYear >= splitYear)
            {
                xlw.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA017R2AfterFY15.xlsx");
            }
            else
            {
                xlw.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/FSPA017R2.xlsx");
            }


			string con = NdbConfiguration.ConnectionString;
			DataSet[] dsTable = new DataSet[7];
			for ( int i = -8 ; i <= -2; i++) {
				dsTable[i+8] = SqlAccess.ExecuteDataset(con, CommandType.Text, GetTable(cyMonth, i));
				addDataSource(xlw,dsTable[i+8]);  
			}

			DataSet[] dsSummary = new DataSet[8];
			for ( int i = -8 ; i <= -2; i++) {
				dsSummary[i+8] = SqlAccess.ExecuteDataset(con, CommandType.Text, GetHState(i, cyMonth));
				addDataSource(xlw,dsSummary[i+8]);
			}
				
			string[]  programId = {"FSP.SSIO1.CA","FSP.WRID1.CA","FSP.FPKO1.FP","FSP.EBTO1.EB"};
			DataSet[] dsProgram = new DataSet[4];
			for ( int i = 0; i < 4; i++) {
				dsProgram[i] = SqlAccess.ExecuteDataset(con, CommandType.Text, GetByProgram(cyMonth,programId[i]));
				addDataSource(xlw,dsProgram[i]);
			}

			string[]  benefitId = {"'FS'","'CA','GH'","'EB'"};
			DataSet[] dsProgramSummary = new DataSet[3];
			for ( int i = 0; i < 3; i++) {
				dsProgramSummary[i] = SqlAccess.ExecuteDataset(con, CommandType.Text, GetSummaryByProgram(cyMonth,benefitId[i]));
				addDataSource(xlw,dsProgramSummary[i]);
			}
				
			addMonthSource(xlw, cyMonth);
			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);
			combineCell(xlApp);
			putFooter(xlApp);
			formatNonCoupon(xlApp);
			addMark(xlApp);	//CER1313
				
			return xlApp;
		}


	
		private string GetTable(int cyMonth, int regionId) {

			int[] elementIds={1,2,4,5,9,10, 1,4,9,  1,0,4,6,9,11,  1,0,4,6,9,11,  1,0,4,6,9,11,  2,5,10};
			int[] timeIds=   {0,1,0,1,0,1,  1,1,1,  2,2,2,2,2,2,   3,3,3,3,3,3,   4,4,4,4,4,4,   4,4,4};


			StringBuilder sql = new StringBuilder(@"SELECT  ST.Name");
		
			for(int i = 0; i< elementIds.Length; i++)
				sql.Append(getSelectCol(elementIds[i], timeIds[i]));

			sql.Append(@"    
			FROM (	SELECT ElementId, StateId,cyMonth, SUM(CellValue) CellValue, SUM(CAST(IsSystemEstimate AS tinyint)) IsSystemEstimate, SUM(CAST(IsBlend AS tinyint)) IsBlend
				FROM  $TMEASURE$ M
				WHERE ElementId IN ($E1$, $E2$,$E3$,$E4$,$E5$, $E6$, $E9$,$E10$, $E11$, $EB$) 
					AND CYMonth IN ($CM$,$CM-1$,$CM-2$,$CM-3$, $CM-4$)
					AND RegionId = $LOCATION$
				GROUP BY ElementId, StateId, cyMonth
				) M
				INNER JOIN TState ST ON ST.stateId = M. stateId
			GROUP BY ST.NAME");

			sql.Replace("$TMEASURE$", ((this.isAnalysis)?SqlAccess.SqlDB_Analysis:SqlAccess.SqlDB_Preload)+ ".dbo.TMeasure");
			replaceElement(sql);
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$CM-1$", lookup.GetCYMonth(cyMonth, -1).ToString());
			sql.Replace("$CM-2$", lookup.GetCYMonth(cyMonth, -2).ToString());
			sql.Replace("$CM-3$", lookup.GetCYMonth(cyMonth, -3).ToString());
			sql.Replace("$CM-4$", lookup.GetCYMonth(cyMonth, -4).ToString());
			sql.Replace("$LOCATION$", regionId.ToString());
			string tt = sql.ToString();
			return sql.ToString();
		}

	
		private string GetHState(int regionId, int cyMonth) {

			int[] elementIds={1,2,0,4,5,6,9,10,11};
			int[] timeIds=   {0,1,2,0,1,2,0,1, 2};

			StringBuilder sql = new StringBuilder(@"SELECT ST.Name, SUBSTRING(P.ProgramId,5,8) ProgramId, P.BenefitId");
		
			for(int i = 0; i< elementIds.Length; i++)
				sql.Append(getSelectCol(elementIds[i], timeIds[i]));

			sql.Append(@"
			FROM (SELECT ElementId, StateId, CYMonth, ProgramId, SUM(CellValue) CellValue, SUM(CAST(IsSystemEstimate AS tinyint)) IsSystemEstimate, SUM(CAST(IsBlend AS tinyint)) IsBlend 
				FROM $TMEASURE$
				WHERE ElementId IN ($E1$, $E2$, $E4$, $E5$, $E6$, $E9$, $E10$,$E11$, $EB$) 
					AND CYMonth IN ($CM$, $CM-1$, $CM-2$ )
					AND RegionId IN ($LOCATION$)
				GROUP BY ElementId, StateId, CYMonth, ProgramId
				) M
				INNER JOIN TProgram P ON P.ProgramId = M.ProgramId
				INNER JOIN TState ST ON ST.StateId = M.StateId
			GROUP BY ST.Name, P.ProgramId, P.BenefitId
			ORDER BY ST.Name");
	
			
			sql.Replace("$TMEASURE$", ((this.isAnalysis)?SqlAccess.SqlDB_Analysis:SqlAccess.SqlDB_Preload)+ ".dbo.TMeasure");
			replaceElement(sql);
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$CM-1$", lookup.GetCYMonth(cyMonth, -1).ToString());
			sql.Replace("$CM-2$", lookup.GetCYMonth(cyMonth, -2).ToString());
			sql.Replace("$LOCATION$", regionId.ToString());			
			return sql.ToString();
		}


		private string GetByProgram(int cyMonth, string programId) {

			int[] elementIds={0,4,5,6,9,10,11};
			int[] timeIds=   {2,0,1,2,0,1,2};

			StringBuilder sql = new StringBuilder(@"SELECT ST.Name Name,ST.RegionId, M.ProgramId,
				SUM(CASE WHEN (ElementId = $E1$ AND CYMonth = $CM$) THEN CellValue ELSE NULL END) E1M0, 
				CASE WHEN SUM(CASE WHEN (ElementId = $E1$ AND CYMonth = $CM$) THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'E' ELSE '' END E1M0E,

				CASE WHEN SUM(CASE WHEN (ElementId = $EB$ AND CYMonth = $CM-1$) THEN IsBlend ELSE NULL END)= 0 
							THEN SUM(CASE WHEN (ElementId = $EB$ AND CYMonth = $CM-1$) THEN CellValue ELSE NULL END)
					 ELSE SUM(CASE WHEN (ElementId = $E2$ AND CYMonth = $CM-1$) THEN CellValue ELSE NULL END)
				END EBM1,
				CASE WHEN SUM(CASE WHEN (ElementId = $EB$ AND CYMonth = $CM-1$) THEN IsBlend ELSE NULL END)= 0 THEN '*'
					WHEN SUM(CASE WHEN (ElementId = $E2$ AND CYMonth = $CM-1$) THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'E' 
					ELSE ''
				END EBM1E");

		
			for(int i = 0; i< elementIds.Length; i++)
				sql.Append(getSelectCol(elementIds[i], timeIds[i]));

			sql.Append(@"
FROM (  SELECT ElementId, StateId, CYMonth, ProgramId, SUM(CellValue) CellValue, SUM(CAST(IsSystemEstimate AS tinyint)) IsSystemEstimate, SUM(CAST(IsBlend AS tinyint)) IsBlend
					FROM $TMEASURE$
					WHERE ElementId IN ($E1$, $E2$, $E4$, $E5$, $E6$, $E9$, $E10$,$E11$,$EB$) 
						AND CYMonth IN ($CM$, $CM-1$, $CM-2$ )
					GROUP BY ElementId, StateId, CYMonth, ProgramId
					) M
				INNER JOIN TProgram P ON P.ProgramId = M.ProgramId
				INNER JOIN TState ST ON ST.StateId = M.StateId
				WHERE M.ProgramId = '$PROGRAMID$'
			GROUP BY ST.Name, ST.RegionId,M.ProgramId");

			sql.Replace("$TMEASURE$", ((this.isAnalysis)?SqlAccess.SqlDB_Analysis:SqlAccess.SqlDB_Preload)+ ".dbo.TMeasure");
			replaceElement(sql);
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$CM-1$", lookup.GetCYMonth(cyMonth, -1).ToString());
			sql.Replace("$CM-2$", lookup.GetCYMonth(cyMonth, -2).ToString());
			sql.Replace("$PROGRAMID$", programId);
			return sql.ToString();
		}


		private string GetSummaryByProgram(int cyMonth, string benefitId) {

			int[] elementIds={1,1,1,1,1, 2,2, 0,0,0,  4,4,4,4,4,  5,5,  6,6,6,  9,9,9,9,9, 10,10, 11,11,11};
			int[] timeIds=   {0,1,2,3,4, 1,4, 2,3,4,  0,1,2,3,4,  1,4,  2,3,4,  0,1,2,3,4, 1,4,     2,3,4};
			//int[] timeIds=   {0,1,2,3,4, 0,4, 2,3,4,  0,1,2,3,4,  0,4,  2,3,4,  0,1,2,3,4, 0,4,     2,3,4};

			StringBuilder sql = new StringBuilder(@"SELECT");
		
			for(int i = 0; i< elementIds.Length; i++)
				sql.Append(getSelectCol(elementIds[i], timeIds[i]));

			sql.Append(@"
		FROM (SELECT ElementId,cyMonth, SUM(CellValue) CellValue, SUM(CAST(IsSystemEstimate AS tinyint)) IsSystemEstimate , SUM(CAST(IsBlend AS tinyint)) IsBlend
			FROM $TMEASURE$ M
				INNER JOIN TProgram P ON P.ProgramId = M.ProgramId
			WHERE ElementId IN ($E1$, $E2$,$EB$,$E4$,$E5$, $E6$, $E9$,$E10$, $E11$) 
				AND CYMonth IN ($CM$, $CM-1$,$CM-2$, $CM-3$, $CM-4$ )
				AND BenefitId IN ($BENEFITID$)
			GROUP BY ElementId, BenefitId, cyMonth
			) M");

			sql.Replace("SELECT,", "SELECT ");


			sql.Replace("$TMEASURE$", ((this.isAnalysis)?SqlAccess.SqlDB_Analysis:SqlAccess.SqlDB_Preload)+ ".dbo.TMeasure");
			replaceElement(sql);
			sql.Replace("$CM$", cyMonth.ToString());
			sql.Replace("$CM-1$", lookup.GetCYMonth(cyMonth, -1).ToString());
			sql.Replace("$CM-2$", lookup.GetCYMonth(cyMonth, -2).ToString());
			sql.Replace("$CM-3$", lookup.GetCYMonth(cyMonth, -3).ToString());
			sql.Replace("$CM-4$", lookup.GetCYMonth(cyMonth, -4).ToString());
			sql.Replace("$BENEFITID$", benefitId);
			return sql.ToString();
		}



		private string getSelectCol( int elementId, int timeId){
			StringBuilder sql= new StringBuilder(@",
SUM(CASE WHEN (ElementId = $E$NUM$$ AND CYMonth =$CM$MONTH$$) THEN CellValue ELSE NULL END) E$NUM$M$TIME$, 
CASE $CASE1$ 
     WHEN SUM(CASE WHEN (ElementId = $E$NUM$$ AND CYMonth =$CM$MONTH$$) THEN IsSystemEstimate ELSE NULL END) > 0 THEN 'E' ELSE '' END E$NUM$M$TIME$E
			");

			if (elementId > 0) {
				sql.Replace("$CASE1$","");
				sql.Replace("$NUM$", elementId.ToString());
			}else{
				sql.Replace("$CASE1$","WHEN SUM(CASE WHEN (ElementId = $EB$ AND CYMonth =$CM$MONTH$$) THEN IsBlend ELSE NULL END)= 0 THEN '*' ");
				sql.Replace("$NUM$", "B");
			}

			if (timeId ==0)
				sql.Replace("$MONTH$","");
			else
				sql.Replace("$MONTH$", "-"+timeId.ToString());

			sql.Replace("$TIME$", timeId.ToString());

			return sql.ToString();

		}

		private void MarkRatio(SAExcelApplication xl, double ratio) {
		
			SAWorksheet sheet;
			for( int j= 4; j <= 9; j++){
				sheet = xl.Worksheets[j];    
				for ( int i = 5; i <= 120; i ++){
					int gap = 3;
					markOneCell(sheet,i,2,4,gap);
					markOneCell(sheet,i,9,11,gap);
					markOneCell(sheet,i,16,18,gap);

					/*
						double negRatio = 0-ratio;
						double tt1 = Convert.ToDouble(sheet.Cells[i,2].Value.ToString());
						double tt2 = Convert.ToDouble(sheet.Cells[i,4].Value.ToString());
						double tmp = (tt1-tt2)*100/tt2;
						if ( (tmp > ratio) ||(tmp < negRatio))
							sheet.Cells[i,7].Format.BackgroundColor =System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.AliceBlue);

						tt1 = Convert.ToDouble(sheet.Cells[i,9].Value.ToString());
						tt2 = Convert.ToDouble(sheet.Cells[i,11].Value.ToString());
						tmp = (tt1-tt2)*100/tt2;
						if ( (tmp > ratio) ||(tmp < negRatio))
							sheet.Cells[i,14].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.AliceBlue);
							
						tt1 = Convert.ToDouble(sheet.Cells[i,16].Value.ToString());
						tt2 = Convert.ToDouble(sheet.Cells[i,18].Value.ToString());
						tmp = (tt1-tt2)*100/tt2;
						if ( (tmp > ratio) ||(tmp < negRatio))
							sheet.Cells[i,21].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.AliceBlue);;
					*/		
					
				}
			}
		}
		


		private void markOneCell(SAWorksheet sheet, int row, int col1, int col2, int markPosition) {
			double tt1, tt2, tmp;
			double negRatio = 0 - _ratio;

			try {
				tt1 = Convert.ToDouble(sheet.Cells[row,col2].Value.ToString());
			}
			catch{ tt1 = 0;}

			try {
				tt2 = Convert.ToDouble(sheet.Cells[row,col1].Value.ToString());
				tmp = (tt1-tt2)*100/tt2;
			}
			catch {
				tt2 = 0;
				tmp = 0;
			}


			if ( (tmp > _ratio) ||(tmp < negRatio))
				sheet.Cells[row,col2+markPosition].Format.BackgroundColor = System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.AliceBlue);
		}


		
		private void combineCell(SAExcelApplication xl){
			SAWorksheet sheet = xl.Worksheets[2];
			string tmp= "";
			
			for ( int i= 7; i<300; i++) {
				string testStr = (sheet.Cells[i,1].Value == null) ? "" : sheet.Cells[i,1].Value.ToString();
				if(testStr.Equals("U.S. Total"))
					break;
				if(testStr.Equals(tmp))
					sheet.Cells[i,1].ClearContents();
				else {
					if ((testStr.IndexOf("Total") < 0) && (testStr.IndexOf("Region") < 0)) {
						for(int j=1; j<=21; j++) {
							sheet.Cells[i,j].Format.set_BorderColor(SACellBorderIndex.sabpTop,System.Drawing.ColorTranslator.ToWin32(System.Drawing.Color.LightBlue));
							sheet.Cells[i,j].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop,SABorderLineStyle.sadgThin);
						}
					}
					tmp = testStr;
				}
			}
		}
	

		private void putFooter(SAExcelApplication xl) {
			for( int ind= 1; ind<=9; ind++){
				xl.Worksheets[ind].PageSetup.RightFooter = "&6Generated: " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString();
				if(this.isAnalysis) 
					xl.Worksheets[ind].Cells[1,1].Value  = xl.Worksheets[ind].Cells[1,1].Value.ToString()+ " - Analysis Data ";
			    else 
                    xl.Worksheets[ind].Cells[1,1].Value  = xl.Worksheets[ind].Cells[1,1].Value.ToString()+ " - Preload Data ";
			}
		}

		private void formatNonCoupon(SAExcelApplication xl) {
			/*
			 * Replace blank data cell value with the string "--"
			 * on the Non-Coupon worksheet.
			 */
			string rowHeading = "";
			SAWorksheet sheet = xl.Worksheets["Non-Coupon"];

			int row = 8;
			do {
				if (sheet.Cells[row, 1].Value != null) {
					rowHeading = sheet.Cells[row,1].Value.ToString();
					if ((rowHeading != "EBTO1.EB") && (rowHeading != "FPKO1.FP") &&
						(rowHeading != "SSIO1.CA") && (rowHeading != "WRID1.CA")) {
						for (int col=4; col<=20; col+=2) {
							if (sheet.Cells[row, col].Value == null)
								sheet.Cells[row, col].Value = "--";
						}
					}
				}

				row++;
			}
			while (rowHeading.ToUpper() != "U.S. TOTAL");

			//			for (int row=1; row<=300; row++)
			//			{
			//				if (sheet.Cells[row,1].Value != null)
			//				{
			//					CellValue = sheet.Cells[row,1].Value.ToString();
			//					switch (CellValue.ToUpper().Trim())
			//					{
			//						case "TOTAL EBT":
			//						case "TOTAL FD PACKAGE":
			//						case "TOTAL SSI":
			//						case "TOTAL WRI":	
			//						case "U.S. TOTAL":  int BorderColor = sheet.Cells[row,1].Format.get_BorderColor(SACellBorderIndex.sabpBottom); 
			//							SABorderLineStyle BorderStyle = sheet.Cells[row,1].Format.get_BorderLineStyle(SACellBorderIndex.sabpBottom);
			//							for (int col=1; col<=21; col++)
			//							{
			//								sheet.Cells[row,col].Format.set_BorderColor(SACellBorderIndex.sabpTop, BorderColor);
			//								sheet.Cells[row,col].Format.set_BorderLineStyle(SACellBorderIndex.sabpTop, BorderStyle);
			//							}
			//							break;
			//					}
			//				}
			//			}
		}

		//CER1313
		private void addMark(SAExcelApplication xl) {
			
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, GetStN(cyMonth));
			int nCount = ds.Tables[0].Rows.Count;
			if (nCount > 0)
				for(int i =0; i< nCount; i++) {	//loop each record
					string st = ds.Tables[0].Rows[i].ItemArray.GetValue(0).ToString();	//state name
					string pr = ds.Tables[0].Rows[i].ItemArray.GetValue(1).ToString().Substring(4);	//programid
					for(int j = 7; j < 117; j++)
						if(xl.Worksheets["TableA"].Cells[j,1].Value!=null&&st.Equals(xl.Worksheets["TableA"].Cells[j,1].Value.ToString())) {
							xl.Worksheets["TableA"].Cells[j,2].Value = "R";
							xl.Worksheets["TableA"].Cells[j,2].Format.Font.Size = 5;
							xl.Worksheets["TableB"].Cells[j,2].Value = "R";
							xl.Worksheets["TableB"].Cells[j,2].Format.Font.Size = 5;
							xl.Worksheets["TableC"].Cells[j,2].Value = "R";
							xl.Worksheets["TableC"].Cells[j,2].Format.Font.Size = 5;
							xl.Worksheets["TableD"].Cells[j,2].Value = "R";
							xl.Worksheets["TableD"].Cells[j,2].Format.Font.Size = 5;
							xl.Worksheets["TableE"].Cells[j,2].Value = "R";
							xl.Worksheets["TableE"].Cells[j,2].Format.Font.Size = 5;
							xl.Worksheets["TableF"].Cells[j,2].Value = "R";
							xl.Worksheets["TableF"].Cells[j,2].Format.Font.Size = 5;
							break;
						}
					
					for(int j = 7; j < 117; j++)
						if(xl.Worksheets["Regional Total"].Cells[j,1].Value!=null&&st.Equals(xl.Worksheets["Regional Total"].Cells[j,1].Value.ToString()))
							for(int l =j; l<j+4; l++)	//max 4 projects
								if(xl.Worksheets["Regional Total"].Cells[l,3].Value!=null&&pr.Equals(xl.Worksheets["Regional Total"].Cells[l,3].Value.ToString())) 
								{
									xl.Worksheets["Regional Total"].Cells[l,2].Value = "R";
									xl.Worksheets["Regional Total"].Cells[l,2].Format.Font.Size = 5;

									break;
								}

					//----------------------------------
					for(int j = 7; j < 117; j++)
						if (xl.Worksheets["Regional Total"].Cells[j,3].Value != null)
							xl.Worksheets["Regional Total"].Cells[j,3].Value = xl.Worksheets["Regional Total"].Cells[j,3].Value.ToString().Replace(".", "-");
					//----------------------------------
                    
					for(int j = 7; j < 117; j++)
						if(xl.Worksheets["Non-Coupon"].Cells[j,1].Value!=null&&pr.Equals(xl.Worksheets["Non-Coupon"].Cells[j,1].Value.ToString())) {
							for(int k=j; k<j+60; k++)	//under programid
								if(xl.Worksheets["Non-Coupon"].Cells[k,1].Value==null)
									break;
								else if(xl.Worksheets["Non-Coupon"].Cells[k,1].Value!=null&&st.Equals(xl.Worksheets["Non-Coupon"].Cells[k,1].Value.ToString())) {
									xl.Worksheets["Non-Coupon"].Cells[k,2].Value = "R";
									xl.Worksheets["Non-Coupon"].Cells[k,2].Format.Font.Size = 5;
									break;
								}
							break;
						}
				}
		}

		//CER1313
		private string GetStN(int forcymonth) {
			StringBuilder sql = new StringBuilder(@" 
				SELECT ST.NAME, S.PROGRAMID FROM TSTATE ST 
				INNER JOIN TAgency A ON ST.StateId = A.StateId 
				INNER JOIN TSubmission388 S ON A.AgencyId = S.AgencyId 
				where S.forcymonth = $cymonth$ and NOTE !='' ORDER BY PROGRAMID
			"); 
			sql.Replace("$cymonth$", forcymonth.ToString()); 
			return sql.ToString();
		} 

		
		private string getAbbr(int cyMonth) {
			int n = cyMonth % 100;

			//	return new DateTime(1900, n,1).ToString("MMM");
			string rStr;
			switch(n) {
				case 1:  rStr = "(January)"; break;
				case 2:  rStr = "(February)"; break;
				case 3:  rStr = "(March)"; break;
				case 4:  rStr = "(April)"; break;
				case 5:  rStr = "(May)"; break;
				case 6:  rStr = "(June)"; break;
				case 7:  rStr = "(July)"; break;
				case 8:  rStr = "(August)"; break;
				case 9:  rStr = "(September)"; break;
				case 10:  rStr = "(October)"; break;
				case 11:  rStr = "(November)"; break;
				case 12:  rStr = "(December)"; break;
				default: rStr = " "; break;
			}
			return rStr;
		}


		private void addMonthSource ( SAExcelTemplateDotNet xlw, int cyMonth) {
			xlw.set_DataSource("CM",10,getAbbr(cyMonth));
			xlw.set_DataSource("CM1",10,getAbbr(lookup.GetCYMonth(cyMonth, -1)));
			xlw.set_DataSource("CM2",10,getAbbr(lookup.GetCYMonth(cyMonth, -2)));
			xlw.set_DataSource("CM3",10,getAbbr(lookup.GetCYMonth(cyMonth, -3)));
			xlw.set_DataSource("CM4",10,getAbbr(lookup.GetCYMonth(cyMonth, -4)));
			xlw.set_DataSource("TIME",10,DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString());
			string tmpStr = getAbbr(cyMonth);
			int i = tmpStr.IndexOf(")",1,tmpStr.Length-1);
			tmpStr = tmpStr.Substring(1, i-1);		 
			xlw.set_DataSource("REPORTMONTH",10,"Report Month: "+tmpStr+" " + (cyMonth/100).ToString());
			xlw.set_DataSource("ATITLE",10,"ORIGINAL FOR CURRENT MONTH " + getAbbr(cyMonth) + " VS. FIRST REVISION FOR PREVIOUS MONTH " +getAbbr(lookup.GetCYMonth(cyMonth, -1)) );
			xlw.set_DataSource("BTITLE",10,"ORIGINAL FOR PREVIOUS MONTH " + getAbbr(lookup.GetCYMonth(cyMonth, -1)).ToUpper() + " AND FIRST REVISION FOR PREVIOUS MONTH " +getAbbr(lookup.GetCYMonth(cyMonth, -1)) );
			xlw.set_DataSource("CTITLE",10,"ORIGINAL AND 2ND REVISION FOR " + getAbbr(lookup.GetCYMonth(cyMonth, -2)).ToUpper() );
			xlw.set_DataSource("DTITLE",10,"ORIGINAL AND 2ND REVISION FOR " + getAbbr(lookup.GetCYMonth(cyMonth, -3)).ToUpper() );
			xlw.set_DataSource("ETITLE",10,"ORIGINAL FNS-388 AND FINAL FNS-46 FOR 4TH PRECEEDING MONTH " + getAbbr(lookup.GetCYMonth(cyMonth, -4)).ToUpper() );
			xlw.set_DataSource("FTITLE",10,"FIRST REVISION FNS-388 AND FINAL FNS-46 FOR 4TH PRECEEDING MONTH " + getAbbr(lookup.GetCYMonth(cyMonth, -4)).ToUpper() );

			tmpStr = "Report Month: "+tmpStr+" " + (cyMonth/100).ToString();
			xlw.set_DataSource("sDATE",1,"Date:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString());
			xlw.set_DataSource("sTIME",1,"Time:" + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortTimeString());
			xlw.set_DataSource("FYMonth",1,tmpStr);

		}


		private void addDataSource ( SAExcelTemplateDotNet xlw, DataSet ds) {
			object[,] empData = new Object[1, 45];
			for ( int i = 0; i < 45; i++)
				empData[0,i] = " ";
				
			if ( ds.Tables[0].Rows.Count < 1 )
				xlw.set_DataSource("",10, empData);
			else
				xlw.set_DataSource("", 65000, ds);
		}


		private void replaceElement (StringBuilder sql) {
			sql.Replace("$E1$", "30001");
			sql.Replace("$E2$", "30002");
			sql.Replace("$E3$", "30003");
			sql.Replace("$E4$", "30004");
			sql.Replace("$E5$", "30005");
			sql.Replace("$E6$", "30706");
			sql.Replace("$E9$", "30009");
			sql.Replace("$E10$", "30010");
			sql.Replace("$E11$", "30708");
			sql.Replace("$EB$", "60001");
		}

		protected override void GetTimeList() {
			string[] timeIn = this.TimeIn.Split(new Char[] {','});
			//StringBuilder timeList = new StringBuilder();
			//return timeIn[0];
			int cm = Convert.ToInt32(timeIn[0]);
            if (Convert.ToInt32(timeIn[0].Substring(4, 2)) > 9)
            {
                FiscalYear = Convert.ToInt32(timeIn[0].Substring(0, 4)) + 1;
            }
            else
            {
                FiscalYear = Convert.ToInt32(timeIn[0].Substring(0, 4));
            }
			cyMonth = cm;
		}


		protected override  void GetLocationList() {
		 ;
		}


		new public double Ratio {
			get { return _ratio;}
			set { _ratio = value;}
		}
	}


	public class NdbAFSPA017R2 :NdbFSPA017R2{
		public NdbAFSPA017R2() {
			this.isAnalysis = true;
		}
	}
}
