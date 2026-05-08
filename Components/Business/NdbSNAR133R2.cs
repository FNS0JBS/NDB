using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Diagnostics;

namespace Ndb8.Business {

	public class NdbSNAR133R2 : NdbReport {

		string errorString = "There is no data for the selected criteria.";
	
		protected string locationStr ;	
		protected string timeStr;
		protected int endMonth;
		protected int START_ROW = 12;
		protected int AVG_COLUMN = 16;
		protected int workSheetCount=1;

		private string[] regionName = {"Northeast", "Mid-Atlantic", "Southeast", "Midwest","Southwest","Mountain Plains","Western","US"};
		private string[] regionShortName = {"NERO", "MARO", "SERO", "MWRO","SWRO","MPRO","WRO","US"};

					
		public NdbSNAR133R2() {
			this.ReportName = "SNAR133R2";
		}


		public override SAExcelApplication GenerateWorkBook(){

			GetTimeList();
			GetLocationList();

			xlApp = new SAExcelApplication();
			xlApp.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/template/SNAR133R2.xlsx", false);


			if (locationStr == "X")
				PutAll();
			else if (Convert.ToInt32(locationStr) < 0) 
				PutOneRegion(locationStr);
			else if (Convert.ToInt32(locationStr) > 0 && Convert.ToInt32(locationStr.Length) < 4) 
				PutOneState(locationStr);
			else
				PutUS();

			return xlApp;
		}

		public void PutAll(){
		
			string sql = GetRawDataSql();
			//loop to get the sql for all region and US level, and get the dataset
			for(int i = -8; i<=-2;i++){
				string locationId = i.ToString();
				sql += GetStateMonthlyData(locationId) + GetStateAverageData(locationId) + GetMonthlyAverageData(locationId) + GetAverageData(locationId);
				if (i>-8)
					createOneSheet(locationId);
				else
					SetHeader(xlApp.Worksheets[1],locationId);
			}
			sql+= GetMonthlyAverageData("0") + GetAverageData("0");
			DataSet data = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

			//loop and populate data for all regions
			for(int i=1; i<=7;i++){
				FillBlockData(xlApp.Worksheets[i],data.Tables[4*(i-1)], data.Tables[4*(i-1)+1],START_ROW);
				int continueLine = data.Tables[4*(i-1)+1].Rows.Count + START_ROW + 1;
				FillBlockData(xlApp.Worksheets[i],data.Tables[4*(i-1)+2], data.Tables[4*(i-1)+3],continueLine);
			}

			//add the last tab for US tab
			createOneSheet("0");
			FillBlockData(xlApp.Worksheets[workSheetCount],data.Tables[28], data.Tables[29],START_ROW);
		}


		public void PutOneRegion(string locationId){
			// get the sql for this region and US level, and get the dataset
			string sql = GetRawDataSql() + GetStateMonthlyData(locationId) + GetStateAverageData(locationId) 
				+ GetMonthlyAverageData(locationId) + GetAverageData(locationId)
				+ GetMonthlyAverageData("0") + GetAverageData("0");
			DataSet data = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

			// fill out all state data
			SetHeader(xlApp.Worksheets[workSheetCount],locationId);
			FillBlockData(xlApp.Worksheets[workSheetCount],data.Tables[0], data.Tables[1],START_ROW);
			// fill out region average data
			int continueLine = data.Tables[1].Rows.Count + START_ROW + 1;
			FillBlockData(xlApp.Worksheets[workSheetCount],data.Tables[2], data.Tables[3],continueLine);

			// add US tab
			createOneSheet("0");
			FillBlockData(xlApp.Worksheets[workSheetCount],data.Tables[4], data.Tables[5],START_ROW);
		}

		public void PutUS(){
			// get sql for US level, and get the dataset
			string sql = GetRawDataSql() + GetMonthlyAverageData("0") + GetAverageData("0");
			DataSet data = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

			// fill out data
			SetHeader(xlApp.Worksheets[workSheetCount],"0");
			FillBlockData(xlApp.Worksheets[workSheetCount],data.Tables[0], data.Tables[1],START_ROW);
		}


		public void PutOneState(string locationId){

			// get sql for state and US level, and get the dataset
			string sql = GetRawDataSql() + GetStateMonthlyData(locationId) + GetStateAverageData(locationId) 
				+ GetMonthlyAverageData("0") + GetAverageData("0");
			DataSet data = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			
			// fill state data
			SetHeader(xlApp.Worksheets[workSheetCount],locationId);
			FillBlockData(xlApp.Worksheets[workSheetCount],data.Tables[0], data.Tables[1],START_ROW);

			// add US tab
			createOneSheet("0");
			FillBlockData(xlApp.Worksheets[workSheetCount],data.Tables[2], data.Tables[3],START_ROW);
		}


		public void FillBlockData(SAWorksheet sheet, DataTable dt1, DataTable dt2, int row){

			FillDataPartOne(sheet, dt1, row);
			FillDataPartTwo(sheet, dt2, row);
		}

		public void FillDataPartOne(SAWorksheet sheet, DataTable ds, int startRow){

			int rowCount = ds.Rows.Count/12;

			if (rowCount > 0)
				for(int i = 0; i<rowCount; i++){
					int line = startRow+i;
					//CR 2333 - Ignore LOC
					sheet.Cells[line,1].Value = ds.Rows[12*i].IsNull("LOC")?"":ds.Rows[12*i]["LOC"];
					sheet.Cells[line,2].Value = ds.Rows[12*i]["Name"];
                    //CR 2361 - show n/a if agency not participating in that month (agency only participate in several months in the selected time range)
					for(int j = 0; j< 12; j++)
						sheet.Cells[line,3+j].Value = ds.Rows[12 * i + j].IsNull("MAvg")?"n/a":ds.Rows[12*i+j]["MAvg"];
				}
			else
				sheet.Cells[startRow, 1].Value = errorString;
		}

		public void FillDataPartTwo(SAWorksheet sheet, DataTable ds, int startRow){

			int rowCount = ds.Rows.Count;

			if (rowCount > 0)
				for(int i = 0; i<rowCount; i++){
					int line = startRow+i; 
					sheet.Cells[line,AVG_COLUMN-1].Value= ds.Rows[i]["NCount"];
					sheet.Cells[line,AVG_COLUMN].Value= ds.Rows[i]["AvgM"];
					sheet.Cells[line,17].Formula="=IF(P"+line.ToString()+"<>\"\",P"+line.ToString()+"*J5,\"\")";
					sheet.Cells[line,18].Formula="=IF(Q"+line.ToString()+"<>\"\",Q"+line.ToString()+"*J6,\"\")";
				}
		}


		private string GetRawDataSql(){
			StringBuilder sqlRawData = new StringBuilder(@"
			DECLARE 
			@ForCYMonth INT, 
			@ForCYMonthEnd INT

			SET @ForCYMonth = $TimeId$
			SET @ForCYMonthEnd = DBO.FGetNextCYMonth(@ForCYMonth, 11) 

			DECLARE @TSubmission TABLE (
				[SUBMISSIONID] [DECIMAL](14, 0) NOT NULL ,
				[AGENCYID] [VARCHAR] (10) COLLATE SQL_LATIN1_GENERAL_CP1_CI_AS NOT NULL ,
				[FORCYMONTH] [INT] NOT NULL ,
				[ONCYMONTH] [INT] NOT NULL ,
				[SUBMISSIONTYPEID] [VARCHAR] (10) COLLATE SQL_LATIN1_GENERAL_CP1_CI_AS NOT NULL ,
				[REVISION] [INT] NOT NULL 
				)

			DECLARE @Temp TABLE (
				[SUBMISSIONID] [DECIMAL](14, 0) NOT NULL ,
				[AGENCYID] [VARCHAR] (10) COLLATE SQL_LATIN1_GENERAL_CP1_CI_AS NOT NULL ,
				[FORCYMONTH] [INT] NOT NULL ,
				[ONCYMONTH] [INT] NOT NULL ,
				[SUBMISSIONTYPEID] [VARCHAR] (10) COLLATE SQL_LATIN1_GENERAL_CP1_CI_AS NOT NULL ,
				[REVISION] [INT] NOT NULL 
				)

			DECLARE @RawData TABLE (
				[AgencyId] [VARCHAR] (10) COLLATE SQL_LATIN1_GENERAL_CP1_CI_AS NOT NULL ,
				[CYMonth] [INT] NOT NULL ,
				[L13] [decimal](19, 6) NULL,
				[L14] [decimal](19, 6) NULL,
				[L18] [decimal](19, 6) NULL
				)

			INSERT INTO @TSubmission
			SELECT S.SubmissionId, S.AgencyId, S.ForCYMonth, S.OnCYMonth, S.SubmissionTypeId, S.Revision
			FROM TSubmission798 S
				INNER JOIN TCYMonth T ON S.ForCYMonth = T.CYMonth
				INNER JOIN TCYMonth TUpper ON T.FiscalYear <= TUpper.FiscalYear
				INNER JOIN TAgency_Program_FormWhen APFW ON APFW.AgencyId = S.AgencyId AND --@ForCYMonthEnd <=APFW.CYMonthEnd AND @ForCYMonth >=APFW.CYMonthStart
			    ----- since the period may span across more than one agency's active time ---
				((@ForCYMonthEnd <=APFW.CYMonthEnd AND @ForCYMonth >=APFW.CYMonthStart) OR
					 (APFW.CYMonthEnd between @ForCYMonth and @ForCYMonthEnd) OR
					 (APFW.CYMonthStart between @ForCYMonth and @ForCYMonthEnd))
				----------------------

            WHERE T.CYMonth >=  @ForCYMonth AND TUpper.CYMonth = @ForCYMonthEnd AND 
				S.ProgramId = 'WIC' AND S.formId= '798' AND S.StatusId = 'P' AND 
				APFW.ProgramId = 'WIC' AND APFW.FormId = '798'


			INSERT INTO @Temp
			SELECT S.*
			FROM @TSubmission S INNER JOIN TSubmissionType ST ON S.SubmissionTypeId = ST.SubmissionTypeId
					INNER JOIN ( SELECT AgencyId, ForCYMonth, OnCYMonth, MAX(SubmissionTypeWeight*100 + Revision) MaxWeight
						FROM @TSubmission S INNER JOIN TSubmissionType ST ON S.SubmissionTypeId = ST.SubmissionTypeId
						GROUP BY S.AgencyId, S.ForCYMonth, S.OnCYMonth ) SMax
					ON S.AgencyId = SMax.AgencyId AND S.ForCYMonth = SMax.ForCYMonth AND S.OnCYMonth = SMax.OnCYMonth
			WHERE (ST.SubmissionTypeWeight * 100 + S.Revision) = SMax.MaxWeight
			        

			DELETE @TSubmission

			INSERT INTO @TSubmission
			SELECT S.*
			FROM @Temp S
				INNER JOIN TCYMonth T ON S.ForCYMonth = T.CYMonth
				INNER JOIN ( SELECT AgencyId, FiscalYear, Max(S.OnCYMonth) MaxWeight
					FROM @Temp S INNER JOIN TCYMonth T ON S.ForCYMonth = T.CYMonth
						GROUP BY S.AgencyId, T.FiscalYear) SMax
				ON S.AgencyId =  SMax.AgencyId AND S.OnCYMonth = SMax.MaxWeight 
			WHERE T.FiscalYear = SMax.FiscalYear


			INSERT INTO @RawData
			SELECT LT.AgencyId, 
				LT.CYMonth,
				SUM(CASE WHEN FormCellId LIKE '%.13.%' THEN CellValue ELSE 0 END) L13,
				SUM(CASE WHEN FormCellId LIKE '%.14.%' THEN CellValue ELSE 0 END) L14,
				SUM(CASE WHEN FormCellId LIKE '%.18E.%' THEN CellValue ELSE 0 END) L18
			FROM   (SELECT APFW.AgencyId, T.CYMonth FROM TCYMonth T CROSS JOIN TAgency_Program_FormWhen APFW 
				WHERE T.CYMonth BETWEEN @ForCYMonth AND @ForCYMonthEnd AND 
					APFW.ProgramId = 'WIC' AND APFW.FormId ='798' AND --APFW.CYMonthStart <= @ForCYMonth AND APFW.CYMonthEnd >= @ForCYMonthEnd
                    -- CR2361, either the period falls on agency's active time, or agency's start or end falls on the period. 
                    ((@ForCYMonthEnd <=APFW.CYMonthEnd AND @ForCYMonth >=APFW.CYMonthStart) OR
					 (APFW.CYMonthEnd between @ForCYMonth and @ForCYMonthEnd) OR
					 (APFW.CYMonthStart between @ForCYMonth and @ForCYMonthEnd))
                ) LT
				LEFT OUTER JOIN 
					( SELECT S.AgencyId,  DBO.FGetCYMonth(S.ForCYMonth, PFFC.PointOfTimeId) CYMonth, SD.FormCellId, SD.CellValue
					FROM @TSubmission S INNER JOIN TSubmissionData798 SD ON S.SubmissionId = SD.SubmissionId
					INNER JOIN TFormCell FC ON SD.FormCellId = FC.FormCellId
					INNER JOIN TProgram_Form_FormCell PFFC ON FC.FormCellId = PFFC.FormCellId
				WHERE FC.FormId = '798' AND RowNumber IN ('14','18E','13') AND PFFC.ProgramId = 'WIC' AND PFFC.FormId = '798' AND PFFC.PointOfTimeId <> 'CM'
					) S ON LT.AgencyId = S.AgencyId AND LT.CYMonth = S.CYMonth
			GROUP BY LT.AgencyId, LT.CYMonth
			ORDER BY LT.AgencyId, LT.CYMonth


		");
			sqlRawData.Replace("$TimeId$",timeStr);
			return sqlRawData.ToString();
		}

		private string GetStateMonthlyData(string locationId){

			StringBuilder sqlStateMonthlyData = new StringBuilder(@"
				SELECT RD.AgencyId, LetterOfCreditNumber As LOC, CASE WHEN A.AgencyId LIKE '__990__' THEN LOWER(A.Name) ELSE S.Name END [NAME],
					CYMonth, --CASE WHEN L13=1 AND L18<>0 THEN CONVERT(Decimal(10,2), L14/L18) ELSE 0 END MAvg
				    --- CR 2361 if agency doesn't participate in this month, set Month Avg Food to null ---
					 CASE WHEN APFW.CYMonthStart is null then null
					      WHEN L13=1 AND L18<>0 THEN CONVERT(Decimal(10,2), L14/L18) ELSE 0 						  
					 END MAvg
                    ------
                    FROM @RawData RD
					INNER JOIN TAgency A ON RD.AgencyId = A.AgencyId
					INNER JOIN TState S ON A.StateId = S.StateId
					LEFT JOIN TLetterOfCredit LOC ON A.AgencyId = LOC.AgencyId AND LOC.ProgramId = 'WIC' AND --LOC.CYMonthStart <=@ForCYMonth AND LOC.CYMonthEnd >= @ForCYMonthEnd
                    ((LOC.CYMonthStart <=@ForCYMonth AND LOC.CYMonthEnd >= @ForCYMonthEnd) OR
					 (LOC.CYMonthStart between @ForCYMonth and @ForCYMonthEnd) OR
					 (LOC.CYMonthEnd between @ForCYMonth and @ForCYMonthEnd))
				-----CR 2361 See if agency participate in this cymonth.---
					LEFT JOIN TAgency_Program_FormWhen APFW on RD.AgencyID = APFW.AgencyId and APFW.ProgramId = 'WIC' AND APFW.FormId ='798' and (RD.CYMonth between APFW.CYMonthStart and APFW.CYMonthEnd) 
				------------
                WHERE S.$Location$= $LocationId$
				ORDER BY RD.AgencyId,  CYMonth

			");

			if (Convert.ToInt32(locationId) > 0)
				sqlStateMonthlyData.Replace("$Location$","StateId");
			else
				sqlStateMonthlyData.Replace("$Location$","RegionId");

			return sqlStateMonthlyData.Replace("$LocationId$", locationId).ToString();
		}

		private string GetStateAverageData(string locationId){
			StringBuilder sqlStateAverageData = new StringBuilder(@"
				SELECT RD.AgencyId, SUM(CASE WHEN L13=1 THEN 1 ELSE 0 END) As NCount, 
					 CONVERT(Decimal(10,2), ISNULL(AVG(CASE WHEN L13=1 THEN L14 ELSE NULL END)/AVG(CASE WHEN L13=1 THEN L18 ELSE NULL END),0)) As AvgM
				FROM @RawData RD
					INNER JOIN TAgency A ON RD.AgencyId = A.AgencyId
					INNER JOIN TState S ON A.StateId = S.StateId
				WHERE S.$Location$ = $LocationId$  
				GROUP BY RD.AgencyId
				ORDER BY RD.AgencyId

			");

			if (Convert.ToInt32(locationId) > 0)
				sqlStateAverageData.Replace("$Location$","StateId");
			else
				sqlStateAverageData.Replace("$Location$","RegionId");

			return sqlStateAverageData.Replace("$LocationId$", locationId).ToString();
		}

		private string GetMonthlyAverageData(string locationId){

			StringBuilder sqlMonthlyData = new StringBuilder(@"
				SELECT '' As AgencyId, '$LEVEL$ Average' As LOC, '' As [NAME],
					CYMonth, 
					CASE WHEN SUM(CASE WHEN L13=1 AND L18<> 0 THEN L18 ELSE 0 END) > 0 
						THEN CONVERT(Decimal(10,2), SUM(CASE WHEN L13=1 AND L18<> 0 THEN L14 ELSE 0 END)/SUM(CASE WHEN L13=1 AND L18<> 0 THEN L18 ELSE 0 END))
						ELSE 0
					END  As MAvg
				FROM @RawData RD
					INNER JOIN TAgency A ON RD.AgencyId = A.AgencyId
					INNER JOIN TState S ON A.StateId = S.StateId
				$LocationCondition$
				GROUP BY RD.CYMonth

			");

			if (Convert.ToInt32(locationId) < 0){
				sqlMonthlyData.Replace("$LocationCondition$","WHERE S.RegionId =" + locationId);
				sqlMonthlyData.Replace("$LEVEL$", "Regional");
			}
			else{
				sqlMonthlyData.Replace("$LocationCondition$","");
				sqlMonthlyData.Replace("$LEVEL$", "National");
			}

			return sqlMonthlyData.ToString();
		}

		private string GetAverageData(string locationId){
			StringBuilder sqlAverageData = new StringBuilder(@"
				SELECT '' As AgencyId, MIN(NCount) As NCount, CASE WHEN SUM(L18) >0 THEN  CONVERT(Decimal(10,2), SUM(L14)/SUM(L18)) ELSE 0 END As AvgM
				FROM (
				SELECT RD.AgencyId, SUM(CASE WHEN L13=1 THEN 1 ELSE 0 END) NCount, SUM(CASE WHEN L13 = 1 THEN L14 ELSE 0 END) L14, SUM(CASE WHEN L13 = 1 THEN L18 ELSE 0 END) L18
				FROM @RawData RD
					INNER JOIN TAgency A ON RD.AgencyId = A.AgencyId
					INNER JOIN TState S ON A.StateId = S.StateId $LocationCondition$
				GROUP BY RD.AgencyId
				) S

			");

			if (Convert.ToInt32(locationId) < 0)
				sqlAverageData.Replace("$LocationCondition$","AND S.RegionId =" + locationId);
			else
				sqlAverageData.Replace("$LocationCondition$","");

			return sqlAverageData.ToString();
		}

		private DataSet GetStateDescription(string locationId){

			string sql = @"SELECT ST.ShortName AS StateShortName, ST.Name AS StateName, Replace(R.Name, 'Region', '') As RegionName
							FROM TState ST INNER JOIN TRegion R ON ST.RegionId = R.RegionId
							WHERE ST.StateId = " + locationId;

			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
		}

		private SAWorksheet createOneSheet(string locationStr) {

			workSheetCount++;
			if (workSheetCount > 1 ) 
				xlApp.Worksheets[1].Copy();
		
			SAWorksheet sheet = xlApp.Worksheets[workSheetCount];
			sheet.PageSetup.PrintArea = sheet.Cells.get_Range(1,1,50,18); 
			sheet.ShowGridlines = 0;
			SetFooter(sheet);
			SetHeader(sheet, locationStr);
			for (int i = START_ROW; i<50;i++)
				for (int j = 1; j<=18; j++)
					sheet.Cells[i,j].ClearContents();
			return sheet; 
		}

		private void SetHeader(SAWorksheet sheet,string locationStr){

			DateTime a = new DateTime(Convert.ToInt32(timeStr)/100,Convert.ToInt32(timeStr)%100,1);
			DateTime b = new DateTime(endMonth/100,endMonth%100,1);
			sheet.Cells[8,8].Value = a.ToString("MMM yyyy") + " -";
			sheet.Cells[8,9].Value = b;
			sheet.Cells[10,3].Value = a;
			sheet.Cells[5,10].Value = this.AdjustedFactor;
			sheet.Cells[6,10].Value = this.InflatedFactor;
			sheet.Cells[1,17].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy");
			sheet.Cells[2,17].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("hh:mm:ss");

			string stateStr="";
			string regionStr="";
			string tabStr="A";
			int locationId = Convert.ToInt32(locationStr);
			if (locationId > 0){
				DataSet ds = GetStateDescription(locationStr);
				stateStr = "State: " + ds.Tables[0].Rows[0]["StateName"];
				regionStr= "Region: " + ds.Tables[0].Rows[0]["RegionName"];
				tabStr = ds.Tables[0].Rows[0]["StateShortName"].ToString();
			}else if (locationId < 0){
				regionStr= "Region: " + regionName[8+locationId];
				tabStr = regionShortName[8+locationId];
			}else{
				regionStr= "National Total";
				tabStr = "US";
			}

			sheet.Cells[2,1].Value= stateStr;
			sheet.Cells[3,1].Value = regionStr;
			sheet.Name = tabStr;
		}

		public void SetFooter(SAWorksheet sheet) {
			sheet.PageSetup.HeaderMargin = 0.25;
			sheet.PageSetup.LeftHeader = @"&""Arial""&09&B&I&UInternal Use Only. Not Authorized for Release.";
			sheet.PageSetup.LeftFooter = "&8Source: National Data Bank (NDB), USDA/Food and Nutrition Service";
			sheet.PageSetup.CenterFooter = "&8Page &P of &N";
		}
		
	
		protected override void GetTimeList() {		
			timeStr = this.TimeIn.Split(new Char[]{','})[0];
			endMonth = new Lookup().GetCYMonth(Convert.ToInt32(timeStr),11);
		}

		protected override void GetLocationList() {		
			locationStr = this.LocationIn.Split(new Char[]{','})[0];			

		}
	}
}
