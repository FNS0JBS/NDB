using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using SoftArtisans.OfficeWriter.ExcelWriter;

using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Diagnostics;

namespace Ndb8.Business 
{
	public class NdbEARSSIAA : NdbReport 
	{
		protected string reportName,reportTemplatePath,WorksheetName;
		protected string ProgramId,CYMonthStart,CYMonthEnd;	
		protected int locationId, fiscalYear;		

		public NdbEARSSIAA() 
		{
			this.ReportName = "EARSSIAA";
		}
		
		public void init(){
			string timeStr = this.TimeIn.Split(new Char[]{','})[0];
			fiscalYear = Convert.ToInt32(timeStr.Substring(0,4));
			//Location
			string locationStr = this.LocationIn.Split(new Char[]{','})[0];
			locationId = Convert.ToInt32(locationStr);			
		}

		public override SAExcelApplication GenerateWorkBook(){
			init();
			
			this.reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".")+"/template/"+this.ReportName+".xlsx";
		
			xlw.Open(reportTemplatePath);

			//page 1, Chart
			xlw.set_DataSource("NoFinancial", 1, getData1("Financial", locationId, fiscalYear));
			xlw.set_DataSource("NoDirect", 1, getData1("Direct", locationId, fiscalYear));
			xlw.set_DataSource("NoSocial", 1, getData1("Social", locationId, fiscalYear));
			xlw.set_DataSource("NoIndirect", 1, getData1("Indirect", locationId, fiscalYear));
			
			string chartTitle = "FY " + fiscalYear + " Reporting";
			string chartHeader = "Number of Implementing Agencies Reporting for FY " + fiscalYear;
			string TIA = "Total Implementing Agencies - " + getData1("Total", locationId, fiscalYear);

			xlw.set_DataSource("ChartTitle", 1, chartTitle);
			xlw.set_DataSource("ChartHeader", 1, chartHeader);
			xlw.set_DataSource("TIA", 1, TIA);

//			xlw.set_DataSource("ds1", 65000, getData1(locationId, fiscalYear));

			//page 2 
			xlw.set_DataSource("ds2", 65000, getData2(locationId, fiscalYear));

			//page 3
			xlw.set_DataSource("A_1a", 1, getData3("A_1a", locationId, fiscalYear));
			xlw.set_DataSource("E_1a", 1, getData3("E_1a", locationId, fiscalYear));
			xlw.set_DataSource("A_1b", 1, getData3("A_1b", locationId, fiscalYear));
			xlw.set_DataSource("E_1b", 1, getData3("E_1b", locationId, fiscalYear));
			xlw.set_DataSource("A_2a", 1, getData3("A_2a", locationId, fiscalYear));
			xlw.set_DataSource("E_2a", 1, getData3("E_2a", locationId, fiscalYear));
			xlw.set_DataSource("A_2b", 1, getData3("A_2b", locationId, fiscalYear));
			xlw.set_DataSource("E_2b", 1, getData3("E_2b", locationId, fiscalYear));
			xlw.set_DataSource("A_3", 1, getData3("A_3", locationId, fiscalYear));
			xlw.set_DataSource("E_3", 1, getData3("E_3", locationId, fiscalYear));
			xlw.set_DataSource("A_10", 1, getData3("A_10", locationId, fiscalYear));
			xlw.set_DataSource("E_10", 1, getData3("E_10", locationId, fiscalYear));

			//page 4
			xlw.set_DataSource("Q1a", 65000, getData4("1a_4", locationId, fiscalYear));
			xlw.set_DataSource("Q1b", 65000, getData4("1b_4", locationId, fiscalYear));
			xlw.set_DataSource("Q2a", 65000, getData4("2a_2", locationId, fiscalYear));
			xlw.set_DataSource("Q2b", 65000, getData4("2b_2", locationId, fiscalYear));

			xlw.set_DataSource("FiscalYear", 1, "FY"+fiscalYear.ToString());

			SAExcelApplication xlApp = new SAExcelApplication();
			xlApp = xlw.Process("out.xls", SAProcessMethod.saProcessOpenForScripting, 0);	
			return xlApp;				
		} 

//		private DataSet getData1(int location, int fiscalYear){
//			StringBuilder sql = new StringBuilder(
//				@"
//SELECT 'Financial Data' AS Question, COUNT(DISTINCT(S.AgencyId)) AS NoIA
//FROM dbo.FSubmissionRecentType('759') S 
//INNER JOIN TSubmissionData759 SD ON S.SubmissionId = SD.SubmissionId 
//INNER JOIN TFormCell FC ON SD.FormCellId = FC.FormCellId
//INNER JOIN TCYMonth M ON S.ForCYMonth = M.CYMonth
//INNER JOIN TAgency A ON S.AgencyId = A.AgencyId
//INNER JOIN TState ST ON A.StateId = ST.StateId
//WHERE (SD.FormCellId LIKE '759.%.9%' OR SD.FormCellId LIKE '759.%.10%')
// AND M.FiscalYear = $FiscalYear$  $Location$
//
//UNION ALL
//
//SELECT 'Direct Data' AS Question, COUNT(DISTINCT(S.AgencyId)) AS NoIA
//FROM dbo.FSubmissionRecentType('759') S 
//INNER JOIN TSubmissionData759 SD ON S.SubmissionId = SD.SubmissionId 
//INNER JOIN TFormCell FC ON SD.FormCellId = FC.FormCellId
//INNER JOIN TCYMonth M ON S.ForCYMonth = M.CYMonth
//INNER JOIN TAgency A ON S.AgencyId = A.AgencyId
//INNER JOIN TState ST ON A.StateId = ST.StateId
//WHERE (FC.FormId = '759' AND FC.RowNumber IN ('1', '3', '4', '6') OR FC.RowNumber LIKE '1a%' OR FC.RowNumber LIKE '1b%' OR FC.RowNumber LIKE '2a%' OR FC.RowNumber LIKE '2b%' OR FC.RowNumber LIKE '3_%' OR FC.RowNumber LIKE '5_%')
// AND M.FiscalYear = $FiscalYear$  $Location$
//
//UNION ALL
//
//SELECT 'Social Engineering' AS Question, COUNT(DISTINCT(S.AgencyId)) AS NoIA
//FROM dbo.FSubmissionRecentType('759') S 
//INNER JOIN TSubmissionData759 SD ON S.SubmissionId = SD.SubmissionId 
//INNER JOIN TFormCell FC ON SD.FormCellId = FC.FormCellId
//INNER JOIN TCYMonth M ON S.ForCYMonth = M.CYMonth
//INNER JOIN TAgency A ON S.AgencyId = A.AgencyId
//INNER JOIN TState ST ON A.StateId = ST.StateId
//WHERE (FC.FormId = '759' AND FC.RowNumber LIKE '7%')
// AND M.FiscalYear = $FiscalYear$  $Location$
//
//UNION ALL
//
//SELECT 'Indirect Data' AS Question, COUNT(DISTINCT(S.AgencyId)) AS NoIA
//FROM dbo.FSubmissionRecentType('759') S 
//INNER JOIN TSubmissionData759 SD ON S.SubmissionId = SD.SubmissionId 
//INNER JOIN TFormCell FC ON SD.FormCellId = FC.FormCellId
//INNER JOIN TCYMonth M ON S.ForCYMonth = M.CYMonth
//INNER JOIN TAgency A ON S.AgencyId = A.AgencyId
//INNER JOIN TState ST ON A.StateId = ST.StateId
//WHERE (FC.FormId = '759' AND FC.RowNumber LIKE '8%')
// AND M.FiscalYear = $FiscalYear$  $Location$
//				"
//				);
//
//			sql.Replace("$FiscalYear$", fiscalYear.ToString());
//				
//			if (location > 0) sql.Replace("$Location$","and S.stateid = " + location);
//			else if (location < 0) sql.Replace("$Location$","and S.regionid = " + location);
//			else sql.Replace("$Location$","");
//
//			return SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
//		}
//

		private int getData1(string question, int location, int fiscalYear){
			StringBuilder sql = new StringBuilder(
				@"
SELECT COUNT(DISTINCT(S.AgencyId)) FROM dbo.FSubmissionRecentType('759') S 
INNER JOIN TSubmissionData759 SD ON S.SubmissionId = SD.SubmissionId 
INNER JOIN TFormCell FC ON SD.FormCellId = FC.FormCellId
INNER JOIN TCYMonth M ON S.ForCYMonth = M.CYMonth
INNER JOIN TAgency A ON S.AgencyId = A.AgencyId
INNER JOIN TState ST ON A.StateId = ST.StateId
WHERE $FormCellId$ AND M.FiscalYear = $FiscalYear$  
$Location$
				"
				);

			string formCellId;

			switch(question){
				case "Financial":
					formCellId = "(SD.FormCellId LIKE '759.%.9%' OR SD.FormCellId LIKE '759.%.10%')";
					break;
				case "Direct":
					formCellId = "((FC.FormId = '759' AND FC.RowNumber IN ('3','4', '6')) OR FC.RowNumber LIKE '1a%' OR FC.RowNumber LIKE '1b%' OR FC.RowNumber LIKE '2a%' OR FC.RowNumber LIKE '2b%' OR FC.RowNumber LIKE '3_%' OR FC.RowNumber LIKE '5_%')";
					break;
				case "Social":
					formCellId = "(FC.FormId = '759' AND FC.RowNumber LIKE '7%')";
					break;
				case "Indirect":
					formCellId = "(FC.FormId = '759' AND FC.RowNumber LIKE '8%')";
					break;
				case "Total":
					formCellId = "(FC.FormId = '759')";
					break;
				default:
					formCellId = "";
					break;
			}

			sql.Replace("$FiscalYear$", fiscalYear.ToString());
			sql.Replace("$FormCellId$", formCellId);

				
			if (location > 0) sql.Replace("$Location$","and ST.StateId = " + location);
			else if (location < 0) sql.Replace("$Location$","and ST.RegionId = " + location);
			else sql.Replace("$Location$","");

			return (int)SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

		}

		private DataSet getData2(int location, int fiscalYear)
		{

			#region data query for sheet2
			StringBuilder sql = new StringBuilder(
				@"
DECLARE  @TOutput TABLE
(
	SubmissionId decimal(14,0),
	AgencyId varchar(10),
	StateName varchar(10),
	AgencyName varchar(70),
	Q1a varchar(3),
	Q1b varchar(3),
	Q2a varchar(3),
	Q2b varchar(3),
	Q3 varchar(3),
	Q4 varchar(3),
	Q5 varchar(3),
	Q6 varchar(3),
	Q7 varchar(3),
	Q8 varchar(3)	 
)
INSERT INTO @TOutput (SubmissionId, AgencyId, StateName, AgencyName)
SELECT DISTINCT S.SubmissionId, S.AgencyId, ST.ShortName, A.ShortName
FROM dbo.FSubmissionRecentType('759') S
INNER JOIN TAgency A ON S.AgencyId = A.AgencyId
INNER JOIN TState ST ON A.StateId = ST.StateId
INNER JOIN TCYMonth M ON S.ForCYMonth = M.CYMonth
AND M.FiscalYear = $FiscalYear$  
$Location$

UPDATE @TOutput 
SET Q1a = CASE ISNULL(SD.CellValue, 0) WHEN '1' THEN 'X-a' WHEN '2' THEN 'X-e' ELSE '' END
FROM @TOutput S INNER JOIN TSubmissionData759 SD ON S.SubmissionId = SD.SubmissionId
INNER JOIN TFormCell FC ON SD.FormCellId = FC.FormCellId
WHERE  FC.FormId = '759' AND FC.RowNumber = '1a'

UPDATE @TOutput 
SET Q1b = CASE ISNULL(SD.CellValue, 0) WHEN '1' THEN 'X-a' WHEN '2' THEN 'X-e' ELSE '' END
FROM @TOutput S INNER JOIN TSubmissionData759 SD ON S.SubmissionId = SD.SubmissionId
INNER JOIN TFormCell FC ON SD.FormCellId = FC.FormCellId
WHERE  FC.FormId = '759' AND FC.RowNumber = '1b'

UPDATE @TOutput 
SET Q2a = CASE ISNULL(SD.CellValue, 0) WHEN '1' THEN 'X-a' WHEN '2' THEN 'X-e' ELSE '' END
FROM @TOutput S INNER JOIN TSubmissionData759 SD ON S.SubmissionId = SD.SubmissionId
INNER JOIN TFormCell FC ON SD.FormCellId = FC.FormCellId
WHERE  FC.FormId = '759' AND FC.RowNumber = '2a'

UPDATE @TOutput 
SET Q2b = CASE ISNULL(SD.CellValue, 0) WHEN '1' THEN 'X-a' WHEN '2' THEN 'X-e' ELSE '' END
FROM @TOutput S INNER JOIN TSubmissionData759 SD ON S.SubmissionId = SD.SubmissionId
INNER JOIN TFormCell FC ON SD.FormCellId = FC.FormCellId
WHERE  FC.FormId = '759' AND FC.RowNumber = '2b'

UPDATE @TOutput 
SET Q3 = CASE ISNULL(SD.CellValue, 0) WHEN '1' THEN 'X-a' WHEN '2' THEN 'X-e' ELSE '' END
FROM @TOutput S INNER JOIN TSubmissionData759 SD ON S.SubmissionId = SD.SubmissionId
INNER JOIN TFormCell FC ON SD.FormCellId = FC.FormCellId
WHERE  FC.FormId = '759' AND FC.RowNumber = '3'

UPDATE @TOutput 
SET Q4 = 'X'
FROM @TOutput S INNER JOIN TSubmissionData759 SD ON S.SubmissionId = SD.SubmissionId
INNER JOIN TFormCell FC ON SD.FormCellId = FC.FormCellId
WHERE  FC.FormId = '759' AND FC.RowNumber = '4'

UPDATE @TOutput 
SET Q5 = 'X'
FROM @TOutput S INNER JOIN TSubmissionData759 SD ON S.SubmissionId = SD.SubmissionId
INNER JOIN TFormCell FC ON SD.FormCellId = FC.FormCellId
WHERE  FC.FormId = '759' AND FC.RowNumber = '5'

UPDATE @TOutput 
SET Q6 = 'X'
FROM @TOutput S INNER JOIN TSubmissionData759 SD ON S.SubmissionId = SD.SubmissionId
INNER JOIN TFormCell FC ON SD.FormCellId = FC.FormCellId
WHERE  FC.FormId = '759' AND FC.RowNumber = '6'

UPDATE @TOutput 
SET Q7 = 'X'
FROM @TOutput S INNER JOIN TSubmissionData759 SD ON S.SubmissionId = SD.SubmissionId
INNER JOIN TFormCell FC ON SD.FormCellId = FC.FormCellId
WHERE  FC.FormId = '759' AND FC.RowNumber = '7'

UPDATE @TOutput 
SET Q8 = 'X'
FROM @TOutput S INNER JOIN TSubmissionData759 SD ON S.SubmissionId = SD.SubmissionId
INNER JOIN TFormCell FC ON SD.FormCellId = FC.FormCellId
WHERE  FC.FormId = '759' AND FC.RowNumber = '8'

SELECT * FROM @TOutput ORDER BY StateName, AgencyName

"
				);

			#endregion data query for sheet2

			sql.Replace("$FiscalYear$", fiscalYear.ToString());
				
			if (location > 0) sql.Replace("$Location$","and ST.StateId = " + location);
			else if (location < 0) sql.Replace("$Location$","and ST.RegionId = " + location);
			else sql.Replace("$Location$","");
			
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			if (ds.Tables[0].Rows.Count == 0){
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
					"SELECT 0 SubmissionId, 'None' AgencyId, '' StateName, '' AgencyName, '' Q1a, '' Q1b, '' Q2a, '' Q2b, '' Q3, '' Q4, '' Q5, '' Q6, '' Q7, '' Q8");
			}

			return ds;
		}
		private int getData3(string question, int location, int fiscalYear){
			StringBuilder sql = new StringBuilder(
				@"
SELECT COUNT(DISTINCT(S.AgencyId)) FROM dbo.FSubmissionRecentType('759') S 
INNER JOIN TSubmissionData759 SD ON S.SubmissionId = SD.SubmissionId 
INNER JOIN TCYMonth M ON S.ForCYMonth = M.CYMonth
INNER JOIN TAgency A ON S.AgencyId = A.AgencyId
INNER JOIN TState ST ON A.StateId = ST.StateId
WHERE SD.FormCellId LIKE $FormCellId$ AND CellValue = $CellValue$
AND M.FiscalYear = $FiscalYear$  
$Location$
				"
			);

			string q = question.Substring(2, question.Length-2);
			string like = (q == "10")?q+".A'":q+".%'";
			string formCellId = "'759.%." + like;
			string CellValue = (question.Substring(0, 1) == "A")?"1":"2";

			sql.Replace("$FiscalYear$", fiscalYear.ToString());
			sql.Replace("$CellValue$", CellValue);
			sql.Replace("$FormCellId$", formCellId);

				
			if (location > 0) sql.Replace("$Location$","and ST.StateId = " + location);
			else if (location < 0) sql.Replace("$Location$","and ST.RegionId = " + location);
			else sql.Replace("$Location$","");

			return (int)SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());
		}
	

		private DataSet getData4(string question, int location, int fiscalYear){
			StringBuilder sql = new StringBuilder(
@"
SELECT ST.ShortName AS StateName, A.ShortName AS IA, SDT.CellValue AS EstmimationMethod FROM dbo.FSubmissionRecentType('759') S
INNER JOIN  TSubmissionDataText759 SDT ON SDT.SubmissionId = S.SubmissionId
INNER JOIN TCYMonth M ON S.ForCYMonth = M.CYMonth
INNER JOIN TAgency A ON S.AgencyId = A.AgencyId
INNER JOIN TState ST ON A.StateId = ST.StateId
WHERE SDT.FormCellId LIKE $FormCellId$ AND M.FiscalYear = $FiscalYear$ 
$Location$
AND RTRIM(LTRIM(SDT.CellValue)) NOT IN ('N/A', '', '0')
ORDER BY ST.ShortName, A.ShortName
"
			);

			sql.Replace("$FiscalYear$", fiscalYear.ToString());
			sql.Replace("$FormCellId$", "'759.%." + question + "%'");

				
			if (location > 0) sql.Replace("$Location$","and ST.StateId = " + location);
			else if (location < 0) sql.Replace("$Location$","and ST.RegionId = " + location);
			else sql.Replace("$Location$","");

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql.ToString());

			if (ds.Tables[0].Rows.Count == 0){
				ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, 
					"SELECT 'None' AS StateName, 'None' AS IA, 'N/A' AS EstmimationMethod");
			}

			return ds;
		}

		protected override void GetTimeList() {	
	
		}

		protected override void GetLocationList() {		

		}		

	}
}
