using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Data;
using SoftArtisans.OfficeWriter.ExcelWriter;
using System.Data.SqlClient;
using Ndb8.Common;
using Ndb8.DataAccess;

namespace Ndb8.Business
{
    public class ExcelReport46SEBT : ExcelReport
    {



        
        public ExcelReport46SEBT()
        {

        }
        public ExcelReport46SEBT(string formId, string formVersion, string submissionId, int maxRows = 1000) :
            base(formId, formVersion, submissionId, maxRows = 1000)
        {

        }


        public override Workbook GenerateWorkbook()
        {
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt.Open(TemplateFile);

            //Bind Submission Data and Text
            DataSet dsData = GetSubmissionDataAndText();
            //Bind MetaData
            DataSet dsMeta = GetSubmissionMetaData();
            //Bind ListData
            //DataSet dsList = GetSubmissionListData();
            DataSet dsList = GetSubmissionListDataFor46SEBT();
            //DataSet dsListOutput = GetSubmissionListDataFor46AS();

            DataBindingProperties bindingProperties = xlt.CreateDataBindingProperties();
            bindingProperties.MaxRows = MaxRows;

           
            xlt.BindData(dsData, "D", bindingProperties);   //bind SubmissionData and SubmissionDataText
            xlt.BindData(dsMeta, "M", bindingProperties);   //bind meta data
            //xlt.BindData(dsList, "L", bindingProperties);
            if (dsList.Tables.Count != 0)
                xlt.BindData(dsList, "J", bindingProperties);

            BindCellData(xlt, bindingProperties);            //bind common properties which is not in meta data queries, ex: PrintedOn
            xlt.RemoveExtraDataMarkers = true;
            xlt.PreserveStrings = true;
            xlt.Process();

            ExcelApplication xlApp = new ExcelApplication();
            Workbook wb = xlApp.Open(xlt);

            PostProcessing46SEBT(wb, dsMeta, dsData);

            return wb;
        }

        protected DataSet GetSubmissionListDataFor46SEBT()
        {
            string sql = SqlSubmissionDataRow46SEBT;
            //sql = sql.Replace("$TSUBMISSION$", GetSubmissionDBPrefix() + "TSUBMISSION" + FormId);
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, new SqlParameter[] { new SqlParameter("SubmissionId", SubmissionId) });
            return ds;
        }


        //Release#8.17 Sprint#108,Story#79958, 80573,79960 - Workflow FNS-46SEBT -- Jyoti Rathore
        #region FNS-46(SEBT)
        public static string SqlSubmissionDataRow46SEBTColumn = @"
				SELECT FC.ColumnDescription, SD.LookupId ProgramId, FC.ColumnNumber 
				FROM TSubmissionDataRow46SEBT SD
				INNER JOIN TFormCell FC ON FC.FormCellId = SD.FormCellId
				WHERE SD.SubmissionId = @submissionId AND SD.LookupId = 'S-EBT'
				GROUP BY SD.LookupId, FC.ColumnNumber, FC.ColumnDescription
				--ORDER BY SD.LookupId DESC
		        UNION ALL
		        SELECT FC.ColumnDescription, SD.LookupId ProgramId, FC.ColumnNumber 
				FROM TSubmissionDataRow46SEBT SD
				INNER JOIN TFormCell FC ON FC.FormCellId = SD.FormCellId
				WHERE SD.SubmissionId = @submissionId AND SD.LookupId != 'S-EBT'
				GROUP BY SD.LookupId, FC.ColumnNumber, FC.ColumnDescription
				";

        //Release#8.17 CR#79327 Sprint#S105 User story#79957, 81572 : Excel Report: S-EBT/FNS-46 (SEBT)

        public static string SqlSubmissionDataRow46SEBT = @"
		if  OBJECT_ID(N'tempdb.dbo.#TableA') IS NOT NULL DROP TABLE  #TableA;
		select FormCellId, MAX(CellValue) CellValue 
		into #TableA 
		from TSubmissionDataRow46SEBT 
		where SubmissionId=@submissionId
		Group by FormCellId
		;
		DECLARE @COLUMNS AS NVARCHAR(MAX)  
		DECLARE @QUERY  AS NVARCHAR(MAX)  
		SET @COLUMNS = STUFF((SELECT distinct ',' + QUOTENAME([FormCellID])   
		            FROM #TableA  
		            FOR XML PATH(''), TYPE  
		            ).value('.', 'NVARCHAR(MAX)')   
		        ,1,1,'')  
		;
		set @query = 'SELECT DISTINCT	' + @COLUMNS + '    
					FROM	#TableA  
					pivot   
					(  
						min([CellValue])  
						for [FormCellId] in (' + @COLUMNS + ')  
					) p   
					/*ORDER BY [ID] DESC*/';   
		execute(@query);  
		if  OBJECT_ID(N'tempdb.dbo.#TableA') IS NOT NULL DROP TABLE  #TableA;
				/*select * from TSubmissionDataRow46SEBT where SubmissionId=@submissionId*/
		";

        #endregion
        protected void PostProcessing46SEBT(Workbook wb_submission, DataSet ds_meta, DataSet ds_data)
        {
            DataRow drMeta = ds_meta.Tables[0].Rows[0];
            DataRow drData = ds_data.Tables[0].Rows[0];
            Worksheet sheet = wb_submission.Worksheets[0];
           

            if (string.IsNullOrEmpty(drMeta["ProgramDisplayName"].ToString()))
                sheet.Cells["D11"].Value = drMeta["ProgramId"].ToString();
            else
                sheet.Cells["D11"].Value = drMeta["ProgramDisplayName"].ToString();



            sheet.Cells["A8"].Value = "   "+drMeta["AgencyName"] + Environment.NewLine +
                                 "   " + drMeta["Address1"] + Environment.NewLine +
                                 "   " + drMeta["City"] + ", " + drMeta["State"] + ", " + drMeta["Zip"];


            
            //Remarks

            if (ds_data.Tables[0].Columns.Contains("46SEBT.202406.16.1"))
            {
                sheet.Cells["A36"].Value = sheet.Cells["A36"].Value + Convert.ToString(drData["46SEBT.202406.16.1"]);

            }
            string origCellValue = sheet.Cells["G8"].Value.ToString();
            int startIndex = origCellValue.Length;

            // NUMBER OF PROJECT AREAS:

            if (ds_data.Tables[0].Columns.Contains("46SEBT.202406.4a.1"))

            {
                sheet.Cells["G8"].Value = sheet.Cells["G8"].Value + " " + Convert.ToInt32(drData["46SEBT.202406.4a.1"]);
                sheet.Cells["G8"].GetCharacters(startIndex).Font.Bold = true;

            }

            //  NUMBER OF ISSUANCE POINTS:

            if (ds_data.Tables[0].Columns.Contains("46SEBT.202406.4b.1"))
            {
               
                sheet.Cells["G9"].Value = sheet.Cells["G9"].Value + " " + Convert.ToInt32(drData["46SEBT.202406.4b.1"]);
                origCellValue = sheet.Cells["G9"].Value.ToString();
                sheet.Cells["G9"].GetCharacters(startIndex).Font.Bold = true;

            }





            //Report Type
            string reportTypeName = drMeta["SubmissionTypeName"].ToString();
            string originalstring = " ___ Initial Report  ___ Final  ___ Revision";
            string finalReportString = string.Empty;

            //ReportMonthYear, Revision 
            string revision = drMeta["Revision"].ToString();
                     

            if (reportTypeName.Equals("Monthly") && revision !="0")
            {
               sheet.Cells["C8"].Value = " _X_ Initial Report  ___ Final  _X_ Revision";

                CharacterRun charrun1 = sheet.Cells["C8"].GetCharacters(1, 2);
                CharacterRun charrun2 = sheet.Cells["C8"].GetCharacters(32,3);
                charrun1.Font.Bold = true;
                charrun1.Font.Underline = Font.UnderlineStyle.Single;
                charrun2.Font.Bold = true;
                charrun2.Font.Underline = Font.UnderlineStyle.Single;
            }

            else if (reportTypeName.Equals("Monthly"))
            {
                sheet.Cells["C8"].Value = originalstring.ToString().Replace(" ___ Initial Report", " _X_ Initial Report");
                CharacterRun charrun1 = sheet.Cells["C8"].GetCharacters(1, 2);
                charrun1.Font.Bold = true;
                charrun1.Font.Underline = Font.UnderlineStyle.Single;
            }

            //ReportMonth, Year, Revision 
            string ForCYMonthFiscalYear = drMeta["ForCYMonthFiscalYear"].ToString();
            string onCYMonthCalendarYear = drMeta["OnCYMonthCalendarYear"].ToString();
            string onCYMonthFiscalYear = drMeta["OnCYMonthFiscalYear"].ToString();
            string forCYMonth = drMeta["ForCYMonth"].ToString();
            string onCYMonth = drMeta["OnCYMonth"].ToString();

            sheet.Cells["C9"].Value = "For " + onCYMonth.Substring(4,2) + "/" + onCYMonthCalendarYear + ", Revision " + revision;
            CharacterRun charrun3 = sheet.Cells["C9"].GetCharacters(4,6);
            charrun3.Font.Bold = true;
            CharacterRun charrun4 = sheet.Cells["C9"].GetCharacters(21, 2);
            charrun4.Font.Bold = true;

            if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])))
            {
                string stampDate = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])).Date.ToString("MM/dd/yyyy");

                sheet.Cells["A39"].Value = sheet.Cells["A39"].Value.ToString().Remove(sheet.Cells["A39"].Value.ToString().IndexOf("%%=M.StampDate"))
                + "  " + stampDate;
                
            }
            else
            {
                sheet.Cells["A39"].Value = sheet.Cells["A39"].Value.ToString().Remove(sheet.Cells["A39"].Value.ToString().IndexOf("%%=M.StampDate"));

            }


            //sheet.Cells["B39"].Value = sheet.Cells["B39"].Value.ToString().Remove(sheet.Cells["B39"].Value.ToString().IndexOf("%%=M.UserName"))
            // + "  " + drMeta["Username"].ToString();
            sheet.Cells["B39"].Value = sheet.Cells["B39"].Value.ToString().Remove(sheet.Cells["B39"].Value.ToString().IndexOf("%%=M.LastUpdateUserId"))
             + "  " + drMeta["LastUpdateUserId"].ToString();


            if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["UpdateDateTime"])))
            {
                string lastUpdatedDate = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["UpdateDateTime"])).Date.ToString("MM/dd/yyyy");

                sheet.Cells["F39"].Value = sheet.Cells["F39"].Value.ToString().Remove(sheet.Cells["F39"].Value.ToString().IndexOf("%%=M.UpdateDateTime"))
                + "  " + lastUpdatedDate;

            }

        }
    }
}