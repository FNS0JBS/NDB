using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Data;
using SoftArtisans.OfficeWriter.ExcelWriter;
using System.Data.SqlClient;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business
{
    public class ExcelReport46AS : ExcelReport
    {
        public ExcelReport46AS()
        {

        }
        public ExcelReport46AS(string formId, string formVersion, string submissionId, int maxRows = 1000) :
            base(formId, formVersion, submissionId, maxRows = 1000)
        {

        }

        private static string SqlSubmissionGetDataRows46AS = @"
        create table #temptable
		(
				Column01 int,--'46AS.202110.6a.1'
				Column02 int,--'46AS.202110.6b.1'
				Column03 int,--'46AS.202110.6c.1'
				Column04 int,--'46AS.202110.6d.1'
				Column05 int,--'46AS.202110.6e.1'
				Column06 int,--'46AS.202110.6f.1'
				Column07 int,--'46AS.202110.6T.1'
				Column08 int,--'46AS.202110.7a.1'
				Column09 int,--'46AS.202110.7b.1'
				Column10 int,--'46AS.202110.7T.1'
				Column11 int,--'46AS.202110.8.1'
				Column12 int,--'46AS.202110.9.1'
				Column13 int,--'46AS.202110.10.1'
				Column14 int,--'46AS.202110.11.1'
				Column15 int,--'46AS.202110.12.1'
				Column16 int,--'46AS.202110.13.1'
				Column17 int,--'46AS.202110.14.1'
				Column18 int,--'46AS.202110.15.1'
				Column19 varchar,--'46AS.202110.16.1'
		);

		insert into #temptable 	
		(Column01,Column02,Column03,Column04,Column05,Column06,Column07,Column08,Column09,Column10,Column11,Column12,Column13,Column14,Column15,Column16,Column17,Column18,Column19)		
		VALUES  
		(
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and 	SDR.FormCellId ='46AS.202110.6a.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and 	SDR.FormCellId ='46AS.202110.6b.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and 	SDR.FormCellId ='46AS.202110.6c.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and	SDR.FormCellId ='46AS.202110.6d.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and	SDR.FormCellId ='46AS.202110.6e.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and 	SDR.FormCellId ='46AS.202110.6f.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and 	SDR.FormCellId ='46AS.202110.6T.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and 	SDR.FormCellId ='46AS.202110.7a.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and 	SDR.FormCellId ='46AS.202110.7b.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and 	SDR.FormCellId ='46AS.202110.7T.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and 	SDR.FormCellId ='46AS.202110.8.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and 	SDR.FormCellId ='46AS.202110.9.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and	SDR.FormCellId ='46AS.202110.10.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and	SDR.FormCellId ='46AS.202110.11.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and	SDR.FormCellId ='46AS.202110.12.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and 	SDR.FormCellId ='46AS.202110.13.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and 	SDR.FormCellId ='46AS.202110.14.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and 	SDR.FormCellId ='46AS.202110.15.1'),
		(select distinct SDR.CellValue from TSubmissionDataRow46AS SDR WHERE SubmissionId = $SUBMISSIONID$ and 	SDR.FormCellId ='46AS.202110.16.1'))
		
		select * from #temptable";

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

            DataSet dsListOutput = GetSubmissionListDataFor46AS();

            DataBindingProperties bindingProperties = xlt.CreateDataBindingProperties();
            bindingProperties.MaxRows = MaxRows;

            xlt.BindData(dsData, "D", bindingProperties);   //bind SubmissionData and SubmissionDataText
            xlt.BindData(dsMeta, "M", bindingProperties);   //bind meta data

            // Rel 7.4 CR 40248 - Add list data - FC 09/24/2018
            xlt.BindData(dsListOutput, "L", bindingProperties);   //bind list data

            BindCellData(xlt, bindingProperties);            //bind common properties which is not in meta data queries, ex: PrintedOn
            xlt.RemoveExtraDataMarkers = true;
            xlt.PreserveStrings = true;
            xlt.Process();

            ExcelApplication xlApp = new ExcelApplication();
            Workbook wb = xlApp.Open(xlt);

            PostProcessing46AS(wb, dsMeta);

            return wb;
        }

        /*protected DataSet GetSubmissionListDataFor46MI()
        {
            string sql = string.Empty;

            sql = SubmissionSql.SqlSubmission_ForListData;
            DataSet ds = SqlAccess.ExecuteDataset(Configuration.ConnectionString, CommandType.Text, sql, new SqlParameter[] {
                new SqlParameter("submissionId", SubmissionId),
                new SqlParameter("formId", FormId)
            });
            return ds;
        }*/
        protected DataSet GetSubmissionListDataFor46AS()
        {
            string sql = SqlSubmissionGetDataRows46AS;
            sql = sql.Replace("$SUBMISSIONID$", SubmissionId);
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, new SqlParameter[] { new SqlParameter("SubmissionId", SubmissionId) });

            return ds;
        }


        protected void PostProcessing46AS(Workbook wb_submission, DataSet ds_meta)
        {
            DataRow drMeta = ds_meta.Tables[0].Rows[0];
            Worksheet sheet = wb_submission.Worksheets[0];

            //Thomas Mathew Release 8.13 User Story 72939:FNS-46 CNMI Excel part 2 post processing 

            //1. NAME AND ADDRESS OF RECONCILIATION POINT
            //Believe this will always be Agency level...but include State block to be a bit safer
            if (drMeta["AgencyName"].ToString() != "")
            {
                sheet.Cells["A8"].Value = drMeta["AgencyName"] + Environment.NewLine + drMeta["Address1"] + Environment.NewLine + drMeta["City"] + ", " + drMeta["State"] + ", " + drMeta["Zip"]; //addr1 city state zip
            }
            else if (drMeta["State"].ToString() != "")
            {
                sheet.Cells["A8"].Value = drMeta["State"]; //addr1 city state zip
            }


            //2. TYPE OF REPORT 
            //First do line 8:
            if (drMeta["SubmissionTypeId"].ToString().ToUpper().Equals("INITIAL"))
            {
                sheet.Cells["C8"].Value = "  X  " + "Initial Report    ___ Final     ___ Revision";
                CharacterRun charrun1 = sheet.Cells["C8"].GetCharacters(1, 3);
                charrun1.Font.Underline = Font.UnderlineStyle.Single;
                charrun1.Font.Bold = true;
            }
            if (drMeta["SubmissionTypeId"].ToString().ToUpper().Equals("REVISION"))
            {
                sheet.Cells["C8"].Value = "  ___  Initial Report   X  Final     ___ Revision";
                CharacterRun charrun1 = sheet.Cells["C8"].GetCharacters(23, 3);
                charrun1.Font.Underline = Font.UnderlineStyle.Single;
                charrun1.Font.Bold = true;
            }
            if (drMeta["SubmissionTypeId"].ToString().ToUpper().Equals("FINAL"))
            {
                sheet.Cells["C8"].Value = "  ___  Initial Report  ___  Final      X  Revision";
                CharacterRun charrun1 = sheet.Cells["C8"].GetCharacters(38, 3);
                charrun1.Font.Underline = Font.UnderlineStyle.Single;
                charrun1.Font.Bold = true;
            }

            //Line 9:
            //Prod both 46 and 46PR it matches the "Sub/On" column in UI
            sheet.Cells["C9"].Value = "For " + drMeta["OnCyMonth"].ToString().Substring(4, 2) + "/" + drMeta["OnCyMonthFiscalYear"] + ", Revision " + drMeta["Revision"];
            int oneOrTwoMonth = drMeta["OnCyMonth"].ToString().Substring(4, 2).Length;
            sheet.Cells["C9"].GetCharacters(4, oneOrTwoMonth + 5).Font.Bold = true;
            sheet.Cells["C9"].GetCharacters(4, oneOrTwoMonth + 5).Font.Bold = true;
            sheet.Cells["C9"].GetCharacters(20 + oneOrTwoMonth, drMeta["Revision"].ToString().Length).Font.Bold = true;

            //3. PROJECT CODE FOR RECONCILIATION POINT
            //Per existing 46 logic, this field is strictly Agency.
            if (drMeta["AgencyId"].ToString() != "")
            {
                int len = sheet.Cells["C10"].Value.ToString().Length;
                sheet.Cells["C10"].Value = (sheet.Cells["C10"].Value).ToString() + "   " + drMeta["AgencyId"].ToString();
                sheet.Cells["C10"].GetCharacters(len+3, drMeta["AgencyId"].ToString().Length).Font.Bold = true;
            }


            //4. CONSOLIDATED RECONCILIATION REPORT
            //Bold the values to match PR look feel
            sheet.Cells["J8"].Style.Font.Bold = true;
            sheet.Cells["J9"].Style.Font.Bold = true;

            //5. Issuance Type used.             
            //Hmm so this is kind of "Project name". Doesn't seem to be accessible. Ok to hardcode in template for now.

            //STAMP DATE FIELD
            if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])))
            {
                sheet.Cells["A40"].Value = sheet.Cells["A40"].Value + " " + DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])).Date.ToString("MM/dd/yyyy");
                sheet.Cells["A40"].GetCharacters("STAMP/CERTIFY DATE ".Length, sheet.Cells["A40"].Value.ToString().Length - "STAMP/CERTIFY DATE ".Length).Font.Bold = true;
            }

            //Last updated By/On
            sheet.Cells["B40"].Value = (sheet.Cells["B40"].Value).ToString() + " " + drMeta["LastUpdateUserId"].ToString();
            sheet.Cells["F40"].Value = (sheet.Cells["F40"].Value).ToString() + " " + drMeta["UpdateDateTime"].ToString();

            sheet.Cells["B40"].GetCharacters("LAST UPDATED BY ".Length, sheet.Cells["B40"].Value.ToString().Length - "LAST UPDATED BY ".Length).Font.Bold = true;
            sheet.Cells["F40"].GetCharacters("LAST UPDATED ON ".Length, sheet.Cells["F40"].Value.ToString().Length - "LAST UPDATED ON ".Length).Font.Bold = true;


            //Printed on
            sheet.Cells["F41"].Value = "Printed On " + DateTime.Now.ToString();
        }
    }
}