using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Data;
using SoftArtisans.OfficeWriter.ExcelWriter;
using System.Configuration;



namespace Ndb8.Business
{
    public class ExcelReport366BQ : ExcelReport
    {
        public ExcelReport366BQ()
        {

        }
        public ExcelReport366BQ(string formId, string formVersion, string submissionId, int maxRows = 1000) :
            base(formId, formVersion, submissionId, maxRows = 1000)
        {

        }


        protected override void PostProcessing(Workbook wb_submission, DataSet ds_meta)
        {
            DataRow drMeta = ds_meta.Tables[0].Rows[0];
            Worksheet sheet = wb_submission.Worksheets[0];

            //RELEASE#8.12  Story#70676  Thomas Mathew
            //Agency ID and Name and bold them
            sheet.Cells["E3"].Value = (sheet.Cells["E3"].Value).ToString() + " " + drMeta["AgencyId"] + " " + drMeta["AgencyName"] + ", " + drMeta["ProgramId"];
            CharacterRun charrun1 = sheet.Cells["E3"].GetCharacters("A.STATE".Length + 1, sheet.Cells["E3"].Value.ToString().Length - "A.STATE".Length);
            charrun1.Font.Bold = true;


            //4. FEDERAL FISCAL YEAR
            sheet.Cells["E5"].Value ="    FY "+drMeta["ForCYMonthFiscalYear"] +", Quarter "+drMeta["ForCYMonthFiscalQuarter"] + ", Revision " + drMeta["Revision"] + ' ' + Environment.NewLine;
            sheet.Cells["E5"].GetCharacters("FY ".Length, 4).Font.Bold = true;
            //sheet.Cells["E5"].GetCharacters("Quarter ".Length, 1).Font.Bold = true;
            //sheet.Cells["E5"].GetCharacters("Revision ".Length, 2).Font.Bold = true;
            sheet.Cells["E5"].GetCharacters("FY YYYY, Quarter ".Length, 1).Font.Bold = true;
            sheet.Cells["E5"].GetCharacters("FY YYYY, Quarter Q, Revision ".Length, sheet.Cells["E5"].Value.ToString().Length - "FY YYYY, Quarter Q, Revision ".Length).Font.Bold = true;


            //4. FROM and TO
            sheet.Cells["E6"].Value = Convert.ToInt32(drMeta["ForCYMonthCalendarMonth"]) - 2;
            sheet.Cells["F6"].Value = drMeta["ForCYMonthCalendarYear"];
            sheet.Cells["H6"].Value = drMeta["ForCYMonthCalendarMonth"];
            sheet.Cells["I6"].Value = drMeta["ForCYMonthCalendarYear"];


            //STAMP DATE FIELD
            if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])))
            {
                sheet.Cells["A29"].Value = sheet.Cells["A29"].Value + " " + DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])).Date.ToString("MM/dd/yyyy");
                sheet.Cells["A29"].GetCharacters("STAMP/CERTIFY DATE ".Length, sheet.Cells["A29"].Value.ToString().Length - "STAMP/CERTIFY DATE ".Length).Font.Bold = true;
            }
            //sheet.Cells["A56"].Value = sheet.Cells["A113"].Value = sheet.Cells["A169"].Value = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])).Date.ToString("MM/dd/yyyy"); 

            //Last updated By
            sheet.Cells["B29"].Value = (sheet.Cells["B29"].Value).ToString() + " " + drMeta["LastUpdateUserId"].ToString(); 
            sheet.Cells["F29"].Value = (sheet.Cells["F29"].Value).ToString() + " " + DateTime.Parse(drMeta["UpdateDateTime"].ToString()).Date.ToString("M/d/yyyy");
            sheet.Cells["A28"].Value = (sheet.Cells["A28"].Value).ToString() + " " + DateTime.Parse(drMeta["SignDate"].ToString()).Date.ToString("M/d/yyyy");
          

            sheet.Cells["B29"].GetCharacters("LAST UPDATED BY ".Length, sheet.Cells["B29"].Value.ToString().Length - "LAST UPDATED BY ".Length).Font.Bold = true;
            sheet.Cells["F29"].GetCharacters("LAST UPDATED ON ".Length, sheet.Cells["F29"].Value.ToString().Length - "LAST UPDATED ON ".Length).Font.Bold = true;
            sheet.Cells["A28"].GetCharacters("DATE ".Length, sheet.Cells["A28"].Value.ToString().Length - "DATE ".Length).Font.Bold = true;


            //Printed on
            sheet.Cells["F30"].Value = (sheet.Cells["F30"].Value).ToString() + " " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");

        }
    }
}