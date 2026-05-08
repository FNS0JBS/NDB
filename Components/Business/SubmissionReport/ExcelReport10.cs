using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Data;
using SoftArtisans.OfficeWriter.ExcelWriter;



namespace Ndb8.Business
{
    public class ExcelReport10 : ExcelReport
    {
        public ExcelReport10()
        {

        }
        public ExcelReport10(string formId, string formVersion, string submissionId, int maxRows = 1000) :
            base(formId, formVersion, submissionId, maxRows = 1000)
        {

        }


        protected override void PostProcessing(Workbook wb_submission, DataSet ds_meta)
        {
            DataRow drMeta = ds_meta.Tables[0].Rows[0];
            Worksheet sheet = wb_submission.Worksheets[0];

           
                sheet.Cells["D3"].Value = sheet.Cells["D3"].Value +
                "    " + drMeta["AgencyId"] + "  " +  drMeta["AgencyName"] + Environment.NewLine +
                                     "    " + drMeta["Address1"] + Environment.NewLine +
                                     "    " + drMeta["City"] + "," + drMeta["State"] + "," + drMeta["Zip"];


            sheet.Cells["D7"].Value = "    " + drMeta["ForCYMonthCalendarYear"];
            sheet.Cells["D9"].Value = "    " + System.Text.RegularExpressions.Regex.Match(drMeta["OnCYMonthDescription"].ToString(), @"^[^0-9]*").Value;



            CharacterRun charrun1;
            if (drMeta["SubmissionTypeId"].ToString() == "30D")
            {
                sheet.Cells["L5"].Value = sheet.Cells["L5"].Value.ToString().Replace("A. ____ 30 - Day", "A. _X_ 30 - Day");
                charrun1 = sheet.Cells["L5"].GetCharacters(3, 5);
                charrun1.Font.Bold = true;
                charrun1.Font.Underline = Font.UnderlineStyle.Single;
            }
            else if (drMeta["SubmissionTypeId"].ToString() == "60D")
            {
                sheet.Cells["L6"].Value = sheet.Cells["L6"].Value.ToString().Replace(" B. ____ 60 - Day", " B. _X_ 60 - Day");
                charrun1 = sheet.Cells["L6"].GetCharacters(3, 5);
                charrun1.Font.Bold = true;
                charrun1.Font.Underline = Font.UnderlineStyle.Single;
            }
            else if (drMeta["SubmissionTypeId"].ToString() == "90D" && drMeta["Revision"].ToString() == "0")
            {
                sheet.Cells["L7"].Value = sheet.Cells["L7"].Value.ToString().Replace(" C. ____ 90 - Day", " C. _X_ 90 - Day");
                charrun1 = sheet.Cells["L7"].GetCharacters(3, 5);
                charrun1.Font.Bold = true;
                charrun1.Font.Underline = Font.UnderlineStyle.Single;
            }
            else if (drMeta["SubmissionTypeId"].ToString() == "90D" && drMeta["Revision"].ToString() != "0")
            {
                sheet.Cells["L8"].Value = sheet.Cells["L8"].Value.ToString().Replace(" D. ____ 90 - Day ", " D. _X_  90 - Day");
                charrun1 = sheet.Cells["L8"].GetCharacters(3, 5);
                charrun1.Font.Bold = true;
                charrun1.Font.Underline = Font.UnderlineStyle.Single;
                sheet.Cells["L9"].Value = sheet.Cells["L9"].Value.ToString().Replace("Revision No.______(1 = 1st rev.;2 =  2nd , etc.)", " Revision No.__" + drMeta["Revision"] + "__(1 = 1st rev.; 2 = 2nd , etc.)");
                CharacterRun charrun2 = sheet.Cells["L9"].GetCharacters(13, 5);
                charrun2.Font.Bold = true;
                charrun2.Font.Underline = Font.UnderlineStyle.Single;
            }
            else if (drMeta["SubmissionTypeId"].ToString() == "CLOSE")
            {
                sheet.Cells["L11"].Value = sheet.Cells["L11"].Value.ToString().Replace(" E. ____ CLOSEOUT         F. ____ OTHER - (Describe)", " E. _X_ CLOSEOUT         F. ____ OTHER - (Describe)");
                charrun1 = sheet.Cells["L11"].GetCharacters(3, 5);
                charrun1.Font.Bold = true;
                charrun1.Font.Underline = Font.UnderlineStyle.Single;
            }
            //else
            //{
            //    sheet.Cells["L11"].Value = sheet.Cells["L11"].Value.ToString().Replace("F. ____ OTHER - (Describe)", " F. _X_ OTHER - (Describe)");
            //    charrun1 = sheet.Cells["L11"].GetCharacters(3, 5);
            //    charrun1.Font.Bold = true;
            //    charrun1.Font.Underline = Font.UnderlineStyle.Single;
            //}





            //AgencyId
            string agencyId = drMeta["AgencyId"].ToString();
            string programId = drMeta["ProgramId"].ToString();
            //string partialProgramId = programId.Substring(5);  /*Release#8.4.0 Story#57850 Task#57864 */
            string partialProgramId = (!string.IsNullOrEmpty(programId) && programId.Length >=5) ? programId.Substring(0,5) : programId;

          



            //Remarks
            sheet.Cells["A136"].Value = sheet.Cells["A136"].Value + drMeta["Note"].ToString();





            if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])))
            {
                string stampDate = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])).Date.ToString("MM/dd/yyyy");

                sheet.Cells["A139"].Value = sheet.Cells["A139"].Value.ToString().Remove(sheet.Cells["A139"].Value.ToString().IndexOf("%%=M.StampDate"))
                + "  " + stampDate;
            }
            else
            {
                sheet.Cells["A139"].Value = sheet.Cells["A139"].Value.ToString().Remove(sheet.Cells["A139"].Value.ToString().IndexOf("%%=M.StampDate"));

            }
                       
            
            sheet.Cells["E139"].Value = sheet.Cells["E139"].Value.ToString() + "  " + ds_meta.Tables[0].Rows[0]["LastUpdateUserId"].ToString(); ;

            sheet.Cells["A136"].Value = sheet.Cells["A136"].Value.ToString().Remove(sheet.Cells["A136"].Value.ToString().IndexOf("%%=M.Note"))
                + "  " + drMeta["Note"].ToString(); 

            if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["UpdateDateTime"])))
            {
                string lastUpdatedDate = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["UpdateDateTime"])).Date.ToString("MM/dd/yyyy");

                sheet.Cells["L139"].Value = sheet.Cells["L139"].Value.ToString().Remove(sheet.Cells["L139"].Value.ToString().IndexOf("%%=M.UpdateDateTime"))
                + "  " + lastUpdatedDate;

            }

        }
    }
}