using SoftArtisans.OfficeWriter.ExcelWriter;
using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Web;

namespace Ndb8.Business
{
    public class ExcelReport10SSO : ExcelReport
    {
        /// <summary>
        /// Represent to update some fields after excel genearated
        /// </summary>
        /// <param name="wb_submission"></param>
        /// <param name="ds_meta"></param>
        protected override void PostProcessing(Workbook wb_submission, DataSet ds_meta)
        {
            DataRow drMeta = ds_meta.Tables[0].Rows[0];
            Worksheet sheet = wb_submission.Worksheets[0];
            sheet.Cells["D3"].Value = drMeta["AgencyName"] + Environment.NewLine +
                                     "   " + drMeta["Address1"] + Environment.NewLine +
                                     "   " + drMeta["City"] + "," + drMeta["State"] + "," + drMeta["Zip"];
            sheet.Cells["D7"].Value = drMeta["ForCYMonthCalendarYear"];
            sheet.Cells["D9"].Value = System.Text.RegularExpressions.Regex.Match(drMeta["OnCYMonthDescription"].ToString(), @"^[^0-9]*").Value;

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
                sheet.Cells["L9"].Value = sheet.Cells["L9"].Value.ToString().Replace("Revision NO.______(1 = 1st rev.;2 =  2nd , etc.)", " Revision No.__" + drMeta["Revision"] + "__(1 = 1st rev.; 2 = 2nd , etc.)");
                CharacterRun charrun2 = sheet.Cells["L9"].GetCharacters(13, 5);
                charrun2.Font.Bold = true;
                charrun2.Font.Underline = Font.UnderlineStyle.Single;
            }
            else if (drMeta["SubmissionTypeId"].ToString() == "CLOSE")
            {
                sheet.Cells["L10"].Value = sheet.Cells["L10"].Value.ToString().Replace("  E. ____ CLOSEOUT", " E. _X_ CLOSEOUT");
                charrun1 = sheet.Cells["L10"].GetCharacters(3, 5);
                charrun1.Font.Bold = true;
                charrun1.Font.Underline = Font.UnderlineStyle.Single;
            }
            else
            {
                sheet.Cells["L11"].Value = sheet.Cells["L11"].Value.ToString().Replace("F. ____ OTHER - (Describe)", " F. _X_ OTHER - (Describe)");
                charrun1 = sheet.Cells["L11"].GetCharacters(3, 5);
                charrun1.Font.Bold = true;
                charrun1.Font.Underline = Font.UnderlineStyle.Single;
            }

            if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["SignDate"])))
            {
                sheet.Cells["L81"].Value = "22. DATE SIGNED " + Environment.NewLine + DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["SignDate"])).Date.ToString("MM/dd/yyyy") + Environment.NewLine;
                CharacterRun charrun2 = sheet.Cells["L81"].GetCharacters("22. DATE SIGNED".Length, sheet.Cells["L81"].Value.ToString().Length - "22. DATE SIGNED".Length);
                charrun2.Font.Bold = true;
            }
        }
    }
}