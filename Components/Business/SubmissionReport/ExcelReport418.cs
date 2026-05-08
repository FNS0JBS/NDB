using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Data;
using SoftArtisans.OfficeWriter.ExcelWriter;

using System.Text;
using System.Xml;
using System.Configuration;
using System.Data.SqlClient;

namespace Ndb8.Business
{
    public class ExcelReport418 : ExcelReport
    {
        public ExcelReport418()
        {

        }
        protected override void PostProcessing(Workbook wb_submission, DataSet ds_meta, DataSet ds_data)
        {
            //CR 2671
            DataRow drMeta = ds_meta.Tables[0].Rows[0];
            DataRow drData = ds_data.Tables[0].Rows[0];
            Worksheet sheet = wb_submission.Worksheets[0];
            sheet.Cells["D3"].Value = sheet.Cells["D3"].Value +"    " + drMeta["AgencyId"] + "  " + drMeta["AgencyName"] + Environment.NewLine +
                     "    " + drMeta["Address1"] + Environment.NewLine +
                     "    " + drMeta["City"] + "," + drMeta["State"] + "," + drMeta["Zip"];


            sheet.Cells["D4"].Value = sheet.Cells["D4"].Value + Environment.NewLine + drMeta["ForCYMonthCalendarYear"];
            sheet.Cells["D5"].Value = sheet.Cells["D5"].Value + Environment.NewLine + System.Text.RegularExpressions.Regex.Match(drMeta["OnCYMonthDescription"].ToString(), @"^[^0-9]*").Value;

            if (drData["418.202503.4B.1"].ToString() == "1.000000")
            {
                sheet.Cells["K5"].Value = sheet.Cells["K5"].Value.ToString().Replace("___  YES", "_X_  YES");
            }
            else
            {
                sheet.Cells["K5"].Value = sheet.Cells["K5"].Value.ToString().Replace("___  NO", "_X_  NO");
            }

            //CharacterRun charrun1;
            //Revision
            sheet.Cells["K3"].Value = sheet.Cells["K3"].Value.ToString().Replace("Revision No.______(1 = 1st rev.;2 =  2nd , etc.)", " Revision " + drMeta["Revision"] + " (1 = 1st rev.;2 =  2nd , etc.)");
            //CharacterRun charrun2 = sheet.Cells["K3"].GetCharacters(13, 5);
            //charrun2.Font.Bold = true;

            if (drMeta["SubmissionTypeId"].ToString() == "30D")
            {
                sheet.Cells["K3"].Value = sheet.Cells["K3"].Value.ToString().Replace("A.  ___  30 - Day", " A. _X_ 30 - Day");
                //charrun1 = sheet.Cells["K3"].GetCharacters(3, 5);
                //charrun1.Font.Bold = true;
                //charrun1.Font.Underline = Font.UnderlineStyle.Single;
            }
            else if (drMeta["SubmissionTypeId"].ToString() == "60D")
            {
                sheet.Cells["K3"].Value = sheet.Cells["K3"].Value.ToString().Replace("B.  ___  60 - Day (Optional)", "B. _X_ 60 - Day");
                //charrun1 = sheet.Cells["K3"].GetCharacters(3, 5);
                //charrun1.Font.Bold = true;
                //charrun1.Font.Underline = Font.UnderlineStyle.Single;
            }
            else if (drMeta["SubmissionTypeId"].ToString() == "90D")
            {
                sheet.Cells["K3"].Value = sheet.Cells["K3"].Value.ToString().Replace("C.  ___  90 - Day", "C.  _X_  90 - Day");
                //charrun1 = sheet.Cells["K3"].GetCharacters(3, 5);
                //charrun1.Font.Bold = true;
                //charrun1.Font.Underline = Font.UnderlineStyle.Single;
            }
            else if (drMeta["SubmissionTypeId"].ToString() == "90D" && drMeta["Revision"].ToString() != "0")
            {
                sheet.Cells["K3"].Value = sheet.Cells["K3"].Value.ToString().Replace(" D. ____ 90 - Day", " D. _X_  90 - Day");
                //charrun1 = sheet.Cells["K3"].GetCharacters(3, 5);
                //charrun1.Font.Bold = true;
                //charrun1.Font.Underline = Font.UnderlineStyle.Single;

              
            }
            else if (drMeta["SubmissionTypeId"].ToString() == "CLOSE")
            {
                sheet.Cells["K3"].Value = sheet.Cells["K3"].Value.ToString().Replace("E.  ___  Closeout", "E. _X_ CLOSEOUT");
                //charrun1 = sheet.Cells["K3"].GetCharacters(3, 5);
                //charrun1.Font.Bold = true;
                //charrun1.Font.Underline = Font.UnderlineStyle.Single;
            }


            //Remarks
            sheet.Cells["A57"].Value =  drMeta["Note"].ToString();

            if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["UpdateDateTime"])))
            {
                string lastUpdatedDate = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["UpdateDateTime"])).Date.ToString("MM/dd/yyyy");
                wb_submission.Worksheets[0].Cells["I31"].Value = lastUpdatedDate;            
            }

            //wb_submission.Worksheets[0].Cells["D31"].Value = ds_meta.Tables[0].Rows[0]["UserName"].ToString();
            wb_submission.Worksheets[0].Cells["D31"].Value = ds_meta.Tables[0].Rows[0]["LastUpdateUserId"].ToString();

            if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])))
            {
                string stampDate = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])).Date.ToString("MM/dd/yyyy");

                wb_submission.Worksheets[0].Cells["A31"].Value = stampDate;

            }

        }
    }
}