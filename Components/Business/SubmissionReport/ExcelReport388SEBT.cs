using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Data;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Common;


namespace Ndb8.Business
{
    public class ExcelReport388SEBT : ExcelReport
    {
        public ExcelReport388SEBT()
        {

        }
        public ExcelReport388SEBT(string formId, string formVersion, string submissionId, int maxRows = 1000) :
            base(formId, formVersion, submissionId, maxRows = 1000)
        {

        }


        protected override void PostProcessing(Workbook wb_submission, DataSet ds_meta, DataSet ds_data)
        {
            DataRow drMeta = ds_meta.Tables[0].Rows[0];
            DataRow drData = ds_data.Tables[0].Rows[0];

            Worksheet sheet = wb_submission.Worksheets[0];
          
            sheet.Cells["A5"].Value = sheet.Cells["A5"].Value +
                "" + drMeta["AgencyName"] + Environment.NewLine +
                                     " ( " + drMeta["AgencyId"] + " ) " +
                                     " " + drMeta["ProgramId"] + ", " + "Revision " + drMeta["Revision"];

            CharacterRun charrun1 = sheet.Cells["A5"].GetCharacters(20);
            charrun1.Font.Underline = Font.UnderlineStyle.Single;




            //Remarks
           
            if (ds_data.Tables[0].Columns.Contains("388SEBT.202405.5.1") )
            {
                sheet.Cells["A35"].Value = sheet.Cells["A35"].Value + Convert.ToString(drData["388SEBT.202405.5.1"]);
                                
            }


            string ForCYMonthFiscalYear = drMeta["ForCYMonthFiscalYear"].ToString();
            string onCYMonthCalendarYear = drMeta["OnCYMonthCalendarYear"].ToString();
            string onCYMonthFiscalYear = drMeta["OnCYMonthFiscalYear"].ToString();
            string forCYMonth = drMeta["ForCYMonth"].ToString();
            // string onCYMonth = drMeta["OnCYMonth"].ToString();

                                 
            int currentMonth = lookup.GetCYMonth(Convert.ToInt32(forCYMonth), 0);
            int PrecedingMonth = lookup.GetCYMonth(Convert.ToInt32(forCYMonth), -1);
            int PrevPrecedingMonth = lookup.GetCYMonth(Convert.ToInt32(forCYMonth), -2);
            

            sheet.Cells["C6"].Value = currentMonth.ToString().Substring(4,2) + "/" + drMeta["OnCYMonthCalendarYear"].ToString();
            
            if (Convert.ToInt32(currentMonth % 100) == 1)
                sheet.Cells["D6"].Value = PrecedingMonth.ToString().Substring(4, 2) + "/" + (Convert.ToInt32(drMeta["OnCYMonthCalendarYear"]) - 1).ToString();
            else
                sheet.Cells["D6"].Value = PrecedingMonth.ToString().Substring(4, 2) + "/" + drMeta["OnCYMonthCalendarYear"].ToString();

            
            if (Convert.ToInt32(currentMonth % 100) == 1 || Convert.ToInt32(currentMonth % 100) == 2)
                sheet.Cells["F6"].Value = PrevPrecedingMonth.ToString().Substring(4, 2) + "/" + (Convert.ToInt32(drMeta["OnCYMonthCalendarYear"]) - 1).ToString();
            else
                sheet.Cells["F6"].Value = PrevPrecedingMonth.ToString().Substring(4, 2) + "/" + drMeta["OnCYMonthCalendarYear"].ToString();

            //Printed on
            //sheet.Cells["E38"].Value = "Printed On " + DateTime.Now.ToString() +" "+ (sheet.Cells["E38"].Value).ToString();
            sheet.Cells["E38"].Value = "Printed On " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt") + " " + (sheet.Cells["E38"].Value).ToString();


            if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])))
            {
                string stampDate = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])).Date.ToString("MM/dd/yyyy");

                sheet.Cells["A37"].Value = sheet.Cells["A37"].Value.ToString().Remove(sheet.Cells["A37"].Value.ToString().IndexOf("%%=M.StampDate"))
                + "  " + stampDate;
            }
            else
            {
                sheet.Cells["A37"].Value = sheet.Cells["A37"].Value.ToString().Remove(sheet.Cells["A37"].Value.ToString().IndexOf("%%=M.StampDate"));

            }


            sheet.Cells["B37"].Value = sheet.Cells["B37"].Value.ToString().Remove(sheet.Cells["B37"].Value.ToString().IndexOf("%%=M.LastUpdateUserId"))
             + "  " + drMeta["LastUpdateUserId"].ToString();




            if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["UpdateDateTime"])))
            {
                string lastUpdatedDate = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["UpdateDateTime"])).Date.ToString("MM/dd/yyyy");

                sheet.Cells["E37"].Value = sheet.Cells["E37"].Value.ToString().Remove(sheet.Cells["E37"].Value.ToString().IndexOf("%%=M.UpdateDateTime"))
                + "  " + lastUpdatedDate;

            }


        }
    }
}