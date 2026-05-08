using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Data;
using SoftArtisans.OfficeWriter.ExcelWriter;

/*  Created by JB
 *  PostPrecessing for all formversions of FNS-388AS ExcelReport subclasses related to form 388AS 
 * 
 * 
 * 
 */


namespace Ndb8.Business
{
    public class ExcelReport388AS : ExcelReport
    {

        public ExcelReport388AS()
        {

        }
        public ExcelReport388AS(string formId, string formVersion, string submissionId, int maxRows = 1000) :
            base(formId, formVersion, submissionId, maxRows = 1000)
        {

        }

        protected override void PostProcessing(Workbook wb_submission, DataSet ds_meta)
        {

            //AgencyId, AgencyName [B6]
            string agencyId = ds_meta.Tables[0].Rows[0]["AgencyId"].ToString();
            string agencyName = ds_meta.Tables[0].Rows[0]["AgencyName"].ToString();

            string finalstring = agencyName + " (" + agencyId + ")";
            //wb_submission.Worksheets[0].Cells["B6"].Value = finalstring;


            //Report Type [H9] 
            //string forCYMonthfiscalYear = ds_meta.Tables[0].Rows[0]["ForCYMonthFiscalYear"].ToString();
            string revision = ds_meta.Tables[0].Rows[0]["Revision"].ToString();
            string programId = ds_meta.Tables[0].Rows[0]["ProgramId"].ToString();
            string programDisplay = ds_meta.Tables[0].Rows[0]["ProgramDisplayName"].ToString();
            string realProgramId = (programDisplay != "") ? programDisplay : programId;

            finalstring = finalstring + " " + realProgramId + ", Revision " + revision;

            wb_submission.Worksheets[0].Cells["B6"].Value = finalstring;

            //wb_submission.Worksheets[0].Cells["H9"].Value = finalstring;
            //CharacterRun charrun = wb_submission.Worksheets[0].Cells["H9"].GetCharacters(0, 3);
            //charrun.Font.Bold = false;
            //charrun = wb_submission.Worksheets[0].Cells["H9"].GetCharacters(7, 12);
            //charrun.Font.Bold = false;
            //charrun = wb_submission.Worksheets[0].Cells["H9"].GetCharacters(19 + revision.Length, 3);
            //charrun.Font.Bold = false;

            //From [I12] To [K12]
            //string forCYMonthFiscalYear = ds_meta.Tables[0].Rows[0]["ForCYMonthFiscalYear"].ToString();
            //int forCYMonthFY = Int32.Parse(forCYMonthFiscalYear);
            //wb_submission.Worksheets[0].Cells["I12"].Value = forCYMonthFY-1;
            //wb_submission.Worksheets[0].Cells["K12"].Value = forCYMonthFY+1; //In future, if it becomes three years or more, need to change here

            //Current CYMonth  
            string SforCYMonth = ds_meta.Tables[0].Rows[0]["ForCYMonth"].ToString();
            int IforCyMonth = Convert.ToInt32(SforCYMonth);
            if (Convert.ToString(IforCyMonth % 100).Length == 2)
            {
                wb_submission.Worksheets[0].Cells["C7"].Value = Convert.ToString(IforCyMonth % 100) + "/" + Convert.ToString(IforCyMonth / 100);
            }
            else
            {
                wb_submission.Worksheets[0].Cells["C7"].Value = "0" + Convert.ToString(IforCyMonth % 100) + "/" + Convert.ToString(IforCyMonth / 100);
            }

            //if Current Month is January 
            if (IforCyMonth % 100 == 1)
            {
                //Previous Month 
                wb_submission.Worksheets[0].Cells["D7"].Value = "12/" + Convert.ToString(IforCyMonth / 100 - 1);
                //SECOND PRECEDING MONTH
                wb_submission.Worksheets[0].Cells["F7"].Value = "11/" + Convert.ToString(IforCyMonth / 100 - 1);
            }
            //if Current Month is Feb
            else if (IforCyMonth % 100 == 2)
            {
                //Previous Month 
                wb_submission.Worksheets[0].Cells["D7"].Value = "01/" + Convert.ToString(IforCyMonth / 100);
                //SECOND PRECEDING MONTH
                wb_submission.Worksheets[0].Cells["F7"].Value = "12/" + Convert.ToString(IforCyMonth / 100 - 1);
            }
            else
            {
                //Previous Month
                if (Convert.ToString((IforCyMonth - 1) % 100).Length == 2)
                {
                    wb_submission.Worksheets[0].Cells["D7"].Value = Convert.ToString((IforCyMonth - 1) % 100) + "/" + Convert.ToString((IforCyMonth - 1) / 100);
                }
                else
                {
                    wb_submission.Worksheets[0].Cells["D7"].Value = "0" + Convert.ToString((IforCyMonth - 1) % 100) + "/" + Convert.ToString((IforCyMonth - 1) / 100);
                }
                //SECOND PRECEDING MONTH
                if (Convert.ToString((IforCyMonth - 2) % 100).Length == 2)
                {
                    wb_submission.Worksheets[0].Cells["F7"].Value = Convert.ToString((IforCyMonth - 2) % 100) + "/" + Convert.ToString((IforCyMonth - 2) / 100);
                }
                else
                {
                    wb_submission.Worksheets[0].Cells["F7"].Value = "0" + Convert.ToString((IforCyMonth - 2) % 100) + "/" + Convert.ToString((IforCyMonth - 2) / 100);
                }

            }
        }

    }
}
