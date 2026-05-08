using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Data;
using SoftArtisans.OfficeWriter.ExcelWriter;

/*  Created by Shanyu 05/2018
 *  PostPrecessing for all formversions of FNS-388PRNAP ExcelReport subclasses related to form 388PRNAP
 * 
 */


namespace Ndb8.Business
{
    public class ExcelReport388PRNAP : ExcelReport
    {
        
        public ExcelReport388PRNAP()
        {

        }
        public ExcelReport388PRNAP(string formId, string formVersion, string submissionId, int maxRows = 1000) :
            base(formId, formVersion, submissionId, maxRows = 1000)
        {

        }

        protected override void PostProcessing(Workbook wb_submission, DataSet ds_meta)
        {
            if ( FormVersion == "201806")
            {
                //AgencyId, AgencyName [H3]
                string agencyId = ds_meta.Tables[0].Rows[0]["AgencyId"].ToString();
                string agencyName = ds_meta.Tables[0].Rows[0]["AgencyName"].ToString();
                string revision = ds_meta.Tables[0].Rows[0]["Revision"].ToString();

                string programId = ds_meta.Tables[0].Rows[0]["ProgramId"].ToString();
                string programDisplay = ds_meta.Tables[0].Rows[0]["ProgramDisplayName"].ToString();
                string realProgramId = (programDisplay != null) ? programDisplay : programId;

                //State and Code
                string finalstring = agencyName+ " (" + agencyId + ") " + realProgramId+ ", Revision " + revision ;
                wb_submission.Worksheets[0].Cells["B6"].Value = finalstring;
  
                
                //Current CYMonth  
                string SforCYMonth = ds_meta.Tables[0].Rows[0]["ForCYMonth"].ToString();
                int IforCyMonth = Convert.ToInt32(SforCYMonth);
                if (Convert.ToString(IforCyMonth % 100).Length == 2)
                {
                    wb_submission.Worksheets[0].Cells["C7"].Value = Convert.ToString(IforCyMonth % 100) + "/" + Convert.ToString(IforCyMonth / 100);
                }
                else
                {
                    wb_submission.Worksheets[0].Cells["C7"].Value = "0"+ Convert.ToString(IforCyMonth % 100) + "/" + Convert.ToString(IforCyMonth / 100);
                }

                //if Current Month is January 
                if (IforCyMonth % 100 == 1)
                {
                    //Previous Month 
                    wb_submission.Worksheets[0].Cells["D7"].Value =  "12/"+ Convert.ToString(IforCyMonth / 100 - 1);
                    //SECOND PRECEDING MONTH
                    wb_submission.Worksheets[0].Cells["F7"].Value ="11/" + Convert.ToString(IforCyMonth / 100 - 1);
                }
                //if Current Month is Feb
                else if (IforCyMonth % 100 == 2)
                {
                    //Previous Month 
                    wb_submission.Worksheets[0].Cells["D7"].Value =  "01/"+ Convert.ToString(IforCyMonth / 100);
                    //SECOND PRECEDING MONTH
                    wb_submission.Worksheets[0].Cells["F7"].Value =  "12/"+ Convert.ToString(IforCyMonth / 100 - 1);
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
                        wb_submission.Worksheets[0].Cells["D7"].Value ="0"+ Convert.ToString((IforCyMonth - 1) % 100) + "/" + Convert.ToString((IforCyMonth - 1) / 100);
                    }
                    //SECOND PRECEDING MONTH
                    if (Convert.ToString((IforCyMonth - 2) % 100).Length == 2)
                    {
                        wb_submission.Worksheets[0].Cells["F7"].Value = Convert.ToString((IforCyMonth - 2) % 100) + "/" + Convert.ToString((IforCyMonth - 2) / 100);
                    }
                    else
                    {
                        wb_submission.Worksheets[0].Cells["F7"].Value ="0"+Convert.ToString((IforCyMonth - 2) % 100) + "/" + Convert.ToString((IforCyMonth - 2) / 100);
                    }

                }

                

            }
        }
    }
}