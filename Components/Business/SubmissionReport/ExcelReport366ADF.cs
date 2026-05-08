using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Data;
using SoftArtisans.OfficeWriter.ExcelWriter;

//CR 2488 Add new Customized Form for PAN -SNAP-TERR-RELIEF/FNS-366A (PR FFCRA/CARES)

namespace Ndb8.Business
{
    public class ExcelReport366ADF : ExcelReport
    {
        public ExcelReport366ADF()
        {

        }
        public ExcelReport366ADF(string formId, string formVersion, string submissionId, int maxRows = 1000) :
            base(formId, formVersion, submissionId, maxRows = 1000)
        {

        }


        protected override void PostProcessing(Workbook wb_submission, DataSet ds_meta)
        {
            DataRow drMeta = ds_meta.Tables[0].Rows[0];
            Worksheet sheet = wb_submission.Worksheets[0];

            /*RELEASE#8.8 */
            //State and State Code H2
            sheet.Cells["H2"].Value = sheet.Cells["H2"].Value  + "  " + drMeta["AgencyId"] + " , " + drMeta["AgencyName"];
            CharacterRun charrun1 = sheet.Cells["H2"].GetCharacters("1. STATE AND STATE CODE".Length, sheet.Cells["H2"].Value.ToString().Length - "1. STATE AND STATE CODE".Length);
            charrun1.Font.Bold = true;
         

            string origCellValue = sheet.Cells["H4"].Value.ToString();
          

            string uei = drMeta["UEI"].ToString();
            sheet.Cells["H4"].Value = sheet.Cells["H4"].Value + "   " + uei;
        
            int startIndex = origCellValue.Length;
            sheet.Cells["H4"].GetCharacters(startIndex).Font.Bold = true;
          
          
            //4. FEDERAL FISCAL YEAR
            sheet.Cells["H6"].Value ="FY "+drMeta["OnCYMonthFiscalYear"]+" , Revision "+drMeta["Revision"]+ " ," +" " + drMeta["ProgramDisplayName"] + Environment.NewLine;
            sheet.Cells["H6"].GetCharacters("FY ".Length, 4).Font.Bold = true;
            sheet.Cells["H6"].GetCharacters("FY YYYY , Revision ".Length, 1).Font.Bold = true;
           
            //sheet.Cells["H6"].GetCharacters("FY YYYY , Revision ".Length, sheet.Cells["H6"].Value.ToString().Length - "FY YYYY , Revision ".Length).Font.Bold = true;
           
            //4. (a and b) FROM and TO
            sheet.Cells["H9"].Value = 10;
            sheet.Cells["I9"].Value = Convert.ToInt32(drMeta["OnCYMonthFiscalYear"])-1;
            sheet.Cells["J9"].Value = 09;
            sheet.Cells["K9"].Value = drMeta["OnCYMonthFiscalYear"];



            //Remarks
            sheet.Cells["A52"].Value = sheet.Cells["A52"].Value.ToString().Remove(sheet.Cells["A52"].Value.ToString().IndexOf("%%=M.Note"))
                + "  " + drMeta["Note"].ToString();


            //StampDate 
            if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])))
            {
                string stampDate = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])).Date.ToString("MM/dd/yyyy");

                sheet.Cells["A54"].Value = sheet.Cells["A54"].Value.ToString().Remove(sheet.Cells["A54"].Value.ToString().IndexOf("%%=M.StampDate"))
                + "  " + stampDate;
            }
            else
            {
                sheet.Cells["A54"].Value = sheet.Cells["A54"].Value.ToString().Remove(sheet.Cells["A54"].Value.ToString().IndexOf("%%=M.StampDate"));

            }

            ////StampDate 
            //if (!string.IsNullOrEmpty(Convert.ToString(drMeta["StampDate"])))
            //{
            //    string stampDate = DateTime.Parse(Convert.ToString(drMeta["StampDate"])).Date.ToString("MM/dd/yyyy");


            //    sheet.Cells["A54"].Value = stampDate;

            //}

            //Last Updated by

            sheet.Cells["D54"].Value = sheet.Cells["D54"].Value.ToString().Remove(sheet.Cells["D54"].Value.ToString().IndexOf("%%=M.LastUpdateUserId"))
            + "  " + drMeta["LastUpdateUserId"].ToString();


            if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["UpdateDateTime"])))
            {
                string lastUpdatedDate = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["UpdateDateTime"])).Date.ToString("MM/dd/yyyy");

                sheet.Cells["H54"].Value = sheet.Cells["H54"].Value.ToString().Remove(sheet.Cells["H54"].Value.ToString().IndexOf("%%=M.UpdateDateTime"))
                + "  " + lastUpdatedDate;

            }

           
        }
    }
}
 