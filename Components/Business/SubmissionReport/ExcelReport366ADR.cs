using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Data;
using SoftArtisans.OfficeWriter.ExcelWriter;

/*  Created by Yue 03/2018
 *  PostPrecessing for all formversions of FNS-366ADR ExcelReport subclasses related to form 366ADR 
 *  If PDB requested to change it from 2 years to 3 or more years, need to change the code for [From] [To] (to month and year will be extended)
 * 
 * 
 */
 

namespace Ndb8.Business
{
    public class ExcelReport366ADR : ExcelReport
    {
        
        public ExcelReport366ADR()
        {

        }
        public ExcelReport366ADR(string formId, string formVersion, string submissionId, int maxRows = 1000) :
            base(formId, formVersion, submissionId, maxRows = 1000)
        {

        }

        protected override void PostProcessing(Workbook wb_submission, DataSet ds_meta)
        {
            if ( FormVersion == "201710")
            {
                //AgencyId, AgencyName [H3]
                string agencyId = ds_meta.Tables[0].Rows[0]["AgencyId"].ToString();
                string agencyName = ds_meta.Tables[0].Rows[0]["AgencyName"].ToString();

                string finalstring = agencyId + ", " + agencyName;
                wb_submission.Worksheets[0].Cells["H3"].Value = finalstring;
  
                
                //Report Type [H9] 
                string forCYMonthfiscalYear = ds_meta.Tables[0].Rows[0]["ForCYMonthFiscalYear"].ToString();
                string revision = ds_meta.Tables[0].Rows[0]["Revision"].ToString();
                string programId = ds_meta.Tables[0].Rows[0]["ProgramId"].ToString();
                string programDisplay = ds_meta.Tables[0].Rows[0]["ProgramDisplayName"].ToString();
                string realProgramId = (programDisplay != "") ? programDisplay : programId;
                
                finalstring = "FY " + forCYMonthfiscalYear + " , Revision " + revision + " , " + realProgramId;

                wb_submission.Worksheets[0].Cells["H9"].Value = finalstring;
                CharacterRun charrun = wb_submission.Worksheets[0].Cells["H9"].GetCharacters(0, 3);
                charrun.Font.Bold = false;
                charrun = wb_submission.Worksheets[0].Cells["H9"].GetCharacters(7, 12);
                charrun.Font.Bold = false;
                charrun = wb_submission.Worksheets[0].Cells["H9"].GetCharacters(19 + revision.Length, 3);
                charrun.Font.Bold = false;

                //From [I12] To [K12]
                string forCYMonthFiscalYear = ds_meta.Tables[0].Rows[0]["ForCYMonthFiscalYear"].ToString();
                int forCYMonthFY = Int32.Parse(forCYMonthFiscalYear);
                int forCYMonthFY2 = forCYMonthFY + 1;
                wb_submission.Worksheets[0].Cells["I12"].Value = forCYMonthFY-1;
                wb_submission.Worksheets[0].Cells["K12"].Value = forCYMonthFY2; //In future, if it becomes three years or more, need to change here
                wb_submission.Worksheets[0].Cells["D13"].Value = "FEDERAL FISCAL QUARTER ENDING - " + forCYMonthFY;
                wb_submission.Worksheets[0].Cells["H13"].Value = "FEDERAL FISCAL QUARTER ENDING - " + forCYMonthFY2;

            }
        }
    }
}