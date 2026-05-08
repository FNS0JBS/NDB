using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Data;
using SoftArtisans.OfficeWriter.ExcelWriter;



namespace Ndb8.Business
{
    // CR2498
    public class ExcelReport778PF : ExcelReport
    {
        public ExcelReport778PF()
        {

        }
        public ExcelReport778PF(string formId, string formVersion, string submissionId, int maxRows = 1000) :
            base(formId, formVersion, submissionId, maxRows = 1000)
        {

        }


        protected override void PostProcessing(Workbook wb_submission, DataSet ds_meta)
        {
            DataRow drMeta = ds_meta.Tables[0].Rows[0];
            Worksheet sheet = wb_submission.Worksheets[0];

            //Recipient Name and Address [A7]
            sheet.Cells["A7"].Value = "" + sheet.Cells["A7"].Value +
                                      drMeta["AgencyName"] + "    " + drMeta["Address1"] + "    " + drMeta["City"] + "," + drMeta["State"] + "," + drMeta["Zip"] + Environment.NewLine;


            //Recipient Name and Address [A51]
            //In 3 lines
            sheet.Cells["A51"].Value = //"" + sheet.Cells["A52"].Value + Environment.NewLine +
                                      "    " + drMeta["AgencyName"] + Environment.NewLine +
                                      "    " + drMeta["Address1"] + Environment.NewLine +
                                      "    " + drMeta["City"] + "," + drMeta["State"] + "," + drMeta["Zip"] + Environment.NewLine;


            string origCellValue = sheet.Cells["A8"].Value.ToString();
           
           

            string uei = drMeta["UEI"].ToString();

           
            DateTime CurrentDate = DateTime.Today;
            int startIndex = origCellValue.Length;
            
            sheet.Cells["A8"].Value = sheet.Cells["A8"].Value + Environment.NewLine + Environment.NewLine + "   " + uei;
            sheet.Cells["A8"].GetCharacters(0).Font.Bold = true;
            sheet.Cells["E51"].Value = uei;
            sheet.Cells["E51"].GetCharacters(0).Font.Bold = true;
         

            //AgencyId
            string agencyId = drMeta["AgencyId"].ToString();
            string programId = drMeta["ProgramId"].ToString();
          
           
            string programName = ds_meta.Tables[0].Rows[0]["ProgramDisplayName"].ToString();

            
            origCellValue = sheet.Cells["F8"].Value.ToString();

            sheet.Cells["F8"].Value = sheet.Cells["F8"].Value + Environment.NewLine + Environment.NewLine + "  " + agencyId;

            startIndex = origCellValue.Length;
            sheet.Cells["F8"].GetCharacters(startIndex).Font.Bold = true;
            sheet.Cells["K51"].Value = agencyId; // Removed Programid after discussion with BA QA Team (02/18) + "," + partialProgramId;

            //Remarks
            origCellValue = sheet.Cells["A37"].Value.ToString();
            sheet.Cells["A37"].Value = sheet.Cells["A37"].Value + Environment.NewLine + drMeta["Note"].ToString();
            startIndex = origCellValue.Length;
            sheet.Cells["A37"].GetCharacters(startIndex).Font.Bold = true;


            //Report Type
            string reportTypeName = drMeta["SubmissionTypeName"].ToString();
            string originalstring = "6. Report Type ";
            if (reportTypeName.Equals("Final"))
            {
                sheet.Cells["M8"].Value = sheet.Cells["M8"].Value.ToString().Replace("__ Final", "_X_Final");
                CharacterRun charrun1 = sheet.Cells["M8"].GetCharacters(originalstring.Length, 3);
                charrun1.Font.Bold = true;
                charrun1.Font.Underline = Font.UnderlineStyle.Single;

                string finalReportString = "  X   YES          ___ NO";

                sheet.Cells["P51"].Value = finalReportString;
                charrun1 = sheet.Cells["P51"].GetCharacters(0, 5);
                charrun1.Font.Bold = true;
                charrun1.Font.Underline = Font.UnderlineStyle.Single;
            }
            else
            {
                if (reportTypeName.Equals("Quarterly"))
                {
                    sheet.Cells["M8"].Value = sheet.Cells["M8"].Value.ToString().Replace("__ Quarterly", "_X_Quarterly");
                    CharacterRun charrun1 = sheet.Cells["M8"].GetCharacters(originalstring.Length, 3);
                    charrun1.Font.Bold = true;
                    charrun1.Font.Underline = Font.UnderlineStyle.Single;
                }
                string finalReportString = "___ YES            X   NO";

                sheet.Cells["P51"].Value = finalReportString;
                CharacterRun charrun2 = sheet.Cells["P51"].GetCharacters(17, 5);
                charrun2.Font.Bold = true;
                charrun2.Font.Underline = Font.UnderlineStyle.Single;
            }


            //ReportMonthYear, Revision [K10][P52]
            string revision = drMeta["Revision"].ToString();
            string reportType = drMeta["SubmissionTypeId"].ToString();
            string onCYMonthFiscalQuarter = drMeta["OnCYMonthFiscalQuarter"].ToString();
            string mmdd = "";
            if (onCYMonthFiscalQuarter == "1")
                mmdd = "12/31/";
            else if (onCYMonthFiscalQuarter == "2")
                mmdd = "03/31/";
            else if (onCYMonthFiscalQuarter == "3")
                mmdd = "06/30/";
            else if (onCYMonthFiscalQuarter == "4")
                mmdd = "09/30/";

            string onCYMonthCalendarYear = drMeta["OnCYMonthCalendarYear"].ToString();
            string onCYMonthFiscalYear = drMeta["OnCYMonthFiscalYear"].ToString();
            string forCYMonth = drMeta["ForCYMonth"].ToString();
            string onCYMonth = drMeta["OnCYMonth"].ToString();

            string submissionTypeDescription = drMeta["SubmissionTypeDescription"].ToString();

            string totorevision = GetTotalRevision(drMeta["formId"].ToString(), programId, agencyId, forCYMonth, onCYMonth, reportType).ToString();
            string finalstring = "";

            finalstring = mmdd + onCYMonthCalendarYear + Environment.NewLine + "Quarter " + onCYMonthFiscalQuarter + ", FY " + onCYMonthFiscalYear + ", " + submissionTypeDescription + ", Revision " + revision + " of " + totorevision;
            string[] celllist = { "K10" };

            foreach (string cellname in celllist)
            {
                wb_submission.Worksheets[0].Cells[cellname].Value = finalstring;
                int index = finalstring.IndexOf("Quarter");
                Cell cell = wb_submission.Worksheets[0].Cells[cellname];
                CharacterRun charrun = cell.GetCharacters(index +8, 2);
                charrun.Font.Bold = true;
                index = finalstring.IndexOf("FY");
                charrun = cell.GetCharacters(index + 3, 4);
                charrun.Font.Bold = true;
                charrun = cell.GetCharacters(index + 9, 14);
                charrun.Font.Bold = true;
                index = finalstring.IndexOf("Revision");
                charrun = cell.GetCharacters(index +9, 2);
                charrun.Font.Bold = true;
                index = finalstring.IndexOf(" of");
                charrun = cell.GetCharacters(index +4, 2);
                charrun.Font.Bold = true;
            }
            

            //778 part 11.a
            if (wb_submission.Worksheets[0].Cells["AA71"].Value != null)
            {
                string value = wb_submission.Worksheets[0].Cells["AA71"].Value.ToString();
                string outstring = wb_submission.Worksheets[0].Cells["B71"].Value.ToString();
                int startpos = 0;
                switch (value)
                {
                    case "1":
                        outstring = outstring.Replace("___ PROVISIONAL", "_X_ PROVISIONAL");
                        startpos = outstring.IndexOf("PROVISIONAL") - 3; //since this one has no space...
                        break;
                    case "2":
                        outstring = outstring.Replace("___ PREDETERMINED", "_X_ PREDETERMINED");
                        startpos = outstring.IndexOf("PREDETERMINED") - 3;
                        break;
                    case "3":
                        outstring = outstring.Replace("___ FINAL", "_X_ FINAL");
                        startpos = outstring.IndexOf("FINAL") - 3;
                        break;
                    case "4":
                        outstring = outstring.Replace("___ FIXED", "_X_ FIXED");
                        startpos = outstring.IndexOf("FIXED") - 3;
                        break;
                    default:
                        break;
                }
               
                string[] cellnames = { "B71" }; // RChandrawat Rel 7.3 CR35207
                foreach (string cellname in cellnames)
                {
                    wb_submission.Worksheets[0].Cells[cellname].Value = outstring;
                    CharacterRun charrun1 = wb_submission.Worksheets[0].Cells[cellname].GetCharacters(startpos, 1);
                    charrun1.Font.Underline = Font.UnderlineStyle.Single;
                    charrun1.Font.Bold = true;
                }
            }

            //StampDate 
           
            if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["UpdateDateTime"])))
            {
                string lastUpdatedDate = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["UpdateDateTime"])).Date.ToString("MM/dd/yyyy");
                string[] celllist4 = { "I43", "H77" };
                foreach (string cellname in celllist4)
                {
                    wb_submission.Worksheets[0].Cells[cellname].Value = lastUpdatedDate ;

                }
            }
            if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])))
            {
                string stampDate = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])).Date.ToString("MM/dd/yyyy");
                string[] celllist4 = { "A43", "A77"};
                foreach (string cellname in celllist4)
                {
                    wb_submission.Worksheets[0].Cells[cellname].Value = stampDate;

                }
            }
        }
    }
}