using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Data;
using System.Configuration;
using SoftArtisans.OfficeWriter.ExcelWriter;

namespace Ndb8.Business
{
    public class ExcelReport778MI:ExcelReport
    {
        public ExcelReport778MI()
        {

        }
        public ExcelReport778MI(string formId, string formVersion, string submissionId, int maxRows = 1000) :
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
            sheet.Cells["A52"].Value = "" + sheet.Cells["A52"].Value + Environment.NewLine +
                                      "    " + drMeta["AgencyName"] + Environment.NewLine +
                                      "    " + drMeta["Address1"] + Environment.NewLine +
                                      "    " + drMeta["City"] + "," + drMeta["State"] + "," + drMeta["Zip"] + Environment.NewLine;

            sheet.Cells["A88"].Value = "" + sheet.Cells["A88"].Value + Environment.NewLine +
                                      "    " + drMeta["AgencyName"] + Environment.NewLine +
                                      "    " + drMeta["Address1"] + Environment.NewLine +
                                      "    " + drMeta["City"] + "," + drMeta["State"] + "," + drMeta["Zip"] + Environment.NewLine;



            //DUNSNumber [A8][E52][E88] ex: 12-345-6789
            string duns = drMeta["DUNSNumber"].ToString();
            //format DUNS to xx-xxx-xxxx only when # of characters >= 9
            duns = duns.Length >= 9 ? String.Format("{0}-{1}-{2}", duns.Substring(0, 2), duns.Substring(2, 3), duns.Substring(5, 4)) : duns;

            //CR 2472
            string agencyUEI = ds_meta.Tables[0].Rows[0]["UEI"].ToString();
            int CYMonth = Convert.ToInt32(ds_meta.Tables[0].Rows[0]["OnCYMonth"].ToString());

            if ((CYMonth > 201909)&&(DateTimeConversion.UTCConversion.ConvertUTCToEST().Year * 10000 + DateTimeConversion.UTCConversion.ConvertUTCToEST().Month * 100 + DateTimeConversion.UTCConversion.ConvertUTCToEST().Day) >= Convert.ToInt32(ConfigurationManager.AppSettings["UEICutOverDate"]))
            {
                //sheet.Cells["A8"].Value = sheet.Cells["A8"].Value + Environment.NewLine + "  " + agencyUEI;
                sheet.Cells["A8"].Value = sheet.Cells["A8"].Value + "  " + agencyUEI;
                sheet.Cells["E52"].Value = agencyUEI;
                sheet.Cells["E88"].Value = agencyUEI;
            }
            else
            {
                sheet.Cells["A8"].Value = sheet.Cells["A8"].Value + "  " + duns;
                sheet.Cells["E52"].Value = duns;
                sheet.Cells["E88"].Value = duns;
            }

            
            //AgencyId
            string agencyId = drMeta["AgencyId"].ToString();
            string programId = drMeta["ProgramId"].ToString();
            string partialProgramId = programId.Substring(5);
            if (partialProgramId.Length > 5)
                partialProgramId = partialProgramId.Substring(0, 5);

            sheet.Cells["F8"].Value = sheet.Cells["F8"].Value + Environment.NewLine + "  " + agencyId;
            // sheet.Cells["K52"].Value = agencyId + "," + partialProgramId;

            //Remarks
            //sheet.Cells["A37"].Value = sheet.Cells["A37"].Value + drMeta["Note"].ToString();

            //Report Type
            string reportTypeName = drMeta["SubmissionTypeName"].ToString();
            string originalstring = "6. Report Type ";
            if (reportTypeName.Equals("Final"))
            {
                sheet.Cells["M8"].Value = sheet.Cells["M8"].Value.ToString().Replace("__ Final", " X  Final");
                CharacterRun charrun1 = sheet.Cells["M8"].GetCharacters(originalstring.Length + 13, 3);
                charrun1.Font.Bold = true;
                charrun1.Font.Underline = Font.UnderlineStyle.Single;

                string finalReportString = "  X   YES          ___ NO";

                sheet.Cells["P52"].Value = finalReportString;
                charrun1 = sheet.Cells["P52"].GetCharacters(0, 5);
                charrun1.Font.Bold = true;
                charrun1.Font.Underline = Font.UnderlineStyle.Single;

                sheet.Cells["P88"].Value = finalReportString;
                charrun1 = sheet.Cells["P88"].GetCharacters(0, 5);
                charrun1.Font.Bold = true;
                charrun1.Font.Underline = Font.UnderlineStyle.Single;
            }
            else
            {
                if (reportTypeName.Equals("Quarterly"))
                {
                    sheet.Cells["M8"].Value = sheet.Cells["M8"].Value.ToString().Replace("__ Quarterly", " X  Quarterly");
                    CharacterRun charrun1 = sheet.Cells["M8"].GetCharacters(originalstring.Length, 3);
                    charrun1.Font.Bold = true;
                    charrun1.Font.Underline = Font.UnderlineStyle.Single;
                }
                string finalReportString = "___ YES            X   NO";

                sheet.Cells["P52"].Value = finalReportString;
                CharacterRun charrun2 = sheet.Cells["P52"].GetCharacters(17, 5);
                charrun2.Font.Bold = true;
                charrun2.Font.Underline = Font.UnderlineStyle.Single;

                sheet.Cells["P88"].Value = finalReportString;
                charrun2 = sheet.Cells["P88"].GetCharacters(17, 5);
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

            string[] celllist = { "K10", "P54", "P90" };

            foreach (string cellname in celllist)
            {
                wb_submission.Worksheets[0].Cells[cellname].Value = finalstring;
                int index = finalstring.IndexOf("Quarter");
                Cell cell = wb_submission.Worksheets[0].Cells[cellname];
                CharacterRun charrun = cell.GetCharacters(index, 8);
                charrun.Font.Bold = false;
                index = finalstring.IndexOf("FY");
                charrun = cell.GetCharacters(index - 2, 5);
                charrun.Font.Bold = false;
                charrun = cell.GetCharacters(index + 7, 2);
                charrun.Font.Bold = false;
                index = finalstring.IndexOf("Revision");
                charrun = cell.GetCharacters(index - 2, 11);
                charrun.Font.Bold = false;
                index = finalstring.IndexOf(" of");
                charrun = cell.GetCharacters(index, 4);
                charrun.Font.Bold = false;
            }

            //778 part 11.a
            if (wb_submission.Worksheets[0].Cells["AA72"].Value != null)
            {
                string value = wb_submission.Worksheets[0].Cells["AA72"].Value.ToString();
                string outstring = wb_submission.Worksheets[0].Cells["B72"].Value.ToString();
                int startpos = 0;
                switch (value)
                {
                    case "1":
                        outstring = outstring.Replace("___PROVISIONAL", "  X  PROVISIONAL");
                        startpos = outstring.IndexOf("PROVISIONAL") - 5; //since this one has no space...
                        break;
                    case "2":
                        outstring = outstring.Replace("___ PREDETERMINED", "  X   PREDETERMINED");
                        startpos = outstring.IndexOf("PREDETERMINED") - 6;
                        break;
                    case "3":
                        outstring = outstring.Replace("___ FINAL", "  X   FINAL");
                        startpos = outstring.IndexOf("FINAL") - 6;
                        break;
                    case "4":
                        outstring = outstring.Replace("___ FIXED", "  X   FIXED");
                        startpos = outstring.IndexOf("FIXED") - 6;
                        break;
                    default:
                        break;
                }

                string[] cellnames = { "B72", "B108" }; // RChandrawat Rel 7.3 CR35207
                foreach (string cellname in cellnames)
                {
                    wb_submission.Worksheets[0].Cells[cellname].Value = outstring;
                    CharacterRun charrun1 = wb_submission.Worksheets[0].Cells[cellname].GetCharacters(startpos, 5);
                    charrun1.Font.Underline = Font.UnderlineStyle.Single;
                    charrun1.Font.Bold = true;
                }
            }

        }

    }
}