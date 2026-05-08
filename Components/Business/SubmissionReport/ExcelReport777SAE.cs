using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using SoftArtisans.OfficeWriter.ExcelWriter;
using System.Data;
using System.Text;
using System.Xml;
using System.Configuration;
using System.Data.SqlClient;


//CR 2472
namespace Ndb8.Business
{
    public class ExcelReport777SAE : ExcelReport
    {
        public ExcelReport777SAE()
        {

        }

                     
        protected override void PostProcessing(Workbook wb_submission, DataSet ds_meta)
        {
            //Recipient Organization [A5] [A45]
            string agencyinfo = ds_meta.Tables[0].Rows[0]["AgencyName"] + Environment.NewLine +
                                ds_meta.Tables[0].Rows[0]["Address1"] + Environment.NewLine +
                                ds_meta.Tables[0].Rows[0]["City"] + ", " + ds_meta.Tables[0].Rows[0]["State"] + ", " + ds_meta.Tables[0].Rows[0]["Zip"];
            wb_submission.Worksheets[0].Cells["A5"].Value = wb_submission.Worksheets[0].Cells["A5"].Value + agencyinfo;
            wb_submission.Worksheets[0].Cells["A45"].Value = wb_submission.Worksheets[0].Cells["A45"].Value + agencyinfo;


            string agencyId = ds_meta.Tables[0].Rows[0]["AgencyId"].ToString();
            string agencyDUNS = ds_meta.Tables[0].Rows[0]["DUNSNumber"].ToString();
            string agencyUEI = ds_meta.Tables[0].Rows[0]["UEI"].ToString();

            wb_submission.Worksheets[0].Cells["K5"].Value = agencyId;
            wb_submission.Worksheets[0].Cells["K45"].Value = agencyId;


            if ((DateTimeConversion.UTCConversion.ConvertUTCToEST().Year * 10000 + DateTimeConversion.UTCConversion.ConvertUTCToEST().Month * 100 + DateTimeConversion.UTCConversion.ConvertUTCToEST().Day) >= Convert.ToInt32(ConfigurationManager.AppSettings["UEICutOverDate"]))
            {
                wb_submission.Worksheets[0].Cells["E5"].Value = agencyUEI;
                wb_submission.Worksheets[0].Cells["E45"].Value = agencyUEI;
            }
            else
            {
                wb_submission.Worksheets[0].Cells["E5"].Value = agencyDUNS;
                wb_submission.Worksheets[0].Cells["E45"].Value = agencyDUNS;
            }



            //If final [P5] [P45]
            string submissionTypeName = ds_meta.Tables[0].Rows[0]["SubmissionTypeName"].ToString();
            string submissiontypeString = "";
            if (submissionTypeName.ToUpper() == "FINAL")
            {
                submissiontypeString = "  X   YES          ___ NO";
            }
            else
            {
                submissiontypeString = "___ YES            X   NO";
            }

            wb_submission.Worksheets[0].Cells["P5"].Value = submissiontypeString;
            wb_submission.Worksheets[0].Cells["P45"].Value = submissiontypeString;

            int startIndex = submissiontypeString.IndexOf("  X  ");
            CharacterRun charrun = wb_submission.Worksheets[0].Cells["P5"].GetCharacters(startIndex, 5);
            charrun.Font.Underline = SoftArtisans.OfficeWriter.ExcelWriter.Font.UnderlineStyle.Single;
            charrun.Font.Bold = true;
            charrun = wb_submission.Worksheets[0].Cells["P45"].GetCharacters(startIndex, 5);
            charrun.Font.Underline = SoftArtisans.OfficeWriter.ExcelWriter.Font.UnderlineStyle.Single;
            charrun.Font.Bold = true;


            //Fiscal Year [E7] [E47]
            string forCYMonthfiscalYear = ds_meta.Tables[0].Rows[0]["ForCYMonthFiscalYear"].ToString();
            wb_submission.Worksheets[0].Cells["S3"].Value = forCYMonthfiscalYear;
            wb_submission.Worksheets[0].Cells["S43"].Value = forCYMonthfiscalYear;
            wb_submission.Worksheets[0].Cells["E7"].Value = "FY " + forCYMonthfiscalYear;
            charrun = wb_submission.Worksheets[0].Cells["E7"].GetCharacters(3);
            charrun.Font.Bold = true;
            wb_submission.Worksheets[0].Cells["E47"].Value = "FY " + forCYMonthfiscalYear;
            charrun = wb_submission.Worksheets[0].Cells["E47"].GetCharacters(3);
            charrun.Font.Bold = true;


            //Period Covered [P7] [P47]
            string onCYMonthfiscalYear = ds_meta.Tables[0].Rows[0]["OnCYMonthFiscalYear"].ToString();
            int onCYMonthfiscalQuarter = Int32.Parse(ds_meta.Tables[0].Rows[0]["OnCYMonthFiscalQuarter"].ToString());
            int quarter = onCYMonthfiscalQuarter;

            if (forCYMonthfiscalYear != onCYMonthfiscalYear)
            {
                quarter = onCYMonthfiscalQuarter + 4;
            }
            string formId = ds_meta.Tables[0].Rows[0]["FormId"].ToString();
            string programId = ds_meta.Tables[0].Rows[0]["ProgramId"].ToString();
            string AgencyId = ds_meta.Tables[0].Rows[0]["AgencyId"].ToString();
            string SubmissionTypeDescription = ds_meta.Tables[0].Rows[0]["SubmissionTypeDescription"].ToString();
            string finaltext = "Quarter " + quarter + ", FY " + forCYMonthfiscalYear + ", "
                                                            + SubmissionTypeDescription
                                                            + ", Revision " + ds_meta.Tables[0].Rows[0]["Revision"].ToString() + " of "
                                                            + GetTotalRevision(formId, programId, AgencyId, ds_meta.Tables[0].Rows[0]["ForCYMonth"].ToString(), ds_meta.Tables[0].Rows[0]["OnCYMonth"].ToString(), ds_meta.Tables[0].Rows[0]["SubmissionTypeId"].ToString());
            wb_submission.Worksheets[0].Cells["P7"].Value = finaltext;
            wb_submission.Worksheets[0].Cells["P7"].Style.Font.Bold = false;
            wb_submission.Worksheets[0].Cells["P47"].Value = finaltext;
            wb_submission.Worksheets[0].Cells["P47"].Style.Font.Bold = false;

            charrun = wb_submission.Worksheets[0].Cells["P7"].GetCharacters(8, quarter.ToString().Length);
            charrun.Font.Bold = true;
            charrun = wb_submission.Worksheets[0].Cells["P47"].GetCharacters(8, quarter.ToString().Length);
            charrun.Font.Bold = true;

            int index = finaltext.IndexOf("FY");
            charrun = wb_submission.Worksheets[0].Cells["P7"].GetCharacters(index + 3, 4);
            charrun.Font.Bold = true;
            charrun = wb_submission.Worksheets[0].Cells["P47"].GetCharacters(index + 3, 4);
            charrun.Font.Bold = true;

            charrun = wb_submission.Worksheets[0].Cells["P7"].GetCharacters(index + 9, SubmissionTypeDescription.Length);
            charrun.Font.Bold = true;
            charrun = wb_submission.Worksheets[0].Cells["P47"].GetCharacters(index + 9, SubmissionTypeDescription.Length);
            charrun.Font.Bold = true;


            index = finaltext.IndexOf("Revision");
            int revisionLength = ds_meta.Tables[0].Rows[0]["Revision"].ToString().Length;
            charrun = wb_submission.Worksheets[0].Cells["P7"].GetCharacters(index + 9, revisionLength);
            charrun.Font.Bold = true;
            charrun = wb_submission.Worksheets[0].Cells["P47"].GetCharacters(index + 9, revisionLength);
            charrun.Font.Bold = true;

            charrun = wb_submission.Worksheets[0].Cells["P7"].GetCharacters(index + 14);
            charrun.Font.Bold = true;
            charrun = wb_submission.Worksheets[0].Cells["P47"].GetCharacters(index + 14);
            charrun.Font.Bold = true;



            //Remarks [A31] [A72]
            string remarks = ds_meta.Tables[0].Rows[0]["Note"].ToString();
            string originaltext = wb_submission.Worksheets[0].Cells["A31"].Value.ToString();
            finaltext = originaltext + remarks;
            index = originaltext.Length;
            wb_submission.Worksheets[0].Cells["A31"].Value = finaltext;
            wb_submission.Worksheets[0].Cells["A72"].Value = finaltext;

            charrun = wb_submission.Worksheets[0].Cells["A31"].GetCharacters(index);
            charrun.Font.Bold = true;
            charrun = wb_submission.Worksheets[0].Cells["A72"].GetCharacters(index);
            charrun.Font.Bold = true;

            //Date Report Submitted [T30] [T71]
            originaltext = wb_submission.Worksheets[0].Cells["T30"].Value.ToString();
            string datestring = ds_meta.Tables[0].Rows[0]["SignDate"].ToString();
            wb_submission.Worksheets[0].Cells["T30"].Value = originaltext + DateTime.Parse(datestring).Date.ToShortDateString();
            wb_submission.Worksheets[0].Cells["T71"].Value = originaltext + DateTime.Parse(datestring).Date.ToShortDateString();




            string stampdate = DateTime.Parse(ds_meta.Tables[0].Rows[0]["StampDate"].ToString()).Date.ToShortDateString();
            wb_submission.Worksheets[0].Cells["A33"].Value = stampdate;
            wb_submission.Worksheets[0].Cells["A74"].Value = stampdate;

            string updateuserId = ds_meta.Tables[0].Rows[0]["LastUpdateUserId"].ToString();
            wb_submission.Worksheets[0].Cells["D33"].Value = updateuserId;
            wb_submission.Worksheets[0].Cells["D74"].Value = updateuserId;


            string updateddate = DateTime.Parse(ds_meta.Tables[0].Rows[0]["UpdateDateTime"].ToString()).Date.ToShortDateString();
            wb_submission.Worksheets[0].Cells["H33"].Value = updateddate;
            wb_submission.Worksheets[0].Cells["H74"].Value = updateddate;


            //Printed On[P39] [P80]
            string time = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
            wb_submission.Worksheets[0].Cells["P39"].Value = "Printed on " + time + wb_submission.Worksheets[0].Cells["P39"].Value;
            wb_submission.Worksheets[0].Cells["P80"].Value = "Printed on " + time + wb_submission.Worksheets[0].Cells["P80"].Value;

                                
        }

        public void GetAdditionalMeta(ref DataSet ds_meta, long submissionId, string formId)
        {
            ds_meta.Tables[0].Columns.Add("FYFiscalYear");
            ds_meta.Tables[0].Rows[0]["FYFiscalYear"] = "FY " + ds_meta.Tables[0].Rows[0]["ForCYMonthFiscalYear"].ToString();

            string agencyinfo = //ds_meta.Tables[0].Rows[0]["AgencyName"] + Environment.NewLine +
                                        ds_meta.Tables[0].Rows[0]["Address1"] + Environment.NewLine +
                                        ds_meta.Tables[0].Rows[0]["City"] + ", " + ds_meta.Tables[0].Rows[0]["State"] + ", " + ds_meta.Tables[0].Rows[0]["Zip"];
            ds_meta.Tables[0].Columns.Add("AgencyInfo");
            ds_meta.Tables[0].Rows[0]["AgencyInfo"] = agencyinfo;

            string forCYMonthfiscalYear = ds_meta.Tables[0].Rows[0]["ForCYMonthFiscalYear"].ToString();
            string onCYMonthfiscalYear = ds_meta.Tables[0].Rows[0]["OnCYMonthFiscalYear"].ToString();
            int onCYMonthfiscalQuarter = Int32.Parse(ds_meta.Tables[0].Rows[0]["OnCYMonthFiscalQuarter"].ToString());
            int quarter = onCYMonthfiscalQuarter;

            if (forCYMonthfiscalYear != onCYMonthfiscalYear)
            {
                quarter = onCYMonthfiscalQuarter + 4;
            }

            string programId = ds_meta.Tables[0].Rows[0]["ProgramId"].ToString();
            string AgencyId = ds_meta.Tables[0].Rows[0]["AgencyId"].ToString();
            string SubmissionTypeDescription = ds_meta.Tables[0].Rows[0]["SubmissionTypeDescription"].ToString();
            string finaltext = "Quarter " + quarter + ", FY " + forCYMonthfiscalYear + ", "
                                                            + SubmissionTypeDescription
                                                            + ", Revision " + ds_meta.Tables[0].Rows[0]["Revision"].ToString() + " of "
                                                            + GetTotalRevision(programId, formId, AgencyId, ds_meta.Tables[0].Rows[0]["ForCYMonth"].ToString(), ds_meta.Tables[0].Rows[0]["OnCYMonth"].ToString(), ds_meta.Tables[0].Rows[0]["SubmissionTypeId"].ToString());
            ds_meta.Tables[0].Columns.Add("Period Covered");
            ds_meta.Tables[0].Rows[0]["Period Covered"] = finaltext;

        }

    }
}