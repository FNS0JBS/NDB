using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Data;
using SoftArtisans.OfficeWriter.ExcelWriter;
using System.Text;
using System.Configuration;

namespace Ndb8.Business
{
    public class ExcelReport425 : ExcelReport
    {
        public ExcelReport425()
        {

        }
        public ExcelReport425(string formId, string formVersion, string submissionId, int maxRows = 1000) :
            base(formId, formVersion, submissionId, maxRows = 1000)
        {

        }


        protected override void PostProcessing(Workbook wb_submission, DataSet ds_meta)
        {
            if (FormVersion == "201110"||FormVersion == "201910")
            {
                //ProgramId [A2]
                string programId = ds_meta.Tables[0].Rows[0]["ProgramId"].ToString();
                string programdDisplayName = ds_meta.Tables[0].Rows[0]["ProgramDisplayName"].ToString();
                if (programdDisplayName.Length>0)
                    wb_submission.Worksheets[0].Cells[1, 0].Value = programdDisplayName + wb_submission.Worksheets[0].Cells[1, 0].Value;
                else
                    wb_submission.Worksheets[0].Cells[1, 0].Value = programId + wb_submission.Worksheets[0].Cells[1, 0].Value;

                //Recipient Name and Address [A6]
                int title_offset = wb_submission.Worksheets[0].Cells[5, 0].Value.ToString().Length;
                wb_submission.Worksheets[0].Cells[5, 0].Value = "" + wb_submission.Worksheets[0].Cells[5, 0].Value +
                                                                "     " + ds_meta.Tables[0].Rows[0]["AgencyName"] + Environment.NewLine +
                                                                "     " + ds_meta.Tables[0].Rows[0]["Address1"] + Environment.NewLine +
                                                                "     " + ds_meta.Tables[0].Rows[0]["City"] + ", " + ds_meta.Tables[0].Rows[0]["State"] + ", " + ds_meta.Tables[0].Rows[0]["Zip"] + Environment.NewLine;

                CharacterRun charrun = wb_submission.Worksheets[0].Cells[5, 0].GetCharacters(title_offset);
                charrun.Font.Bold = true;

                //DUNS Number [A7] ex: 12-345-6789
                title_offset = wb_submission.Worksheets[0].Cells[6, 0].Value.ToString().Length;
                
                string duns = ds_meta.Tables[0].Rows[0]["DUNSNumber"].ToString();
                duns = duns.Length >= 9 ? String.Format("{0}-{1}-{2}", duns.Substring(0, 2), duns.Substring(2, 3), duns.Substring(5, 4)) : duns;


                //CR 2472
                if (FormVersion == "201910")
                {
                    if ((DateTimeConversion.UTCConversion.ConvertUTCToEST().Year * 10000 + DateTimeConversion.UTCConversion.ConvertUTCToEST().Month * 100 + DateTimeConversion.UTCConversion.ConvertUTCToEST().Day) >= Convert.ToInt32(ConfigurationManager.AppSettings["UEICutOverDate"]))
                    {
                        string agencyUEI = ds_meta.Tables[0].Rows[0]["UEI"].ToString();
                        wb_submission.Worksheets[0].Cells[6, 0].Value = "" + wb_submission.Worksheets[0].Cells[6, 0].Value + agencyUEI;
                    }
                    else
                        wb_submission.Worksheets[0].Cells[6, 0].Value = "" + wb_submission.Worksheets[0].Cells[6, 0].Value + duns;
                }
                else
                    wb_submission.Worksheets[0].Cells[6, 0].Value = "" + wb_submission.Worksheets[0].Cells[6, 0].Value + duns;


                charrun = wb_submission.Worksheets[0].Cells[6, 0].GetCharacters(title_offset);
                charrun.Font.Bold = true;

                //AgencyId  [E7]
                title_offset = wb_submission.Worksheets[0].Cells[6, 4].Value.ToString().Length;
                string AgencyId = ds_meta.Tables[0].Rows[0]["AgencyId"].ToString();
                wb_submission.Worksheets[0].Cells[6, 4].Value = "" + wb_submission.Worksheets[0].Cells[6, 4].Value + AgencyId;

                charrun = wb_submission.Worksheets[0].Cells[6, 4].GetCharacters(title_offset);
                charrun.Font.Bold = true;

                //Submission Type [I7]
                string submissiontype = ds_meta.Tables[0].Rows[0]["SubmissionTypeName"].ToString();
                if (submissiontype.Length > 0) { 
                int loc = wb_submission.Worksheets[0].Cells[6, 8].Value.ToString().IndexOf(" "+submissiontype)+1;//to avoid confusion between Annual and Semi-Annual.
                wb_submission.Worksheets[0].Cells[6, 8].Value = wb_submission.Worksheets[0].Cells[6, 8].Value.ToString().Replace("__ " + submissiontype, " X  " + submissiontype);

                charrun = wb_submission.Worksheets[0].Cells[6, 8].GetCharacters(loc - 3, 3);
                charrun.Font.Underline = SoftArtisans.OfficeWriter.ExcelWriter.Font.UnderlineStyle.Single;
                charrun.Font.Bold = true;
                }

                //Reporting Period [H9]
                string yy = ds_meta.Tables[0].Rows[0]["OnCYMonthCalendarYear"].ToString();
                string onCYMonthFiscalQ = ds_meta.Tables[0].Rows[0]["OnCYMonthFiscalQuarter"].ToString();

                StringBuilder text = new StringBuilder();
                text.Append(wb_submission.Worksheets[0].Cells["H9"].Value);
                if (onCYMonthFiscalQ == "1")
                    text.Append("12/31/" + yy + Environment.NewLine);
                else if (onCYMonthFiscalQ == "2")
                    text.Append("03/31/" + yy + Environment.NewLine);
                else if (onCYMonthFiscalQ == "3")
                    text.Append("06/30/" + yy + Environment.NewLine);
                else if (onCYMonthFiscalQ == "4")
                    text.Append("09/30/" + yy + Environment.NewLine);
                text.Append("Quarter " + onCYMonthFiscalQ + ", FY " + ds_meta.Tables[0].Rows[0]["OnCYMonthFiscalYear"].ToString() + ", " + ds_meta.Tables[0].Rows[0]["SubmissionTypeDescription"].ToString() + Environment.NewLine);
                text.Append("Revision " + ds_meta.Tables[0].Rows[0]["Revision"].ToString() + " of " + GetTotalRevision(FormId,programId, AgencyId, ds_meta.Tables[0].Rows[0]["ForCYMonth"].ToString(), ds_meta.Tables[0].Rows[0]["OnCYMonth"].ToString(), ds_meta.Tables[0].Rows[0]["SubmissionTypeId"].ToString()));
                string finaltext = text.ToString();
                wb_submission.Worksheets[0].Cells["H9"].Value = finaltext;
                wb_submission.Worksheets[0].Cells["H9"].Style.Font.Bold = true;
                charrun = wb_submission.Worksheets[0].Cells["H9"].GetCharacters(finaltext.IndexOf("Quarter"), 7);
                charrun.Font.Bold = false;
                charrun = wb_submission.Worksheets[0].Cells["H9"].GetCharacters(finaltext.IndexOf(", FY"), 4);
                charrun.Font.Bold = false;
                charrun = wb_submission.Worksheets[0].Cells["H9"].GetCharacters(finaltext.IndexOf("FY")+7, 1);
                charrun.Font.Bold = false;


                //Remarks [A36]
                wb_submission.Worksheets[0].Cells["A36"].Value = wb_submission.Worksheets[0].Cells["A36"].Value + ds_meta.Tables[0].Rows[0]["Note"].ToString();

                DataSet ds_User = GetCertifierInfo(SubmissionId);

                //Official's name[A38], phone[H38], email[H39] 
                if (ds_User.Tables[0].Rows.Count>0) { 
                wb_submission.Worksheets[0].Cells["A38"].Value = wb_submission.Worksheets[0].Cells["A38"].Value + ds_User.Tables[0].Rows[0]["UserName"].ToString();
                wb_submission.Worksheets[0].Cells["H38"].Value = wb_submission.Worksheets[0].Cells["H38"].Value + ds_User.Tables[0].Rows[0]["WorkPhone"].ToString();
                wb_submission.Worksheets[0].Cells["H39"].Value = wb_submission.Worksheets[0].Cells["H39"].Value + ds_User.Tables[0].Rows[0]["Email"].ToString();
                }
                //StampDate[A41], LastUpdateBy[D41], LastUpdateOn[F41]
                if (ds_meta.Tables[0].Rows[0]["StampDate"].ToString().Length>0)
                    wb_submission.Worksheets[0].Cells["A41"].Value = wb_submission.Worksheets[0].Cells["A41"].Value + DateTime.Parse(ds_meta.Tables[0].Rows[0]["StampDate"].ToString()).Date.ToString("M/d/yyyy");
                wb_submission.Worksheets[0].Cells["D41"].Value = wb_submission.Worksheets[0].Cells["D41"].Value + ds_meta.Tables[0].Rows[0]["LastUpdateUserId"].ToString();
                if (ds_meta.Tables[0].Rows[0]["ProcessDate"].ToString().Length>0)
                    wb_submission.Worksheets[0].Cells["F41"].Value = wb_submission.Worksheets[0].Cells["F41"].Value + DateTime.Parse(ds_meta.Tables[0].Rows[0]["ProcessDate"].ToString()).Date.ToString("M/d/yyyy");

                //Printed On[A42]
                //wb_submission.Worksheets[0].Cells["A42"].Value = wb_submission.Worksheets[0].Cells["A42"].Value + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");



            }
            else if (FormVersion == "200810")
            {
                //ProgramId [A2]
                string programId = ds_meta.Tables[0].Rows[0]["ProgramId"].ToString();
                //wb_submission.Worksheets[0].Cells["A2"].Value = programId + wb_submission.Worksheets[0].Cells["A2"].Value;
                string programdDisplayName = ds_meta.Tables[0].Rows[0]["ProgramDisplayName"].ToString();
                if (programdDisplayName.Length > 0)
                    wb_submission.Worksheets[0].Cells["A2"].Value = programdDisplayName;

                //Recipient Name and Address [A7]
                int title_offset = wb_submission.Worksheets[0].Cells["A7"].Value.ToString().Length;
                wb_submission.Worksheets[0].Cells["A7"].Value = "" + wb_submission.Worksheets[0].Cells["A7"].Value +
                                                                "     " + ds_meta.Tables[0].Rows[0]["AgencyName"] + Environment.NewLine +
                                                                "     " + ds_meta.Tables[0].Rows[0]["Address1"] + Environment.NewLine +
                                                                "     " + ds_meta.Tables[0].Rows[0]["City"] + ", " + ds_meta.Tables[0].Rows[0]["State"] + ", " + ds_meta.Tables[0].Rows[0]["Zip"] + Environment.NewLine;

                CharacterRun charrun = wb_submission.Worksheets[0].Cells["A7"].GetCharacters(title_offset);
                charrun.Font.Bold = true;

                //DUNS Number [A8]
                title_offset = wb_submission.Worksheets[0].Cells["A8"].Value.ToString().Length;
                string duns = ds_meta.Tables[0].Rows[0]["DUNSNumber"].ToString();
                //format DUNS to xx-xxx-xxxx only when # of characters >= 9
                duns = duns.Length >= 9 ? String.Format("{0}-{1}-{2}", duns.Substring(0, 2), duns.Substring(2, 3), duns.Substring(5, 4)) : duns;

                wb_submission.Worksheets[0].Cells["A8"].Value = "" + wb_submission.Worksheets[0].Cells["A8"].Value + duns;

                charrun = wb_submission.Worksheets[0].Cells["A8"].GetCharacters(title_offset);
                charrun.Font.Bold = true;

                //AgencyId  [E8]
                title_offset = wb_submission.Worksheets[0].Cells["E8"].Value.ToString().Length;
                string AgencyId = ds_meta.Tables[0].Rows[0]["AgencyId"].ToString();
                wb_submission.Worksheets[0].Cells["E8"].Value = "" + wb_submission.Worksheets[0].Cells["E8"].Value + AgencyId;

                charrun = wb_submission.Worksheets[0].Cells["E8"].GetCharacters(title_offset);
                charrun.Font.Bold = true;

                //Submission Type [I8]
                string submissiontype = ds_meta.Tables[0].Rows[0]["SubmissionTypeName"].ToString();
                int loc = wb_submission.Worksheets[0].Cells["I8"].Value.ToString().IndexOf(submissiontype);
                wb_submission.Worksheets[0].Cells["I8"].Value = wb_submission.Worksheets[0].Cells["I8"].Value.ToString().Replace("__ " + submissiontype, " X  " + submissiontype);

                charrun = wb_submission.Worksheets[0].Cells["I8"].GetCharacters(loc - 3, 3);
                charrun.Font.Underline = SoftArtisans.OfficeWriter.ExcelWriter.Font.UnderlineStyle.Single;
                charrun.Font.Bold = true;

                //Project/Grant Period [A10]
                string ForCYMonthFY = ds_meta.Tables[0].Rows[0]["ForCYMonthFiscalYear"].ToString();
                wb_submission.Worksheets[0].Cells["A10"].Value = "" + wb_submission.Worksheets[0].Cells["A10"].Value + ForCYMonthFY;

                //Reporting Period [H10]
                string onCYMonthFiscalQ = ds_meta.Tables[0].Rows[0]["OnCYMonthFiscalQuarter"].ToString();

                StringBuilder text = new StringBuilder();
                text.Append("Quarter " + onCYMonthFiscalQ + ", FY " + ds_meta.Tables[0].Rows[0]["OnCYMonthFiscalYear"].ToString() + ", " + ds_meta.Tables[0].Rows[0]["SubmissionTypeDescription"].ToString() + "," + Environment.NewLine);
                text.Append("Revision " + ds_meta.Tables[0].Rows[0]["Revision"].ToString() + " of " + GetTotalRevision(FormId, programId, AgencyId, ds_meta.Tables[0].Rows[0]["ForCYMonth"].ToString(), ds_meta.Tables[0].Rows[0]["OnCYMonth"].ToString(), ds_meta.Tables[0].Rows[0]["SubmissionTypeId"].ToString()));

                string finaltext = text.ToString();
                wb_submission.Worksheets[0].Cells["H10"].Value = finaltext;
                wb_submission.Worksheets[0].Cells["H10"].Style.Font.Bold = true;
                charrun = wb_submission.Worksheets[0].Cells["H10"].GetCharacters(finaltext.IndexOf("Quarter"), 7);
                charrun.Font.Bold = false;
                int index_rel = finaltext.IndexOf("FY");
                charrun = wb_submission.Worksheets[0].Cells["H10"].GetCharacters(index_rel - 2, 4);
                charrun.Font.Bold = false;
                charrun = wb_submission.Worksheets[0].Cells["H10"].GetCharacters(index_rel + 7, 2);
                charrun.Font.Bold = false;
                index_rel = finaltext.IndexOf("Revision");
                charrun = wb_submission.Worksheets[0].Cells["H10"].GetCharacters(index_rel - 3, 10);
                charrun.Font.Bold = false;
                charrun = wb_submission.Worksheets[0].Cells["H10"].GetCharacters(finaltext.IndexOf("of"), 2);
                charrun.Font.Bold = false;

                //Remarks [A37]
                wb_submission.Worksheets[0].Cells["A37"].Value = wb_submission.Worksheets[0].Cells["A37"].Value + ds_meta.Tables[0].Rows[0]["Note"].ToString();

                DataSet ds_User = GetCertifierInfo(SubmissionId);


                //StampDate[A42], LastUpdateBy[D42], LastUpdateOn[F42]
                wb_submission.Worksheets[0].Cells["A42"].Value = wb_submission.Worksheets[0].Cells["A42"].Value + DateTime.Parse(ds_meta.Tables[0].Rows[0]["StampDate"].ToString()).Date.ToString("M/d/yyyy");
                wb_submission.Worksheets[0].Cells["D42"].Value = wb_submission.Worksheets[0].Cells["D42"].Value + ds_meta.Tables[0].Rows[0]["LastUpdateUserId"].ToString();
                wb_submission.Worksheets[0].Cells["F42"].Value = wb_submission.Worksheets[0].Cells["F42"].Value + DateTime.Parse(ds_meta.Tables[0].Rows[0]["ProcessDate"].ToString()).Date.ToString("M/d/yyyy");

                //Printed On[A43]
                //wb_submission.Worksheets[0].Cells["A43"].Value = wb_submission.Worksheets[0].Cells["A43"].Value + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");



            }
        }
    }
}