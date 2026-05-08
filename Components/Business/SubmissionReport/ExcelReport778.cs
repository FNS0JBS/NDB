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

//using Gc.DataAccess;
//using Gc.IdwServicesFAM;
namespace Ndb8.Business
{
    public class ExcelReport778 : ExcelReport
    {
        public ExcelReport778()
        {

        }
        

        protected override void PostProcessing(Workbook wb_submission, DataSet ds_meta)
        {
            if (FormVersion == "201810" )
            {
                string programdDisplayName = ds_meta.Tables[0].Rows[0]["ProgramDisplayName"].ToString();
                if (programdDisplayName.Length > 0)
                    wb_submission.Worksheets[0].Cells["A2"].Value = programdDisplayName;

                //Fiscal Year [S48] [S84] [S120]
                string forCYMonthFiscalYear = ds_meta.Tables[0].Rows[0]["ForCYMonthFiscalYear"].ToString();
                wb_submission.Worksheets[0].Cells["S48"].Value = wb_submission.Worksheets[0].Cells["S48"].Value + forCYMonthFiscalYear;
                wb_submission.Worksheets[0].Cells["S84"].Value = wb_submission.Worksheets[0].Cells["S84"].Value + forCYMonthFiscalYear;
                wb_submission.Worksheets[0].Cells["S120"].Value = wb_submission.Worksheets[0].Cells["S120"].Value + forCYMonthFiscalYear;
                wb_submission.Worksheets[0].Cells["S156"].Value = wb_submission.Worksheets[0].Cells["S156"].Value + forCYMonthFiscalYear;

                //Agency Name Address
                string agencyName = ds_meta.Tables[0].Rows[0]["AgencyName"].ToString();
                string agencyAddress1 = ds_meta.Tables[0].Rows[0]["Address1"].ToString();
                string agencyCity = ds_meta.Tables[0].Rows[0]["City"].ToString();
                string agencyState = ds_meta.Tables[0].Rows[0]["State"].ToString();
                string agencyZip = ds_meta.Tables[0].Rows[0]["Zip"].ToString();

                wb_submission.Worksheets[0].Cells["A7"].Value = wb_submission.Worksheets[0].Cells["A7"].Value + agencyName + "      " + agencyAddress1 + "      " + agencyCity + ", " + agencyState + ", " + agencyZip;
                string agencyInfoString = Environment.NewLine +
                                          agencyName + Environment.NewLine +
                                          agencyAddress1 + Environment.NewLine +
                                          agencyCity + ", " + agencyState + ", " + agencyZip;
                wb_submission.Worksheets[0].Cells["A50"].Value = agencyInfoString;
                wb_submission.Worksheets[0].Cells["A86"].Value = agencyInfoString;
                wb_submission.Worksheets[0].Cells["A122"].Value = agencyInfoString;
                wb_submission.Worksheets[0].Cells["A158"].Value = agencyInfoString;

                //DUNS number
                string DUNS_number = ds_meta.Tables[0].Rows[0]["DUNSNumber"].ToString();

                //CR 2472
                string agencyUEI = ds_meta.Tables[0].Rows[0]["UEI"].ToString();
                int CYMonth = Convert.ToInt32(ds_meta.Tables[0].Rows[0]["OnCYMonth"].ToString());


                if ((CYMonth>201909)&&(DateTimeConversion.UTCConversion.ConvertUTCToEST().Year * 10000 + DateTimeConversion.UTCConversion.ConvertUTCToEST().Month * 100 + DateTimeConversion.UTCConversion.ConvertUTCToEST().Day) >= Convert.ToInt32(ConfigurationManager.AppSettings["UEICutOverDate"]))
                {
                    wb_submission.Worksheets[0].Cells["A8"].Value = wb_submission.Worksheets[0].Cells["A8"].Value + agencyUEI;
                    wb_submission.Worksheets[0].Cells["E50"].Value = agencyUEI;
                    wb_submission.Worksheets[0].Cells["E86"].Value = agencyUEI;
                    wb_submission.Worksheets[0].Cells["E122"].Value = agencyUEI;
                    wb_submission.Worksheets[0].Cells["E158"].Value = agencyUEI;
                }
                else
                {
                    wb_submission.Worksheets[0].Cells["A8"].Value = wb_submission.Worksheets[0].Cells["A8"].Value + DUNS_number;
                    wb_submission.Worksheets[0].Cells["E50"].Value = DUNS_number;
                    wb_submission.Worksheets[0].Cells["E86"].Value = DUNS_number;
                    wb_submission.Worksheets[0].Cells["E122"].Value = DUNS_number;
                    wb_submission.Worksheets[0].Cells["E158"].Value = DUNS_number;
                }
                
                //if (DUNS_number.StartsWith("0"))
                //{
                //    wb_submission.Worksheets[0].Cells["E158"].Value = DUNS_number;
                //    wb_submission.Worksheets[0].Cells["E86"].Value = DUNS_number;
                //    wb_submission.Worksheets[0].Cells["E122"].Value = DUNS_number;
                //    wb_submission.Worksheets[0].Cells["E158"].Value = DUNS_number;
                //}

                //AgencyId
                string agencyId = ds_meta.Tables[0].Rows[0]["AgencyId"].ToString();
                string programId = ds_meta.Tables[0].Rows[0]["ProgramId"].ToString();
                string ProgramName = ds_meta.Tables[0].Rows[0]["ProgramDisplayName"].ToString();
                //if (partialProgramId.Length > 5)
                //    partialProgramId = partialProgramId.Substring(0, 5);

                wb_submission.Worksheets[0].Cells["F8"].Value = wb_submission.Worksheets[0].Cells["F8"].Value + agencyId;
                //wb_submission.Worksheets[0].Cells["K50"].Value = agencyId;// + "," + partialProgramId;
                //CR 2499
                wb_submission.Worksheets[0].Cells["K50"].Value = agencyId + ", " + ProgramName;
                wb_submission.Worksheets[0].Cells["K86"].Value = agencyId + ", " + ProgramName;
                wb_submission.Worksheets[0].Cells["K122"].Value = agencyId + ", " + ProgramName;
                wb_submission.Worksheets[0].Cells["K158"].Value = agencyId + ", " + ProgramName;

                //Report Type
                string reportTypeName = ds_meta.Tables[0].Rows[0]["SubmissionTypeName"].ToString();
                string originalstring = "6. Report Type ";
                if (reportTypeName.Equals("Final"))
                {
                    wb_submission.Worksheets[0].Cells["M8"].Value = wb_submission.Worksheets[0].Cells["M8"].Value.ToString().Replace(
                    "__ Final", " X  Final");
                    CharacterRun charrun1 = wb_submission.Worksheets[0].Cells["M8"].GetCharacters(originalstring.Length + 13, 3);
                    charrun1.Font.Bold = true;
                    charrun1.Font.Underline = Font.UnderlineStyle.Single;

                    string finalReportString = "  X   YES          ___ NO";
                    wb_submission.Worksheets[0].Cells["P50"].Value = finalReportString;
                    charrun1 = wb_submission.Worksheets[0].Cells["P50"].GetCharacters(0, 5);
                    charrun1.Font.Bold = true;
                    charrun1.Font.Underline = Font.UnderlineStyle.Single;

                    wb_submission.Worksheets[0].Cells["P86"].Value = finalReportString;
                    charrun1 = wb_submission.Worksheets[0].Cells["P86"].GetCharacters(0, 5);
                    charrun1.Font.Bold = true;
                    charrun1.Font.Underline = Font.UnderlineStyle.Single;

                    wb_submission.Worksheets[0].Cells["P122"].Value = finalReportString;
                    charrun1 = wb_submission.Worksheets[0].Cells["P122"].GetCharacters(0, 5);
                    charrun1.Font.Bold = true;
                    charrun1.Font.Underline = Font.UnderlineStyle.Single;

                    wb_submission.Worksheets[0].Cells["P158"].Value = finalReportString;
                    charrun1 = wb_submission.Worksheets[0].Cells["P158"].GetCharacters(0, 5);
                    charrun1.Font.Bold = true;
                    charrun1.Font.Underline = Font.UnderlineStyle.Single;

                }
                else
                {
                    if (reportTypeName.Equals("Quarterly"))
                    {
                        wb_submission.Worksheets[0].Cells["M8"].Value = wb_submission.Worksheets[0].Cells["M8"].Value.ToString().Replace(
                    "__ Quarterly", " X  Quarterly");
                        CharacterRun charrun1 = wb_submission.Worksheets[0].Cells["M8"].GetCharacters(originalstring.Length, 3);
                        charrun1.Font.Bold = true;
                        charrun1.Font.Underline = Font.UnderlineStyle.Single;
                    }
                    string finalReportString = "___ YES            X   NO";
                    wb_submission.Worksheets[0].Cells["P50"].Value = finalReportString;
                    CharacterRun charrun2 = wb_submission.Worksheets[0].Cells["P50"].GetCharacters(17, 5);
                    charrun2.Font.Bold = true;
                    charrun2.Font.Underline = Font.UnderlineStyle.Single;

                    wb_submission.Worksheets[0].Cells["P86"].Value = finalReportString;
                    charrun2 = wb_submission.Worksheets[0].Cells["P86"].GetCharacters(17, 5);
                    charrun2.Font.Bold = true;
                    charrun2.Font.Underline = Font.UnderlineStyle.Single;

                    wb_submission.Worksheets[0].Cells["P122"].Value = finalReportString;
                    charrun2 = wb_submission.Worksheets[0].Cells["P122"].GetCharacters(17, 5);
                    charrun2.Font.Bold = true;
                    charrun2.Font.Underline = Font.UnderlineStyle.Single;

                    wb_submission.Worksheets[0].Cells["P158"].Value = finalReportString;
                    charrun2 = wb_submission.Worksheets[0].Cells["P158"].GetCharacters(17, 5);
                    charrun2.Font.Bold = true;
                    charrun2.Font.Underline = Font.UnderlineStyle.Single;

                }

                string onCYMonthFiscalYear = ds_meta.Tables[0].Rows[0]["OnCYMonthFiscalYear"].ToString();
                //From To
                if (FormVersion == "201810")
                {
                    wb_submission.Worksheets[0].Cells["A10"].Value = "From: " + wb_submission.Worksheets[0].Cells["A10"].Value;
                    CharacterRun charrun = wb_submission.Worksheets[0].Cells["A10"].GetCharacters(0, 6);
                    charrun.Font.Bold = false;
                    wb_submission.Worksheets[0].Cells["F10"].Value = "To: " + wb_submission.Worksheets[0].Cells["F10"].Value;
                    charrun = wb_submission.Worksheets[0].Cells["F10"].GetCharacters(0, 4);
                    charrun.Font.Bold = false;
                    wb_submission.Worksheets[0].Cells["E52"].Value = "From: " + wb_submission.Worksheets[0].Cells["E52"].Value;
                    charrun = wb_submission.Worksheets[0].Cells["E52"].GetCharacters(0, 6);
                    charrun.Font.Bold = false;
                    wb_submission.Worksheets[0].Cells["K52"].Value = "To: " + wb_submission.Worksheets[0].Cells["K52"].Value;
                    charrun = wb_submission.Worksheets[0].Cells["K52"].GetCharacters(0, 4);
                    charrun.Font.Bold = false;
                    wb_submission.Worksheets[0].Cells["E88"].Value = "From: " + wb_submission.Worksheets[0].Cells["E88"].Value;
                    charrun = wb_submission.Worksheets[0].Cells["E88"].GetCharacters(0, 6);
                    charrun.Font.Bold = false;
                    wb_submission.Worksheets[0].Cells["K88"].Value = "To: " + wb_submission.Worksheets[0].Cells["K88"].Value;
                    charrun = wb_submission.Worksheets[0].Cells["K88"].GetCharacters(0, 4);
                    charrun.Font.Bold = false;
                    wb_submission.Worksheets[0].Cells["E124"].Value = "From: " + wb_submission.Worksheets[0].Cells["E124"].Value;
                    charrun = wb_submission.Worksheets[0].Cells["E124"].GetCharacters(0, 6);
                    charrun.Font.Bold = false;
                    wb_submission.Worksheets[0].Cells["K124"].Value = "To: " + wb_submission.Worksheets[0].Cells["K124"].Value;
                    charrun = wb_submission.Worksheets[0].Cells["K124"].GetCharacters(0, 4);
                    charrun.Font.Bold = false;
                    wb_submission.Worksheets[0].Cells["E160"].Value = "From: " + wb_submission.Worksheets[0].Cells["E160"].Value;
                    charrun = wb_submission.Worksheets[0].Cells["E160"].GetCharacters(0, 6);
                    charrun.Font.Bold = false;
                    wb_submission.Worksheets[0].Cells["K160"].Value = "To: " + wb_submission.Worksheets[0].Cells["K160"].Value;
                    charrun = wb_submission.Worksheets[0].Cells["K160"].GetCharacters(0, 4);
                    charrun.Font.Bold = false;
                }               


                //ReportMonthYear, Revision [I6]
                string revision = ds_meta.Tables[0].Rows[0]["Revision"].ToString();
                string reportType = ds_meta.Tables[0].Rows[0]["SubmissionTypeId"].ToString();
                string onCYMonthFiscalQuarter = ds_meta.Tables[0].Rows[0]["OnCYMonthFiscalQuarter"].ToString();
                string mmdd = "";
                if (onCYMonthFiscalQuarter == "1")
                    mmdd = "12/31/";
                else if (onCYMonthFiscalQuarter == "2")
                    mmdd = "03/31/";
                else if (onCYMonthFiscalQuarter == "3")
                    mmdd = "06/30/";
                else if (onCYMonthFiscalQuarter == "4")
                    mmdd = "09/30/";

                string onCYMonthCalendarYear = ds_meta.Tables[0].Rows[0]["OnCYMonthCalendarYear"].ToString();
                //string onCYMonthFiscalYear = ds_meta.Tables[0].Rows[0]["OnCYMonthFiscalYear"].ToString();
                string forCYMonth = ds_meta.Tables[0].Rows[0]["ForCYMonth"].ToString();
                string onCYMonth = ds_meta.Tables[0].Rows[0]["OnCYMonth"].ToString();

                string submissionTypeDescription = ds_meta.Tables[0].Rows[0]["SubmissionTypeDescription"].ToString();

                //GetTotalRevision(programId, agencyId, forCYMonth, onCYMonth, reportType).ToString();
                string totorevision = GetTotalRevision(ds_meta.Tables[0].Rows[0]["formId"].ToString(), programId, agencyId, forCYMonth, onCYMonth, reportType).ToString();

                string finalstring = "";
                if (FormVersion == "201810")
                    finalstring = mmdd + onCYMonthCalendarYear + Environment.NewLine + "Quarter " + onCYMonthFiscalQuarter + ", FY " + onCYMonthFiscalYear + ", " + submissionTypeDescription + ", Revision " + revision + " of " + totorevision;
                else if (FormVersion == "201110")
                    finalstring = mmdd + onCYMonthCalendarYear + Environment.NewLine + "Quarter " + onCYMonthFiscalQuarter + ", FY " + onCYMonthFiscalYear + ", " + submissionTypeDescription + ", Revision " + revision + " of " + totorevision;
                else if (FormVersion == "200810")
                    finalstring = "Quarter " + onCYMonthFiscalQuarter + ", FY " + onCYMonthFiscalYear + ", " + submissionTypeDescription + ", Revision " + revision + " of " + totorevision;

                string[] celllist = { "K10", "P52", "P88", "P124", "P160" };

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

                //Remark [A37]
                string remark = ds_meta.Tables[0].Rows[0]["Note"].ToString();
                string[] celllist2 = { "A37", "A74", "A110", "A146", "A182" };

                foreach (string cellname in celllist2)
                {
                    wb_submission.Worksheets[0].Cells[cellname].Value = wb_submission.Worksheets[0].Cells[cellname].Value + remark;
                }

                //StampDate 
                if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])))
                {
                    string stampDate = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])).Date.ToString("MM/dd/yyyy"); 
                    string[] celllist4 = { "A76", "A112", "A148", "A184" };
                    foreach (string cellname in celllist4)
                    {
                        wb_submission.Worksheets[0].Cells[cellname].Value = stampDate;
                    }
                }

                //Date Submitted
                if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["SignDate"])))
                {
                    string signDate = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["SignDate"])).Date.ToString("MM/dd/yyyy"); //CR40989 Raj
                    string[] celllist3 = { "T70", "T106", "T142", "T178" };
                    foreach (string cellname in celllist3)
                    {
                        wb_submission.Worksheets[0].Cells[cellname].Value = wb_submission.Worksheets[0].Cells[cellname].Value + signDate;
                    }
                }

                //425 part 
                //Stamp Date
                if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])))
                {
                    wb_submission.Worksheets[0].Cells["A42"].Value = wb_submission.Worksheets[0].Cells["A42"].Value + DateTime.Parse(ds_meta.Tables[0].Rows[0]["StampDate"].ToString()).Date.ToString("MM/dd/yyyy");
                }

                wb_submission.Worksheets[0].Cells["E42"].Value = wb_submission.Worksheets[0].Cells["E42"].Value + ds_meta.Tables[0].Rows[0]["LastUpdateUserId"].ToString();

                if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["UpdateDateTime"])))
                {
                    wb_submission.Worksheets[0].Cells["I42"].Value = wb_submission.Worksheets[0].Cells["I42"].Value + DateTime.Parse(ds_meta.Tables[0].Rows[0]["UpdateDateTime"].ToString()).Date.ToString("MM/dd/yyyy");
                }
                //778 part 11.a
                if (wb_submission.Worksheets[0].Cells["AA70"].Value != null)
                {
                    string value = wb_submission.Worksheets[0].Cells["AA70"].Value.ToString();
                    string outstring = wb_submission.Worksheets[0].Cells["B70"].Value.ToString();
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

                    string[] cellnames = { "B70", "B106", "B142", "B178" };
                    foreach (string cellname in cellnames)
                    {
                        wb_submission.Worksheets[0].Cells[cellname].Value = outstring;
                        CharacterRun charrun1 = wb_submission.Worksheets[0].Cells[cellname].GetCharacters(startpos, 5);
                        charrun1.Font.Underline = Font.UnderlineStyle.Single;
                        charrun1.Font.Bold = true;
                    }
                }


                //Printed On [L52], [E96], [H119]
                string printedOn = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
                wb_submission.Worksheets[0].Cells["A43"].Value = wb_submission.Worksheets[0].Cells["A43"].Value + printedOn;
                wb_submission.Worksheets[0].Cells["P79"].Value = wb_submission.Worksheets[0].Cells["P79"].Value + printedOn;
                wb_submission.Worksheets[0].Cells["P115"].Value = wb_submission.Worksheets[0].Cells["P115"].Value + printedOn;
                wb_submission.Worksheets[0].Cells["P151"].Value = wb_submission.Worksheets[0].Cells["P151"].Value + printedOn;
                wb_submission.Worksheets[0].Cells["P187"].Value = wb_submission.Worksheets[0].Cells["P187"].Value + printedOn;
            }
            //return wb_submission;
        }
    }
}