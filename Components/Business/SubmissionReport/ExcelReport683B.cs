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


namespace Ndb8.Business
{
    public class ExcelReport683B : ExcelReport
    {
        public ExcelReport683B()
        {

        }

        
        protected override void PostProcessing(Workbook wb_submission, DataSet ds_meta)
        {
            DataRow drMeta = ds_meta.Tables[0].Rows[0];
            Worksheet sheet = wb_submission.Worksheets[0];


            //AgencyId
            string agencyId = ds_meta.Tables[0].Rows[0]["AgencyId"].ToString();
                    wb_submission.Worksheets[0].Cells["D8"].Value = wb_submission.Worksheets[0].Cells["D8"].Value + agencyId;

                    //UEI/DUNS number CR 2472
                    string DUNS_number = ds_meta.Tables[0].Rows[0]["DUNSNumber"].ToString();
                    string UEI_number = ds_meta.Tables[0].Rows[0]["UEI"].ToString();

                    if ((DateTimeConversion.UTCConversion.ConvertUTCToEST().Year * 10000 + DateTimeConversion.UTCConversion.ConvertUTCToEST().Month * 100 + DateTimeConversion.UTCConversion.ConvertUTCToEST().Day) >= Convert.ToInt32(ConfigurationManager.AppSettings["UEICutOverDate"]))
                        wb_submission.Worksheets[0].Cells["I8"].Value = wb_submission.Worksheets[0].Cells["I8"].Value + UEI_number;
                    else
                        wb_submission.Worksheets[0].Cells["I8"].Value = wb_submission.Worksheets[0].Cells["I8"].Value + DUNS_number;



                    //Agency Name Address
                    string agencyName = ds_meta.Tables[0].Rows[0]["AgencyName"].ToString();
                    string agencyAddress1 = ds_meta.Tables[0].Rows[0]["Address1"].ToString();
                    string agencyCity = ds_meta.Tables[0].Rows[0]["City"].ToString();
                    string agencyState = ds_meta.Tables[0].Rows[0]["State"].ToString();
                    string agencyZip = ds_meta.Tables[0].Rows[0]["Zip"].ToString();

                    string agencyInfoString = agencyName + Environment.NewLine +
                                              agencyAddress1 + Environment.NewLine +
                                              agencyCity + ", " + agencyState + ", " + agencyZip;
                    wb_submission.Worksheets[0].Cells["A10"].Value = agencyInfoString;




                    //Report Type [H10]
                    string submissionTypeDescription = ds_meta.Tables[0].Rows[0]["SubmissionTypeDescription"].ToString();
                    string revision = ds_meta.Tables[0].Rows[0]["Revision"].ToString();
                    wb_submission.Worksheets[0].Cells["H10"].Value = "Revision " + revision + ",  " + submissionTypeDescription;
                    CharacterRun charrun = wb_submission.Worksheets[0].Cells["H10"].GetCharacters(9, revision.Length + 1);
                    charrun.Font.Bold = true;
                    charrun = wb_submission.Worksheets[0].Cells["H10"].GetCharacters(9 + revision.Length + 1);
                    charrun.Font.Bold = true;




                    //From [H12] To [K12]
                    string forCYMonthFiscalYear = ds_meta.Tables[0].Rows[0]["ForCYMonthFiscalYear"].ToString();
                    int forCYMonthFY = Int32.Parse(forCYMonthFiscalYear);
                    wb_submission.Worksheets[0].Cells["H12"].Value = "10/" + (forCYMonthFY - 1).ToString();
                    wb_submission.Worksheets[0].Cells["K12"].Value = "09/" + forCYMonthFiscalYear;




                    //Date Submitted
                    //string signDate = DateTime.Parse(ds_meta.Tables[0].Rows[0]["SignDate"].ToString()).Date.ToString("MM/dd/yyyy");
                    //string originalstring = wb_submission.Worksheets[0].Cells["J59"].Value.ToString();
                    //wb_submission.Worksheets[0].Cells["J59"].Value = originalstring + signDate;
                    //charrun = wb_submission.Worksheets[0].Cells["J59"].GetCharacters(originalstring.Length);
                    //charrun.Font.Bold = true;

                    //string stampdate = DateTime.Parse(ds_meta.Tables[0].Rows[0]["StampDate"].ToString()).Date.ToString("MM/dd/yyyy");
                    //stringoriginalstring = wb_submission.Worksheets[0].Cells["A60"].Value.ToString();
                    //wb_submission.Worksheets[0].Cells["A60"].Value = originalstring + stampdate;
                    //charrun = wb_submission.Worksheets[0].Cells["A60"].GetCharacters(originalstring.Length);
                    //charrun.Font.Bold = true;

                    //string updateuserId = ds_meta.Tables[0].Rows[0]["LastUpdateUserId"].ToString();
                    //originalstring = wb_submission.Worksheets[0].Cells["E60"].Value.ToString();
                    //wb_submission.Worksheets[0].Cells["E60"].Value = originalstring + updateuserId;
                    //charrun = wb_submission.Worksheets[0].Cells["E60"].GetCharacters(originalstring.Length);
                    //charrun.Font.Bold = true;

                    //string updateddate = DateTime.Parse(ds_meta.Tables[0].Rows[0]["UpdateDateTime"].ToString()).Date.ToString("MM/dd/yyyy");
                    //originalstring = wb_submission.Worksheets[0].Cells["J60"].Value.ToString();
                    //wb_submission.Worksheets[0].Cells["J60"].Value = originalstring + updateddate;
                    //charrun = wb_submission.Worksheets[0].Cells["J60"].GetCharacters(originalstring.Length);
                    //charrun.Font.Bold = true;


                    //Printed On [A61]
                    string printedOn = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt");
                    wb_submission.Worksheets[0].Cells["A61"].Value = wb_submission.Worksheets[0].Cells["A61"].Value + printedOn;

                    //Remarks [A56]
                    string remarks = ds_meta.Tables[0].Rows[0]["Note"].ToString();
                    wb_submission.Worksheets[0].Cells["A56"].Value = wb_submission.Worksheets[0].Cells["A56"].Value + remarks;


            if (FormVersion == "201401")
            {
                //22. INDIRECT EXPENSE


                if (wb_submission.Worksheets[0].Cells["B35"].Value != null)
                {
                    string value = wb_submission.Worksheets[0].Cells["B35"].Value.ToString();

                    switch (value)
                    {
                        case "1":
                            sheet.Cells["B35"].Value = "  _X_  Provisional";
                            sheet.Cells["C35"].Value = "  __  Predetermined";
                            sheet.Cells["G35"].Value = "  __  Final";
                            sheet.Cells["I35"].Value = "  __  Fixed";
                            CharacterRun charrun1 = sheet.Cells["B35"].GetCharacters(2, 3);
                            charrun1.Font.Bold = true;
                            charrun1.Font.Underline = Font.UnderlineStyle.Single;
                            break;
                        case "2":
                            sheet.Cells["B35"].Value = "  __  Provisional";
                            sheet.Cells["C35"].Value = "  _X_  Predetermined";
                            sheet.Cells["G35"].Value = "  __  Final";
                            sheet.Cells["I35"].Value = "  __  Fixed";
                            charrun1 = sheet.Cells["C35"].GetCharacters(2, 3);
                            charrun1.Font.Bold = true;
                            charrun1.Font.Underline = Font.UnderlineStyle.Single;
                            break;
                        case "3":
                            sheet.Cells["B35"].Value = "  __  Provisional";
                            sheet.Cells["C35"].Value = "  __  Predetermined";
                            sheet.Cells["G35"].Value = "  _X_  Final";
                            sheet.Cells["I35"].Value = "  __  Fixed";
                            charrun1 = sheet.Cells["G35"].GetCharacters(2, 3);
                            charrun1.Font.Bold = true;
                            charrun1.Font.Underline = Font.UnderlineStyle.Single;

                            break;
                        case "4":
                            sheet.Cells["B35"].Value = "  __  Provisional";
                            sheet.Cells["C35"].Value = "  __  Predetermined";
                            sheet.Cells["G35"].Value = "  __  Final";
                            sheet.Cells["I35"].Value = "  _X_  Fixed";
                            charrun1 = sheet.Cells["I35"].GetCharacters(2, 3);
                            charrun1.Font.Bold = true;
                            charrun1.Font.Underline = Font.UnderlineStyle.Single;

                            break;
                        default:
                            sheet.Cells["B35"].Value = "  __  Provisional";
                            sheet.Cells["C35"].Value = "  __  Predetermined";
                            sheet.Cells["G35"].Value = "  __  Final";
                            sheet.Cells["I35"].Value = "  __  Fixed";
                            break;
                    }

                }
                else
                {
                    sheet.Cells["B35"].Value = "  __  Provisional";
                    sheet.Cells["C35"].Value = "  __  Predetermined";
                    sheet.Cells["G35"].Value = "  __  Final";
                    sheet.Cells["I35"].Value = "  __  Fixed";
                }

                //Remark [A56]
                sheet.Cells["A56"].Value = sheet.Cells["A56"].Value.ToString().Remove(sheet.Cells["A56"].Value.ToString().IndexOf("%%=M.Note"))
                + "  " + drMeta["Note"].ToString();

                //Date Submitted
                string signDate = DateTime.Parse(ds_meta.Tables[0].Rows[0]["SignDate"].ToString()).Date.ToString("MM/dd/yyyy");
                string originalstring = wb_submission.Worksheets[0].Cells["J59"].Value.ToString();
                wb_submission.Worksheets[0].Cells["J59"].Value = originalstring + signDate;
                charrun = wb_submission.Worksheets[0].Cells["J59"].GetCharacters(originalstring.Length);
                charrun.Font.Bold = true;

                string stampdate = DateTime.Parse(ds_meta.Tables[0].Rows[0]["StampDate"].ToString()).Date.ToString("MM/dd/yyyy");
                originalstring = wb_submission.Worksheets[0].Cells["A60"].Value.ToString();
                wb_submission.Worksheets[0].Cells["A60"].Value = originalstring + stampdate;
                charrun = wb_submission.Worksheets[0].Cells["A60"].GetCharacters(originalstring.Length);
                charrun.Font.Bold = true;

                string updateuserId = ds_meta.Tables[0].Rows[0]["LastUpdateUserId"].ToString();
                originalstring = wb_submission.Worksheets[0].Cells["E60"].Value.ToString();
                wb_submission.Worksheets[0].Cells["E60"].Value = originalstring + updateuserId;
                charrun = wb_submission.Worksheets[0].Cells["E60"].GetCharacters(originalstring.Length);
                charrun.Font.Bold = true;

                string updateddate = DateTime.Parse(ds_meta.Tables[0].Rows[0]["UpdateDateTime"].ToString()).Date.ToString("MM/dd/yyyy");
                originalstring = wb_submission.Worksheets[0].Cells["J60"].Value.ToString();
                wb_submission.Worksheets[0].Cells["J60"].Value = originalstring + updateddate;
                charrun = wb_submission.Worksheets[0].Cells["J60"].GetCharacters(originalstring.Length);
                charrun.Font.Bold = true;

                //   //StampDate 
                //   if (!string.IsNullOrEmpty(Convert.ToString(drMeta["StampDate"])))
                //   {
                //       string stampDate = DateTime.Parse(Convert.ToString(drMeta["StampDate"])).Date.ToString("MM/dd/yyyy");
                //       sheet.Cells["A60"].Value = sheet.Cells["A60"].Value.ToString().Remove(sheet.Cells["A60"].Value.ToString().IndexOf("%%=M.StampDate"))
                //  + "  " + stampDate;
                //   }
                //   else
                //   {
                //       sheet.Cells["A60"].Value = sheet.Cells["A60"].Value.ToString().Remove(sheet.Cells["A60"].Value.ToString().IndexOf("%%=M.StampDate"));
                //   }

                //   //LAST UPDATED BY                
                //   sheet.Cells["E60"].Value = sheet.Cells["E60"].Value.ToString().Remove(sheet.Cells["E60"].Value.ToString().IndexOf("%%=M.UserName"))
                //+ "  " + drMeta["Username"].ToString();

                //   //LAST UPDATE ON
                //   if (!string.IsNullOrEmpty(Convert.ToString(drMeta["UpdateDateTime"])))
                //   {
                //       string lastUpdatedDate = DateTime.Parse(Convert.ToString(drMeta["UpdateDateTime"])).Date.ToString("MM/dd/yyyy");
                //       sheet.Cells["J60"].Value = sheet.Cells["J60"].Value.ToString().Remove(sheet.Cells["J60"].Value.ToString().IndexOf("%%=M.UpdateDateTime"))
                //  + "  " + lastUpdatedDate;

                //   }
            }
            else if (FormVersion == "202412")
            {
                //22. INDIRECT EXPENSE


                if (wb_submission.Worksheets[0].Cells["B36"].Value != null)
                {
                    string value = wb_submission.Worksheets[0].Cells["B36"].Value.ToString();

                    switch (value)
                    {
                        case "1":
                            sheet.Cells["B36"].Value = "  _X_  Provisional";
                            sheet.Cells["C36"].Value = "  __  Predetermined";
                            sheet.Cells["G36"].Value = "  __  Final";
                            sheet.Cells["I36"].Value = "  __  Fixed";
                            CharacterRun charrun1 = sheet.Cells["B36"].GetCharacters(2, 3);
                            charrun1.Font.Bold = true;
                            charrun1.Font.Underline = Font.UnderlineStyle.Single;
                            break;
                        case "2":
                            sheet.Cells["B36"].Value = "  __  Provisional";
                            sheet.Cells["C36"].Value = "  _X_  Predetermined";
                            sheet.Cells["G36"].Value = "  __  Final";
                            sheet.Cells["I36"].Value = "  __  Fixed";
                            charrun1 = sheet.Cells["C36"].GetCharacters(2, 3);
                            charrun1.Font.Bold = true;
                            charrun1.Font.Underline = Font.UnderlineStyle.Single;
                            break;
                        case "3":
                            sheet.Cells["B36"].Value = "  __  Provisional";
                            sheet.Cells["C36"].Value = "  __  Predetermined";
                            sheet.Cells["G36"].Value = "  _X_  Final";
                            sheet.Cells["I36"].Value = "  __  Fixed";
                            charrun1 = sheet.Cells["G36"].GetCharacters(2, 3);
                            charrun1.Font.Bold = true;
                            charrun1.Font.Underline = Font.UnderlineStyle.Single;

                            break;
                        case "4":
                            sheet.Cells["B36"].Value = "  __  Provisional";
                            sheet.Cells["C36"].Value = "  __  Predetermined";
                            sheet.Cells["G36"].Value = "  __  Final";
                            sheet.Cells["I36"].Value = "  _X_  Fixed";
                            charrun1 = sheet.Cells["I36"].GetCharacters(2, 3);
                            charrun1.Font.Bold = true;
                            charrun1.Font.Underline = Font.UnderlineStyle.Single;

                            break;
                        default:
                            sheet.Cells["B36"].Value = "  __  Provisional";
                            sheet.Cells["C36"].Value = "  __  Predetermined";
                            sheet.Cells["G36"].Value = "  __  Final";
                            sheet.Cells["I36"].Value = "  __  Fixed";
                            break;
                    }

                }
                else
                {
                    sheet.Cells["B36"].Value = "  __  Provisional";
                    sheet.Cells["C36"].Value = "  __  Predetermined";
                    sheet.Cells["G36"].Value = "  __  Final";
                    sheet.Cells["I36"].Value = "  __  Fixed";
                }

                //Remark [A56]
                sheet.Cells["A57"].Value = sheet.Cells["A57"].Value.ToString().Remove(sheet.Cells["A57"].Value.ToString().IndexOf("%%=M.Note"))
                + "  " + drMeta["Note"].ToString();

                //StampDate 
                if (!string.IsNullOrEmpty(Convert.ToString(drMeta["StampDate"])))
                {
                    string stampDate = DateTime.Parse(Convert.ToString(drMeta["StampDate"])).Date.ToString("MM/dd/yyyy");
                    sheet.Cells["A61"].Value = sheet.Cells["A61"].Value.ToString().Remove(sheet.Cells["A61"].Value.ToString().IndexOf("%%=M.StampDate"))
               + "  " + stampDate;
                }
                else
                {
                    sheet.Cells["A61"].Value = sheet.Cells["A61"].Value.ToString().Remove(sheet.Cells["A61"].Value.ToString().IndexOf("%%=M.StampDate"));
                }

                //LAST UPDATED BY                
                sheet.Cells["E61"].Value = sheet.Cells["E61"].Value.ToString().Remove(sheet.Cells["E61"].Value.ToString().IndexOf("%%=M.UserName"))
             + "  " + drMeta["LastUpdateUserId"].ToString();

                //LAST UPDATE ON
                if (!string.IsNullOrEmpty(Convert.ToString(drMeta["UpdateDateTime"])))
                {
                    string lastUpdatedDate = DateTime.Parse(Convert.ToString(drMeta["UpdateDateTime"])).Date.ToString("MM/dd/yyyy");
                    sheet.Cells["J61"].Value = sheet.Cells["J61"].Value.ToString().Remove(sheet.Cells["J61"].Value.ToString().IndexOf("%%=M.UpdateDateTime"))
               + "  " + lastUpdatedDate;

                }

            }



        }


    }
}