using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Data;
using SoftArtisans.OfficeWriter.ExcelWriter;
using System.Configuration;


namespace Ndb8.Business
{
    public class ExcelReport366A : ExcelReport
    {
        public ExcelReport366A()
        {

        }
        public ExcelReport366A(string formId, string formVersion, string submissionId, int maxRows = 1000) :
            base(formId, formVersion, submissionId, maxRows = 1000)
        {

        }


        protected override void PostProcessing(Workbook wb_submission, DataSet ds_meta)
        {
            DataRow drMeta = ds_meta.Tables[0].Rows[0];
            Worksheet sheet = wb_submission.Worksheets[0];

            
            //Agency ID and Name G2
            sheet.Cells["G2"].Value = sheet.Cells["G2"].Value +Environment.NewLine + drMeta["AgencyId"] + " , " + drMeta["AgencyName"] + Environment.NewLine;
            CharacterRun charrun1 = sheet.Cells["G2"].GetCharacters("1. STATE AND STATE CODE".Length, sheet.Cells["G2"].Value.ToString().Length - "1. STATE AND STATE CODE".Length);
            charrun1.Font.Bold = true;

            //UEI G4 G64 G120
            if ((DateTimeConversion.UTCConversion.ConvertUTCToEST().Year * 10000 + DateTimeConversion.UTCConversion.ConvertUTCToEST().Month * 100 + DateTimeConversion.UTCConversion.ConvertUTCToEST().Day) >= Convert.ToInt32(ConfigurationManager.AppSettings["UEICutOverDate"]))
            {
                sheet.Cells["G4"].Value = sheet.Cells["G4"].Value + Environment.NewLine + drMeta["UEI"];
                sheet.Cells["G64"].Value = sheet.Cells["G64"].Value + Environment.NewLine + drMeta["UEI"];
                sheet.Cells["G120"].Value = sheet.Cells["G120"].Value + Environment.NewLine + drMeta["UEI"];
            }
            else
            {
                sheet.Cells["G4"].Value = sheet.Cells["G4"].Value + Environment.NewLine + drMeta["DUNSNumber"];
                sheet.Cells["G64"].Value = sheet.Cells["G64"].Value + Environment.NewLine + drMeta["DUNSNumber"];
                sheet.Cells["G120"].Value = sheet.Cells["G120"].Value + Environment.NewLine + drMeta["DUNSNumber"];
            }


            CharacterRun charrun5 = sheet.Cells["G4"].GetCharacters("3. DUNS/UEI No.".Length, sheet.Cells["G4"].Value.ToString().Length - "3. DUNS/UEI No.".Length);
            CharacterRun charrun6 = sheet.Cells["G64"].GetCharacters("3. DUNS/UEI No.".Length, sheet.Cells["G64"].Value.ToString().Length - "3. DUNS/UEI No.".Length);
            CharacterRun charrun7 = sheet.Cells["G120"].GetCharacters("3. DUNS/UEI No.".Length, sheet.Cells["G120"].Value.ToString().Length - "3. DUNS/UEI No.".Length);
            charrun5.Font.Bold = true;
            charrun6.Font.Bold = true;
            charrun7.Font.Bold = true;



            //4. FEDERAL FISCAL YEAR
            sheet.Cells["G6"].Value ="FY "+drMeta["OnCYMonthFiscalYear"]+" , Revision "+drMeta["Revision"]+" " + drMeta["ProgramDisplayName"] + Environment.NewLine;
            sheet.Cells["G6"].GetCharacters("FY ".Length, 4).Font.Bold = true;
            sheet.Cells["G6"].GetCharacters("FY YYYY , Revision ".Length, sheet.Cells["G6"].Value.ToString().Length - "FY YYYY , Revision ".Length).Font.Bold = true;


            //4. FROM and TO
            sheet.Cells["G9"].Value = 10;
            sheet.Cells["H9"].Value = Convert.ToInt32(drMeta["OnCYMonthFiscalYear"])-1;
            sheet.Cells["I9"].Value = 09;
            sheet.Cells["J9"].Value = drMeta["OnCYMonthFiscalYear"];

            //---------------------------------------------------
            //2nd PAGE
            //Agency ID and Name G62
            sheet.Cells["G62"].Value = sheet.Cells["G2"].Value;
            sheet.Cells["G62"].GetCharacters("1. STATE AND STATE CODE".Length, sheet.Cells["G62"].Value.ToString().Length - "1. STATE AND STATE CODE".Length).Font.Bold=true;


            //4. FEDERAL FISCAL YEAR
            sheet.Cells["G66"].Value = sheet.Cells["G6"].Value;
            sheet.Cells["G66"].GetCharacters("FY ".Length, 4).Font.Bold = true;
            sheet.Cells["G66"].GetCharacters("FY YYYY , Revision ".Length, sheet.Cells["G66"].Value.ToString().Length - "FY YYYY , Revision ".Length).Font.Bold = true;

            //4. FROM and TO
            sheet.Cells["G69"].Value = sheet.Cells["G9"].Value;
            sheet.Cells["H69"].Value = sheet.Cells["H9"].Value;
            sheet.Cells["I69"].Value = sheet.Cells["I9"].Value;
            sheet.Cells["J69"].Value = sheet.Cells["J9"].Value;

            //---------------------------------------------------

            //3rd PAGE
            //Agency ID and Name G62
            sheet.Cells["G118"].Value = sheet.Cells["G2"].Value;
            sheet.Cells["G118"].GetCharacters("1. STATE AND STATE CODE".Length, sheet.Cells["G62"].Value.ToString().Length - "1. STATE AND STATE CODE".Length).Font.Bold=true;


            //4. FEDERAL FISCAL YEAR
            sheet.Cells["G122"].Value = sheet.Cells["G6"].Value;
            sheet.Cells["G122"].GetCharacters("FY ".Length, 4).Font.Bold = true;
            sheet.Cells["G122"].GetCharacters("FY YYYY , Revision ".Length, sheet.Cells["G122"].Value.ToString().Length - "FY YYYY , Revision ".Length).Font.Bold = true;

            //4. FROM and TO
            sheet.Cells["G125"].Value = sheet.Cells["G9"].Value;
            sheet.Cells["H125"].Value = sheet.Cells["H9"].Value;
            sheet.Cells["I125"].Value = sheet.Cells["I9"].Value;
            sheet.Cells["J125"].Value = sheet.Cells["J9"].Value;

            ////STAMP DATE FIELD
            //if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])))
            //    sheet.Cells["A56"].Value = sheet.Cells["A113"].Value = sheet.Cells["A169"].Value = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])).Date.ToString("MM/dd/yyyy");
            //DATE FIELD
            if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["SignDate"])))
            {
                sheet.Cells["I54"].Value = "8. DATE " + Environment.NewLine + DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["SignDate"])).Date.ToString("MM/dd/yyyy") + Environment.NewLine;
                CharacterRun charrun2 = sheet.Cells["I54"].GetCharacters("8. DATE".Length, sheet.Cells["I54"].Value.ToString().Length - "8. DATE".Length);
                charrun2.Font.Bold = true;
                sheet.Cells["I167"].Value = sheet.Cells["I111"].Value = sheet.Cells["I54"].Value;
                CharacterRun charrun3 = sheet.Cells["I111"].GetCharacters("8. DATE".Length, sheet.Cells["I111"].Value.ToString().Length - "8. DATE".Length);
                charrun3.Font.Bold = true;
                CharacterRun charrun4 = sheet.Cells["I167"].GetCharacters("8. DATE".Length, sheet.Cells["I167"].Value.ToString().Length - "8. DATE".Length);
                charrun4.Font.Bold = true;
            }
        }
    }
}