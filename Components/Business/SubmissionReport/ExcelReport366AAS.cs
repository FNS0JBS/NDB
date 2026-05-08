using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Data;
using SoftArtisans.OfficeWriter.ExcelWriter;

using System.Data.SqlClient;


namespace Ndb8.Business
{
    public class ExcelReport366AAS : ExcelReport
    {
        public ExcelReport366AAS()
        {

        }
        public ExcelReport366AAS(string formId, string formVersion, string submissionId, int maxRows = 1000) :
            base(formId, formVersion, submissionId, maxRows = 1000)
        {

        }
        
        public override Workbook GenerateWorkbook()
        {
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt.Open(TemplateFile);

            //Bind Submission Data and Text
            DataSet dsData = GetSubmissionDataAndText();
            //Bind MetaData
            DataSet dsMeta = GetSubmissionMetaData();
            //Bind ListData
            //DataSet dsList = GetSubmissionListData();


            DataBindingProperties bindingProperties = xlt.CreateDataBindingProperties();
            bindingProperties.MaxRows = MaxRows;
            
            xlt.BindData(dsData, "D", bindingProperties);   //bind SubmissionData and SubmissionDataText
            xlt.BindData(dsMeta, "M", bindingProperties);   //bind meta data

            BindCellData(xlt, bindingProperties);            //bind common properties which is not in meta data queries, ex: PrintedOn
            xlt.RemoveExtraDataMarkers = true;
            xlt.PreserveStrings = true;
            xlt.Process();
            
            ExcelApplication xlApp = new ExcelApplication();
            Workbook wb = xlApp.Open(xlt);

            PostProcessing46AAS(wb, dsMeta);

            return wb;
        }


        protected void PostProcessing46AAS(Workbook wb_submission, DataSet ds_meta)
        {
            DataRow drMeta = ds_meta.Tables[0].Rows[0];
            Worksheet sheet = wb_submission.Worksheets[0];

            //Thomas Mathew Release 8.14 User Story 74977:FNS-366A CNMI Excel part 2 post processing 

            //1. STATE AND STATE CODE
            sheet.Cells["G2"].Value = sheet.Cells["G2"].Value + Environment.NewLine + drMeta["AgencyId"] + " , " + drMeta["AgencyName"] + Environment.NewLine;
            CharacterRun charrun1 = sheet.Cells["G2"].GetCharacters("1. STATE AND STATE CODE".Length, sheet.Cells["G2"].Value.ToString().Length - "1. STATE AND STATE CODE".Length);
            charrun1.Font.Bold = true;
            //Page 2
            sheet.Cells["G62"].Value = sheet.Cells["G62"].Value + Environment.NewLine + drMeta["AgencyId"] + " , " + drMeta["AgencyName"] + Environment.NewLine;
            CharacterRun charrun2 = sheet.Cells["G62"].GetCharacters("1. STATE AND STATE CODE".Length, sheet.Cells["G62"].Value.ToString().Length - "1. STATE AND STATE CODE".Length);
            charrun2.Font.Bold = true;

            //2.LETTER OF CREDIT NO.
            //Existing 366A, both functionally and in code, does not seem to fill in this value.

            //3. DUNS/UEI No.
            //In the system we have sometimes DUNS and sometime UEI number. Took a look at existing 366Acode to make sure handling correctly
            string G4Value = sheet.Cells["G4"].Value.ToString();

            //Checks the DUNS UEI cutover date, and gets DUNS or UEI
            //string dunsOrUei = (Convert.ToDateTime(SysConfigurationService.GetConfigurationValue("DUNS", "DUNSToUEICutover")) > System.DateTime.Now) ? drMeta["DUNSNumber"].ToString() : drMeta["UEI"].ToString();

            ////format DUNS to xx-xxx-xxxx only when # of characters >= 9
            //if (Convert.ToDateTime(SysConfigurationService.GetConfigurationValue("DUNS", "DUNSToUEICutover")) > System.DateTime.Now)
            //    dunsOrUei = dunsOrUei.Length >= 9 ? String.Format("{0}-{1}-{2}", dunsOrUei.Substring(0, 2), dunsOrUei.Substring(2, 3), dunsOrUei.Substring(5, 4)) : dunsOrUei;

            //Finally set cell text
            //sheet.Cells["G4"].Value = sheet.Cells["G4"].Value + "   " + dunsOrUei;
            sheet.Cells["G4"].Value = sheet.Cells["G4"].Value + "   " + drMeta["DUNSNumber"];

            //Page 2's cell
            sheet.Cells["G64"].Value = sheet.Cells["G4"].Value;

            //Bold chars
            int startIndex = G4Value.Length;
            sheet.Cells["G4"].GetCharacters(startIndex).Font.Bold = true;
            sheet.Cells["G64"].GetCharacters(startIndex).Font.Bold = true;

            //4.FEDERAL FISCAL YEAR
            sheet.Cells["G6"].Value = "FY " + drMeta["OnCYMonthFiscalYear"] + " , Revision " + drMeta["Revision"] + " " + drMeta["ProgramDisplayName"] + Environment.NewLine;
            sheet.Cells["G6"].GetCharacters("FY ".Length, 4).Font.Bold = true;
            sheet.Cells["G6"].GetCharacters("FY YYYY , Revision ".Length, sheet.Cells["G6"].Value.ToString().Length - "FY YYYY , Revision ".Length).Font.Bold = true;
            //Page 2
            sheet.Cells["G66"].Value = "FY " + drMeta["OnCYMonthFiscalYear"] + " , Revision " + drMeta["Revision"] + " " + drMeta["ProgramDisplayName"] + Environment.NewLine;
            sheet.Cells["G66"].GetCharacters("FY ".Length, 4).Font.Bold = true;
            sheet.Cells["G66"].GetCharacters("FY YYYY , Revision ".Length, sheet.Cells["G66"].Value.ToString().Length - "FY YYYY , Revision ".Length).Font.Bold = true;

            //4A.FROM
            sheet.Cells["G9"].Value = 10;
            sheet.Cells["H9"].Value = Convert.ToInt32(drMeta["OnCYMonthFiscalYear"]) - 1;
            //Page 2
            sheet.Cells["G69"].Value = 10;
            sheet.Cells["H69"].Value = Convert.ToInt32(drMeta["OnCYMonthFiscalYear"]) - 1;

            //4B.TO
            sheet.Cells["I9"].Value = 09;
            sheet.Cells["J9"].Value = drMeta["OnCYMonthFiscalYear"];
            //Page 2
            sheet.Cells["I69"].Value = 09;
            sheet.Cells["J69"].Value = drMeta["OnCYMonthFiscalYear"];

            //REMARKS
            sheet.Cells["A53"].Value = drMeta["Note"];
            sheet.Cells["A93"].Value = drMeta["Note"];

            //STAMP DATE FIELD
            if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])))
            {
                sheet.Cells["A56"].Value = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])).Date.ToString("MM/dd/yyyy");
                //Page 2
                sheet.Cells["A96"].Value = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])).Date.ToString("MM/dd/yyyy");
            }

            //Last updated By/On
            //sheet.Cells["D56"].Value = drMeta["Username"].ToString();
            sheet.Cells["D56"].Value = drMeta["LastUpdateUserId"].ToString();
            sheet.Cells["F56"].Value = drMeta["UpdateDateTime"].ToString();
            //Page 2
            //sheet.Cells["D96"].Value = drMeta["Username"].ToString();
            sheet.Cells["D96"].Value = drMeta["LastUpdateUserId"].ToString();
            sheet.Cells["F96"].Value = drMeta["UpdateDateTime"].ToString();

            ////Printed on
            //sheet.Cells["G57"].Value = "Printed On " + DateTime.Now.ToString();
            ////Page 2
            //sheet.Cells["G97"].Value = "Printed On " + DateTime.Now.ToString();

        }
    }
}