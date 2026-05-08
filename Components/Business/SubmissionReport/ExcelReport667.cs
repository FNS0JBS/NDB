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
    public class ExcelReport667 : ExcelReport
    {
        public ExcelReport667()
        {

        }


        public override Workbook GenerateWorkbook()
        {
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt.Open(TemplateFile);

            ////Bind Submission Data and Text
            DataSet dsData = GetSubmissionDataAndText();
            //Bind MetaData
            DataSet dsMeta = GetSubmissionMetaData();

            // Rel 7.4 CR 40248 - Add list data - FC 09/24/2018
            //Bind ListData
            DataSet dsList = GetSubmissionListData();


            DataBindingProperties bindingProperties = xlt.CreateDataBindingProperties();
            bindingProperties.MaxRows = MaxRows;

            xlt.BindData(dsData, "D", bindingProperties);   //bind SubmissionData and SubmissionDataText
            xlt.BindData(dsMeta, "M", bindingProperties);   //bind meta data

           
            //xlt.BindData(dsList, "L", bindingProperties);   //bind list data

            BindCellData(xlt, bindingProperties);            //bind common properties which is not in meta data queries, ex: PrintedOn
            xlt.RemoveExtraDataMarkers = true;
            xlt.PreserveStrings = true;
            xlt.Process();

            ExcelApplication xlApp = new ExcelApplication();
            Workbook wb = xlApp.Open(xlt);

            PostProcessing(wb, dsMeta);

            return wb;
        }


        protected override void PostProcessing(Workbook wb_submission, DataSet ds_meta)
        {
            if (FormVersion == "200807")
            {

                //Agency Info
                string agencyId = ds_meta.Tables[0].Rows[0]["AgencyId"].ToString();
                string agencyName = ds_meta.Tables[0].Rows[0]["AgencyName"].ToString();
                string agencyAddress1 = ds_meta.Tables[0].Rows[0]["Address1"].ToString();
                string agencyCity = ds_meta.Tables[0].Rows[0]["City"].ToString();
                string agencyState = ds_meta.Tables[0].Rows[0]["State"].ToString();
                string agencyZip = ds_meta.Tables[0].Rows[0]["Zip"].ToString();
                string programId = ds_meta.Tables[0].Rows[0]["ProgramId"].ToString();
           

                int ForCYMonthFiscalYear = Convert.ToInt16(ds_meta.Tables[0].Rows[0]["ForCYMonthFiscalYear"]);
                string onCYMonthCalendarYear = ds_meta.Tables[0].Rows[0]["OnCYMonthCalendarYear"].ToString();
                string onCYMonthFiscalYear = ds_meta.Tables[0].Rows[0]["OnCYMonthFiscalYear"].ToString();
                string onCYMonthFiscalQuarter = ds_meta.Tables[0].Rows[0]["OnCYMonthFiscalQuarter"].ToString();

                string forCYMonth = ds_meta.Tables[0].Rows[0]["ForCYMonth"].ToString();
                string onCYMonth = ds_meta.Tables[0].Rows[0]["OnCYMonth"].ToString();
                string reportType = ds_meta.Tables[0].Rows[0]["SubmissionTypeId"].ToString();
                string revision = ds_meta.Tables[0].Rows[0]["Revision"].ToString();
                string totalRevision = GetTotalRevision(ds_meta.Tables[0].Rows[0]["formId"].ToString(), programId, agencyId, forCYMonth, onCYMonth, reportType).ToString();
                
                //Program Title
                if (programId.Equals("P-TEFAP-FFA"))
                    wb_submission.Worksheets[0].Cells["A4"].Value = "REPORT OF THE EMERGENCY FOOD ASSISTANCE PROGRAM(PAN–TEFAP–Family First Act) ADMINISTRATIVE COSTS";
                else if(programId.Equals("P-TEFAP-CARE"))
                    wb_submission.Worksheets[0].Cells["A4"].Value = "REPORT OF THE EMERGENCY FOOD ASSISTANCE PROGRAM(PAN–TEFAP–CARES Act) ADMINISTRATIVE COSTS";
                //Section 1. Agency ID Number
                
                wb_submission.Worksheets[0].Cells["A7"].Value = agencyId;

                //Section 2. Agency Name
                wb_submission.Worksheets[0].Cells["B7"].Value = agencyName;

                //Section 3. Final Report
                string reportTypeName = ds_meta.Tables[0].Rows[0]["SubmissionTypeName"].ToString();
                if (reportTypeName.Equals("Final"))
                {
                    wb_submission.Worksheets[0].Cells["H7"].Value = "     X   YES      ___ NO";
                }
                else
                {

                    wb_submission.Worksheets[0].Cells["H7"].Value = "    ___ YES       X   NO";

                }

                //Section 4. Basis
                

                //Section 5.GRANT PERIOD
                wb_submission.Worksheets[0].Cells["A13"].Value = "October 01," + (ForCYMonthFiscalYear - 1).ToString();
                wb_submission.Worksheets[0].Cells["C13"].Value = "September 30. " + ForCYMonthFiscalYear;

                //Section 6. PERIOD COVERED BY THIS REPORT
                string fromMMDD = "";
                string toMMDD = "";
                if (onCYMonthFiscalQuarter == "1")
                {
                    fromMMDD = "October 01, " + (ForCYMonthFiscalYear - 1).ToString();
                    toMMDD = "December 31, " + (ForCYMonthFiscalYear - 1).ToString();

                }
                    
                else if (onCYMonthFiscalQuarter == "2")
                {
                    fromMMDD = "January 01, " + ForCYMonthFiscalYear.ToString();
                    toMMDD = "March 31, " + ForCYMonthFiscalYear.ToString();

                }
                    
                else if (onCYMonthFiscalQuarter == "3")
                {
                    fromMMDD = "April 01, " + ForCYMonthFiscalYear.ToString();
                    toMMDD = "June 30, " + ForCYMonthFiscalYear.ToString();
                }
                    
                else if (onCYMonthFiscalQuarter == "4")
                {
                    fromMMDD = "July 01, " + ForCYMonthFiscalYear.ToString();
                    toMMDD = "September 30, " + ForCYMonthFiscalYear.ToString();
                }

                wb_submission.Worksheets[0].Cells["E13"].Value = fromMMDD;
                wb_submission.Worksheets[0].Cells["G13"].Value = toMMDD;

                //Revision
                string strRevision = reportType.ToString() + ", Revision " + revision + " of " + totalRevision;
                wb_submission.Worksheets[0].Cells["E11"].Value = strRevision;
                int index = strRevision.IndexOf("Revision");
                Cell cell = wb_submission.Worksheets[0].Cells["E11"];
                CharacterRun charrun = cell.GetCharacters(index, 8);                             
                charrun.Font.Bold = false;
                index = strRevision.IndexOf(" of");
                charrun = cell.GetCharacters(index, 2);
                charrun.Font.Bold = false;

                //Report Submitted
                if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["SignDate"])))
                {
                    string signDate = DateTime.Parse(Convert.ToString(ds_meta.Tables[0].Rows[0]["SignDate"])).Date.ToString("MM/dd/yyyy"); //CR40989 Raj
                    wb_submission.Worksheets[0].Cells["E32"].Value = wb_submission.Worksheets[0].Cells["E32"].Value + signDate;
                }

                //Stamp Date
                if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["StampDate"])))
                {
                    wb_submission.Worksheets[0].Cells["A34"].Value = DateTime.Parse(ds_meta.Tables[0].Rows[0]["StampDate"].ToString()).Date.ToString("MM/dd/yyyy");
                }

                //LAST UPDATED BY
                wb_submission.Worksheets[0].Cells["E34"].Value = ds_meta.Tables[0].Rows[0]["LastUpdateUserId"].ToString();

                //LAST UPDATED ON
                if (!string.IsNullOrEmpty(Convert.ToString(ds_meta.Tables[0].Rows[0]["UpdateDateTime"])))
                {
                    wb_submission.Worksheets[0].Cells["H34"].Value =  DateTime.Parse(ds_meta.Tables[0].Rows[0]["UpdateDateTime"].ToString()).Date.ToString("MM/dd/yyyy");
                }
            
                //Printed On 
                string printedOn = DateTime.Now.ToString("MM/dd/yyyy hh:mm:ss tt");
                wb_submission.Worksheets[0].Cells["D35"].Value = wb_submission.Worksheets[0].Cells["A43"].Value + printedOn;               
            }
            
        }
    }
}