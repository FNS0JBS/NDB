using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using Ndb8.Common;
using Ndb8.DataAccess;
using System.Data;
using SoftArtisans.OfficeWriter.ExcelWriter;
using System.Data.SqlClient;
using System.Reflection;
using System.Text;

namespace Ndb8.Business
{
    public sealed class ExcelReportFactory
    {
        public ExcelReportFactory(){}

        public static ExcelReport LoadExcelReport(string formId)
        {
            string classImpl = "NDB8.Business.ExcelReport";
            if (formId != null) classImpl += formId;
            Assembly assembly = Assembly.GetExecutingAssembly();
            ExcelReport excelReport = (ExcelReport)assembly.CreateInstance(classImpl, true);
            //If this form doesn't have its own class, use the generic class
            if (excelReport == null)
            {
                return (new ExcelReport());
            }

            return excelReport;
        }

    }

    public class ExcelReport
    {

        protected string TemplateFile;
        protected string FormId;
        protected string FormVersion;
        protected string SubmissionId;
        protected int MaxRows;
        protected string SubmissionDB; //where submission data comes from, if not specifying, use the default in connection string.

        protected Lookup lookup = new Lookup();


        public ExcelReport()
        {

        }

        public void Initialization(string formId, string formVersion, string submissionId, string submissionDB="", int maxRows = 1000)
        {
            FormId = formId;
            FormVersion = formVersion;
            SubmissionId = submissionId;
            MaxRows = maxRows;
            TemplateFile = HttpContext.Current.Request.MapPath(@"ExcelTemplate/form" + formId + "_v" + formVersion + ".xlsx");
            SubmissionDB = submissionDB;
        }

        public ExcelReport(string formId, string formVersion, string submissionId, int maxRows=1000)
        {
            FormId = formId;
            FormVersion = formVersion;
            SubmissionId = submissionId;
            MaxRows = maxRows;
            TemplateFile = HttpContext.Current.Request.MapPath(@"ExcelTemplate/form"+formId+"_v"+formVersion+".xlsx"); 
            
        }

        
        public virtual Workbook GenerateWorkbook()
        {
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            xlt.Open(TemplateFile);

            //Bind Submission Data and Text
            DataSet dsData = GetSubmissionDataAndText();

            //Bind MetaData
            DataSet dsMeta = GetSubmissionMetaData();

            // CR2356 - Add list data
            //Bind ListData
            DataSet dsList = GetSubmissionListData();


            DataBindingProperties bindingProperties = xlt.CreateDataBindingProperties();
            bindingProperties.MaxRows = MaxRows;

            xlt.BindData(dsData, "D", bindingProperties);   //bind SubmissionData and SubmissionDataText
            xlt.BindData(dsMeta, "M", bindingProperties);   //bind meta data

            // CR 2356 - Add list data 
            xlt.BindData(dsList, "L", bindingProperties);   //bind list data


            BindCellData(xlt,bindingProperties);            //bind common properties which is not in meta data queries, ex: PrintedOn
            xlt.RemoveExtraDataMarkers = true;
            xlt.PreserveStrings = true;
            xlt.Process();

            ExcelApplication xlApp = new ExcelApplication();
            Workbook wb = xlApp.Open(xlt);

            //PostProcessing(wb,dsMeta);

            //CR 2627  : Excel Report: S-EBT/FNS-388 (SEBT)
            //CR 2671
            if (FormId == "388SEBT") PostProcessing(wb, dsMeta, dsData);
            else if (FormId == "418" && FormVersion == "202503") PostProcessing(wb, dsMeta, dsData);
            else PostProcessing(wb, dsMeta);

            return wb;
        }

        protected DataSet GetSubmissionDataAndText()
        {
            string sqlSubmissionData = SubmissionSql.SqlSubmissionDataTranspose;
            
            sqlSubmissionData = sqlSubmissionData.Replace("$SUBMISSIONID$", SubmissionId.ToString());
            if (Int64.Parse(SubmissionId) > 1000000000)
                sqlSubmissionData = sqlSubmissionData.Replace("$TSUBMISSIONData$", GetSubmissionDBPrefix() + "TSUBMISSIONData" + FormId);
            else
                sqlSubmissionData = sqlSubmissionData.Replace("$TSUBMISSIONData$", GetSubmissionDBPrefix() + "TSUBMISSIONEstimateData");
            sqlSubmissionData = sqlSubmissionData.Replace("$TSUBMISSIONDataText$", GetSubmissionDBPrefix() + "TSUBMISSIONDataText" + FormId);

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionData);
            
            return ds;

        }

        
        protected virtual DataSet GetSubmissionMetaData()
        {
            string sql = SubmissionSql.SqlSubmission_ForExcelReport;

            sql = sql.Replace("$TSUBMISSION$", (Int64.Parse(SubmissionId) > 1000000000) ? "[TSubmission" + FormId + "]" : "TSubmissionEstimate");
            //sql = sql.Replace("$TSUBMISSION$", GetSubmissionDBPrefix() + "TSUBMISSION" + FormId);

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, new SqlParameter[] { new SqlParameter("SubmissionId", SubmissionId)});

            return ds;

        }

        // CR 2356 - Add list data 
        protected virtual DataSet GetSubmissionListData()
        {
            string sql = SubmissionSql.SqlSubmission_ForListData;
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, new SqlParameter[] {
                new SqlParameter("submissionId", SubmissionId),
                new SqlParameter("formId", FormId)
            });
            return ds;
        }

        public static bool UseTemplate(string formId, string formVersion)
        {

            string sql = "Select Isnull(UseTemplate,0) from TFormVersion where formId = '" + formId + "' and version = '" + formVersion + "'";
            bool useTemplate = (bool)SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql);

            return (useTemplate);

           
        }

        protected virtual void PostProcessing(Workbook wb_submission, DataSet ds_meta)
        {
            
        }

        //Release#8.16 CR#2627: Excel Report: S-EBT/FNS-388 (SEBT)
        protected virtual void PostProcessing(Workbook wb_submission, DataSet ds_meta, DataSet ds_data)
        {

        }


        //Bind Cell Data for common properties which are not in metadata queries.
        //Child classes can override this method if needed.
        protected virtual void BindCellData(SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt, DataBindingProperties properties)
        {
            //if the properties do not exist in the Excel template, the binding just do nothing.
            xlt.BindCellData(GetPrintedOn(), "PrintedOn", properties);   

        }

        //specifying where submission data comes from. In NDB, we have D2I and D3.
        protected virtual string GetSubmissionDBPrefix()
        {
            return (SubmissionDB.Length > 0 ? (SubmissionDB + "..") : "");
        }

        /*
         *Utility functions
         */

        public int GetTotalRevision(string formId, string programId, string agencyId, string forCYMonth, string onCYMonth, string SubmissionTypeId)
        {
            int totalRevision = 0;

            string sql = @"
                        SELECT ISNULL(MAX(Revision), 0) FROM $TSUBMISSION$
                        WHERE ForCYMonth = @forCYMonth AND OnCYMonth = @onCYMonth AND AgencyId = @agencyId AND ProgramId = @programId AND FormId = @formId AND SubmissionTypeId = @submissionTypeId
                         ";
            SqlParameter[] parms = new SqlParameter[] {
                                                          new SqlParameter("@programId", SqlDbType.VarChar, 12),
                                                          new SqlParameter("@formId", SqlDbType.VarChar, 10),
                                                          new SqlParameter("@agencyId", SqlDbType.VarChar, 10),
                                                          new SqlParameter("@forCYMonth", SqlDbType.Int),
                                                          new SqlParameter("@onCYMonth", SqlDbType.Int),
                                                          new SqlParameter("@submissionTypeId", SqlDbType.VarChar, 10),
                                                         };
            parms[0].Value = programId;
            parms[1].Value = formId;
            parms[2].Value = agencyId;
            parms[3].Value = forCYMonth;
            parms[4].Value = onCYMonth;
            parms[5].Value = SubmissionTypeId;

            sql = sql.Replace("$TSUBMISSION$", GetSubmissionDBPrefix() + "TSubmission" + formId);

            totalRevision = (int)SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
            return totalRevision;
        }


        //Rel 8.1 - CR 51203:Add new Form version of SF-425 (10-19) 
        //The SF-425 cover page for all the five 778 forms(mentioned below) shall be updated to show the old OMB number for submissions prior to FY2020 and new SF-425 cover page for submissions from FY2020. 
       
        public void ConfigureExcelTemplate(string submissionId, string formId)
        {
            Object formVersion;
            string sql = @"
                        SELECT ETC.version FROM TFormVersionExtra ETC
                        INNER JOIN $TSUBMISSION$ S ON S.FormId = ETC.FormId 
                        and S.OnCYMonth>=ETC.StartMonth and S.OnCYMonth<=ETC.EndMonth
                        WHERE S.SubmissionId = @submissionId 
                         ";
            SqlParameter[] param = new SqlParameter[] { new SqlParameter("@submissionId", SqlDbType.VarChar, 14) };
            param[0].Value = submissionId;
            sql = sql.Replace("$TSUBMISSION$", "TSubmission" + formId);
           formVersion =SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql, param);
            if (formVersion == null) return;
            else TemplateFile = HttpContext.Current.Request.MapPath(@"ExcelTemplate/form" + formId + "_v" + formVersion.ToString() + ".xlsx");
        }

        public DataSet GetCertifierInfo(string submissionId)
        {
            StringBuilder sqlSubmissionCertifier = new StringBuilder(@"select * from FPRS..TUser WHERE UserId in (select top 1 userID from FPRS..TSubmissionStatus WHERE SubmissionId = $submissionId$ AND StatusId ='C')");
            sqlSubmissionCertifier.Replace("$submissionId$", submissionId);
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionCertifier.ToString());
            return ds;
        }

        public virtual string GetPrintedOn()
        {
            return("Printed on " + DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy hh:mm:ss tt"));
                
        }


    }

    
            
}