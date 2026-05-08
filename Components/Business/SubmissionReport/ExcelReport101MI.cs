using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Data;
using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Common;
using Ndb8.DataAccess;
using System.Data.SqlClient;


namespace Ndb8.Business
{
    public class ExcelReport101MI : ExcelReport
    {
        
        public ExcelReport101MI()
        {

        }
        public ExcelReport101MI(string formId, string formVersion, string submissionId, int maxRows = 1000) :
            base(formId, formVersion, submissionId, maxRows = 1000)
        {

        }

        //override for 101MI from Vinoth's code
        protected override DataSet GetSubmissionMetaData()
        {
            string sql = SubmissionSql.SqlSubmission_ForExcelReport;
            if (FormId == "101MI") sql = sql.Replace("ISNULL(SUB.StampDate,'')", "ISNULL(SUB.StampDate,NULL)");
            sql = sql.Replace("$TSUBMISSION$", GetSubmissionDBPrefix() + "TSUBMISSION" + FormId);
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, new SqlParameter[] { new SqlParameter("SubmissionId", SubmissionId) });
            return ds;
        }

        //override for 101MI from Vinoth's code
        protected override DataSet GetSubmissionListData()
        {
            string sql = string.Empty;
            // CR 35731 Rel 7.5 ; 101MI - Vinoth K 
            if (FormId == "101MI") sql = SubmissionSql.SqlSubmissionDataRowTemplateAgency101;
            else sql = SubmissionSql.SqlSubmission_ForListData;
            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, new SqlParameter[] {
                new SqlParameter("submissionId", SubmissionId),
                new SqlParameter("formId", FormId)
            });
            return ds;
        }
    }
}