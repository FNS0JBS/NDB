using System;
using Ndb8.DataAccess;
using Ndb8.Common;
using System.Data;
using System.Text;

namespace Ndb8.Web.Ndb
{
    public partial class CannedReport425List : NdbPageBase
    {
        protected void Page_Load(object sender, EventArgs e)
        {
            if (IsSignIn)
            {
                reportListHtml.Text = getReportHtml();
            }
        }


        protected string getReportHtml()
        {
            DataSet ds = getReportList();
            if (ds == null || ds.Tables[0].Rows.Count == 0) { return "no records"; }
            StringBuilder sb = new StringBuilder();
            sb.Append("<table id='tbReportList'><thead><th width='25%'>Program</th><th>Description</th></thead>");
            sb.Append("<tbody>");
            for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
            {
                DataRow dr = ds.Tables[0].Rows[i];
                string programUrl = String.Format("<a href='GetOutputReport.aspx?r={0}'>{1}</a>", dr["ReportId"].ToString(), dr["ProgramId"].ToString());
                string openUrl = String.Format("window.open('GetOutputReport.aspx?r={0}','_self')", dr["ReportId"].ToString());
                sb.AppendFormat("<tr class='{0}' onclick={3}><td>{1}</td><td>{2}</td></tr>", dr["ProgramCategory"].ToString(),programUrl, dr["Description"].ToString(),openUrl);
            }
            sb.Append("</tbody></table></div>");

            return sb.ToString();

        }

        protected DataSet getReportList()
        {
            string sql = @"Select * from (select isnull(D.Display,P.ProgramId) as ProgramId,P.Description,P.MainProgramId,R.ReportId, R.Description as ReportDesc, 
case when P.MainProgramId = 'CN' then 'CN'
	 when P.MainProgramId = 'SNAP' then 'SNAP'
	 when P.MainProgramId = 'WIC' then 'WIC'
     when P.MainProgramId = 'FS' then 'FS'
	 when P.MainProgramId in ('CSFP', 'FD','FDPIR','TEFAP', 'NSIP/NPE') then 'FD'
end as ProgramCategory
from D2I..TReport R
inner join D2I..TProgram_Form PF on R.ProgramId = PF.ProgramId and PF.FormId = '425' 
inner join D2I..TProgram P on PF.ProgramId = P.ProgramId
left join D2I..TDisplay D on D.Category='ProgramId' and D.Id = P.ProgramId
where R.FormId = '425' and R.ReportClassName = 'Ndb8.Business.NdbSubmissionReport425' 
and P.Description not like 'Recovery Act%' --exclude Recovery Act and keep them in their original menu.
) X order by X.ProgramCategory,X.ProgramId";

            DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, System.Data.CommandType.Text, sql);
            return ds;

        }
    }
}