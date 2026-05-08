using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;

using System.Data.SqlClient;
using Ndb8.Web;
using Ndb8.Business;
using Ndb8.DataAccess;
using System.Data;
using Ndb8.Common;

namespace Ndb8.Help.HelpFile
{
    public partial class ProgramHelp : PageBase
    {
        protected void Page_Load(object sender, EventArgs e)
        {
           // if (IsSignIn) { 
//            string CNSql = @"select '<a href='+'""'+'javascript: putValue('''+ProgramId+''', top.document.forms[0]); '+'"">'+ProgramId+'</a>' as ProgramIDLink, Description as ProgramDescription  from  
//D2I..TProgram 
//Where MainProgramid = 'CN' 
//order by ProgramId";

                string CNSql = @"select case when T2.Display is not null then T2.Display else T1.ProgramId end as ProgramName, Description, ProgramId   
from D2I..TProgram T1 
left Join D2I..TDisplay T2 
on T1.ProgramId= T2.Id and T2.Category='ProgramId' 
where T1.MainProgramId IN ('CN', 'FS') or T1.ProgramId in ('RA-CN-NSLP') 
order by ProgramName ";
                DataSet ds_CN = DataAccess.SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, CNSql.ToString());

            CNProgramGrid.DataSource = ds_CN.Tables[0].DefaultView;
            CNProgramGrid.DataBind();

            string FDSql = @"
select case when T2.Display is not null then T2.Display else T1.ProgramId end as ProgramName, Description, ProgramId 
from D2I..TProgram T1
left Join D2I..TDisplay T2
on T1.ProgramId= T2.Id and T2.Category='ProgramId'
where T1.MainProgramId in ('CSFP', 'FD' ,'FDPIR', 'TEFAP', 'NSIP/NPE') or T1.ProgramId in ('RA-FDPIR','RA-TEFAP')  
order by ProgramName";
            DataSet ds_FD = DataAccess.SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, FDSql.ToString());

            FDProgramGrid.DataSource = ds_FD.Tables[0].DefaultView;
            FDProgramGrid.DataBind();


            string SNAPSql = @"
select case when T2.Display is not null then T2.Display else T1.ProgramId end as ProgramName, Description, ProgramId 
from D2I..TProgram T1 
left Join D2I..TDisplay T2 
on T1.ProgramId= T2.Id and T2.Category='ProgramId' 
where T1.MainProgramId in ('SNAP') or T1.ProgramId in ('RA-SNAP')  
order by ProgramName";
            DataSet ds_SNAP = DataAccess.SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, SNAPSql.ToString());

            SNAPProgramGrid.DataSource = ds_SNAP.Tables[0].DefaultView;
            SNAPProgramGrid.DataBind();

            string WICSql = @"
select case when T2.Display is not null then T2.Display else T1.ProgramId end as ProgramName, Description, ProgramId 
from D2I..TProgram T1 
left Join D2I..TDisplay T2 
on T1.ProgramId= T2.Id and T2.Category='ProgramId' 
where T1.MainProgramId in ('WIC') or T1.ProgramId like 'RA-WIC%'    
order by ProgramName";
            DataSet ds_WIC = DataAccess.SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, WICSql.ToString());

            WICProgramGrid.DataSource = ds_WIC.Tables[0].DefaultView;
            WICProgramGrid.DataBind();

            string SEBTSql = @"
select case when T2.Display is not null then T2.Display else T1.ProgramId end as ProgramName, Description, ProgramId 
from D2I..TProgram T1 
left Join D2I..TDisplay T2 
on T1.ProgramId= T2.Id and T2.Category='ProgramId' 
where T1.MainProgramId in ('S-EBT')     
order by ProgramName";
            DataSet ds_SEBT = DataAccess.SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, SEBTSql.ToString());

            SEBTProgramGrid.DataSource = ds_SEBT.Tables[0].DefaultView;
            SEBTProgramGrid.DataBind();


            //}
        }
    }
}