using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Data.SqlClient;
using Ndb8.Web;
using Ndb8.Business;
using Ndb8.DataAccess;
using System.Data;
using Ndb8.Common;
namespace Ndb8.Help.HelpFile
{
    public partial class FormHelp : PageBase
    {
        protected void Page_Load(object sender, EventArgs e)
        {
            string FormSql = @"  select FormName, FormId, Description  
  from D2I..TForm 
  where FormName is not null  
  order by FormId ";
            DataSet ds_Form = DataAccess.SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, FormSql.ToString());

            FormGrid.DataSource = ds_Form.Tables[0].DefaultView;
            FormGrid.DataBind();
        }
    }
}