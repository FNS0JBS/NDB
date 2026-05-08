using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;
using System.Diagnostics;

using System.Data.SqlClient;
using Ndb8.Web;
using Ndb8.Business;
using Ndb8.DataAccess;

using System.Net.Mail;
using System.Configuration;



namespace Ndb8.Web.Admin 
{
    /// <summary>
    /// Summary description for UserGroupEmail.
    /// </summary>
    public partial class UserGroupEmail : PageBase
    {
        new protected Ndb8.Web.Header Header;
        protected Ndb8.Web.TabMenu TabMenu;

        AdminUserLookup AdminLookup = new AdminUserLookup();

        protected void Page_Load(object sender, System.EventArgs e)
        {
            this.ButtonListUser.Attributes.Add("onClick", "return ValidateListUser();");

            if (IsSignIn)
            {
                if (!IsPostBack)
                {
                    DataSet ds = AdminLookup.GetUserGroup();
                    if (ds.Tables[0].Rows.Count > 0)
                    {
                        chklistUserGroup.DataTextField = "Description";
                        chklistUserGroup.DataValueField = "UserGroupId";
                        chklistUserGroup.DataSource = ds.Tables[0].DefaultView;
                        chklistUserGroup.DataBind();
                    }
                }
            }
        }

        #region Web Form Designer generated code
        override protected void OnInit(EventArgs e)
        {
            //
            // CODEGEN: This call is required by the ASP.NET Web Form Designer.
            //
            InitializeComponent();
            base.OnInit(e);
        }

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {

        }
        #endregion

        protected void ButtonListUser_Click(object sender, System.EventArgs e)
        {
            string UserGroupIdList = "";

            /*
			 * Build the list of UserGroupIDs based on the User Group checkboxes
			 * that are checked
			 */
            for (int i = 0; i < chklistUserGroup.Items.Count; i++)
                if (chklistUserGroup.Items[i].Selected)
                    UserGroupIdList += "'" + chklistUserGroup.Items[i].Value + "',";

            if (UserGroupIdList != "")
            {
                taEmailList.InnerText = "";

                /*
				 * Retrieve users in the selected user group(s) and populate the
				 * grid with user data
				 */
                UserGroupIdList = UserGroupIdList.Substring(0, UserGroupIdList.Length - 1);
                string sql;
                sql = "SELECT DISTINCT U.UserLocationGroupId, UGL.Shortname, " +
                                      "UPPER(U.UserId) AS UserId, U.Name, U.Email " +
                      "FROM TNdbUser U INNER JOIN TNdbUser_UserGroup UUG ON U.UserId = UUG.UserId " +
                                      "INNER JOIN TUserLocationGroup UGL ON U.UserLocationGroupId = UGL.UserLocationGroupId " +
                      "WHERE UUG.UserGroupId IN (" + UserGroupIdList + ") " +
                      "AND U.Email IS NOT NULL " +
                      "AND U.Active = 1 " +
                      "AND DATEDIFF(day, ISNULL(U.LoginDateTime, d2i.dbo.FGetEasternTime()), d2i.dbo.FGetEasternTime()) < 60 " +
                      "ORDER BY U.UserLocationGroupId, UserId";
                DataSet ds = SqlAccess.ExecuteDataset(Ndb8.Common.NdbConfiguration.ConnectionString, CommandType.Text, sql);
                if (ds.Tables[0].Rows.Count > 0)
                {
                    gridUserGroup.DataSource = ds.Tables[0].DefaultView;
                    gridUserGroup.DataBind();

                    lblNoUser.Visible = false;
                    gridUserGroup.Visible = true;
                    SendRecipientList.Visible = true;
                }
                else
                {
                    lblNoUser.Visible = true;
                    gridUserGroup.Visible = false;
                    SendRecipientList.Visible = false;
                }
            }
        }

        protected void ButtonClear_Click(object sender, System.EventArgs e)
        {
            for (int i = 0; i < chklistUserGroup.Items.Count; i++)
                chklistUserGroup.Items[i].Selected = false;

            lblNoUser.Visible = false;
            gridUserGroup.Visible = false;
            SendRecipientList.Visible = false;
            taEmailList.InnerText = "";
        }

        protected void SendRecipientList_Click(object sender, System.EventArgs e)
        {
            string EmailList = "";

            for (int i = 0; i < gridUserGroup.Items.Count; i++)
            {
                CheckBox selection = (CheckBox)gridUserGroup.Items[i].FindControl("chkSelect");
                if (!selection.Checked)
                {
                    EmailList += gridUserGroup.Items[i].Cells[5].Text + ";";
                }
            }

            if (EmailList != "")
            {
                EmailList = EmailList.Substring(0, EmailList.Length - 1);
                //taEmailList.InnerText = Server.HtmlEncode(EmailList);
                taEmailList.InnerText = EmailList;
            }

            //CR 2475
            MailAddress from = new MailAddress("SM.FN.NDBAdmin@usda.gov");
            MailAddress to = new MailAddress(NdbUser.Email);
            MailMessage msgMail = new MailMessage(from, to);

            msgMail.Subject = "Recipient List";
            msgMail.Body = EmailList;
            string SmtpServer = ConfigurationManager.AppSettings["Ndb8.CER.SMTPServer"];
            SmtpClient client = new SmtpClient(SmtpServer);
            try
            {
                //SmtpMail.Send(msgMail); 
                client.Send(msgMail);
            }
            catch (Exception ex)
            {
                //InstructionText_Set(TEXTTYPE_ERROR, "CER e-mail notification failed - " + ex.Message);
                string errMsg = "E-mail send failed - " + ex.Message + ".  ";
                while (ex.InnerException != null)
                {
                    errMsg += "InnerException:  " + ex.InnerException.ToString() + "  ";
                    ex = ex.InnerException;
                }
                //InstructionText_Set(TEXTTYPE_ERROR, errMsg);
            }
        }




    }

}
