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

using System.Data.SqlClient;
using Ndb8.Web;
using Ndb8.Business;
using Ndb8.DataAccess;

namespace Ndb8.Web.Admin {
	/// <summary>
	/// Summary description for ResetPassword.
	/// </summary>
	public partial class ResetPassword : PageBase {
		new protected Ndb8.Web.Header Header;

		AdminUserLookup AdminLookup = new AdminUserLookup();

		private string UserId;

		private const byte TEXTTYPE_INSTRUCTION = 0;
		private const byte TEXTTYPE_SUCCESS = 1;
		private const byte TEXTTYPE_ERROR = 2;

		protected void Page_Load(object sender, System.EventArgs e) 
		{

			this.ButtonResetPassword.Attributes.Add("onClick", "return ValidateSave();");

			if (IsSignIn)
			{
				UserId = Request.QueryString["Id"];

				if (!IsPostBack)
				{
					if (Session["AdminListUserSearchCriteria"] != null)
					{
						ViewState["AdminListUserSearchCriteria"] = Session["AdminListUserSearchCriteria"];
						Session.Remove("AdminListUserSearchCriteria");
					}

					/*
					 * Initialize User Id, Name textboxes
					 */
					SqlDataReader dr = AdminLookup.GetUserByUserId(UserId);
					if (dr.HasRows)
					{
						if (dr.Read())
						{
							lblUserId.Text = UserId;
							if (!dr.IsDBNull(1)) lblName.Text = dr.GetString(1);
						}
					}
				}
			}
		}

		#region Web Form Designer generated code
		override protected void OnInit(EventArgs e) {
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
		private void InitializeComponent() {    

		}
		#endregion

		protected void ButtonResetPassword_Click(object sender, System.EventArgs e)
		{
			string sql = ""; 
			int rowsAffected;

			string encryptedPassword = NdbUser.Encrypt(txtPassword.Text.Trim(), Ndb8.Business.User.key, Ndb8.Business.User.iv);

			/*
			 * If the user's TNdbUser.Password value already exists in TNdbPasswordHistory,
			 * then TNdbUser.Password is a temporary password previously reset by an admin.
			 * This scenario occurs when user fails another 3 login attempts after the
			 * password has been reset and admin. has to repeatedly reset the password (and
			 * using the same temporary password).  In such case do NOT save the user's
			 * TNdbUser.Password to the TNdbPasswordHistory table.
			 */
			SqlDataReader drCurrentPwd = AdminLookup.GetUserByUserId(lblUserId.Text);
            
                
            drCurrentPwd.Read();

            //Bug 71310

            //if (!(drCurrentPwd.IsDBNull(2)))
            //{
                if ((!(drCurrentPwd.IsDBNull(2))) && (!AdminLookup.IsPasswordDuplicate(lblUserId.Text, drCurrentPwd.GetString(2))) && !(encryptedPassword == NdbUser.EncryptedPassword))
                {
                    SqlDataReader drPwdHistory = AdminLookup.GetPasswordHistorySummaryM(UserId.Trim());
                    drPwdHistory.Read();
                    //				if (drPwdHistory.GetInt32(0) < 5)	//If fewer than 5 previous passwords are stored
                    if (drPwdHistory.GetInt32(0) < 23)  //CER 1466, If fewer than 24 previous passwords are stored
                    {
                        /*
                         * If fewer than 5 previous passwords are stored,
                         * copy the existing password into the TNdbPasswordHistory table.
                         */

                        /*
                         * If fewer than 24 previous passwords are stored,
                         * copy the existing password into the TNdbPasswordHistory table.
                         */
                        sql = "INSERT INTO $DB$..TNdbPasswordHistory ";
                        sql += "SELECT UserId, Password, PasswordStartDate, d2i.dbo.FGetEasternTime() ";
                        sql += "FROM $DB$..TNdbUser ";
                        sql += "WHERE UserId = '" + lblUserId.Text + "';";
                    }
                    else
                    {
                        sql = "UPDATE $DB$..TNdbPasswordHistory ";
                        sql += "SET Password = '" + drCurrentPwd.GetString(2) + "', ";
                        sql += "PasswordStartDate = '" + drCurrentPwd.GetDateTime(5).ToString() + "', ";
                        sql += "UpdateDateTime = d2i.dbo.FGetEasternTime() ";
                        sql += "WHERE UserId = '" + lblUserId.Text + "' AND ";
                        sql += "DateDiff(DY, UpdateDateTime, '" + drPwdHistory.GetDateTime(1).ToString() + "') = 0 And ";
                        sql += "DateDiff(S, UpdateDateTime, '" + drPwdHistory.GetDateTime(1).ToString() + "') = 0 And ";
                        sql += "Convert(varchar(50), UpdateDateTime, 113) Like '%" + drPwdHistory.GetString(2) + "';";
                    }
                }
            //}
			if ((!AdminLookup.IsPasswordDuplicate(lblUserId.Text, encryptedPassword)) && !(encryptedPassword == NdbUser.EncryptedPassword))
			{
				sql += "UPDATE $DB$..TNdbUser ";
				sql += "SET Password='" + encryptedPassword + "', ";
				sql +=     "AdminPasswordReset=1, ";
				sql +=     "FailedLoginCount=0, ";
				sql +=     "PasswordStartDate=d2i.dbo.FGetEasternTime(), ";
				sql +=     "UpdateDateTime=d2i.dbo.FGetEasternTime() ";
				sql += "WHERE UPPER(UserId)='" + lblUserId.Text.ToUpper() + "';";
				//
				sql += "INSERT INTO $DB$..TNdbPasswordAdminHistory ";
				sql += "VALUES " ;
				sql += "('" + lblUserId.Text.ToUpper() + "',";
				sql += "'" + NdbUser.UserId.ToUpper() + "',";
				sql += "2, d2i.dbo.FGetEasternTime())";

				sql = sql.Replace("$DB$", SqlAccess.SqlDB_UserData);
			}
			else
			{
				MessageText_Set(TEXTTYPE_ERROR, "The new password you entered has recently been used. Please enter a different password.");
				lblMessage.ForeColor = Color.Red;
				return;
			}

			SqlConnection con = new SqlConnection(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"]);
			con.Open();
			SqlTransaction trans = con.BeginTransaction("UpdatePassword");
			SqlCommand cmd = new SqlCommand(sql, con);
			cmd.CommandType = CommandType.Text;
			cmd.Transaction = trans;
			try
			{
				rowsAffected = cmd.ExecuteNonQuery();
				trans.Commit();

				NdbUser.EncryptedPassword = encryptedPassword;
				NdbUser.Password = txtPassword.Text;

				MessageText_Set(TEXTTYPE_SUCCESS, "Password has been reset successfully.");
			}
			catch (SqlException ex)
			{
				trans.Rollback();
				MessageText_Set(TEXTTYPE_ERROR, "Reset Password command failed - Error Number " + ex.Number + " (" + ex.Message + ")");
			}
			finally
			{
				con.Close();
			}

//			if (txtPassword.Text.Trim().Length > 0)
//			{
//				EncryptedPassword = NdbUser.Encrypt(txtPassword.Text.Trim(), Ndb8.Business.User.key, Ndb8.Business.User.iv);
//
//				sql  = "UPDATE " + SqlAccess.SqlDB_UserData + "..TNdbUser SET Password = '" + EncryptedPassword + "' ";
//				sql += "WHERE UserId = '" + lblUserId.Text + "'";
//
//				SqlConnection con = new SqlConnection(System.Configuration.ConfigurationSettings.AppSettings["Ndb8.DataAccess.ConnectionString"]);
//				con.Open();
//				SqlCommand cmd = new SqlCommand(sql, con);
//				cmd.CommandType = CommandType.Text;
//				try
//				{
//					RowsAffected = cmd.ExecuteNonQuery();
//					/*
//					 * If the Reset Password command is being used for the login user himself/herself,
//					 * then update password information contained in the NdbUser object.  Doing so
//					 * will allow the user to sign in to the Admin. module using the updated password.
//					 */
//					if (NdbUser.UserId == lblUserId.Text)
//					{
//						NdbUser.EncryptedPassword = EncryptedPassword;
//					}
//					MessageText_Set(TEXTTYPE_SUCCESS, "Password has been reset successfully.");
//				}
//				catch (SqlException ex)
//				{
//					MessageText_Set(TEXTTYPE_ERROR, 
//						"Reset Password command failed - Error Number " + ex.Number + " (" + ex.Message + ")");
//				}
//				finally
//				{
//					con.Close();
//				}
//			}
		}

		protected void ButtonCancel_Click(object sender, System.EventArgs e)
		{
			Response.Redirect("ListUser.aspx?" + ViewState["AdminListUserSearchCriteria"]);
		}

		private void MessageText_Set(byte TextType, string Text)
		{
			switch (TextType)
			{
				case TEXTTYPE_INSTRUCTION:
					lblMessage.Text = Text;
					lblMessage.ForeColor = Color.DarkBlue;
					//hiddenMessage.Value = Text;
					break;

				case TEXTTYPE_SUCCESS:
					lblMessage.Text = Text;
					lblMessage.ForeColor = Color.DarkGreen;
					//hiddenMessage.Value = Text;
					break;

				case TEXTTYPE_ERROR:
					lblMessage.Text = Text;
					lblMessage.CssClass = "ndbError";
					//hiddenMessage.Value = Text;
					break;
			}
		}

		private static string DBConvert_Text(string Text)
		{
			if (Text.Trim().Length > 0)
				return "'" + Text.Trim() + "'";
			else
				return "NULL";
		}
	}
}
