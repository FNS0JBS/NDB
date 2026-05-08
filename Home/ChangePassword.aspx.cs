/*
 * Home.ChangePassword
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Home/ChangePassword.aspx.cs 1     6/03/13 2:05p Jshi $
 */

using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;

using Ndb8.Web;
using Ndb8.Business;
using Ndb8.DataAccess;


namespace Ndb8.Web.Home 
{
	/// <summary>
	/// Summary description for ChangePassword.
	/// </summary>
	public partial class ChangePassword : PageBase {
		protected System.Web.UI.WebControls.Button ButtonSignIn;

		AdminUserLookup AdminLookup = new AdminUserLookup();

		private const byte TEXTTYPE_INSTRUCTION = 0;
		private const byte TEXTTYPE_SUCCESS = 1;
		private const byte TEXTTYPE_ERROR = 2;

		protected void Page_Load(object sender, System.EventArgs e) 
		{
			this.ButtonChange.Attributes.Add("onClick", "return ValidateChange();");
			
			if (IsSignIn)
			{
				if (!IsPostBack)
				{
					if (!AdminLookup.IsPasswordMinimumAge(NdbUser.UserId))
					{
						lblPassword.Visible = false;
						Password.Visible = false;
						lblNewPassword.Visible = false;
						NewPassword.Visible = false;
						lblPasswordFootnote1.Visible = false;
						lblConfirmPassword.Visible = false;
						ConfirmPassword.Visible = false;
//						lblMinimumPasswordAge.Text = "Your password was last changed on " + NdbUser.PasswordStartDate.ToString("MM/dd/yyyy") +
//							                         ".&nbsp;&nbsp;A minimum of 7 days must elapse before the password can be changed again.";
						lblMinimumPasswordAge.Text = "Your password was last changed on " + NdbUser.PasswordStartDate.ToString("MM/dd/yyyy") +
							".&nbsp;&nbsp;A minimum of 1 day must elapse before the password can be changed again.";	//CER 1425
						lblMinimumPasswordAge.Visible = true;
						ButtonChange.Visible = false;
						lblPasswordFootnote2.Visible = false;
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

		protected void ButtonChange_Click(object sender, System.EventArgs e)
		{
			int result = NdbUser.AdmSignIn(NdbUser.UserId, Password.Text.Trim()); //CER 1402
//			if (result == Ndb8.Business.User.SignIn_3FailedLogins)
			if (result == Ndb8.Business.User.SignIn_5FailedLogins)	//CER 1466
			{
//				lblMessage.Text = "*** Due to three (3) failed login attempts.&nbsp;&nbsp;Please contact one of the administrators on the Home page. ***";
				lblMessage.Text = "*** Due to five (5) failed login attempts.&nbsp;&nbsp;Please contact one of the administrators on the Home page. ***";
				lblMessage.ForeColor = Color.Red;
					
			}
			else if (NdbUser.Password != Password.Text.Trim())
			{
				String strMsg = "Invalid Password.\n\n";
				strMsg += "Please enter your current password in the Password field correctly.";
				InstructionText_Set(TEXTTYPE_ERROR, strMsg);
			}
			else if (Password.Text.Trim() == NewPassword.Text.Trim())
			{
				String strMsg = "The new password you entered is identical to your current password.&nbsp;&nbsp;Please enter a different password.";
				InstructionText_Set(TEXTTYPE_ERROR, strMsg);
			}
			else
			{
				string encryptedPassword = NdbUser.Encrypt(NewPassword.Text, Ndb8.Business.User.key, Ndb8.Business.User.iv);

				if (!AdminLookup.IsPasswordMinimumAge(NdbUser.UserId))
				{
					/*
					 * Prevent the user from illegally changing password by re-accessing this
					 * page via the browser's Back button.
					 */
//					InstructionText_Set(TEXTTYPE_ERROR, "Change Password failed - Your password was last changed on " + NdbUser.PasswordStartDate.ToString("MM/dd/yyyy") +
//						                                ".&nbsp;&nbsp;A minimum of 7 days must elapse before the password can be changed again.");
					InstructionText_Set(TEXTTYPE_ERROR, "Change Password failed - Your password was last changed on " + NdbUser.PasswordStartDate.ToString("MM/dd/yyyy") +
						".&nbsp;&nbsp;A minimum of 1 day must elapse before the password can be changed again.");	//CER 1425
					lblPassword.ForeColor = Color.DarkGray;
					Password.Enabled = false;
					lblNewPassword.ForeColor = Color.DarkGray;
					NewPassword.Enabled = false;
					lblPasswordFootnote1.ForeColor = Color.DarkGray;
					lblConfirmPassword.ForeColor = Color.DarkGray;
					ConfirmPassword.Enabled = false;
					ButtonChange.Enabled = false;
					lblPasswordFootnote2.ForeColor = Color.DarkGray;
				}
				else if (AdminLookup.IsPasswordDuplicate(NdbUser.UserId, encryptedPassword))
				{
					string strMsg = "The new password you entered has recently been used.&nbsp;&nbsp;Please enter a different password.";
					InstructionText_Set(TEXTTYPE_ERROR, strMsg);
				}
				else
				{
					Change_Password();
				}
			}
		}

		protected void ButtonCancel_Click(object sender, System.EventArgs e)
		{
			Server.Transfer("Home.aspx");
		}

//		private bool Validate_Input()
//		{
//			if ((UserName.Text.Trim().Length == 0) ||
//			    (Password.Text.Trim().Length == 0) ||
//				(NewPassword.Text.Trim().Length == 0) ||
//                (ConfirmPassword.Text.Trim().Length == 0))
//			{
//				InstructionText_Set(TEXTTYPE_ERROR, "Please enter information in all fields.");
//				return false;
//			}
//			else if (NewPassword.Text != ConfirmPassword.Text)
//			{
//				InstructionText_Set(TEXTTYPE_ERROR, "Unable to confirm new password.  Please re-type your new password in the Confirm Password field exactly as in New Password.");
//				return false;
//			}
//
//			return true;
//		}

		private bool Change_Password()
		{
			string sql = "";
			int rowsAffected;

			string encryptedPassword = NdbUser.Encrypt(NewPassword.Text, Ndb8.Business.User.key, Ndb8.Business.User.iv);

			SqlDataReader drPwdHistory = AdminLookup.GetPasswordHistorySummary(NdbUser.UserId);
			drPwdHistory.Read();
//			if (drPwdHistory.GetInt32(0) < 5)	//If fewer than 5 previous passwords are stored
			if(!AdminLookup.IsPasswordDuplicate(NdbUser.UserId, NdbUser.EncryptedPassword))	{
			
				if (drPwdHistory.GetInt32(0) < 23)	//CER 1466. If fewer than 24 previous passwords are stored	
				{
					sql += "INSERT INTO $DB$..TNdbPasswordHistory ";
					sql += "(UserId, Password, PasswordStartDate, UpdateDateTime) VALUES (";
					sql += "'" + NdbUser.UserId + "', ";
					sql += "'" + NdbUser.EncryptedPassword + "', ";
					sql += "'" + NdbUser.PasswordStartDate.ToString() + "', d2i.dbo.FGetEasternTime());";
				 }
				else
				{
					sql  = "UPDATE $DB$..TNdbPasswordHistory ";
					sql += "SET Password = '" + NdbUser.EncryptedPassword + "', ";
					sql += "PasswordStartDate = '" + NdbUser.PasswordStartDate + "', ";
					sql += "UpdateDateTime = d2i.dbo.FGetEasternTime() "; 
					sql += "WHERE UserId = '" + NdbUser.UserId + "' AND ";
//					sql +=       "DateDiff(DAY, PasswordStartDate,'"+ drPwdHistory.GetDateTime(1)+"') = 0 ";
//					sql +=       "And DateDiff(n, PasswordStartDate,'"+ drPwdHistory.GetDateTime(1)+"') = 0 ;";
					sql += "Cast(PasswordStartDate As Float) = Cast(Convert(Datetime, '" + drPwdHistory.GetDateTime(1) + "') As Float);";
				}
			}

			sql += "UPDATE $DB$..TNdbUser ";
			sql += "SET Password='" + encryptedPassword + "', ";
			sql +=     "AdminPasswordReset=0, ";
			sql +=     "PasswordStartDate=d2i.dbo.FGetEasternTime(), ";
			sql +=     "UpdateDateTime=d2i.dbo.FGetEasternTime() ";
			sql += "WHERE UPPER(UserId)='" + NdbUser.UserId.ToUpper() + "';";

			sql = sql.Replace("$DB$", SqlAccess.SqlDB_UserData);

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
			}
			catch (SqlException ex)
			{
				trans.Rollback();
				InstructionText_Set(TEXTTYPE_ERROR, "Change Password failed - Error Number " + ex.Number + " (" + ex.Message + ")");
				return false;
			}
			finally
			{
				con.Close();
			}

			SqlDataReader dr = AdminLookup.GetUserByUserId(NdbUser.UserId);
			if (dr.HasRows)
			{
				dr.Read();
				NdbUser.PasswordStartDate = dr.GetDateTime(5);
			}
			dr.Close();

			/*
			 * Reset password-related properties in the NdbUser object after password
			 * has been successfully updated.
			 */
			NdbUser.EncryptedPassword = encryptedPassword;
			NdbUser.PasswordAgeInDays = 0;
			NdbUser.PasswordExpired = false;
			

//			InstructionText_Set(TEXTTYPE_SUCCESS, "Password changed successfully.  Please note that the password will expire in 60 days.");
//			InstructionText_Set(TEXTTYPE_SUCCESS, "Password changed successfully.  Please note that the password will expire in 90 days.");	//CER 1425
			InstructionText_Set(TEXTTYPE_SUCCESS, "Password changed successfully.  Please note that the password will expire in 60 days.");	//CER 1466
			lblPassword.ForeColor = Color.DarkGray;
			Password.Enabled = false;
			lblNewPassword.ForeColor = Color.DarkGray;
			NewPassword.Enabled = false;
			lblPasswordFootnote1.ForeColor = Color.DarkGray;
			lblConfirmPassword.ForeColor = Color.DarkGray;
			ConfirmPassword.Enabled = false;
			ButtonChange.Enabled = false;
			lblPasswordFootnote2.ForeColor = Color.DarkGray;
			ButtonCancel.Text = "Home";	//CER 1425
			return true;

//			string sql; 
//			int RowsAffected;
//
//			string EncryptedPassword = NdbUser.Encrypt(NewPassword.Text, Ndb8.Business.User.key, Ndb8.Business.User.iv);
//
//			/* 
//			 * Build SQL to update existing record in the TNdbUser table
//			 */
//			sql = "UPDATE $DB$..TNdbUser SET Password='" + EncryptedPassword + "', ";
//			sql +=                 "UpdateDateTime=d2i.dbo.FGetEasternTime() ";
//			sql +=                 "WHERE UPPER(UserId)='" + NdbUser.UserId.ToUpper() + "';";
//			sql = sql.Replace("$DB$", SqlAccess.SqlDB_UserData);
//			/*
//			 * Update the Pdb.TNdbUser table
//			 */
//			SqlConnection con = new SqlConnection(System.Configuration.ConfigurationSettings.AppSettings["Ndb8.DataAccess.ConnectionString"]);
//			con.Open();
//			SqlCommand cmd = new SqlCommand(sql, con);
//			cmd.CommandType = CommandType.Text;
//			try
//			{
//				RowsAffected = cmd.ExecuteNonQuery();
//			}
//			catch (SqlException ex)
//			{
//				InstructionText_Set(TEXTTYPE_ERROR, 
//					"Change Password failed - Error Number " + ex.Number + " (" + ex.Message + ")");
//				return false;
//			}
//			finally
//			{
//				con.Close();
//			}
//
//			NdbUser.EncryptedPassword = EncryptedPassword;
//			InstructionText_Set(TEXTTYPE_SUCCESS, "Password changed successfully.");
//			return true;
		}

		private void InstructionText_Set(byte TextType, string Text)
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
	}
}
