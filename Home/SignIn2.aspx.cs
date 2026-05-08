/*
 * Home.SignIn
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Home/SignIn2.aspx.cs 1     6/03/13 2:05p Jshi $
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

using Ndb8.DataAccess;
using Ndb8.Business;
using Ndb8.Common;

namespace Ndb8.Web.Home 
{
	/// <summary>
	/// Summary description for SignIn.
	/// </summary>
	public partial class SignIn2 : PageBase 
	{
		protected Ndb8.Web.TabMenu TabMenu;
		new protected Ndb8.Web.Header Header;
		protected System.Web.UI.WebControls.Label lblPasswordInstructions;

		AdminUserLookup AdminLookup = new AdminUserLookup();

		protected void Page_Load(object sender, System.EventArgs e)
		{
			
			if(!(Session["LogOn"]==null))
			{
				string msg;
				//NoPass.Text = "User don't need password for Login now";
				msg = AdminLookup.GetScreenMessage("SignIn", 1);
				//CER 1402
				Session ["passwordgood"] = "false";
				Session["TabIdgood"] = -1;
				Session["trials"]=0;
				//Session["reset"] =false;
			
				if (msg != "")
					lblMessage1.Text = msg;
				else
					TableMessage.Visible = false;

				if (!IsPostBack)
				{
					if (Request.QueryString["Mode"] == null)
					{
						/*
						 * Load and display this page in standard sign-in mode
						 */
						NdbUser = null;
						lblMessage.Text = "";
					}
					else if (Request.QueryString["Mode"] == "ChangePassword")
					{
						/*
						 * The Mode query string is set to ChangePassword when:
						 *    . User's password has expired, and
						 *    . User attempts to access a NDB8 web page directly via
						 *      the browser's Address bar without first changing
						 *      his/her password when the password has expired, then
						 *    . PageBase's IsSignIn() function detects the expired
						 *      password condition and re-directs to this page to
						 *      force the user to change password.
						 */
						ChangePasswordScreenMode();
					}
				
				}
				else // IsPostBack
				{
					if (!IsDatabaseAvailable())
					{
						lblMessage.Text = "*** NDB is temporarily unavailable.&nbsp;&nbsp;Please try again later. ***";
						lblMessage.ForeColor = Color.Red;
					}
					else
					{

						
						if (ButtonSignIn.Text == "Sign In")
						{
							NdbUser = new User();
							//int result = NdbUser.SignIn(UserId.Text, Password.Text.Trim()); //CER1402
							int result = NdbUser.SignIn(UserId.Text); 
							if (result == Ndb8.Business.User.SignIn_OK)
							{
								if (NdbUser.PasswordExpired)
								{
									/*
									 * User must change password before being allowed to proceed.
									 * Clear the PermitPage StringDictionary object so that no
									 * other NDB web page can be accessed (by directly typing the
									 * webpage path in the Address bar, for example.)
									 */
									NdbUser.PermitPage.Clear();
									ChangePasswordScreenMode();
									lblMessage.Text = "";
								}
								else

								{
									Session["trials"] = NdbUser.FailedLoginCount;
									//Session["reset"] = NdbUser.AdminPasswordReset;
									
									if (ReturnUrl == null)
										Response.Redirect(UrlBase + "/Home/Home.aspx");
									else
										Response.Redirect(ReturnUrl);
								}
							}
							else if (result == Ndb8.Business.User.SignIn_ChangePasswordAfterReset)
							{
								/*
								 * User must change password before being allowed to proceed.
								 * Clear the PermitPage StringDictionary object so that no
								 * other NDB web page can be accessed (by directly typing the
								 * webpage path in the Address bar, for example.)
								 */
								NdbUser.PermitPage.Clear();							
								ChangePasswordScreenMode();
								lblNewPasswordRequired.Text = "Please enter a new password.";
								lblMessage.Text = "";
							}
							else if ((result == Ndb8.Business.User.SignIn_InvalidUserId) ||
								(result == Ndb8.Business.User.SignIn_InvalidPassword))
							{
								//lblMessage.Text = "*** Sign In Failed!&nbsp;&nbsp;Please check your user ID and password. ***";
								lblMessage.Text = "*** Sign In Failed!&nbsp;&nbsp;Please check your user ID. ***";
								lblMessage.ForeColor = Color.Red;
								NdbUser = null;
							}
								//						else if (result == Ndb8.Business.User.SignIn_3FailedLogins)
							else if (result == Ndb8.Business.User.SignIn_5FailedLogins)	//CER 1466
							{
								//							lblMessage.Text = "*** Your User ID has been disabled due to three (3) failed login attempts.&nbsp;&nbsp;Please contact one of the administrators below for assistance. ***";
								//							lblMessage.Text = "*** Your User ID has been disabled due to five (5) failed login attempts.&nbsp;&nbsp;Please contact one of the administrators below for assistance. ***";	//CER 1466
								//							lblMessage.Text = "***You exceeded the number of attempts to enter a valid ID and/or password. Please contact a NDB administrator listed on the NDB Sign In page.***";
								lblMessage.Text = "***You exceeded the number of attempts to enter a valid ID and/or password. &nbsp;&nbsp; Please contact a NDB administrator listed on the NDB Sign In page.***"; //CER 1466
								lblMessage.ForeColor = Color.Red;
								NdbUser = null;
							}
								//						else if (result == Ndb8.Business.User.SignIn_90DaysInactive)	//CER 1425 from 60 to 90
							else if (result == Ndb8.Business.User.SignIn_60DaysInactive)	//CER 1466 from 90 to 60
							{
								//							lblMessage.Text = "*** Your User ID has been disabled due to inactivity.&nbsp;&nbsp;Please contact one of the administrators below for assistance. ***";
								lblMessage.Text = "*** Your User ID has been disabled due to an inactive account exceeding 60 days.&nbsp;&nbsp;Please contact one of the administrators below for assistance. ***";	//CER 1466
								lblMessage.ForeColor = Color.Red;
								NdbUser = null;
							}
							else if (result == Ndb8.Business.User.SignIn_InactiveUser)
							{
								lblMessage.Text = "*** Your User ID has been deactivated.&nbsp;&nbsp;Please contact one of the administrators below for assistance. ***";
								lblMessage.ForeColor = Color.Red;
								NdbUser = null;
							}
						}
						else if (ButtonSignIn.Text == "Change Password")
						{
							string encryptedPassword = NdbUser.Encrypt(NewPassword.Text, Ndb8.Business.User.key, Ndb8.Business.User.iv);
							if (!AdminLookup.IsPasswordMinimumAge(NdbUser.UserId))
							{
								/*
								 * Prevent the user from illegally changing password by re-accessing this
								 * page via the browser's Back button.
								 */
								//							lblMessage.Text = "Your password was last changed on " + NdbUser.PasswordStartDate.ToString("MM/dd/yyyy") +
								//								              ".&nbsp;&nbsp;A minimum of 7 days must elapse before the password can be changed again.";
								lblMessage.Text = "Your password was last changed on " + NdbUser.PasswordStartDate.ToString("MM/dd/yyyy") +
									".&nbsp;&nbsp;A minimum of 1 day must elapse before the password can be changed again.";	//CER 1425
								lblMessage.ForeColor = Color.Red;
								lblNewPassword.ForeColor = Color.DarkGray;
								NewPassword.Enabled = false;
								lblPasswordFootnote1.ForeColor = Color.DarkGray;
								//lblConfirmPassword.ForeColor = Color.DarkGray;
								//ConfirmPassword.Enabled = false;
								ButtonSignIn.Text = "Continue";
								ButtonSignIn.Attributes.Remove("onClick");
								lblPasswordFootnote2.ForeColor = Color.DarkGray;
							}
							else if (NdbUser.Password == NewPassword.Text.Trim())
							{
								lblMessage.Text = "The new password you entered is identical to your current password.&nbsp;&nbsp;Please enter a different password.";
								lblMessage.ForeColor = Color.Red;
								TabMenu.FocusField = "frmSignIn.NewPassword";
							}
							else if (AdminLookup.IsPasswordDuplicate(UserId.Text.Trim(), encryptedPassword))
							{
								lblMessage.Text = "The new password you entered has recently been used.&nbsp;&nbsp;Please enter a different password.";
								lblMessage.ForeColor = Color.Red;
								TabMenu.FocusField = "frmSignIn.NewPassword";
							}
							else
							{
								Change_Password();
							}
						}
						else if (ButtonSignIn.Text == "Continue")
						{
							if (ReturnUrl == null)
								Response.Redirect(UrlBase + "/Home/Home.aspx");
							else
								Response.Redirect(ReturnUrl);
						}
					}
				}
			}
			else
				Response.Redirect("SignIn.aspx");
			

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

		private bool IsDatabaseAvailable()
		{
			SqlConnection con = new SqlConnection(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"]);
			try
			{
				con.Open();
			}
			catch (Exception )
			{
				return false;
			}
			
			/*
			 * If the TNdbUser, TNdbUser_UserGroup, or TCer table is empty, then
			 * database is still performing some NDB-related maintenance task and 
			 * is therefore not ready.
			 */
			string[] TableNames = new string[3] {"TNdbUser", "TNdbUser_UserGroup", "TCer"};
			for (int i = 0; i < 3; i++)
			{
				string sql = "SELECT COUNT(*) FROM " + TableNames[i];
				SqlDataReader dr = SqlAccess.ExecuteReader(con, CommandType.Text, sql);
				dr.Read();
				if (dr.GetInt32(0) == 0)
				{
					return false;
				}			
				dr.Close();
			}

			con.Close();

			return true;
		}

		private void ChangePasswordScreenMode()
		{
			TabMenu.FocusField = "frmSignIn.NewPassword";
			Header.Title = "Change Password";
			for (int i=0; i<=3; i++)
				TableSignIn.Rows[i].Cells[0].Width = "120";
			//----------------------------------------------------------
			lblUserId.Text = "User Id";	//remove Access Key underscore in field label
			lblUserId.ForeColor = Color.DarkGray;
			UserId.Text = NdbUser.UserId;
			UserId.Enabled = false;
			//----------------------------------------------------------
			//lblPassword.Visible = false; //CER1402
			//Password.Visible = false;
			//----------------------------------------------------------
			lblNewPasswordRequired.Visible = true;
			lblNewPassword.Visible = true;
			NewPassword.Visible = true;
			lblPasswordFootnote1.Visible = true;
			//----------------------------------------------------------
			//lblConfirmPassword.Visible = true;
			//ConfirmPassword.Visible = true;
			//----------------------------------------------------------
			ButtonSignIn.Text = "Change Password";
			ButtonSignIn.Width = 120;
			ButtonSignIn.Attributes.Add("onClick", "return ValidateChangePassword()");
			//----------------------------------------------------------
			lblPasswordFootnote2.Visible = true;
		}

		private bool Change_Password()
		{
			string sql = "";
			int rowsAffected;

			string encryptedPassword = NdbUser.Encrypt(NewPassword.Text, Ndb8.Business.User.key, Ndb8.Business.User.iv);

			if (lblNewPasswordRequired.Text.IndexOf("expired") > 0)
			{
				/*
				 * If lblNewPasswordRequired reads "Your password has expired...", then
				 * the Change Password screen mode is shown because the current password is over
				 * 90 days old and should be stored in TNdbPasswordHistory.
				 * If lblNewPasswordRequired reads "Please enter a new password.", then
				 * the user is being forced to enter a new password to overwrite the password
				 * reset by administrator.  In this case, the password currently in TNdbUser table,
				 * which is created and reset by administrator, should not be stored in TNdbPasswordHistory.
				 * The user's old password has already been written to TNdbPasswordHistory when admin
				 * reset the password.
				 */
				//days from 90 changes to 60 by CER 1466
				SqlDataReader drPwdHistory = AdminLookup.GetPasswordHistorySummary(UserId.Text.Trim());
				drPwdHistory.Read();
//				if (drPwdHistory.GetInt32(0) < 5)	//If fewer than 5 previous passwords are stored
				if (drPwdHistory.GetInt32(0) < 23)	//CER 1466. If fewer than 24 previous passwords are stored
				{
					sql  = "INSERT INTO $DB$..TNdbPasswordHistory ";
					sql += "(UserId, Password, PasswordStartDate, UpdateDateTime) VALUES (";
					sql += "'" + NdbUser.UserId + "', ";
					sql += "'" + NdbUser.EncryptedPassword + "', ";
					sql += "'" + NdbUser.PasswordStartDate.ToString() + "', d2i.dbo.FGetEasternTime());";
				}
				else
				{
					sql  = "UPDATE $DB$..TNdbPasswordHistory ";
					sql += "SET Password = '" + NdbUser.EncryptedPassword + "', ";
					sql +=     "PasswordStartDate = '" + NdbUser.PasswordStartDate + "', ";
					sql +=     "UpdateDateTime = d2i.dbo.FGetEasternTime() ";
					sql += "WHERE UserId = '" + NdbUser.UserId + "' AND ";
					sql +=       "PasswordStartDate = '" + drPwdHistory.GetDateTime(1).ToString() + "';";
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
				lblMessage.Text = "Change Password failed - Error Number " + ex.Number + " (" + ex.Message + ")";
				lblMessage.ForeColor = Color.Red;
				return false;
			}
			finally
			{
				con.Close();
			}

			/*
			 * Reset password-related properties in the NdbUser object after password
			 * has been successfully updated.
			 */
			NdbUser.EncryptedPassword = encryptedPassword;
			NdbUser.PasswordAgeInDays  = 0;
			NdbUser.PasswordExpired = false;

			/*
			 * After user successfuly changes password, re-load the PermitPage StringDictionary
			 * object which contains the list of NDB web pages that the user is authorized to
			 * access.  PermitPage has previously been cleared so that the user is forced to
			 * change the password without being given access to any NDB web pages.
			 */
			NdbUser.SetPermitPage();
			Header.Title = "Change Password";
			lblNewPasswordRequired.ForeColor = Color.DarkGray;
//			lblMessage.Text = "Password changed successfully.  Please note that the password will expire in 60 days.";
//			lblMessage.Text = "Password changed successfully.  Please note that the password will expire in 90 days.";	//CER 1425
			lblMessage.Text = "Password changed successfully.  Please note that the password will expire in 60 days.";	//CER 1466
			lblMessage.ForeColor = Color.DarkGreen;
			lblNewPassword.ForeColor = Color.DarkGray;
			NewPassword.Enabled = false;
			lblPasswordFootnote1.ForeColor = Color.DarkGray;
			//lblConfirmPassword.ForeColor = Color.DarkGray;
			//ConfirmPassword.Enabled = false;
			ButtonSignIn.Text = "Continue";
			ButtonSignIn.Attributes.Remove("onClick");
			lblPasswordFootnote2.ForeColor = Color.DarkGray;
			return true;
		}


		private void TextBox1_TextChanged(object sender, System.EventArgs e)
		{
			
		}



	}
}
