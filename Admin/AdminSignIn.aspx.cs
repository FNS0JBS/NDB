/*
 * Admin.AdminSignIn
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Admin/AdminSignIn.aspx.cs 1     6/03/13 2:01p Jshi $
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
using System.Text;
using System.Net.Mail;
using System.Security.Cryptography;

using Ndb8.Business;
using Ndb8.Web;
using Ndb8.DataAccess;

using System.Text.RegularExpressions;


namespace Ndb8.Web.Admin
{
	/// <summary>
	/// Summary description for AdminSignIn.
	/// </summary>
	public partial class AdminSignIn : PageBase {
		protected Ndb8.Web.TabMenu TabMenu;
		new protected Ndb8.Web.Header Header;
		protected System.Web.UI.HtmlControls.HtmlTable TableSignIn;
		protected System.Web.UI.WebControls.Label lblPasswordFootnote2;

		AdminUserLookup AdminLookup = new AdminUserLookup();

		private const byte TEXTTYPE_INSTRUCTION = 0;
		private const byte TEXTTYPE_SUCCESS = 1;
		private const byte TEXTTYPE_ERROR = 2;

		protected System.Web.UI.WebControls.Button ButtonSignIn;
		protected System.Web.UI.WebControls.Label Label3;
		protected System.Web.UI.WebControls.Label Label2;
		

		protected string onLoadFocus;
		public string FocusField = "";
		
		protected const int MINPASSWORDLENGTHINT = 12;	//CER 1425
//		protected const string WARNINGMESSAGE = "According to new Password Policy, the current password is invalid! See below for details.";
		protected const string WARNINGMESSAGE = "The password entered does not comply with the new FNS Password Policy dated 9/11/2007. See the new password policy criteria below.";
	//"According to new Password Policy, password should contain 12 or more characters in length, alpha, numeric, and special character (e.g., !@#$%^&*?) combination. Please enter a new password!";
		protected const string WARNINGMESSAGE2 = @"* Please enter a password that: <br>
													&nbsp;&nbsp;&nbsp;&nbsp;1) is at least 12 characters in length <br>
													&nbsp;&nbsp;&nbsp;&nbsp;2) does not contain blank space(s)	<br>
													&nbsp;&nbsp;&nbsp;&nbsp;3) includes at least one of the each following three types of characters: <br>
													&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Lowercase letters (a-z) or Uppercase letters (A-Z)	<br>
													&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Numbers (0-9)	<br>
													&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Special characters (e.g., !@#$%^&*?) <br>
												  ";
		protected bool ChangePasswordBool = false;		

		//CER 1482
		private StringBuilder messageBody = new StringBuilder();
		/*
		 * never used so comment it to avoid compiling warning 
		 * commented by SZheng 
		//private string userName = "", emailAddress = "", password = "", userID = "";
		*/
		private const string FROMEMAILADDRESS = "SM.FN.NDBAdmin@usda.gov";
		private string SMTPCLIENT = System.Configuration.ConfigurationManager.AppSettings["Ndb8.CER.SMTPServer"];
		private bool accountActive = true;
		/*
		 * never used so comment it to avoid compiling warning 
		 * commented by SZheng 
		// passwordReset = false; 
		//private int failedLoginCount = 0;
        */
		char [] specialChars = { '~', '!', '@', '#', '$', '%', '^', '&', '*', '?', '[', ']', '{', '}'};
		char [] upperLetters = new char[26], lowerLetters = new char[26];
		int randomStringLen, specialCharNum, digitalCharNum, letterCharNum, upperLetterCharNum, lowerLetterCharNum;
		string tempPassword = "";
        

		protected System.Web.UI.WebControls.Button Button3;

		protected void Page_Load(object sender, System.EventArgs e)
		{
			//this.Button1.Attributes.Add("onClick", "return ValidateSignIn();");
			
			if (IsSignIn)
			{
                //CR 2317
                if (Session["passwordgood"].ToString().Equals("true"))
                {
                    Response.Redirect(Ndb8.Web.PageBase.UrlBase + "/Common/MenuList.aspx?m=211");
                }

				if (!IsPostBack)
				{
					UserId.Text = NdbUser.UserId;
					if (Request.QueryString["Mode"] == null)
					{
						//NdbUser = null;
						//lblMessage.Text = "";
						TabMenu.FocusField = "frmAdminSignIn.Password";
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
			}
		}

		private bool Change_Password()
		{
			string sql = "";
			int rowsAffected;

			string encryptedPassword = NdbUser.Encrypt(NewPassword.Text, Ndb8.Business.User.key, Ndb8.Business.User.iv);

//			if (lblNewPasswordRequired.Text.IndexOf("expired") > 0 || lblNewPasswordRequired.Text.IndexOf("Policy") > 0)
			if (lblNewPasswordRequired.Text.IndexOf("expired") > 0 || ChangePasswordBool)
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
				SqlDataReader drPwdHistory = AdminLookup.GetPasswordHistorySummaryM(UserId.Text.Trim());
				drPwdHistory.Read();
//				if (drPwdHistory.GetInt32(0) < 5)	//If fewer than 5 previous passwords are stored
				if (drPwdHistory.GetInt32(0) < 23)	//CER 1466, If fewer than 24 previous passwords are stored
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
					sql += "PasswordStartDate = '" + NdbUser.PasswordStartDate + "', ";
					sql += "UpdateDateTime = d2i.dbo.FGetEasternTime() ";
					sql += "WHERE UserId = '" + NdbUser.UserId + "' AND ";
					sql += "DateDiff(DY, UpdateDateTime, '" + drPwdHistory.GetDateTime(1).ToString() + "') = 0 And ";
					sql += "DateDiff(S, UpdateDateTime, '" + drPwdHistory.GetDateTime(1).ToString() + "') = 0 And ";
					sql += "Convert(varchar(50), UpdateDateTime, 113) Like '%" + drPwdHistory.GetString(2) + "';";	

//					sql += "DateDiff(DAY, PasswordStartDate,'" + drPwdHistory.GetDateTime(1)+ "') = 0; ";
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

				NdbUser.Password = NewPassword.Text;
				NdbUser.EncryptedPassword = encryptedPassword;
                Session["savepassword"] = NdbUser.Password; 
//				UpdatePasswordHistory(NewPassword.Text);	//CER 1482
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
			NdbUser.PasswordStartDate = System.DateTime.Today.Date;	//CER 1425 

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
			lblConfirmPassword.ForeColor = Color.DarkGray;
			ConfirmPassword.Enabled = false;
			Button1.Text = "Continue";
			Button1.Attributes.Remove("onClick");

			Button2.Text = "Home";	//CER 1425
			
			//lblPasswordFootnote2.ForeColor = Color.DarkGray;
			return true;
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

		protected void Button1_Click(object sender, System.EventArgs e)
		{

            if (Session["savepassword"] != null)
                Password.Text = Session["savepassword"].ToString();

			if (Password.Text.Trim().Length == 0)
			{
				InstructionText_Set(TEXTTYPE_ERROR, "Please enter password.");
			}
			else 
			{
				if (Button1.Text == "Enter")
				{
					int result = NdbUser.AdmSignIn(UserId.Text, Password.Text.Trim());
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
						else if (PasswordValidate(Password.Text) < 0)
						{
							ChangePasswordScreenMode();
							lblMessage.Text = "";
						}
						else
						{
							//CER 1402
							if(Session ["passwordgood"].ToString().Equals("false")&&(Session["TabIdgood"].ToString().Equals("4")))
							{
								Session ["passwordgood"]  = "true";
								Response.Redirect(Ndb8.Web.PageBase.UrlBase + "/Ndb/Note.aspx?db=preload");
							}
							if(Session ["passwordgood"].ToString().Equals("false")&&(Session["TabIdgood"].ToString().Equals("5")))
							{
								Session ["passwordgood"]  = "true";
								Response.Redirect(Ndb8.Web.PageBase.UrlBase + "/Ndb/Note.aspx?db=submission");
							}
							if(Session ["passwordgood"].ToString().Equals("false")&&(Session["TabIdgood"].ToString().Equals("6")))
							{
								Session ["passwordgood"]  = "true";
								Response.Redirect(Ndb8.Web.PageBase.UrlBase + "/Ndb/ReportList.aspx?db=OutputReport&m=141");
							}
							if(Session ["passwordgood"].ToString().Equals("false")&&(Session["TabIdgood"].ToString().Equals("7")))
							{
								Session ["passwordgood"]  = "true";
								Response.Redirect(Ndb8.Web.PageBase.UrlBase + "/Ndb/Note.aspx?db=analysis");
							}
							if(Session ["passwordgood"].ToString().Equals("false")&&(Session["TabIdgood"].ToString().Equals("8")))
							{
								Session ["passwordgood"]  = "true";
								Response.Redirect(Ndb8.Web.PageBase.UrlBase + "/Ndb/Note.aspx?db=greensheets");
							}
							if(Session ["passwordgood"].ToString().Equals("false")&&(Session["TabIdgood"].ToString().Equals("9")))
							{
								Session ["passwordgood"]  = "true";
								Response.Redirect(Ndb8.Web.PageBase.UrlBase + "/Ndb/Note.aspx?db=yearend");
							}
							if(Session ["passwordgood"].ToString().Equals("false")&&(Session["TabIdgood"].ToString().Equals("9")))
							{
								Session ["passwordgood"]  = "true";
								Response.Redirect(Ndb8.Web.PageBase.UrlBase + "/CER/CerList.aspx?show=outstanding");
							}
							else
							{
								Session ["passwordgood"]  = "true";
								int MenuId;
								string AdminDefaultPage = "ManageUser.aspx";

								SqlDataReader dr = AdminLookup.GetAdminDefaultPage();
								if (dr.HasRows)
								{
									while (dr.Read())
									{
										if (!dr.IsDBNull(1)) 
										{
											MenuId = dr.GetInt32(0);
											if (NdbUser.Menu.ContainsKey(MenuId.ToString()))
											{
												//								AdminDefaultPage = dr.GetString(1);
												//								int ForwardSlashIndex = AdminDefaultPage.LastIndexOf(@"/");
												//								if (ForwardSlashIndex > 0) 
												//								{
												//									AdminDefaultPage = AdminDefaultPage.Substring(ForwardSlashIndex+1);
												//								}
												AdminDefaultPage = "../" + dr.GetString(1);
												break;
											}
										}
									}
								}
				
								Response.Redirect(AdminDefaultPage);
							}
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
						//NdbUser.PermitPage.Clear();							
						ChangePasswordScreenMode();
						lblNewPasswordRequired.Text = "Please enter a new password.";
						lblMessage.Text = "";
						PasswordButton.Visible = false;	//CER 1482
					}
					else if ((result == Ndb8.Business.User.SignIn_InvalidUserId) ||
						(result == Ndb8.Business.User.SignIn_InvalidPassword))
					{
						lblMessage.Text = "*** Sign In Failed!&nbsp;&nbsp;Please check your password. ***";
						lblMessage.ForeColor = Color.Red;
					}
//					else if (result == Ndb8.Business.User.SignIn_3FailedLogins)
					else if (result == Ndb8.Business.User.SignIn_5FailedLogins)	//CER 1466
					{
//						lblMessage.Text = "*** Due to three (3) failed login attempts.&nbsp;&nbsp;Please contact one of the administrators on the Home page. ***";
//						lblMessage.Text = "*** Due to five (5) failed login attempts.&nbsp;&nbsp;Please contact one of the administrators on the Home page. ***";	//CER 1466
						lblMessage.Text = "***You exceeded the number of attempts to enter a valid ID and/or password. Please contact a NDB administrator listed on the NDB Sign In page.***"; //CER 1466
						lblMessage.ForeColor = Color.Red;
					}
				}
				else if (Button1.Text == "Change Password")
				{
					string encryptedPassword = NdbUser.Encrypt(NewPassword.Text, Ndb8.Business.User.key, Ndb8.Business.User.iv);
					if (!AdminLookup.IsPasswordMinimumAge(NdbUser.UserId))
					{
						/*
							 * Prevent the user from illegally changing password by re-accessing this
							 * page via the browser's Back button.
							 */
//						lblMessage.Text = "Your password was last changed on " + NdbUser.PasswordStartDate.ToString("MM/dd/yyyy") +
//							".&nbsp;&nbsp;A minimum of 7 days must elapse before the password can be changed again.";
						lblMessage.Text = "Your password was last changed on " + NdbUser.PasswordStartDate.ToString("MM/dd/yyyy") +
							".&nbsp;&nbsp;A minimum of 1 day must elapse before the password can be changed again.";	//CER 1425
						lblMessage.ForeColor = Color.Red;
						lblNewPassword.ForeColor = Color.DarkGray;
						NewPassword.Enabled = false;
						lblPasswordFootnote1.ForeColor = Color.DarkGray;
						lblConfirmPassword.ForeColor = Color.DarkGray;
						ConfirmPassword.Enabled = false;
						Button1.Text = "Continue";
						Button1.Attributes.Remove("onClick");

						Button2.Text = "Home";	//CER 1425

//						lblPasswordFootnote2.ForeColor = Color.DarkGray;
					}
					else if (NdbUser.Password == NewPassword.Text.Trim())
					{
						lblMessage.Text = "The new password you entered is identical to your current password.&nbsp;&nbsp;Please enter a different password.";
						lblMessage.ForeColor = Color.Red;
						TabMenu.FocusField = "frmAdminSignIn.NewPassword";
					}
					else if (AdminLookup.IsPasswordDuplicate(UserId.Text.Trim(), encryptedPassword))
					{
						lblMessage.Text = "The new password you entered has recently been used.&nbsp;&nbsp;Please enter a different password.";
						lblMessage.ForeColor = Color.Red;
						TabMenu.FocusField = "frmAdminSignIn.NewPassword";
					}
					else
					{
						if (!AdminLookup.IsPasswordDuplicate(NdbUser.UserId, NdbUser.EncryptedPassword))
							ChangePasswordBool = true;
						Change_Password();
					}
				}
				else if (Button1.Text == "Continue")
				{
					//CER 1402
					if(Session ["passwordgood"].ToString().Equals("false")&&(Session["TabIdgood"].ToString().Equals("4")))
					{
						Session ["passwordgood"]  = "true";
						Response.Redirect(Ndb8.Web.PageBase.UrlBase + "/Ndb/Note.aspx?db=preload");
					}
					if(Session ["passwordgood"].ToString().Equals("false")&&(Session["TabIdgood"].ToString().Equals("5")))
					{
						Session ["passwordgood"]  = "true";
						Response.Redirect(Ndb8.Web.PageBase.UrlBase + "/Ndb/Note.aspx?db=submission");
					}
					if(Session ["passwordgood"].ToString().Equals("false")&&(Session["TabIdgood"].ToString().Equals("6")))
					{
						Session ["passwordgood"]  = "true";
						Response.Redirect(Ndb8.Web.PageBase.UrlBase + "/Ndb/ReportList.aspx?db=OutputReport&m=141");
					}
					if(Session ["passwordgood"].ToString().Equals("false")&&(Session["TabIdgood"].ToString().Equals("7")))
					{
						Session ["passwordgood"]  = "true";
						Response.Redirect(Ndb8.Web.PageBase.UrlBase + "/Ndb/Note.aspx?db=analysis");
					}
					if(Session ["passwordgood"].ToString().Equals("false")&&(Session["TabIdgood"].ToString().Equals("8")))
					{
						Session ["passwordgood"]  = "true";
						Response.Redirect(Ndb8.Web.PageBase.UrlBase + "/Ndb/Note.aspx?db=greensheets");
					}
					if(Session ["passwordgood"].ToString().Equals("false")&&(Session["TabIdgood"].ToString().Equals("9")))
					{
						Session ["passwordgood"]  = "true";
						Response.Redirect(Ndb8.Web.PageBase.UrlBase + "/Ndb/Note.aspx?db=yearend");
					}
					if(Session ["passwordgood"].ToString().Equals("false")&&(Session["TabIdgood"].ToString().Equals("10")))
					{
						Session ["passwordgood"]  = "true";
						Response.Redirect(Ndb8.Web.PageBase.UrlBase + "/CER/CerList.aspx?show=outstanding");
					}
					if (ReturnUrl == null)
						//Response.Redirect(UrlBase + "/Home/Home.aspx"); //CER 1402
					{
						Session ["passwordgood"]  = "true";
						
						int MenuId;
						string AdminDefaultPage = "ManageUser.aspx";

						SqlDataReader dr = AdminLookup.GetAdminDefaultPage();
						if (dr.HasRows)
						{
							while (dr.Read())
							{
								if (!dr.IsDBNull(1)) 
								{
									MenuId = dr.GetInt32(0);
									if (NdbUser.Menu.ContainsKey(MenuId.ToString()))
									{
										//								AdminDefaultPage = dr.GetString(1);
										//								int ForwardSlashIndex = AdminDefaultPage.LastIndexOf(@"/");
										//								if (ForwardSlashIndex > 0) 
										//								{
										//									AdminDefaultPage = AdminDefaultPage.Substring(ForwardSlashIndex+1);
										//								}
										AdminDefaultPage = "../" + dr.GetString(1);
										break;
									}
								}
							}
						}
				
						Response.Redirect(AdminDefaultPage);
					}
					else
						Response.Redirect(ReturnUrl);
				}
			}
				//InstructionText_Set(TEXTTYPE_ERROR, "Invalid Password.");
			
			/*else 
			{
				int MenuId;
				string AdminDefaultPage = "ManageUser.aspx";

				SqlDataReader dr = AdminLookup.GetAdminDefaultPage();
				if (dr.HasRows)
				{
					while (dr.Read())
					{
						if (!dr.IsDBNull(1)) 
						{
							MenuId = dr.GetInt32(0);
							if (NdbUser.Menu.ContainsKey(MenuId.ToString()))
							{
//								AdminDefaultPage = dr.GetString(1);
//								int ForwardSlashIndex = AdminDefaultPage.LastIndexOf(@"/");
//								if (ForwardSlashIndex > 0) 
//								{
//									AdminDefaultPage = AdminDefaultPage.Substring(ForwardSlashIndex+1);
//								}
								AdminDefaultPage = "../" + dr.GetString(1);
								break;
							}
						}
					}
				}
				
				Response.Redirect(AdminDefaultPage);
			}*/
		}

		private void ButtonCancel_Click(object sender, System.EventArgs e)
		{
			Response.Redirect("../home/Home.aspx");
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

		private void ChangePasswordScreenMode()
		{
			//document.frmAdminSignIn.NewPassword.focus();
			
			Header.Title = "Change Password";
			for (int i=0; i<=3; i++)
				Table1.Rows[i].Cells[0].Width = "120";
			//----------------------------------------------------------
			lblUserId.Text = "User Id";	//remove Access Key underscore in field label
			lblUserId.ForeColor = Color.DarkGray;
			UserId.Text = NdbUser.UserId;
			UserId.Enabled = false;
			//----------------------------------------------------------
			lblPassword.Visible = false; 
			Password.Visible = false;

            Session["savepassword"] = Password.Text;

			//----------------------------------------------------------
			Label1.Visible = false;		//cer 1402
			lblNewPasswordRequired.Visible = true;
			lblNewPassword.Visible = true;
			NewPassword.Visible = true;
			lblPasswordFootnote1.Visible = true;
			//----------------------------------------------------------
			lblConfirmPassword.Visible = true;
			ConfirmPassword.Visible = true;
			//----------------------------------------------------------
			Button1.Text = "Change Password";
			Button1.Width = 128;
			Button1.Attributes.Add("onClick", "return ValidateChangePassword()");
			//----------------------------------------------------------
			//lblPasswordFootnote2.Visible = true;
		}

		//CER 1425
		private int PasswordValidate(string passwordString)
		{
			//return 0: pass validation
			//		-1: fail validation

			int returnValueInt = 0;
			Match letterMatch, digitMatch, specialCharMatch, whiteSpaceMatch;
			Regex RE1 = new Regex("[a-zA-Z]");	//include letters?
			Regex RE2 = new Regex("[0-9]");		//include digits?
//			Regex RE3 = new Regex(@"[\W]");		//include special chars?
			Regex RE3 = new Regex(@"[^A-Za-z0-9]");		//include special chars?	//Cer 1482
			Regex RE4 = new Regex(@"[\s]");		//include whitespaces?

			letterMatch = RE1.Match(passwordString); 
			digitMatch = RE2.Match(passwordString);
			specialCharMatch = RE3.Match(passwordString);
			whiteSpaceMatch = RE4.Match(passwordString);

			if (letterMatch.Success && digitMatch.Success && specialCharMatch.Success && !whiteSpaceMatch.Success && passwordString.Trim().Length > 11)
			{
				returnValueInt = 0;
			}
			else
			{
				returnValueInt = -1;
			}
			
			if (returnValueInt < 0)
			{
				lblNewPasswordRequired.Text = WARNINGMESSAGE;
				lblMessage2.Text = WARNINGMESSAGE2;
				ChangePasswordBool = true;
			}

			return returnValueInt;
		}

		//CER 1482
		//send email to User Accout for forgot password 
		protected void PasswordButton_Click(object sender, System.EventArgs e)
		{
			if (UserId.Text.Trim().Length == 0)
			{
				lblMessage.Text = "Please privde UserID for forget password!";
				lblMessage.ForeColor = Color.Red;

				return;
			}
			else
			{
				if(!accountActive)
				{
					lblMessage.Text = "Account is inactive, please contact NDB Administrator!";
					lblMessage.ForeColor = Color.Red;
					return;
				}
                
                //initial random values
				AssignLetterSets();
				SetRandomValues();

				//get the random string
				tempPassword = GenerateRamdonString();

				ResetAdminPassword(NdbUser.UserId);
	
				if (SendMail(NdbUser.Email))
				{
					lblMessage.Text = "Temporary password has been sent to your email account.";	//"Please check your email for the password reset issue!";
					lblMessage.ForeColor = Color.Green;
				}
				else
				{
					lblMessage.Text = "Mail is failed to be sent out! Please contact with NDB Team!";
					lblMessage.ForeColor = Color.Red;
				}
			}
		}

		private bool SendMail(string EmailAddress)
		{
			bool returnValue = false;
			//MailMessage message = new MailMessage();

			if (!ValidateEmailAddress(EmailAddress.Trim()))
				return returnValue;

			try
			{
				BuildMessageBody();
                SmtpClient client = new SmtpClient(SMTPCLIENT);
				//message.To = EmailAddress.Trim();
                MailAddress from = new MailAddress(FROMEMAILADDRESS);
                MailAddress to = new MailAddress(EmailAddress);
                MailMessage message = new MailMessage(from, to);
				message.Subject = "NDB Account Password.";
				//message.From = FROMEMAILADDRESS;
                
				message.IsBodyHtml = true;	
				message.Body = messageBody.ToString();

                
                
                client.Send(message);

				returnValue = true;
			}
			catch 
			{
				returnValue = false;
			}

			return returnValue;
		}

		private void BuildMessageBody()
		{
			string appPath = HttpContext.Current.Request.PhysicalApplicationPath;
                
			messageBody.Append("<span style='color:black;font-family:Tahoma;'>");

			messageBody.Append("DO NOT REPLY TO THIS MESSAGE. <br /> IT WAS SENT FROM AN AUTOMATED SYSTEM AND REPLIES WILL NOT BE ANSWERED. <br/ > <br />");

			messageBody.Append("Dear " + NdbUser.Name + ": <br /><br /></u>");

			messageBody.Append(@"We received the message that you have forgotten your NDB password. 
								<i>Your temporary password (case sensitive) is:</i>  <span style = 'color:#0070c0'><B>" + tempPassword + 
								"</B> </span> <br /><br />After you <a href = '" + UrlBase + "/Home/Signin.aspx'><span style = 'color:#0070c0'>login</span></a>, you will be asked to reset your password. <br />");

			messageBody.Append("<br />If you did not request to reset your NDB account password, please contact the ");

			messageBody.Append("<a href = 'mailto://Tim.Kreh@usda.gov?subject=NDB Password Reset'><span style = 'color:#0070c0'>NDB System Administrator</span></a>. <br />"); 
			
			messageBody.Append("<br /> <br />Thanks.<br /> <br />NDB Team");
			messageBody.Append("</span>");
		}

        private bool ValidateEmailAddress(string EmailAddress)
		{
			bool returnValue = true;

			if ((EmailAddress.IndexOf("@") < 0) || (EmailAddress.IndexOf(".") < 2) || EmailAddress.Trim().Length < 5)
				returnValue = false;

			return returnValue;
		}

        //CR 2288
		protected void ResetAdminPassword(string UserID)
		{
			SqlConnection cn = new SqlConnection();
			SqlCommand cmd = new SqlCommand();
			SqlDataReader dr;
			string oldPassword = "";
            string psd = "";
			
            cn.ConnectionString = System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"].ToString();

			try
			{
				cn.Open();

				cmd.Connection = cn;
				
				cmd.CommandText = "Select Password, PasswordStartDate From M1..TNdbuser Where UserID = '" + UserID.Trim() + "'";

				dr = cmd.ExecuteReader();

                if (dr.Read())
                {
                    oldPassword = dr[0].ToString().Trim();
                    psd = dr[1].ToString();
                }

				dr.Close();
                
                string sql = "";
                string mSecond = "";
                SqlDataReader drPwdHistory = AdminLookup.GetPasswordHistorySummaryM(NdbUser.UserId);
                drPwdHistory.Read();

                cmd.CommandText = @"Update M1..tNdbUser Set AdminPasswordReset = 1, Password = '" +
                    NdbUser.Encrypt(tempPassword, Ndb8.Business.User.key, Ndb8.Business.User.iv).ToString() +
                    "', PasswordStartDate=d2i.dbo.FGetEasternTime() " +
                    @" Where UserID = '" + UserID.Trim() + "'";

                cmd.ExecuteNonQuery();

                mSecond = "%" + drPwdHistory[2].ToString().Trim();
                
                if (drPwdHistory.GetInt32(0) < 23)
                {
                    sql = "INSERT INTO M1..TNdbPasswordHistory ";
                    sql += "(UserId, Password, PasswordStartDate, UpdateDateTime) VALUES (";
                    sql += "'" + NdbUser.UserId + "', ";
                    sql += "'" + oldPassword + "', '";
                    sql += psd + "', d2i.dbo.FGetEasternTime());";
                }
                else
                {
                    sql = "UPDATE M1..TNdbPasswordHistory ";
                    sql += "SET Password = '" + oldPassword + "', ";
                    sql += "PasswordStartDate = '" + psd + "', ";
                    sql += "UpdateDateTime = d2i.dbo.FGetEasternTime() ";
                    sql += "WHERE UserId = '" + NdbUser.UserId + "' AND ";
                    sql += "Convert(varchar(50), updatedatetime, 113) like '" + mSecond + "' ";
                    sql += "And DateDiff(S, UpdateDateTime,'" + drPwdHistory.GetDateTime(1) + "') = 0 ";
                    sql += "And DateDiff(DY, UpdateDateTime,'" + drPwdHistory.GetDateTime(1) + "') = 0; ";
                }
                
                SqlCommand cmd2 = new SqlCommand(sql, cn);
                cmd2.CommandType = CommandType.Text;
                cmd2.ExecuteNonQuery();

				cn.Close();
                
//				UpdatePasswordHistory(tempPassword);
//              UpdatePasswordHistory(NdbUser.Decrypt(oldPassword, Ndb8.Business.User.key, Ndb8.Business.User.iv));
			}
			catch //(Exception eee)
			{
			}
		}

		protected void AssignLetterSets()
		{
			for (int i = 0; i < 26; i++)
			{
				upperLetters[i] = Convert.ToChar(i + 65);
				lowerLetters[i] = Convert.ToChar(i + 97);
			}
		}

		protected void SetRandomValues()
		{
			Random r1 = new Random(DateTimeConversion.UTCConversion.ConvertUTCToEST().Millisecond);
			Random r2 = new Random(DateTimeConversion.UTCConversion.ConvertUTCToEST().Millisecond + 1000);
			Random r3 = new Random(DateTimeConversion.UTCConversion.ConvertUTCToEST().Millisecond + 2000);
			Random r4 = new Random(DateTimeConversion.UTCConversion.ConvertUTCToEST().Millisecond + 3000);

			//set random string length
			//randomStringLen = r2.Next(12, 16);
			randomStringLen = r2.Next(10, 12);

			//set special char num in the string
			specialCharNum = r3.Next(1, 3);

			//set digit char num in the string
			digitalCharNum = r4.Next(2, 3);

			//set letter char num in the string
			letterCharNum = randomStringLen - specialCharNum - digitalCharNum;

			//set the Upper char num in the string
			upperLetterCharNum = letterCharNum / 2; 
			lowerLetterCharNum = letterCharNum - upperLetterCharNum;
		}

		protected string GenerateRamdonString()
		{
			Random r = new Random(DateTimeConversion.UTCConversion.ConvertUTCToEST().Millisecond);
			Random rCategory = new Random(DateTimeConversion.UTCConversion.ConvertUTCToEST().Millisecond + 4000);
			StringBuilder RString = new StringBuilder();
			bool bs = true, bd = true, bul = true, bll = true;  //bools for special char, digitial char, upper letter and lower letter
			int currentCategory = 0, sUsed = 0, dUsed = 0, ulUsed = 0, llUsed = 0;
			bool lastChar = false;

			while (bs || bd || bul || bll)
			{
				currentCategory = rCategory.Next(1, 4);

				if (!bs && !bd)
					currentCategory = rCategory.Next(3, 4);

				if (bul && (llUsed > 2) && (ulUsed == 0))
					currentCategory = 4;

				if (bul && !bll && !lastChar)
					currentCategory = 4;

				if (bul && sUsed > 0 && !lastChar)
					currentCategory = 4;

				//assign the special chars on the string
				if ((currentCategory == 1) && (sUsed <= specialCharNum))
				{
					RString.Append(specialChars[r.Next(0, specialChars.Length - 1)]);
					sUsed ++;
					if (sUsed > specialCharNum)
						bs = false;
					lastChar = false;
				}
				//assign the digital chars on the string
				if ((currentCategory == 2) && (dUsed <= digitalCharNum))
				{
					RString.Append(r.Next(0, 9));
					dUsed++;
					if (dUsed > digitalCharNum)
						bd = false;
					lastChar = false;
				}
				//assign the lower chars on the string
                if ((currentCategory == 3) && (llUsed <= lowerLetterCharNum))
                {
                    RString.Append(lowerLetters[r.Next(0, 25)]);
                    llUsed++;
                    if (llUsed > lowerLetterCharNum)
                        bll = false;
                    lastChar = false;
                }
				//assign the upper chars on the string
                if ((currentCategory == 4) && (ulUsed <= upperLetterCharNum))
                {
                    RString.Append(upperLetters[r.Next(0, 25)]);
                    ulUsed++;
                    if (ulUsed > upperLetterCharNum)
                        bul = false;
                    lastChar = true;
                }        
			}

			return RString.ToString();
		}

		/*private void UpdatePasswordHistory(string NewPassword)
		{
			string sql = "";
			string mSecond = "";

			string encryptedPassword = NdbUser.Encrypt(NewPassword, Ndb8.Business.User.key, Ndb8.Business.User.iv);

			SqlDataReader drPwdHistory = AdminLookup.GetPasswordHistorySummaryM(NdbUser.UserId);
			drPwdHistory.Read();

			mSecond = "%" + drPwdHistory[2].ToString().Trim();
            DateTime psd = NdbUser.PasswordStartDate;

			if (drPwdHistory.GetInt32(0) < 23)
			{
				sql  = "INSERT INTO M1..TNdbPasswordHistory ";
				sql += "(UserId, Password, PasswordStartDate, UpdateDateTime) VALUES (";
				sql += "'" + NdbUser.UserId + "', ";
				sql += "'" + encryptedPassword + "', '";
				sql += psd + "', d2i.dbo.FGetEasternTime());";
			}
			else
			{
				sql  = "UPDATE M1..TNdbPasswordHistory ";
				sql += "SET Password = '" + encryptedPassword + "', ";
				sql +=     "PasswordStartDate = '" + psd + "', ";
				sql +=     "UpdateDateTime = d2i.dbo.FGetEasternTime() ";
				sql += "WHERE UserId = '" + NdbUser.UserId + "' AND ";
				sql += "Convert(varchar(50), updatedatetime, 113) like '" + mSecond + "' ";
				sql += "And DateDiff(S, UpdateDateTime,'" + drPwdHistory.GetDateTime(1)+ "') = 0 ";
				sql += "And DateDiff(DY, UpdateDateTime,'" + drPwdHistory.GetDateTime(1)+ "') = 0; ";
			}

			SqlConnection con = new SqlConnection(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"]);
			
			try
			{
				con.Open();
				SqlCommand cmd = new SqlCommand(sql, con);
				cmd.CommandType = CommandType.Text;
				cmd.ExecuteNonQuery();
				con.Close();
			}
			catch(Exception eUpdate)
			{
				Response.Write(eUpdate.Message);
			}
		}*/

		protected void Button2_Click(object sender, System.EventArgs e)
		{
			Response.Redirect(UrlBase + "/Home/Home.aspx");
		}

	}
}
