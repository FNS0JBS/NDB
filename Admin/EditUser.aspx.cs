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
using System.Diagnostics;

using Ndb8.Web;
using Ndb8.Business;
using Ndb8.DataAccess;

namespace Ndb8.Web.Admin
{
	/// <summary>
	/// Summary description for EditUser.
	/// </summary>
	public partial class EditUser : PageBase
	{
		new protected Ndb8.Web.Header Header;
		protected Ndb8.Web.TabMenu TabMenu;
		protected System.Web.UI.WebControls.Button ButtonSearch;
		protected System.Web.UI.WebControls.Label lblNoUserFound;

		AdminUserLookup AdminLookup = new AdminUserLookup();

		private string UserId;

		private const byte TEXTTYPE_INSTRUCTION = 0;
		private const byte TEXTTYPE_SUCCESS = 1;
		private const byte TEXTTYPE_ERROR = 2;

		protected void Page_Load(object sender, System.EventArgs e)
		{

			this.ButtonSave.Attributes.Add("onClick", "return ValidateSave();");
			this.ButtonSaveNew.Attributes.Add("onClick", "return ValidateSave();");

			if (IsSignIn)
			{
				if (!IsPostBack)
				{
					if (Session["AdminListUserSearchCriteria"] != null)
					{
						ViewState["AdminListUserSearchCriteria"] = Session["AdminListUserSearchCriteria"];
						Session.Remove("AdminListUserSearchCriteria");
					}

					UserId = Request.QueryString["Id"];

					if (UserId == null)
					{
						Header.Title = "Add New User";
						//TabMenu.FocusField = "frmList.txtUserId";

						//						/*
						//						 * Initially show and disable password textboxes.
						//						 * Enable when an admin.-related user group checkbox
						//						 * is selected
						//						 */
						//						lblPassword.ForeColor = Color.DarkGray;
						//						txtPassword.Enabled = false;
						//						lblConfirmPassword.ForeColor = Color.DarkGray;
						//						txtConfirmPassword.Enabled = false;

						Region_Load();
						UserGroup_Load();
					}
					else
					{
						Header.Title = "Edit User";
						//TabMenu.FocusField = "frmList.txtUserName";

						/*
						 * Hide the password fields when in edit mode.
						 * Admin can use the Reset Password link on the User List screen
						 * to reset user's password.
						 */
						lblPassword.Visible = false;
						txtPassword.Visible = false;
						lblConfirmPassword.Visible = false;
						txtConfirmPassword.Visible = false;
						Label1.Visible = false; //CER 1402
						Label2.Visible = false;


						/*
						 * Initialize User Id, Name, Email Address textboxes
						 */
						SqlDataReader dr = AdminLookup.GetUserByUserId(UserId);
						if (dr.HasRows)
						{
							if (dr.Read())
							{
								txtUserId.Text = UserId;
								txtUserId.Enabled = false;
								if (!dr.IsDBNull(1)) txtUserName.Text = dr.GetString(1);
								if (!dr.IsDBNull(3)) txtEmail.Text = dr.GetString(3);
								//								if (! dr.IsDBNull(2))
								//								{
								//									string pwd = NdbUser.Decrypt(dr.GetString(2), Ndb8.Business.User.key, Ndb8.Business.User.iv);
								//									txtPassword.Attributes.Add("value", pwd);
								//								}
							}
						}

						/*
						 * Load the Region drop down list
						 */
						Region_Load();
						if (!dr.IsDBNull(4))
						{
							for (int i = 0; i < listRegion.Items.Count; i++)
								if (listRegion.Items[i].Value == dr.GetInt16(4).ToString())
									listRegion.SelectedIndex = i;
						}
						dr.Close();


						UserGroup_Load();
						/*
						 * Retrieve the user group(s) to which the user has been assigned
						 * and select the correpsonding checkboxes in the User Group data grid.
						 */
						dr = AdminLookup.GetUserGroupByUserId(UserId);
						if (dr.HasRows)
						{
							while (dr.Read())
							{
								for (int i = 0; i < gridUserGroup.Items.Count; i++)
								{
									if (dr.GetString(0) == gridUserGroup.Items[i].Cells[1].Text)
									{
										CheckBox selection = (CheckBox)gridUserGroup.Items[i].FindControl("chkSelect");
										if (selection != null)
											selection.Checked = true;
										break;
									}
								}
							}
						}
						dr.Close();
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

		protected void ItemDataBound(object sender, DataGridItemEventArgs e)
		{
			DataGridItem item = e.Item;
			string backColor = (item.ItemType == ListItemType.Item) ? "white" : "#F7F7F7";
			if ((item.ItemType == ListItemType.Item) || (item.ItemType == ListItemType.AlternatingItem))
			{
				string UserGroupId = item.Cells[1].Text;

				//				/*
				//				 * Enable the password textboxes if one or more admin.-related
				//				 * checkbox is selected.
				//				 */
				//				if ((UserGroupId == Ndb8.Common.UserGroupId.UserGroupId_SecurityOfficer) ||
				//					(UserGroupId == Ndb8.Common.UserGroupId.UserGroupId_ProgramDivisionUser) ||
				//					(UserGroupId == Ndb8.Common.UserGroupId.UserGroupId_PRAMBAnalyst) ||
				//					(UserGroupId == Ndb8.Common.UserGroupId.UserGroupId_SystemAdmin) ||
				//					(UserGroupId == Ndb8.Common.UserGroupId.UserGroupId_AcuSysContractor))
				//				{
				//					CheckBox chkUserGroup = (CheckBox)e.Item.Cells[0].Controls[1];
				//					chkUserGroup.Attributes.Add("onClick", "return SecurityAdminCheckBox_Click(this);");
				//					//chkUserGroup.CheckedChanged += new System.EventHandler(this.SecurityAdminCheckbox_Click);
				//				}

				SqlDataReader dr = AdminLookup.GetTabByUserGroup(UserGroupId);
				if (dr.HasRows)
				{
					while (dr.Read())
					{
						if (dr.GetString(0) == UserGroupId)
						{
							switch (dr.GetString(1).ToUpper())
							{
								case "PUBLIC USE": item.Cells[3].Text = "x"; break;
								case "PRELOAD": item.Cells[4].Text = "x"; break;
								case "SUBMISSION": item.Cells[5].Text = "x"; break;
								case "ANALYSIS": item.Cells[6].Text = "x"; break;
								case "GREENSHEETS": item.Cells[7].Text = "x"; break;
								case "YEAR END": item.Cells[8].Text = "x"; break;
								case "CR": item.Cells[9].Text = "x"; break;
									//case "ADMIN."      : item.Cells[10].Text = "x"; break;
							}
						}
					}
				}
				dr.Close();
				if (AdminLookup.IsUserGroupAdminUpdateDB(UserGroupId))
					item.Cells[10].Text = "x";
				//if (AdminLookup.IsUserGroupAdminBudgetInterface(UserGroupId))
				//	item.Cells[11].Text = "x";


				/*
				item.Attributes.Add("onmouseover", "this.style.backgroundColor='#738A9C';this.style.color='#F7F7F7';this.style.cursor='pointer'");
				item.Attributes.Add("onmouseout", "this.style.backgroundColor='" + backColor + "';this.style.color='#4A3C8C'");
				item.Attributes.Add("onclick", "window.location.href='getsubmission.aspx?id=" + item.Cells[0].Text + "&form=" + item.Cells[2].Text.Trim() + "&version=" + item.Cells[3].Text.Trim() + "'");
				*/
			}
		}

		protected void ItemCreated(object sender, DataGridItemEventArgs e)
		{

			Char[] delimiter = new Char[] { ',' };
			/*
			String[] aSortField = sortField.Split(delimiter);
			String[] aSortOrder = sortOrder.Split(delimiter);

			for (int i = 0; i < e.Item.Controls.Count; i++) {
				if (e.Item.ItemType == ListItemType.Header) {
					//if ((e.Item.Cells[i].Controls.Count > 0) && e.Item.Cells[i].Controls[0].ToString() == "System.Web.UI.WebControls.DataGridLinkButton") {
					//if (e.Item.Attributes["SortExpression"] == e.Item.Cells[i].SortExpression) {
					if ((e.Item.Cells[i].Controls.Count > 0)) {
						int ind = Array.IndexOf(aSortField, ((LinkButton)e.Item.Cells[i].Controls[0]).CommandArgument.ToUpper());
						if (ind >= 0) {
							Label arrowLabel = new Label();
							arrowLabel.Font.Name = "webdings";
							arrowLabel.Font.Size = FontUnit.XSmall;
							arrowLabel.Text = (aSortOrder[ind].ToUpper() == "DESC") ? "6" : "5";
							e.Item.Cells[i].Controls.Add(arrowLabel);
						}
					}
				}
			}
			*/
		}

		protected void gridUserGroup_PreRender(object sender, System.EventArgs e)
		{
			//			if (NdbUser.RegionSecurityAdmin)
			//			{
			//				for (int j=3; j < gridUserGroup.Columns.Count; j++)
			//					gridUserGroup.Columns[j].Visible = false;
			//				//				/*
			//				//				 * Show only menu columns that are applicable to the user group(s) displayed in grid
			//				//				 */
			//				//				bool[] colVisible = new bool[gridUserGroup.Columns.Count];
			//				//				for (int i=0; i < gridUserGroup.Items.Count; i++)
			//				//				{
			//				//					for (int j=3; j < gridUserGroup.Columns.Count; j++)
			//				//						if (gridUserGroup.Items[i].Cells[j].Text == "x")
			//				//							colVisible[j] = true;
			//				//				}
			//				//				for (int j=3; j < gridUserGroup.Columns.Count; j++)
			//				//					gridUserGroup.Columns[j].Visible = colVisible[j];
			//			}
		}

		protected void ButtonSave_Click(object sender, System.EventArgs e)
		{
			if (txtUserId.Enabled)
			{
				/*
				 * Switching from Add New to Edit Existing mode
				 */
				if (Save_Insert("Save"))
				{
					Header.Title = "Edit User";
					txtUserId.Enabled = false;
					lblPassword.Visible = false;
					txtPassword.Visible = false;
					lblConfirmPassword.Visible = false;
					txtConfirmPassword.Visible = false;
					Label1.Visible = false; //CER 1402
					Label2.Visible = false;
				}
			}
			else
			{
				/*
				 * Remaining in Edit Existing mode
				 */
				if (Save_Update("Save"))
				{
					Header.Title = "Edit User";
				}
			}
		}

		protected void ButtonSaveNew_Click(object sender, System.EventArgs e)
		{
			if (txtUserId.Enabled)
			{
				/*
				 * Remaining in Add New Mode
				 */
				if (Save_Insert("SaveNew"))
				{
					ClearFields();
					Header.Title = "Add New User";
				}
			}
			else
			{
				/*
				 * Switching from Edit Existing to Add New mode
				 */
				if (Save_Update("SaveNew"))
				{
					ClearFields();
					Header.Title = "Add New User";
					lblPassword.Visible = true;
					txtPassword.Visible = true;
					lblConfirmPassword.Visible = true;
					txtConfirmPassword.Visible = true;
					Label1.Visible = true;  //CER 1402
					Label2.Visible = true;
					/*
					 * In the Region drop down list display and default to a blank entry 
					 * so user will be forced to select a region rather than always default
					 * to the first entry in the drop down list (i.e. NERO).
					 */
					if (listRegion.Items[0].Text != "")
					{
						listRegion.Items.Insert(0, new ListItem("", ""));
					}
				}
			}
		}

		protected void ButtonCancel_Click(object sender, System.EventArgs e)
		{
			Response.Redirect("ListUser.aspx?" + ViewState["AdminListUserSearchCriteria"]);
		}

		//		private void SecurityAdminCheckbox_Click(object sender, System.EventArgs e)
		//		{
		//			if (txtPassword.Enabled)
		//			{
		//				lblPassword.ForeColor = Color.DarkGray;
		//				txtPassword.Enabled = false;
		//			}
		//			else
		//			{
		//				lblPassword.ForeColor = Color.Black;
		//				txtPassword.Enabled = true;
		//			}
		//		}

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

		private void ClearFields()
		{
			txtUserId.Text = "";
			txtUserId.Enabled = true;
			txtUserName.Text = "";
			txtEmail.Text = "";
			listRegion.ClearSelection();
			for (int i = 0; i < gridUserGroup.Items.Count; i++)
			{
				CheckBox selection = (CheckBox)gridUserGroup.Items[i].FindControl("chkSelect");
				selection.Checked = false;
			}
		}

		private void Region_Load()
		{
			SqlDataReader dr = AdminLookup.GetUserLocationGroup(false);
			/*
			 * If in Add New User mode, display empty string in the
			 * Region drop down list in order to force the admin. to
			 * designate a region for the new user (instead of 
			 * always defaulting to the first entry in the drop down
			 * list.
			 */
			if (Request.QueryString["Id"] == null)
				listRegion.Items.Add(new ListItem("", ""));
			while (dr.Read())
			{
				listRegion.Items.Add(new ListItem(dr.GetString(1), dr.GetInt16(0).ToString()));
			}

			//			if (NdbUser.Contractor || NdbUser.HQSecurityAdmin)
			//			{
			//				/*
			//				 * If in Add New User mode, display empty string in the
			//				 * Region drop down list in order to force the admin. to
			//				 * designate a region for the new user (instead of 
			//				 * always defaulting to the first entry in the drop down
			//				 * list.
			//				 */
			//				if (Request.QueryString["Id"] == null)
			//					listRegion.Items.Add(new ListItem("", ""));
			//
			//				while (dr.Read())
			//				{
			//					listRegion.Items.Add(new ListItem(dr.GetString(1), dr.GetInt16(0).ToString()));
			//				}
			//			}
			//			else if (NdbUser.RegionSecurityAdmin)
			//			{
			//				/*
			//				 * If login user is a Region Administrator, show only the Region Admin's
			//				 * own region in the Region drop down list.
			//				 */
			//				while (dr.Read())
			//				{
			//					if (dr.GetInt16(0) == NdbUser.UserLocationGroupId)
			//					{
			//						listRegion.Items.Add(new ListItem(dr.GetString(1), dr.GetInt16(0).ToString()));
			//						break;
			//					}
			//				}			
			//			}
			dr.Close();
		}

		private void UserGroup_Load()
		{
			DataSet ds = null;
			if (NdbUser.Contractor)
			{
				ds = AdminLookup.GetUserGroup(false);
			}
			else
			{
				ds = AdminLookup.GetUserGroup_HQAdmin(false);
			}
			//			else if (NdbUser.HQSecurityAdmin)
			//			{
			//				ds = AdminLookup.GetUserGroup_HQAdmin(false);
			//			}
			//			else if (NdbUser.RegionSecurityAdmin)
			//			{
			//				ds = AdminLookup.GetUserGroup_RegionAdmin(false);
			//			}
			gridUserGroup.DataSource = ds.Tables[0].DefaultView;
			gridUserGroup.DataBind();
		}

		//private bool Save_Insert(string Mode)
		//{
		//	string sql; 
		//	int RowsAffected;

		//	/*
		//	 * Build SQL to insert new record into the TUser table
		//	 */
		//	if (txtPassword.Text.Trim().Length > 0)
		//	{
		//		string EncryptedPassword = NdbUser.Encrypt(txtPassword.Text.Trim(), Ndb8.Business.User.key, Ndb8.Business.User.iv);
		//		sql = "INSERT INTO $DB$..TNdbUser (UserId, Name, Password, Email, UserLocationGroupId, PasswordStartDate, Active, AdminPasswordReset, UpdateDateTime) VALUES (";
		//		sql += DBConvert_Text(txtUserId.Text) + ", ";
		//		sql += DBConvert_Text(txtUserName.Text) + ", ";
		//		sql += "'" + EncryptedPassword + "', ";
		//		sql += DBConvert_Text(txtEmail.Text) + ", ";
		//		sql += DBConvert_Text(listRegion.SelectedValue) + ", ";
		//		sql += "d2i.dbo.FGetEasternTime(), 1, 1, d2i.dbo.FGetEasternTime())";
		//	}
		//	else
		//	{
		//		sql = "INSERT INTO $DB$..TNdbUser (UserId, Name, Email, UserLocationGroupId, Active, UpdateDateTime) VALUES (";
		//		sql += DBConvert_Text(txtUserId.Text) + ", ";
		//		sql += DBConvert_Text(txtUserName.Text) + ", ";
		//		sql += DBConvert_Text(txtEmail.Text) + ", ";
		//		sql += DBConvert_Text(listRegion.SelectedValue) + ", 1, d2i.dbo.FGetEasternTime())";
		//	}
		//	/*
		//	 * Build SQL to insert new record(s) into the TNdbUser_UserGroup table
		//	 */
		//	for (int i=0; i < gridUserGroup.Items.Count; i++)
		//	{
		//		CheckBox selection = (CheckBox)gridUserGroup.Items[i].FindControl("chkSelect");
		//		if (selection.Checked)
		//		{
		//			sql += ";INSERT INTO $DB$..TNdbUser_UserGroup (UserId, UserGroupId, UpdateDateTime) VALUES (";
		//			sql += DBConvert_Text(txtUserId.Text) + ", ";
		//			sql += DBConvert_Text(gridUserGroup.Items[i].Cells[1].Text) + ", d2i.dbo.FGetEasternTime())";
		//		}
		//	}

		//	sql = sql.Replace("$DB$", SqlAccess.SqlDB_UserData);

		//	SqlConnection con = new SqlConnection(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"]);
		//	con.Open();
		//	SqlTransaction trans = con.BeginTransaction("AddUser");
		//	SqlCommand cmd = new SqlCommand(sql, con);
		//	cmd.CommandType = CommandType.Text;
		//	cmd.Transaction = trans;
		//	try 
		//	{
		//		RowsAffected = cmd.ExecuteNonQuery();
		//		trans.Commit();
		//	}
		//	catch (SqlException ex)
		//	{
		//		trans.Rollback("AddUser");
		//		switch (ex.Number)
		//		{
		//			case 2627:
		//				string UserName = "";
		//				string UserLocationGroupId = "", UserLocationGroup = "";
		//				SqlDataReader dr = AdminLookup.GetUserByUserId(txtUserId.Text.Trim());
		//				if (dr.HasRows)
		//					if (dr.Read())
		//					{
		//						if (!dr.IsDBNull(1)) UserName = dr.GetString(1);
		//						if (!dr.IsDBNull(4)) 
		//						{
		//							UserLocationGroupId = dr.GetInt16(4).ToString();
		//							dr.Close();
		//							dr = AdminLookup.GetUserLocationGroup(UserLocationGroupId);
		//							if (dr.HasRows)
		//								if (dr.Read())
		//									if (!dr.IsDBNull(1)) UserLocationGroup = dr.GetString(1);
		//						}
		//					}
		//				dr.Close();
		//				string msg = "Save command failed - User ID '" + txtUserId.Text.Trim() + "' already exists";
		//				if (UserName != "")
		//				{
		//					if (UserLocationGroup != "")
		//						msg += " (as " + UserName + " in " + UserLocationGroup + ")";
		//					else
		//						msg += " (as " + UserName + ")";
		//				}
		//				else
		//				{
		//					if (UserLocationGroup != "")
		//						msg += " (in " + UserLocationGroup + ")";
		//				}
		//				msg += ".";
		//				MessageText_Set(TEXTTYPE_ERROR, msg);
		//				return false;
		//			case 2601:
		//				string UserName2 = "";
		//				string UserLocationGroupId2 = "", UserLocationGroup2 = "";
		//				SqlDataReader dr2 = AdminLookup.GetUserByUserId(txtUserId.Text.Trim());
		//				if (dr2.HasRows)
		//					if (dr2.Read())
		//					{
		//						if (!dr2.IsDBNull(1)) UserName2 = dr2.GetString(1);
		//						if (!dr2.IsDBNull(4)) 
		//						{
		//							UserLocationGroupId2 = dr2.GetInt16(4).ToString();
		//							dr2.Close();
		//							dr2 = AdminLookup.GetUserLocationGroup(UserLocationGroupId2);
		//							if (dr2.HasRows)
		//								if (dr2.Read())
		//									if (!dr2.IsDBNull(1)) UserLocationGroup2 = dr2.GetString(1);
		//						}
		//					}
		//				dr2.Close();
		//				string msg2 = "Save command failed - User Email '" + txtEmail.Text.Trim() + "' already exists";
		//				if (UserName2 != "")
		//				{
		//					if (UserLocationGroup2 != "")
		//						msg2 += " (as " + UserName2 + " in " + UserLocationGroup2 + ")";
		//					else
		//						msg2 += " (as " + UserName2 + ")";
		//				}
		//				else
		//				{
		//					if (UserLocationGroup2 != "")
		//						msg2 += " (in " + UserLocationGroup2 + ")";
		//				}
		//				msg2 += ".";
		//				MessageText_Set(TEXTTYPE_ERROR, msg2);
		//				return false;

		//			default:
		//				MessageText_Set(TEXTTYPE_ERROR, 
		//					"Save command failed - Error Number " + ex.Number + " (" + ex.Message + ")");
		//				return false;
		//		}
		//	}
		//	finally
		//	{
		//		con.Close();
		//	}

		//	switch (Mode)
		//	{
		//		case "Save" : 
		//			MessageText_Set(TEXTTYPE_SUCCESS, "User account saved successfully.");
		//			break;

		//		case "SaveNew" :
		//			string msg  = "User '" + txtUserId.Text.Trim() + "' saved successfully.";
		//			MessageText_Set(TEXTTYPE_SUCCESS, msg); 
		//			break;
		//	}
		//	return true;
		//}

		private bool Save_Insert(string Mode)
		{
			// Gather and validate inputs (UI controls)
			string userIdText = txtUserId.Text.Trim();
			string userNameText = txtUserName.Text.Trim();
			string emailText = txtEmail.Text.Trim();
			string passwordText = txtPassword.Text.Trim();

			if (string.IsNullOrEmpty(userIdText))
			{
				MessageText_Set(TEXTTYPE_ERROR, "User ID is required.");
				return false;
			}
			if (string.IsNullOrEmpty(userNameText))
			{
				MessageText_Set(TEXTTYPE_ERROR, "User Name is required.");
				return false;
			}
			if (string.IsNullOrEmpty(emailText))
			{
				MessageText_Set(TEXTTYPE_ERROR, "Email is required.");
				return false;
			}
			if (!int.TryParse(listRegion.SelectedValue, out int userLocationGroupId))
			{
				MessageText_Set(TEXTTYPE_ERROR, "Invalid Location Group selection.");
				return false;
			}

			// Build catalog-qualified table names safely.
			// NOTE: SqlAccess.SqlDB_UserData MUST NOT come from user input.
			string db = SqlAccess.SqlDB_UserData;
			string tUser = $"[{db}]..[TNdbUser]";
			string tUserUserGroup = $"[{db}]..[TNdbUser_UserGroup]";

			// Legacy encryption (still reversible). Best practice is hashing; keeping behavior per original code.
			string encryptedPassword = null;
			if (passwordText.Length > 0)
			{
				encryptedPassword = NdbUser.Encrypt(passwordText, Ndb8.Business.User.key, Ndb8.Business.User.iv);
			}

			// Parameterized SQL text (no user-controlled string concatenation).
			string insertUserSqlWithPwd = $@"
        INSERT INTO {tUser}
            (UserId, Name, Password, Email, UserLocationGroupId, PasswordStartDate, Active, AdminPasswordReset, UpdateDateTime)
        VALUES
            (@UserId, @Name, @Password, @Email, @UserLocationGroupId, d2i.dbo.FGetEasternTime(), 1, 1, d2i.dbo.FGetEasternTime());";

			string insertUserSqlNoPwd = $@"
        INSERT INTO {tUser}
            (UserId, Name, Email, UserLocationGroupId, Active, UpdateDateTime)
        VALUES
            (@UserId, @Name, @Email, @UserLocationGroupId, 1, d2i.dbo.FGetEasternTime());";

			string insertUserGroupSql = $@"
        INSERT INTO {tUserUserGroup} (UserId, UserGroupId, UpdateDateTime)
        VALUES (@UserId, @UserGroupId, d2i.dbo.FGetEasternTime());";

			// Use connectionStrings instead of AppSettings.
			string connStr = System.Configuration.ConfigurationManager.AppSettings.Get("Ndb8.DataAccess.ConnectionString");

			using (var con = new SqlConnection(connStr))

			{
				con.Open();
				using (var trans = con.BeginTransaction("AddUser"))
				{
					try
					{
						// Insert User (with or without password)
						using (var cmdUser = new SqlCommand(
							encryptedPassword != null ? insertUserSqlWithPwd : insertUserSqlNoPwd, con, trans))
						{
							cmdUser.CommandType = CommandType.Text;
							cmdUser.Parameters.Add("@UserId", SqlDbType.NVarChar, 50).Value = userIdText;       // adjust sizes to schema
							cmdUser.Parameters.Add("@Name", SqlDbType.NVarChar, 200).Value = userNameText;
							cmdUser.Parameters.Add("@Email", SqlDbType.NVarChar, 256).Value = emailText;
							cmdUser.Parameters.Add("@UserLocationGroupId", SqlDbType.Int).Value = userLocationGroupId;

							if (encryptedPassword != null)
							{
								cmdUser.Parameters.Add("@Password", SqlDbType.VarChar, 4000).Value = encryptedPassword;
							}

							cmdUser.ExecuteNonQuery();
						}

						// Insert selected UserGroup memberships
						for (int i = 0; i < gridUserGroup.Items.Count; i++)
						{
							var selection = (CheckBox)gridUserGroup.Items[i].FindControl("chkSelect");
							if (selection?.Checked == true)
							{
								string groupIdText = gridUserGroup.Items[i].Cells[1]?.Text?.Trim();
								if (!int.TryParse(groupIdText, out int userGroupId))
								{
									trans.Rollback();
									MessageText_Set(TEXTTYPE_ERROR, $"Invalid UserGroupId: '{groupIdText}'.");
									return false;
								}

								using (var cmdGrp = new SqlCommand(insertUserGroupSql, con, trans))
								{
									cmdGrp.CommandType = CommandType.Text;
									cmdGrp.Parameters.Add("@UserId", SqlDbType.NVarChar, 50).Value = userIdText;
									cmdGrp.Parameters.Add("@UserGroupId", SqlDbType.Int).Value = userGroupId;
									cmdGrp.ExecuteNonQuery();
								}
							}
						}

						trans.Commit();

						// Preserve original success messages
						switch (Mode)
						{
							case "Save":
								MessageText_Set(TEXTTYPE_SUCCESS, "User account saved successfully.");
								break;
							case "SaveNew":
								MessageText_Set(TEXTTYPE_SUCCESS, $"User '{userIdText}' saved successfully.");
								break;
							default:
								MessageText_Set(TEXTTYPE_SUCCESS, "User account saved successfully.");
								break;
						}
						return true;
					}
					catch (SqlException ex)
					{
						try { trans.Rollback(); } catch { /* best effort */ }

						// Keep original error mapping for 2627/2601, but note: both are unique violations.
						switch (ex.Number)
						{
							case 2627: // Unique constraint violation (often PK)
								{
									string existingUserName = "";
									string existingGroupId = "", existingGroupName = "";

									SqlDataReader dr = AdminLookup.GetUserByUserId(userIdText);
									if (dr.HasRows && dr.Read())
									{
										if (!dr.IsDBNull(1)) existingUserName = dr.GetString(1);
										if (!dr.IsDBNull(4))
										{
											existingGroupId = dr.GetInt16(4).ToString();
											dr.Close();
											dr = AdminLookup.GetUserLocationGroup(existingGroupId);
											if (dr.HasRows && dr.Read())
											{
												if (!dr.IsDBNull(1)) existingGroupName = dr.GetString(1);
											}
										}
									}
									dr.Close();

									string msg = $"Save command failed - User ID '{userIdText}' already exists";
									if (!string.IsNullOrEmpty(existingUserName))
									{
										msg += string.IsNullOrEmpty(existingGroupName)
											? $" (as {existingUserName})"
											: $" (as {existingUserName} in {existingGroupName})";
									}
									else if (!string.IsNullOrEmpty(existingGroupName))
									{
										msg += $" (in {existingGroupName})";
									}
									msg += ".";
									MessageText_Set(TEXTTYPE_ERROR, msg);
									return false;
								}

							case 2601: // Unique index violation (often email unique index)
								{
									string existingUserName = "";
									string existingGroupId = "", existingGroupName = "";

									// NOTE: Ideally use AdminLookup.GetUserByEmail(emailText) if available
									SqlDataReader dr2 = AdminLookup.GetUserByUserId(userIdText);
									if (dr2.HasRows && dr2.Read())
									{
										if (!dr2.IsDBNull(1)) existingUserName = dr2.GetString(1);
										if (!dr2.IsDBNull(4))
										{
											existingGroupId = dr2.GetInt16(4).ToString();
											dr2.Close();
											dr2 = AdminLookup.GetUserLocationGroup(existingGroupId);
											if (dr2.HasRows && dr2.Read())
											{
												if (!dr2.IsDBNull(1)) existingGroupName = dr2.GetString(1);
											}
										}
									}
									dr2.Close();

									string msg2 = $"Save command failed - User Email '{emailText}' already exists";
									if (!string.IsNullOrEmpty(existingUserName))
									{
										msg2 += string.IsNullOrEmpty(existingGroupName)
											? $" (as {existingUserName})"
											: $" (as {existingUserName} in {existingGroupName})";
									}
									else if (!string.IsNullOrEmpty(existingGroupName))
									{
										msg2 += $" (in {existingGroupName})";
									}
									msg2 += ".";
									MessageText_Set(TEXTTYPE_ERROR, msg2);
									return false;
								}

							default:
								MessageText_Set(TEXTTYPE_ERROR,
									$"Save command failed - Error Number {ex.Number} ({ex.Message})");
								return false;
						}
					}
					catch (Exception ex)
					{
						try { trans.Rollback(); } catch { /* best effort */ }
						MessageText_Set(TEXTTYPE_ERROR, $"Save command failed - {ex.Message}");
						return false;
					}
				}
			}
		}

		//      private bool Save_Update(string Mode)
		//{
		//	string EncryptedPassword = "";
		//	string sql; 
		//	int RowsAffected;

		//	if (txtPassword.Text.Trim().Length > 0)
		//	{
		//		EncryptedPassword = NdbUser.Encrypt(txtPassword.Text.Trim(), Ndb8.Business.User.key, Ndb8.Business.User.iv);
		//	}

		//	/* 
		//	 * Build SQL to update existing record in the TUser table
		//	 */
		//	sql = "UPDATE $DB$..TNdbUser SET Name=" + DBConvert_Text(txtUserName.Text) + ", ";
		//	if (EncryptedPassword.Length > 0)
		//	{
		//		sql += "Password='" + EncryptedPassword + "', ";
		//	}
		//	sql += "Email=" + DBConvert_Text(txtEmail.Text) + ", ";
		//	sql += "UserLocationGroupId=" + DBConvert_Text(listRegion.SelectedValue) + ", ";
		//	sql += "UpdateDateTime=d2i.dbo.FGetEasternTime() ";
		//	sql += "WHERE UserId=" + DBConvert_Text(txtUserId.Text) + ";";
		//	/* 
		//	 * Build SQL to update (via Delete and Insert) records in the TNdbUser_UserGroup table
		//	 */
		//	sql += "DELETE FROM $DB$..TNdbUser_UserGroup WHERE UserID=" + DBConvert_Text(txtUserId.Text) + ";";
		//	for (int i=0; i < gridUserGroup.Items.Count; i++)
		//	{
		//		CheckBox selection = (CheckBox)gridUserGroup.Items[i].FindControl("chkSelect");
		//		if (selection.Checked)
		//		{
		//			sql += "INSERT INTO $DB$..TNdbUser_UserGroup (UserId, UserGroupId, UpdateDateTime) VALUES (";
		//			sql += DBConvert_Text(txtUserId.Text) + ", ";
		//			sql += DBConvert_Text(gridUserGroup.Items[i].Cells[1].Text) + ", d2i.dbo.FGetEasternTime());";
		//		}
		//	}

		//	sql = sql.Replace("$DB$", SqlAccess.SqlDB_UserData);

		//	SqlConnection con = new SqlConnection(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"]);
		//	con.Open();
		//	SqlTransaction trans = con.BeginTransaction("UpdatePdbUser");
		//	SqlCommand cmd = new SqlCommand(sql, con);
		//	cmd.CommandType = CommandType.Text;
		//	cmd.Transaction = trans;
		//	try
		//	{
		//		RowsAffected = cmd.ExecuteNonQuery();
		//		trans.Commit();
		//	}
		//	catch (SqlException ex)
		//	{
		//		trans.Rollback("UpdatePdbUser");
		//		MessageText_Set(TEXTTYPE_ERROR, 
		//			"Save command failed - Error Number " + ex.Number + " (" + ex.Message + ")");
		//		return false;
		//	}
		//	finally
		//	{
		//		con.Close();
		//	}

		//	switch (Mode)
		//	{
		//		case "Save" :
		//			MessageText_Set(TEXTTYPE_SUCCESS, "User account updated successfully.");
		//			break;

		//		case "SaveNew" :
		//			string msg  = "User '" + txtUserId.Text.Trim() + "' updated successfully.";
		//			MessageText_Set(TEXTTYPE_SUCCESS, msg);
		//			break;
		//	}
		//	return true;
		//}

		private bool Save_Update(string Mode)
		{
			// Validate/parse inputs
			//if (!int.TryParse(txtUserId.Text, out int userId))
			//{
			//    MessageText_Set(TEXTTYPE_ERROR, "Invalid UserId.");
			//    return false;
			//}

			string userId = txtUserId.Text.Trim();

			string name = txtUserName.Text?.Trim();
			string email = txtEmail.Text?.Trim();
			string regionValue = listRegion.SelectedValue?.Trim();

			// Adjust type based on your schema:
			// If UserLocationGroupId is INT:
			int? userLocationGroupId = null;
			if (!string.IsNullOrWhiteSpace(regionValue) && int.TryParse(regionValue, out int parsedRegion))
				userLocationGroupId = parsedRegion;

			// If it's not INT in your schema, change parameter type below to NVarChar and pass the raw string.

			string encryptedPassword = string.Empty;
			if (!string.IsNullOrWhiteSpace(txtPassword.Text))
			{
				encryptedPassword = NdbUser.Encrypt(
					txtPassword.Text.Trim(),
					Ndb8.Business.User.key,
					Ndb8.Business.User.iv
				);
			}

			// Trusted database name (identifier cannot be parameterized)
			string dbName = SqlAccess.SqlDB_UserData;

			// Build static SQL with parameters (no concatenation of user data)
			// Use COALESCE so password is updated only when provided (else remains unchanged)
			string updateAndDeleteSql = $@"


UPDATE [{dbName}]..[TNdbUser]
SET
    [Name] = @Name,
    [Password] = COALESCE(@Password, [Password]),
    [Email] = @Email,
    [UserLocationGroupId] = @UserLocationGroupId,
    [UpdateDateTime] = d2i.dbo.FGetEasternTime()
WHERE [UserId] = @UserId;

DELETE FROM [{dbName}]..[TNdbUser_UserGroup]
WHERE [UserId] = @UserId;

";

			string connectionString = System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"];

			try
			{
				using (var con = new SqlConnection(connectionString))
				{
					con.Open();
					using (var trans = con.BeginTransaction("UpdatePdbUser"))
					{
						// 1) Update user + delete all groups for user
						using (var cmd = new SqlCommand(updateAndDeleteSql, con, trans))
						{
							// Adjust sizes/types to match your schema
							cmd.Parameters.Add("@Name", SqlDbType.NVarChar, 200).Value =
								(object)name ?? DBNull.Value;

							// If Password column is VARBINARY, change type accordingly and pass the binary.


							cmd.Parameters.Add("@Password", SqlDbType.NVarChar, 256)
								.Value = string.IsNullOrEmpty(encryptedPassword)
									? (object)DBNull.Value
									: encryptedPassword;

							//cmd.Parameters.Add("@Password", SqlDbType.VarChar, 4000).Value = encryptedPassword;

							cmd.Parameters.Add("@Email", SqlDbType.NVarChar, 320).Value =
								(object)email ?? DBNull.Value;

							// If your column is NVARCHAR, change to NVarChar and pass regionValue instead.
							if (userLocationGroupId.HasValue)
								cmd.Parameters.Add("@UserLocationGroupId", SqlDbType.Int).Value = userLocationGroupId.Value;
							else
								cmd.Parameters.Add("@UserLocationGroupId", SqlDbType.Int).Value = DBNull.Value;

							cmd.Parameters.Add("@UserId", SqlDbType.NVarChar, 100).Value = (object)userId ?? DBNull.Value;

							cmd.ExecuteNonQuery();

							trans.Commit();
						}

						// 2) Reinsert selected groups safely
						// Prepare once; reuse the command inside the loop
						string insertSql = $@"
INSERT INTO [{dbName}]..[TNdbUser_UserGroup] (UserId, UserGroupId, UpdateDateTime)
VALUES (@UserId, @UserGroupId, d2i.dbo.FGetEasternTime());
";
						using (var insertCmd = new SqlCommand(insertSql, con, trans))
						{
							insertCmd.Parameters.Add("@UserId", SqlDbType.NVarChar, 100).Value = userId;
							var pGroup = insertCmd.Parameters.Add("@UserGroupId", SqlDbType.NVarChar, 100);


							for (int i = 0; i < gridUserGroup.Items.Count; i++)
							{
								var selection = (CheckBox)gridUserGroup.Items[i].FindControl("chkSelect");
								if (selection?.Checked == true)
								{
									// Expect an integer group ID in cell[1]; adjust parsing/type as needed
									string cellText = gridUserGroup.Items[i].Cells[1].Text?.Trim();
									if (int.TryParse(cellText, out int groupId))
									{
										pGroup.Value = cellText;
										//insertCmd.ExecuteNonQuery();
										//insertCmd.Parameters.Add("@UserGroupId", SqlDbType.NVarChar, 100).Value = cellText;
										insertCmd.ExecuteNonQuery();
									}



									else
									{
										// If not int in your schema, change parameter type above to NVarChar and pass raw text
										MessageText_Set(TEXTTYPE_ERROR, $"Invalid UserGroupId at row {i + 1}.");
										trans.Rollback("UpdatePdbUser");
										return false;
									}
								}
							}
						}

						//trans.Commit();
					}
				}

				switch (Mode)
				{
					case "Save":
						MessageText_Set(TEXTTYPE_SUCCESS, "User account updated successfully.");
						break;

					case "SaveNew":
						string msg = $"User '{txtUserId.Text.Trim()}' updated successfully.";
						MessageText_Set(TEXTTYPE_SUCCESS, msg);
						break;
				}

				return true;
			}
			catch (SqlException ex)
			{
				MessageText_Set(TEXTTYPE_ERROR, $"Save command failed - Error Number {ex.Number} ({ex.Message})");
				return false;
			}
		}

		private static string DBConvert_Text(string Text)
		{
			if (Text.Trim().Length > 0)
				return "'" + Text.Trim().Replace("'", "''") + "'";
			else
				return "NULL";
		}

		protected void gridUserGroup_SelectedIndexChanged(object sender, System.EventArgs e)
		{

		}
	}
}
