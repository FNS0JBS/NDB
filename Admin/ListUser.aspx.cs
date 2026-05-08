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

namespace Ndb8.Web.Admin 
{
	/// <summary>
	/// Summary description for ListUser.
	/// </summary>
	public partial class ListUser : PageBase {

		protected System.Web.UI.WebControls.Label lblGrid;
	
		AdminUserLookup AdminLookup = new AdminUserLookup();

		private const byte TEXTTYPE_INSTRUCTION = 0;
		private const byte TEXTTYPE_SUCCESS = 1;
		private const byte TEXTTYPE_ERROR = 2;

		protected void Page_Load(object sender, System.EventArgs e) 
		{
			if (IsSignIn) 
			{
				if (!IsPostBack)
				{
					UserGroup_Load();
					Region_Load();

//					DataSet ds = AdminLookup.GetAdminUsers();
//					ViewState["AdminUsers"] = ds;

//					if (NdbUser.Contractor || NdbUser.HQSecurityAdmin)
//					{
//						Region_Load();
//					}
//					else
//					{
//						lblRegion.Visible = false;
//						listRegion.Visible = false;
//					}

					/*
					 * If any of the following Request.QueryString values exists,
					 * then we are returning to this page from EditUser.aspx.
					 * Set this page so it appears the same as before transferring to EditUser.aspx.
					 */					
					bool SearchInit = false;
					if (Request.QueryString["UserId"] != null)
					{
						txtUserId.Text = Request.QueryString["UserId"];
						SearchInit = true;
					}
					if (Request.QueryString["Name"] != null)
					{
						txtUserName.Text = Request.QueryString["Name"];
						SearchInit = true;
					}
					if (Request.QueryString["UserGroupId"] != null)
					{
						listUserGroup.SelectedValue = Request.QueryString["UserGroupId"];
						SearchInit = true;
					}
					if (Request.QueryString["UserLocationGroupId"] != null)
					{
						listRegion.SelectedValue = Request.QueryString["UserLocationGroupId"];
						SearchInit = true;
					}
					if (Request.QueryString["SelectAllUsers"] != null)
					{
						/*
						 * If app. user searches for all users on this page and then transfer to
						 * another user edit page (EditUser.aspx or ResetPassword.aspx), the
						 * SelectAllUsers querystring will be present when returning to this page.
						 * The presence of this querystring indicates that we are returning to 
						 * this page from a previous user edit page and should display all users.
						 */
						SearchInit = true;
					}
					if (SearchInit)
					{
						BuildSearchSQL();
						if (Request.QueryString["CurrentPageIndex"] != null)
						{
							gridUser.CurrentPageIndex = Int32.Parse(Request.QueryString["CurrentPageIndex"]);
							Session["AdminListUserSearchCriteria"] += "&CurrentPageIndex=" + gridUser.CurrentPageIndex;
						}
						UpdateGrid();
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
			this.gridUser.ItemCommand += new System.Web.UI.WebControls.DataGridCommandEventHandler(this.gridUser_ItemCommand);

		}
		#endregion



		protected void ItemDataBound(object sender, DataGridItemEventArgs e) {
			DataGridItem item = e.Item;
			string backColor = (item.ItemType == ListItemType.Item) ? "white" : "#F7F7F7";
			if ((item.ItemType == ListItemType.Item) || (item.ItemType == ListItemType.AlternatingItem)) {
				LinkButton lbEdit = (LinkButton)e.Item.FindControl("linkbuttonEdit");
				LinkButton lbDelete = (LinkButton)e.Item.FindControl("linkbuttonDelete");
				LinkButton lbResetPassword = (LinkButton)e.Item.FindControl("linkbuttonResetPassword");
				Label lblAdminAction = (Label)e.Item.FindControl("lblAdminAction");
				if ((e.Item.Cells[1].Text.ToUpper() == "FALSE") ||     //TNdbUser.Active = False
					(Int32.Parse(e.Item.Cells[2].Text) >= 60))		   //DaysSinceLastLogin >= 60
				{
					e.Item.Cells[8].ForeColor = Color.SlateGray;	   //grey out User Id
					e.Item.Cells[9].ForeColor = Color.SlateGray;	   //grey out User Name
					e.Item.Cells[10].ForeColor = Color.SlateGray;	   //grey out Email
					lbEdit.Enabled = false;
					lbEdit.Text = " ";
					lbEdit.Width = 34;
					lbDelete.Text = "Enable";
					lbDelete.CommandArgument = "Enable";
					lbDelete.Attributes.Add("onClick", "return ConfirmEnable();");
					lbResetPassword.Enabled = false;
					lbResetPassword.Text = " ";
					//lbResetPassword.Width = 108;
				}
				else
				{
					lbDelete.Text = "Disable";
					lbDelete.CommandArgument = "Disable";
					lbDelete.Attributes.Add("onClick", "return ConfirmDisable();");

					//if ((e.Item.Cells[4].Text.ToUpper() == "TRUE") &&  //TNdbUser.AdminPasswordReset = true
					//	  (e.Item.Cells[6].Text == "2"))	             //TNdbPasswordAdminHistory.Action = PasswordReset
					if (e.Item.Cells[6].Text == "2")	               //TNdbPasswordAdminHistory.Action = PasswordReset
					{
						lblAdminAction.Text = "<br>Password reset by " + e.Item.Cells[5].Text + ", " + Convert.ToDateTime(e.Item.Cells[7].Text).ToString("MM/dd/yyyy HH:mmtt");
					}
					else if ((e.Item.Cells[1].Text.ToUpper() == "TRUE") &&	//TNdbUser.Active = true
						     (Int32.Parse(e.Item.Cells[2].Text) < 60) &&	//DaysSinceLastLogin < 60
							 (Int32.Parse(e.Item.Cells[3].Text) >= 60) &&	//Password Age >= 60
							 (e.Item.Cells[6].Text == "1"))					//TNdbPasswordAdminHistory.Action = Enable
					{
						lblAdminAction.Text = "<br>Enabled by " + e.Item.Cells[5].Text + ", " + Convert.ToDateTime(e.Item.Cells[7].Text).ToString("MM/dd/yyyy HH:mmtt");
					}
				}


				/*
				 * Show the Reset Password link only for admin. user 
				 */
//				if (!AdminLookup.IsUserAdmin(e.Item.Cells[1].Text))
//				{
//					lbResetPassword.Enabled = false;
//					lbResetPassword.Text = " ";
//				}
////				bool IsAdminUser = false;
////				DataSet ds = (DataSet)ViewState["AdminUsers"];
////				for (int i = 0; i < ds.Tables[0].Rows.Count; i++)
////				{
////					if (ds.Tables[0].Rows[i][0].ToString() == e.Item.Cells[1].Text)
////					{
////						IsAdminUser = true;
////						break;
////					}
////				}
////				if (!IsAdminUser)
////				{
////					lbResetPassword.Enabled = false;
////					lbResetPassword.Text = " ";
////				}

//				switch (e.Item.Cells[1].Text.ToUpper())
//				{
//					case "TRUE":  lbDelete.Text = "Disable";
//								  lbDelete.CommandArgument = "Disable";
//								  lbDelete.Attributes.Add("onClick", "return ConfirmDisable();");
//						          break;
//					case "FALSE": e.Item.Cells[2].ForeColor = Color.SlateGray;
//						          e.Item.Cells[3].ForeColor = Color.SlateGray;
//								  e.Item.Cells[4].ForeColor = Color.SlateGray;
//						          //e.Item.Cells[4].ForeColor = Color.DarkGray;
//								  lbEdit.Enabled = false;
//								  lbEdit.Text = " ";
//								  lbResetPassword.Enabled = false;
//								  lbResetPassword.Text = " ";
//								  lbResetPassword.Width = 108;
//								  lbDelete.Text = "Enable";
//						          lbDelete.CommandArgument = "Enable";
//								  lbDelete.Attributes.Add("onClick", "return ConfirmEnable();");
//						          break;
//				}
				//item.Attributes.Add("onmouseover", "this.style.backgroundColor='#738A9C';this.style.color='#F7F7F7';this.style.cursor='pointer'");
				//item.Attributes.Add("onmouseout", "this.style.backgroundColor='" + backColor + "';this.style.color='#4A3C8C'");
			}
		}

		protected void ItemCreated(object sender, DataGridItemEventArgs e) {
			/*
			Char[] delimiter = new Char[] {','};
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

		protected void listUserGroup_SelectedIndexChanged(object sender, System.EventArgs e)
		{
			//MessageText_Set(TEXTTYPE_INSTRUCTION, "");
		}

		protected void PageIndexChange(object sender, DataGridPageChangedEventArgs e) 
		{
			//MessageText_Set(TEXTTYPE_INSTRUCTION, "");

			gridUser.CurrentPageIndex = e.NewPageIndex;
			string criteria = (String)Session["AdminListUserSearchCriteria"];
			if (criteria == "")
			{
				Session["AdminListUserSearchCriteria"] += "CurrentPageIndex=" + e.NewPageIndex;
			}
			else
			{
				int position = criteria.IndexOf("CurrentPageIndex=");
				if (position == -1)
				{
					Session["AdminListUserSearchCriteria"] += "&CurrentPageIndex=" + e.NewPageIndex;
				}
				else
				{
					/*
					 * Session variable already contains CurrentPageIndex value.  
					 * Replace old CurrentPageIndex value with current page index.
					 */
					criteria = criteria.Substring(0, position + "CurrentPageIndex=".Length);
					Session["AdminListUserSearchCriteria"] = criteria + e.NewPageIndex;
				}
			}
			UpdateGrid();
		}

		protected void ButtonAdd_Click(object sender, System.EventArgs e)
		{
			Response.Redirect("EditUser.aspx");
		}

		protected void ButtonClear_Click(object sender, System.EventArgs e)
		{
			txtUserId.Text = "";
			txtUserName.Text = "";
			listUserGroup.ClearSelection();
			listRegion.ClearSelection();
			lblNoUserFound.Visible = false;
			lblMessage.Text = "";
			gridUser.Visible = false;
		}

		protected void ButtonSearch_Click(object sender, System.EventArgs e)
		{
			//MessageText_Set(TEXTTYPE_INSTRUCTION, "");
			gridUser.CurrentPageIndex = 0;
			BuildSearchSQL();
			UpdateGrid();
		}

		private bool Delete_User(string UserId)
		{
			string sql; 
			int RowsAffected;

			UserId = DBConvert_Text(UserId);
			sql  = "DELETE TNdbUser_UserGroup WHERE UserId = " + UserId + ";";
			sql += "DELETE TNdbUser_Preference WHERE UserId = " + UserId + ";";
			sql += "DELETE TNdbUser_Report WHERE UserId = " + UserId + ";";
			sql += "DELETE TUserShortcut WHERE UserId = " + UserId + ";";
			sql += "DELETE TUserReport WHERE UserId = " + UserId + ";";
			//sql += "DELETE TUser_Program_Form WHERE UserId = " + UserId + ";";
			sql += "DELETE TNdbUser WHERE UserId = " + UserId;
	
			SqlConnection con = new SqlConnection(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"]);
			con.Open();
			SqlTransaction trans = con.BeginTransaction("DeleteUser");
			SqlCommand cmd = new SqlCommand(sql, con);
			cmd.CommandType = CommandType.Text;
			cmd.Transaction = trans;
			try
			{
				RowsAffected = cmd.ExecuteNonQuery();
				trans.Commit();
			}
			catch (SqlException ex)
			{
				trans.Rollback();
				MessageText_Set(TEXTTYPE_ERROR, 
					"Delete command failed - Error Number " + ex.Number + " (" + ex.Message + ")");
				return false;
			}
			finally
			{
				con.Close();
			}

			MessageText_Set(TEXTTYPE_SUCCESS, "User '" + UserId + "' deleted successfully.");
			UpdateGrid();
			return true;
		}

//		//***Use the following event handler if having the DataGrid's Property Builder create
//		//***the Delete button
//		protected void gridUser_Delete(object source, DataGridCommandEventArgs e)
//		{
//			int rowToDelete = e.Item.ItemIndex;
//			string UserId = gridUser.Items[rowToDelete].Cells[0].Text;
//			Delete_User(UserId);
//		}


		private bool Disable_User(string UserId)
		{
			string sql; 
			int RowsAffected;

			UserId = DBConvert_Text(UserId);

			sql  = "UPDATE $DB$..TNdbUser SET Active = 0 WHERE UserId = " + UserId + ";";
			//
			sql += "INSERT INTO $DB$..TNdbPasswordAdminHistory ";
			sql += "VALUES " ;
			sql += "(" + UserId + ",";
			sql += "'" + NdbUser.UserId.ToUpper() + "',";
			sql += "0, d2i.dbo.FGetEasternTime())";

			sql = sql.Replace("$DB$", SqlAccess.SqlDB_UserData);
	
			SqlConnection con = new SqlConnection(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"]);
			con.Open();
			SqlCommand cmd = new SqlCommand(sql, con);
			cmd.CommandType = CommandType.Text;
			try
			{
				RowsAffected = cmd.ExecuteNonQuery();
			}
			catch (SqlException ex)
			{
				MessageText_Set(TEXTTYPE_ERROR, 
					"Disable command failed - Error Number " + ex.Number + " (" + ex.Message + ")");
				return false;
			}
			finally
			{
				con.Close();
			}

			MessageText_Set(TEXTTYPE_SUCCESS, "User '" + UserId + "' disabled successfully.");
			UpdateGrid();
			return true;
		}


		private bool Enable_User(string UserId)
		{
			string sql; 
			int RowsAffected;

			UserId = DBConvert_Text(UserId);

			sql  = "UPDATE $DB$..TNdbUser SET Active = 1, LoginDateTime = d2i.dbo.FGetEasternTime() ";
			sql += "WHERE UserId = " + UserId + ";";
			//
			sql += "INSERT INTO $DB$..TNdbPasswordAdminHistory ";
			sql += "VALUES " ;
			sql += "(" + UserId + ",";
			sql += "'" + NdbUser.UserId.ToUpper() + "',";
			sql += "1, d2i.dbo.FGetEasternTime())";

			sql = sql.Replace("$DB$", SqlAccess.SqlDB_UserData);
	
			SqlConnection con = new SqlConnection(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"]);
			con.Open();
			SqlCommand cmd = new SqlCommand(sql, con);
			cmd.CommandType = CommandType.Text;
			try
			{
				RowsAffected = cmd.ExecuteNonQuery();
			}
			catch (SqlException ex)
			{
				MessageText_Set(TEXTTYPE_ERROR, 
					"Enable command failed - Error Number " + ex.Number + " (" + ex.Message + ")");
				return false;
			}
			finally
			{
				con.Close();
			}

			MessageText_Set(TEXTTYPE_SUCCESS, "User '" + UserId + "' enabled successfully.");
			UpdateGrid();
			return true;
		}

		protected void gridUser_ItemCommand (object sender, DataGridCommandEventArgs e)
		{
			string UserId = "";

			if (e.Item.ItemIndex >= 0)
			{
				UserId = gridUser.Items[e.Item.ItemIndex].Cells[0].Text;
			}

			switch (e.CommandName)
			{
				case "Edit":  
					        /*
							 * Need to use Response.Redirect() instead of Server.Transfer()
							 * so that Request.Path can correctly reflect "EditUser.aspx"
							 * in the IsSignIn() function.
							 */
							//Server.Transfer("EditUser.aspx?Id=" + UserId);		
							Response.Redirect("EditUser.aspx?Id=" + UserId);
							break;
				case "Delete":  
					        if ((String)e.CommandArgument == "Enable")
							   Enable_User(UserId);
					        else if ((String)e.CommandArgument == "Disable")
                               Disable_User(UserId);
							//Delete_User(UserId);								
							break;
				case "ResetPassword":  
					        /*
							 * Need to use Response.Redirect() instead of Server.Transfer()
							 * so that Request.Path can correctly reflect "ResetPassword.aspx"
							 * in the IsSignIn() function.
							 */
							//Server.Transfer("ResetPassword.aspx?Id=" + UserId); 
							Response.Redirect("ResetPassword.aspx?Id=" + UserId);
							break;
			}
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

		private void Region_Load()
		{
			SqlDataReader dr = AdminLookup.GetUserLocationGroup(true);
			while (dr.Read())
			{
				listRegion.Items.Add(new ListItem(dr.GetString(1), dr.GetInt32(0).ToString()));
			}
//			if (NdbUser.Contractor || NdbUser.HQSecurityAdmin)
//			{
//				while (dr.Read())
//				{
//					listRegion.Items.Add(new ListItem(dr.GetString(1), dr.GetInt32(0).ToString()));
//				}
//			}
//			else if (NdbUser.RegionAdmin)
//			{
//				/*
//				 * If login user is a Region Administrator, show only the Region Admin's
//				 * own region in the Region drop down list.
//				 */
//				while (dr.Read())
//				{
//					if (dr.GetInt16(0) == NdbUser.RegionId)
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
				ds = AdminLookup.GetUserGroup(true);
			}
			else
			{
				ds = AdminLookup.GetUserGroup_HQAdmin(true);
			}
//			else if (NdbUser.HQSecurityAdmin)
//			{
//				ds = AdminLookup.GetUserGroup_HQAdmin(true);
//			}
//			else if (NdbUser.RegionSecurityAdmin)
//			{
//				ds = AdminLookup.GetUserGroup_RegionAdmin(true);
//			}
			listUserGroup.DataSource = ds.Tables[0].DefaultView;
			listUserGroup.DataValueField = "UserGroupId";
			listUserGroup.DataTextField = "Description";
			listUserGroup.DataBind();
		}

		private void BuildSearchSQL()
		{
//			string sql =  "SELECT DISTINCT U.UserId, U.Name, U.Email, U.Active, ";
//			sql += "DATEDIFF(day, ISNULL(U.LoginDateTime, d2i.dbo.FGetEasternTime()), d2i.dbo.FGetEasternTime()) AS DaysSinceLastLogin ";
//			sql += "FROM TNdbUser U INNER JOIN TNdbUser_UserGroup UUG ";
//			sql += "ON U.UserId = UUG.UserId";
			string sql =  "SELECT DISTINCT U.UserId, U.Name, U.Email, U.Active, ";
			       sql +=                 "DATEDIFF(day, ISNULL(U.LoginDateTime, d2i.dbo.FGetEasternTime()), d2i.dbo.FGetEasternTime()) AS DaysSinceLastLogin, ";
			       sql +=                 "DATEDIFF(day, ISNULL(U.PasswordStartDate, d2i.dbo.FGetEasternTime()), d2i.dbo.FGetEasternTime()) AS PasswordAge, ";
			       sql +=                 "U.AdminPasswordReset, ";
			       sql +=                 "Y.AdminName, Y.Action AS AdminAction, Y.UpdateDateTime AS AdminTimestamp ";
			       sql += "FROM TNdbUser U ";
			       sql +=       "INNER JOIN TNdbUser_UserGroup UUG ON U.UserId = UUG.UserId ";
			       sql +=       "LEFT JOIN ";
			       sql +=       "(SELECT PAH.UserId, U.Name AS AdminName, PAH.Action, PAH.UpdateDateTime ";
			       sql +=        "FROM TNdbPasswordAdminHistory PAH ";
			       sql +=             "INNER JOIN "; 
				   sql +=             "(SELECT UserId, MAX(UpdateDateTime) AS UpdateDateTime "; 
			       sql +=              "FROM TNdbPasswordAdminHistory ";
			       //sql +=              "WHERE Action = 2 ";		//get most recent admin password reset
			       sql +=              "GROUP BY UserId ";
			       sql +=             ") X ON X.UserId = PAH.UserId ";
			       sql +=                 "AND X.UpdateDateTime = PAH.UpdateDateTime ";
			       sql +=             "INNER JOIN TNdbUser U ";
			       sql +=                        "ON U.UserId = PAH.AdminUserId ";
                   sql +=        "WHERE d2i.dbo.FGetEasternTime() BETWEEN PAH.UpdateDateTime AND DATEADD(hh, 12, PAH.UpdateDateTime) ";
			       sql +=       ") Y ON Y.UserId = U.UserId ";
					    
			string sqlWhere = "";
			string QueryString = "";

			if (txtUserId.Text.Trim() != "")
			{
				sqlWhere = " AND U.UserId LIKE '%" + txtUserId.Text.Trim().Replace("'", "''") + "%'";
				QueryString = "UserId=" + txtUserId.Text.Trim();
			}

			if (txtUserName.Text.Trim() != "")
			{
				sqlWhere += " AND U.Name LIKE '%" + txtUserName.Text.Trim().Replace("'", "''") + "%'";
				if (sqlWhere != "")
					QueryString += "&Name=" + txtUserName.Text.Trim();
				else
					QueryString += "Name=" + txtUserName.Text.Trim();
			}

			if ((listUserGroup.SelectedItem.Text != "") &&
				(listUserGroup.SelectedItem.Text != "--- All ---"))
			{
				sqlWhere += " AND UUG.UserGroupId = " + DBConvert_Text(listUserGroup.SelectedValue);
				if (sqlWhere != "")
					QueryString += "&UserGroupId=" + listUserGroup.SelectedValue;
				else
					QueryString = "UserGroupId=" + listUserGroup.SelectedValue;
			}
			else if (!NdbUser.Contractor)
			{
				/*
				 * If user is not an AcuSys contractor, then restrict this admin. user
				 * from viewing users who are AcuSys contractors.
				 */
				sqlWhere += " AND UUG.UserGroupId <> '" + Ndb8.Common.UserGroupId.UserGroupId_AcuSysContractor + "'";

//				/*
//				 * If user is not an AcuSys Contractor but a HQ. Admin. and/or a Regional
//				 * Admin., then restrict the users that can be viewed by this admin. based
//				 * on admin's level.  By default, AcuSys Contractor can view all users.
//				 */
//				if (NdbUser.HQSecurityAdmin)
//				{
//					//sqlWhere += " AND UUG.UserGroupId <> '90'";
//					sqlWhere += " AND UUG.UserGroupId <> '" + Ndb8.Common.UserGroupId.UserGroupId_AcuSysContractor + "'";
//				}
//				else if (NdbUser.RegionSecurityAdmin)
//				{
//					//sqlWhere += " AND UUG.UserGroupId IN ('30','85')";
//					sqlWhere += " AND UUG.UserGroupId IN ('" + Ndb8.Common.UserGroupId.UserGroupId_Production + "',";
//					sqlWhere +=                          "'" + Ndb8.Common.UserGroupId.UserGroupId_SecurityAdmin + "')";
//				}
			}

			if (listRegion.Visible)
			{
				if ((listRegion.SelectedItem.Text != "") &&
					(listRegion.SelectedItem.Text != "--- All ---"))
				{
					sqlWhere += " AND U.UserLocationGroupId = " + listRegion.SelectedValue;
					if (sqlWhere != "")
						QueryString += "&UserLocationGroupId=" + listRegion.SelectedValue;
					else
						QueryString += "UserLocationGroupId=" + listRegion.SelectedValue;
				}
			}

//			if (NdbUser.Contractor || NdbUser.HQSecurityAdmin)
//			{
//				sql += sqlWhere;
//			}
//			else if (NdbUser.RegionSecurityAdmin)
//			{
//				sql += sqlWhere + " AND U.UserLocationGroupId = '" + NdbUser.UserLocationGroupId.ToString() + "'";
//			}
			if (sqlWhere.Length > 0)
			{
				sql += " WHERE" + sqlWhere.Substring(4);
			}
			sql += " ORDER BY U.UserId";

			ViewState["SearchSQL"] = sql;

			if (QueryString == "")
				Session["AdminListUserSearchCriteria"] = "SelectAllUsers=true";
			else
				Session["AdminListUserSearchCriteria"] = QueryString;

			
//			if (sqlWhere != "")
//			{
//				if (NdbUser.Contractor || NdbUser.HQAdmin) 
//				{
//					sql += sqlWhere;
//				}
//				else if (NdbUser.RegionAdmin)
//				{
//					sql += sqlWhere + " AND U.UserLocationGroupId = '" + NdbUser.UserLocationGroupId.ToString() + "'";
//				}
//
//				sql += " ORDER BY U.UserId";
//				ViewState["SearchSQL"] = sql;
//				Session["AdminListUserSearchCriteria"] = QueryString;
//			}
//			else
//			{
//				ViewState["SearchSQL"] = "";
//			}
		}

		private void UpdateGrid()
		{
			try
			{
				string sql = (string)ViewState["SearchSQL"];
				if (sql.Length > 0)
				{
					DataSet ds = AdminLookup.GetUserBySearch(sql);

					/*
					 * This procedure can be invoked to reload the User Group grid
					 * after a User Group row is deleted.  The deletion of a row can
					 * decrease the grid's page count.  Determine if the current
					 * page index points to a page that no longer exists; if so, reset
					 * the grid's CurrentPageIndex to the first page.
					 */
					int RowCount = ds.Tables[0].Rows.Count; 
					int GridPageCount = (RowCount / gridUser.PageSize) +
						(((RowCount % gridUser.PageSize) > 0) ? 1 : 0);
					if (GridPageCount < (gridUser.CurrentPageIndex+1))
					{
						gridUser.CurrentPageIndex = 0;
					}

					if (ds.Tables[0].Rows.Count > 0)
					{
						gridUser.DataSource = ds.Tables[0].DefaultView;
						gridUser.DataBind();
						gridUser.Visible = true;
						lblNoUserFound.Visible = false;
					}
					else
					{
						gridUser.Visible = false;
						lblNoUserFound.Visible = true;
					}
				}
			}
			catch (Exception e)
			{
				MessageText_Set(TEXTTYPE_ERROR, "Search command failed - " + e.Message);
			}
		}

		private static string DBConvert_Text(string Text)
		{
			if (Text.Trim().Length > 0)
				return "'" + Text.Trim().Replace("'", "''") + "'";
			else
				return "NULL";
		}
	}
}
