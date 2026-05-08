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

namespace Ndb8.Web.Admin {
	/// <summary>
	/// Summary description for ListUserRole.
	/// </summary>
	public partial class ListUserGroup : PageBase {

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
					if (Request.QueryString["CurrentPageIndex"] != null)
					{
						/*
						 * Returning to this page from EditUserGroup.aspx.
						 * Set this page so it appears the same as before transferring to EditUserGroup.aspx.
						 */
						gridUserGroup.CurrentPageIndex = Int32.Parse(Request.QueryString["CurrentPageIndex"]);
						Session["AdminListUserGroupSearchCriteria"] = "CurrentPageIndex=" + gridUserGroup.CurrentPageIndex;
					}

					UpdateGrid();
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
			this.gridUserGroup.ItemCommand += new System.Web.UI.WebControls.DataGridCommandEventHandler(this.gridUserGroup_ItemCommand);

		}
		#endregion

		protected void ItemDataBound(object sender, DataGridItemEventArgs e) {
			DataGridItem item = e.Item;

			string backColor = (item.ItemType == ListItemType.Item) ? "white" : "#F7F7F7";
			if ((item.ItemType == ListItemType.Item) || (item.ItemType == ListItemType.AlternatingItem)) {
				LinkButton lb = (LinkButton)e.Item.FindControl("linkbuttonDelete");
				lb.Attributes.Add("onClick", "return ConfirmDelete();");
				//item.Attributes.Add("onmouseover", "this.style.backgroundColor='#738A9C';this.style.color='#F7F7F7';this.style.cursor='pointer'");
				//item.Attributes.Add("onmouseout", "this.style.backgroundColor='" + backColor + "';this.style.color='#4A3C8C'");

//				string UserGroupId = item.Cells[0].Text;
//				if (UserGroupId == "Contractor")
//				{
//					HyperLink linkDelete = (HyperLink)item.FindControl("linkDelete");
//					linkDelete.Visible = false;
//				}
//				if (UserGroupId == "HQUser")
//				{
//					HyperLink linkDelete = (HyperLink)item.FindControl("linkDelete");
//					linkDelete.Enabled = false;
//				}
			}
		}

		protected void ItemCreated(object sender, DataGridItemEventArgs e) {

			Char[] delimiter = new Char[] {','};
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

//		protected void gridUserGroup_Delete(object source, DataGridCommandEventArgs e)
//		{
//			int rowToDelete = e.Item.ItemIndex;
//			string UserGroupId = gridUserGroup.Items[rowToDelete].Cells[0].Text;
//			string UserGroupDesc = gridUserGroup.Items[rowToDelete].Cells[1].Text;
//			if (AdminLookup.IsUserGroupInUse(UserGroupId))
//			{
//				//string msg = "User Group '" + UserGroupId + "' cannot be deleted.<br>There are user(s) currently assinged to this group.";
//				string msg = "User Group '" + UserGroupDesc + "' cannot be deleted.\n\nThere are user(s) currently assinged to this group.";
//				MessageText_Set(TEXTTYPE_ERROR, msg);
//			}
//			else
//			{
//				Delete_UserGroup(UserGroupId);
//			}
//		}

		protected void gridUserGroup_ItemCommand (object sender, DataGridCommandEventArgs e)
		{
			string UserGroupId = "";
			string UserGroupDesc = "";

			if (e.Item.ItemIndex >= 0)
			{
				UserGroupId = gridUserGroup.Items[e.Item.ItemIndex].Cells[0].Text;
				UserGroupDesc = gridUserGroup.Items[e.Item.ItemIndex].Cells[1].Text;
			}

			switch (e.CommandName)
			{
				case "Edit"   :  
					    Response.Redirect("EditUserGroup.aspx?Id=" + UserGroupId);
						break;

				case "Delete" :  
						if (AdminLookup.IsUserGroupInUse(UserGroupId))
						{
							string msg = "User Group '" + UserGroupDesc + "' cannot be deleted.\n\nThere are user(s) currently assinged to this group.";
							MessageText_Set(TEXTTYPE_ERROR, msg);
						}
						else
						{
							Delete_UserGroup(UserGroupId);
						}
						break;
			}
		}

		protected void PageIndexChange(object sender, DataGridPageChangedEventArgs e) 
		{
			gridUserGroup.CurrentPageIndex = e.NewPageIndex;
			Session["AdminListUserGroupSearchCriteria"] = "CurrentPageIndex=" + e.NewPageIndex;
			UpdateGrid();
		}

		protected void ButtonAdd_Click(object sender, System.EventArgs e)
		{
			Response.Redirect("EditUserGroup.aspx");
		}

		private bool Delete_UserGroup(string UserGroupId)
		{
			string sql; 
			int RowsAffected;

			sql = "DELETE TUserGroup WHERE UserGroupId = " + DBConvert_Text(UserGroupId);
	
			/*
			 * Delete user group from the Pdb database
			 */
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
					"Delete command failed - Error Number " + ex.Number + " (" + ex.Message + ")");
				return false;
			}
			finally
			{
				con.Close();
			}
//			/*
//			 * Delete user group from the P1 database
//			 */
//			con = new SqlConnection(System.Configuration.ConfigurationSettings.AppSettings["Ndb8.DataAccess.P1ConnectionString"]);
//			con.Open();
//			cmd = new SqlCommand(sql, con);
//			cmd.CommandType = CommandType.Text;
//			try
//			{
//				RowsAffected = cmd.ExecuteNonQuery();
//			}
//			catch (SqlException ex)
//			{
//				MessageText_Set(TEXTTYPE_ERROR, 
//					"Delete command failed - Error Number " + ex.Number + " (" + ex.Message + ")");
//				return false;
//			}
//			finally
//			{
//				con.Close();
//			}

			MessageText_Set(TEXTTYPE_SUCCESS, "User Group '" + UserGroupId + "' deleted successfully.");
			UpdateGrid();
			return true;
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

		private void UpdateGrid() 
		{
			try
			{
				DataSet ds = AdminLookup.GetUserGroup();

				/*
				 * This procedure can be invoked to reload the User Group grid
				 * after a User Group row is deleted.  The deletion of a row can
				 * decrease the grid's page count.  Determine if the current
				 * page index points to a page that no longer exists; if so, reset
				 * the grid's CurrentPageIndex to the first page.
				 */
				int RowCount = ds.Tables[0].Rows.Count; 
				int GridPageCount = (RowCount / gridUserGroup.PageSize) +
					(((RowCount % gridUserGroup.PageSize) > 0) ? 1 : 0);
				if (GridPageCount < (gridUserGroup.CurrentPageIndex+1))
				{
					gridUserGroup.CurrentPageIndex = 0;
				}
				gridUserGroup.DataSource = ds.Tables[0].DefaultView;
				gridUserGroup.DataBind();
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
