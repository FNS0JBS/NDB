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

namespace Ndb8.Web.Admin 
{
	/// <summary>
	/// Summary description for EditUserRole.
	/// </summary>
	public partial class EditUserGroup : PageBase {
		new protected Ndb8.Web.Header Header;

		AdminUserLookup AdminLookup = new AdminUserLookup();

		private string UserGroupId;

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
					if (Session["AdminListUserGroupSearchCriteria"] != null)
					{
						ViewState["AdminListUserGroupSearchCriteria"] = Session["AdminListUserGroupSearchCriteria"];
						Session.Remove("AdminListUserGroupSearchCriteria");
					}
					
					UserGroupId = Request.QueryString["Id"];

					if (UserGroupId == null)
					{
						Header.Title = "Add New User Group";
					}
					else
					{
						Header.Title = "Edit User Group";

						/*
						 * Initialize User Id, Name, Password, Email Address textboxes
						 */
						SqlDataReader dr = AdminLookup.GetUserGroup(UserGroupId);
						if (dr.HasRows)
						{
							if (dr.Read())
							{
								txtUserGroupId.Text = UserGroupId;
								txtUserGroupId.Enabled = false;
								if (!dr.IsDBNull(1)) txtDescription.Text = dr.GetString(1);
								if (!dr.IsDBNull(2)) chkEstimate.Checked = dr.GetBoolean(2);
							}
						}
						dr.Close();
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

		protected void ItemDataBound(object sender, DataGridItemEventArgs e) {
			DataGridItem item = e.Item;
			string backColor = (item.ItemType == ListItemType.Item) ? "white" : "#F7F7F7";
			if ((item.ItemType == ListItemType.Item) || (item.ItemType == ListItemType.AlternatingItem)) {

				item.Attributes.Add("onmouseover", "this.style.backgroundColor='#738A9C';this.style.color='#F7F7F7';this.style.cursor='pointer'");
				item.Attributes.Add("onmouseout", "this.style.backgroundColor='" + backColor + "';this.style.color='#4A3C8C'");
				//item.Attributes.Add("onclick", "window.location.href='getsubmission.aspx?id=" + item.Cells[0].Text + "&form=" + item.Cells[2].Text.Trim() + "&version=" + item.Cells[3].Text.Trim() + "'");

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

		protected void ButtonSave_Click(object sender, System.EventArgs e)
		{
			if (txtUserGroupId.Enabled)
			{
				/*
				 * Switching from Add New to Edit Existing mode
				 */
				if (Save_Insert("Save"))
				{
					txtUserGroupId.Enabled = false;
					Header.Title = "Edit User Group";
				}
			}
			else
			{
				/*
				 * Remaining in Edit Existing mode
				 */
				if (Save_Update("Save"))
				{
					Header.Title = "Edit User Group";
				}
			}
		}

		protected void ButtonSaveNew_Click(object sender, System.EventArgs e)
		{
			if (txtUserGroupId.Enabled)
			{
				/*
				 * Remaining in Add New mode
				 */
				if (Save_Insert("SaveNew")) 
				{
					ClearFields();
					Header.Title = "Add New User Group";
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
					Header.Title = "Add New User Group";
				}
			}
		}

		protected void ButtonCancel_Click(object sender, System.EventArgs e)
		{
			Response.Redirect("ListUserGroup.aspx?" + ViewState["AdminListUserGroupSearchCriteria"]);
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

		private void ClearFields()
		{
			txtUserGroupId.Text = "";
			txtUserGroupId.Enabled = true;
			txtDescription.Text = "";
			chkEstimate.Checked = false;
		}

		private bool Save_Insert(string Mode)
		{
			string sql; 
			int RowsAffected;

			sql = "INSERT INTO TUserGroup (UserGroupId, Description, ShowEstimate, UpdateDateTime) VALUES (";
			sql += DBConvert_Text(txtUserGroupId.Text) + ", ";
			sql += DBConvert_Text(txtDescription.Text) + ", ";
			sql += (chkEstimate.Checked ? "1" : "0") + ", d2i.dbo.FGetEasternTime())";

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
				switch (ex.Number)
				{
					case 2627:
						MessageText_Set(TEXTTYPE_ERROR, 
							"Save command failed - User Group ID '" + txtUserGroupId.Text.Trim() + "' already exists!");
						return false;

					default:
						MessageText_Set(TEXTTYPE_ERROR, 
							"Save command failed - Error Number " + ex.Number + " (" + ex.Message + ")");
						return false;
				}
			}
			finally
			{
				con.Close();
			}

			switch (Mode)
			{
				case "Save" : 
					MessageText_Set(TEXTTYPE_SUCCESS, "User Group saved successfully.");
					break;

				case "SaveNew" :
					string msg  = "User Group '" + txtUserGroupId.Text.Trim() + "' saved successfully.";
					MessageText_Set(TEXTTYPE_SUCCESS, msg); 
					break;
			}
			return true;
		}

		private bool Save_Update(string Mode)
		{
			string sql; 
			int RowsAffected;

			
			sql = "UPDATE TUserGroup SET Description=" + DBConvert_Text(txtDescription.Text) + ", ";
			sql +=                 "ShowEstimate=" + (chkEstimate.Checked ? "1" : "0") + ", ";
			sql +=                 "UpdateDateTime=d2i.dbo.FGetEasternTime() ";
			sql +=                 "WHERE UserGroupId=" + DBConvert_Text(txtUserGroupId.Text) + ";";
	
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
					"Save command failed - Error Number " + ex.Number + " (" + ex.Message + ")");
				return false;
			}
			finally
			{
				con.Close();
			}

			switch (Mode)
			{
				case "Save" :
					MessageText_Set(TEXTTYPE_SUCCESS, "User Group updated successfully.");
					break;

				case "SaveNew" :
					string msg  = "User Group '" + txtUserGroupId.Text.Trim() + "' updated successfully.";
					MessageText_Set(TEXTTYPE_SUCCESS, msg);
					break;
			}
			return true;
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
