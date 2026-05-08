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

using Ndb8.Business;

namespace Ndb8.Web.Agency {
	/// <summary>
	/// Summary description for AgencySearch.
	/// </summary>
	public partial class AgencySearch : PageBase {

		/*
		protected System.Web.UI.WebControls.TextBox txtAgencyId;
		protected System.Web.UI.WebControls.TextBox txtName;
		protected System.Web.UI.WebControls.DropDownList agencyTypeList;
		protected System.Web.UI.WebControls.TextBox txtAgencyParent;
		protected System.Web.UI.WebControls.DropDownList regionList;
		protected System.Web.UI.WebControls.DropDownList stateList;
		protected System.Web.UI.WebControls.DropDownList programList;
		protected System.Web.UI.WebControls.Button ButtonSearch;
		protected System.Web.UI.WebControls.Button ButtonCancel;
		protected System.Web.UI.WebControls.Label lblGrid;
		protected System.Web.UI.WebControls.TextBox txtSortField;
		protected System.Web.UI.WebControls.TextBox txtSortOrder;
		protected System.Web.UI.WebControls.DataGrid gridSearch;
	
		protected string sortString, sortField, sortOrder;
*/
		protected void Page_Load(object sender, System.EventArgs e) {
		/*	if (IsSignIn) {

				if (!IsPostBack) {
					txtSortField.Text = "A.AgencyId, A.Name, A.AgencyParent, S.ShortName, R.ShortName";
					txtSortOrder.Text = "ASC, ASC, ASC, ASC, ASC";
				} else {
					sortField = txtSortField.Text.Replace(" ", "").ToUpper();
					sortOrder = txtSortOrder.Text.Replace(" ", "").ToUpper();

					UpdateGrid(); 
				}
			}
		*/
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

	/*	private void UpdateGrid() {

			string agencyTypeId = "";
			string regionId = "";
			string stateId = "";
			string programId = "";

			AgencyFacade agency = new AgencyFacade();
			DataSet ds = agency.Search(txtAgencyId.Text, txtName.Text, txtAgencyParent.Text, agencyTypeId, regionId, stateId, programId, GetSortString(sortField, sortOrder));

			gridSearch.DataSource = ds.Tables[0].DefaultView;
			int recordCount = ds.Tables[0].Rows.Count;
			if (recordCount >= 100) {
				lblGrid.Text = "Found more than 100 records. Retrieve only first 100 records";
				lblGrid.ForeColor = Color.Red;
			} else {
				lblGrid.Text = "Found: " + recordCount.ToString() + " record(s)";
				lblGrid.ForeColor = Color.Black;
			}
			gridSearch.DataBind();
		}

		protected void ItemDataBound(object sender, DataGridItemEventArgs e) {
			DataGridItem item = e.Item;
			string backColor = (item.ItemType == ListItemType.Item) ? "white" : "#F7F7F7";
			if ((item.ItemType == ListItemType.Item) || (item.ItemType == ListItemType.AlternatingItem)) {

				item.Attributes.Add("onmouseover", "this.style.backgroundColor='#738A9C';this.style.color='#F7F7F7';this.style.cursor='pointer'");
				item.Attributes.Add("onmouseout", "this.style.backgroundColor='" + backColor + "';this.style.color='#4A3C8C'");
				//item.Attributes.Add("onclick", "window.location.href='getsubmission.aspx?id=" + item.Cells[0].Text + "&form=" + item.Cells[2].Text.Trim() + "&version=" + item.Cells[3].Text.Trim() + "&type=form'");
				item.Attributes.Add("onclick", "window.location.href='getagency.aspx?id=" + item.Cells[0].Text + "'");

				//LinkButton button = (LinkButton)e.Item.Cells[0].Controls[0];
				//item.Attributes["onclick"] = Page.GetPostBackClientHyperlink(button, "");
				//HyperLinkColumn button = (HyperLinkColumn)e.Item.Cells[0].Controls[0];
				//item.Attributes["onclick"] = Page.GetPostBackClientHyperlink(button, "");
			}
		}

		protected void ItemCreated(object sender, DataGridItemEventArgs e) {

			Char[] delimiter = new Char[] {','};
			String[] aSortField = sortField.Split(delimiter);
			String[] aSortOrder = sortOrder.Split(delimiter);

			for (int i = 0; i < e.Item.Controls.Count; i++) {
				if (e.Item.ItemType == ListItemType.Header) {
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
		}

		protected void PageIndexChange(object sender, DataGridPageChangedEventArgs e) {
			gridSearch.CurrentPageIndex = e.NewPageIndex;
			UpdateGrid();
		}

		protected void SortCommand(object source, DataGridSortCommandEventArgs e) {
			//Response.Write(e.SortExpression);
			//PrepareSortingString(e.SortExpression);
			//Response.Write(gridSearch.Attributes["SortingFields"]);
			//Response.Write(gridSearch.Attributes["SortingOrders"]);
			Char[] delimiter = new Char[] {','};
			String[] aSortField = sortField.Split(delimiter);
			String[] aSortOrder = sortOrder.Split(delimiter);

			int ind = Array.IndexOf(aSortField, e.SortExpression.ToUpper());
			aSortOrder[ind] = (aSortOrder[ind].ToUpper() == "DESC") ? "ASC" : "DESC";

			System.Text.StringBuilder str = new System.Text.StringBuilder();
			for (int i=0; i < aSortOrder.Length; i++) {
				str.Append(aSortOrder[i].Trim() + ",");
			}
			sortOrder = str.ToString().Trim(delimiter);
			txtSortOrder.Text = sortOrder;
			//Response.Write(GetSortString(sortField, sortOrder));
			UpdateGrid();
		}

		private string GetSortString(string sortField, string sortOrder) {
			System.Text.StringBuilder str = new System.Text.StringBuilder();
			Char[] delimiter = new Char[] {','};
			String[] aSortField = sortField.Split(delimiter);
			String[] aSortOrder = sortOrder.Split(delimiter);
			for (int i=0; i < aSortField.Length; i++) {
				str.Append(aSortField[i].Trim() + " " + aSortOrder[i].Trim() + ",");
			}
			return str.ToString().Trim(delimiter);
		}

		private void ButtonSearch_Click(object sender, System.EventArgs e) {
			UpdateGrid();
		}
*/
	}
}
