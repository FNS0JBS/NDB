/*
 * HistorySearch
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Submission/HistorySearch.aspx.cs 1     6/03/13 2:11p Jshi $
 */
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

using Ndb8.Web;
using Ndb8.Business;
using Ndb8.Common;

using System.IO;

namespace Ndb8.Web.Submission {
	/// <summary>
	/// Summary description for HistorySearch.
	/// </summary>
	public partial class HistorySearch : PageBase {
		
		protected Ndb8.Web.TabMenu TabMenu;

		protected string sortString, sortField, sortOrder;
		private string programId, formId;
		
		Lookup lookup = new Lookup();

		protected void Page_Load(object sender, System.EventArgs e) {
			if (IsSignIn) {
				string tabName = (Request.QueryString["tab"] == null) ? "SUBMISSION" : Request.QueryString["tab"].ToUpper();
				if (tabName == "FORMVIEW")
					TabMenu.TabId = 3;

				if (!IsPostBack) 
				{
					//FNSHandBook.NavigateUrl = @"../ndb/FNSHandbook/FNSHandBook.pdf";
					
					//HandbookPath = System.Web.HttpContext.Current.Request.MapPath(@"../ndb/FNSHandbook/FNSHandBook.pdf");
					//HandbookProperty.Text = DisplayFileInfo(HandbookPath);

					//txtSortField.Text = "Version, CYMonthStart, CYMonthEnd";
					//txtSortOrder.Text = "ASC, ASC, ASC";

					//formList.DataSource = lookup.GetFormList();
					DataSet ds = (TabMenu.TabId==3)?lookup.GetFormListWOFBCI():lookup.GetFormList();
					/*
					 * Remove 13M from the list of forms since 13M is not an actual
					 * FNS form.
					 */
					for (int i=0; i<ds.Tables[0].Rows.Count; i++)
					{
						if (ds.Tables[0].Rows[i][0].ToString().ToUpper() == "13M")
						{
							ds.Tables[0].Rows[i].Delete();
							break;
						}
					}
					
					formList.DataSource = ds;
					formList.DataTextField = "Display";
					formList.DataValueField = "FormId";
					formList.DataBind();

					UpdateProgram();
				} 
				else {
					lblGrid.Text = "";
					//sortField = txtSortField.Text.Replace(" ", "").ToUpper();
					//sortOrder = txtSortOrder.Text.Replace(" ", "").ToUpper();

					/*
					//If we not do this, the SortCommand will not be fired.
					DataSet ds = new DataSet();
					ds.Tables.Add(new DataTable());
					gridSearch.DataSource = ds.Tables[0].DefaultView;
					gridSearch.DataBind();
					*/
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
		protected string DisplayFileInfo(string PathName)
		{
			//try
			//{
			FileInfo TheFile = new FileInfo(PathName);
			if (TheFile.Exists)
			{
				return "Last Updated on " + TheFile.LastWriteTime.ToLongDateString();
			}
			else 
			{
				return "File does not exist.";
			}
			//	throw new FileNotFoundException();
			//}
			/*catch(FileNotFoundException )
			{
				tbFolder.Text = PathName;
				listFileItems.Items.Add(
					"This file or folder does not exist");
			}
			catch(Exception e)
			{
				tbFolder.Text = PathName;
				listFileItems.Items.Add("Error Processing");
				listFileItems.Items.Add(e.Message);
			}
			finally
			{
				ListItems = false;
			}*/
		}
		protected void ItemDataBound(object sender, DataGridItemEventArgs e) {
			DataGridItem item = e.Item;
			string backColor = (item.ItemType == ListItemType.Item) ? "white" : "#F7F7F7";
			if ((item.ItemType == ListItemType.Item) || (item.ItemType == ListItemType.AlternatingItem)) {

				item.Attributes.Add("onmouseover", "this.style.backgroundColor='#738A9C';this.style.color='#F7F7F7'");
				item.Attributes.Add("onmouseout", "this.style.backgroundColor='" + backColor + "';this.style.color='#4A3C8C'");
				//item.Attributes.Add("onclick", "window.location.href='getsubmission.aspx?version=" + item.Cells[1].Text + "&form=" + item.Cells[0].Text + "&type=h'");
			}
		}

		protected void ItemCreated(object sender, DataGridItemEventArgs e) {

			/*		Char[] delimiter = new Char[] {','};
					String[] aSortField = sortField.Split(delimiter);
					String[] aSortOrder = sortOrder.Split(delimiter);

					for (int i = 0; i < e.Item.Controls.Count; i++) 
					{
						if (e.Item.ItemType == ListItemType.Header) 
						{
							//if ((e.Item.Cells[i].Controls.Count > 0) && e.Item.Cells[i].Controls[0].ToString() == "System.Web.UI.WebControls.DataGridLinkButton") {
							//if (e.Item.Attributes["SortExpression"] == e.Item.Cells[i].SortExpression) {
							if ((e.Item.Cells[i].Controls.Count > 0)) 
							{
								int ind = Array.IndexOf(aSortField, ((LinkButton)e.Item.Cells[i].Controls[0]).CommandArgument.ToUpper());
								if (ind >= 0) 
								{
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

		protected void PageIndexChange(object sender, DataGridPageChangedEventArgs e) {
			gridSearch.CurrentPageIndex = e.NewPageIndex;
			UpdateGrid();
		}

		/*
		protected void SortCommand(object source, DataGridSortCommandEventArgs e) {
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
		*/

		protected void ButtonSearch_Click(object sender, System.EventArgs e) {
			UpdateGrid();
		}


		private void UpdateProgram() {
			formId = formList.SelectedItem.Value;

//			programList.DataSource = lookup.GetProgramList(formId);
			DataSet dsProgram = lookup.GetProgramList(formId);
////			ConvertDisplay.UpdateDataSet(dsProgram, "Display", 0);
////			programList.DataSource = dsProgram;
			DataView dv = ConvertDisplay.UpdateDataSetView(dsProgram, "Display", 0, "ProgramId");
			programList.DataSource = dv;

			programList.DataTextField = "Display";
			programList.DataValueField = "ProgramId";
			programList.DataBind();

			if (programList.Items.Count > 0) {
				programList.Enabled = true;

				if (ViewState["programId"] != null) {
					for (int i = 0; i < programList.Items.Count; i++) {
						if (programList.Items[i].Value == ViewState["programId"].ToString()) {
							programList.SelectedIndex = i;
						}
					}
				}
				ViewState["programId"] = programList.SelectedItem.Value;
			} 
			else {
				programList.Enabled = false;
			}
		}

		protected  void formList_SelectedIndexChanged(object sender, System.EventArgs e) {
			UpdateProgram();
		}

		private void UpdateGrid() {
			formId = formList.SelectedItem.Value;
			programId = programList.SelectedItem.Value;
	
			DataSet ds = lookup.GetProgramFormVersionList(formId, programId);
			gridSearch.DataSource = ds.Tables[0].DefaultView;
			int recordCount = ds.Tables[0].Rows.Count;
			if (recordCount >= 100) {
				lblGrid.Text = "Found more than 100 records. Retrieve only first 100 records";
				lblGrid.ForeColor = Color.Red;
			} 
			else {
				lblGrid.Text = "Found: " + recordCount.ToString() + " record(s)";
				lblGrid.ForeColor = Color.Black;
			}
			gridSearch.DataBind();
		}
	}
}
