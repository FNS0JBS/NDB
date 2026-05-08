/*
 * JobStatus
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Admin/JobStatus.aspx.cs 1     6/03/13 2:01p Jshi $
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

namespace Ndb8.Web.Admin
{
	/// <summary>
	/// Summary description for JobStatus.
	/// </summary>
	public partial class JobStatus : PageBase
	{

		protected string sortString, sortField, sortOrder;

		Lookup lookup = new Lookup();
	
		protected void Page_Load(object sender, System.EventArgs e)
		{
			if (IsSignIn) {
				if (!IsPostBack) 
				{
				//	txtSortField.Text = "JobId, ReferenceId, UpdateDateTime, Description, Status";
				//	txtSortOrder.Text = "DESC, DESC, DESC, DESC, DESC";
				//	sortString = "JobId DESC, ReferenceId DESC, UpdateDateTime DESC, Description DESC, Status DESC";
				//	sortField = "JobId,ReferenceId,UpdateDateTime,Description,Status";
				//	sortOrder = "DESC,DESC,DESC,DESC,DESC";
					txtSortField.Text = "JobId";
					txtSortOrder.Text = "DESC";
					sortString = "JobId DESC";
					sortField = "JobId";
					sortOrder = "DESC";
				} 
				else
				{
					sortField = txtSortField.Text.Replace(" ", "").ToUpper();
					sortOrder = txtSortOrder.Text.Replace(" ", "").ToUpper();
					sortString = GetSortString(sortField, sortOrder);
				}

				UpdateGrid(sortString);
			}
		}

		protected void ItemDataBound(object sender, DataGridItemEventArgs e) 
		{
			DataGridItem item = e.Item;
			string backColor = (item.ItemType == ListItemType.Item) ? "white" : "#F7F7F7";
			if ((item.ItemType == ListItemType.Item) || (item.ItemType == ListItemType.AlternatingItem)) 
			{

				item.Attributes.Add("onmouseover", "this.style.backgroundColor='#738A9C';this.style.color='#F7F7F7';this.style.cursor='pointer'");
				item.Attributes.Add("onmouseout", "this.style.backgroundColor='" + backColor + "';this.style.color='#4A3C8C'");
			}
		}

		protected void ItemCreated(object sender, DataGridItemEventArgs e) 
		{
			Char[] delimiter = new Char[] {','};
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
		}

		protected void ButtonClose_Click(object sender, System.EventArgs e) 
		{
			Response.Redirect("../Common/MenuList.aspx?m=211");
		}

		private void UpdateGrid(string sortString) 
		{
			DataSet ds = lookup.GetJobStatus(sortString);
			gridJobStatus.DataSource = ds.Tables[0].DefaultView;
			int recordCount = ds.Tables[0].Rows.Count;
			if (recordCount >= 100) 
			{
				lblGrid.Text = "Found more than 100 records. Retrieve only first 100 records";
				lblGrid.ForeColor = Color.Red;
			} 
			else 
			{
				lblGrid.Text = "Found: " + recordCount.ToString() + " record(s)";
				lblGrid.ForeColor = Color.Black;
			}
			gridJobStatus.DataBind();
		}

		private string GetSortString(string sortField, string sortOrder) 
		{
			System.Text.StringBuilder str = new System.Text.StringBuilder();
			Char[] delimiter = new Char[] {','};
			String[] aSortField = sortField.Split(delimiter);
			String[] aSortOrder = sortOrder.Split(delimiter);
			for (int i=0; i < aSortField.Length; i++) 
			{
				str.Append(aSortField[i].Trim() + " " + aSortOrder[i].Trim() + ",");
			}
			return str.ToString().Trim(delimiter);
		}

		protected void PageIndexChange(object sender, DataGridPageChangedEventArgs e) 
		{
			gridJobStatus.CurrentPageIndex = e.NewPageIndex;
			string sortString = GetSortString(sortField, sortOrder);
			UpdateGrid(sortString);
		}

		protected void SortCommand(object source, DataGridSortCommandEventArgs e) 
		{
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
			for (int i=0; i < aSortOrder.Length; i++) 
			{
				str.Append(aSortOrder[i].Trim() + ",");
			}
			sortOrder = str.ToString().Trim(delimiter);
			txtSortOrder.Text = sortOrder;
			//Response.Write(GetSortString(sortField, sortOrder));
			string sortString = GetSortString(sortField, sortOrder);
			UpdateGrid(sortString);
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

		
	}
}
