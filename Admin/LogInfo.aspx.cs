/*
 * LogInfo
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Admin/LogInfo.aspx.cs 1     6/03/13 2:01p Jshi $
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
	/// Summary description for HistorySearch.
	/// </summary>
	public partial class LogInfo : PageBase 
	{
		
		Lookup lookup = new Lookup();

		protected void Page_Load(object sender, System.EventArgs e) 
		{
			if (IsSignIn) 
			{
				int nJobId;
				if (!IsPostBack) 
				{
					string jobId = Request["jobId"] != null ? Request["jobId"] : "0";
					Session["LogInfoJobId"] = jobId;
					nJobId = Convert.ToInt32(jobId);			
				} 
				else
					nJobId = Convert.ToInt32(Session["LogInfoJobId"].ToString());

				UpdateGrid(nJobId);	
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

				item.Attributes.Add("onmouseover", "this.style.backgroundColor='#738A9C';this.style.color='#F7F7F7'");
				item.Attributes.Add("onmouseout", "this.style.backgroundColor='" + backColor + "';this.style.color='#4A3C8C'");
			}
		}

		protected void Ok_Click(object sender, System.EventArgs e) 
		{
			Response.Redirect("JobStatus.aspx");
		}

		protected void PageIndexChange(object sender, DataGridPageChangedEventArgs e) 
		{
			gridLogInfo.CurrentPageIndex = e.NewPageIndex;

			int nJobId = Convert.ToInt32(Session["LogInfoJobId"].ToString());
			UpdateGrid(nJobId);
		}

		private void UpdateGrid(int nJobId) 
		{
			DataSet ds = lookup.GetLogInfo(nJobId);
			gridLogInfo.DataSource = ds.Tables[0].DefaultView;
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
			gridLogInfo.DataBind();
		}
	}
}
