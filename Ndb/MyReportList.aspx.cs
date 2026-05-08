/*
 * MyReport.MyReportList
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Ndb/MyReportList.aspx.cs 1     6/03/13 2:06p Jshi $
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
using System.Diagnostics;
using System.Globalization;
using Ndb8.Common;
using Ndb8.Business;


namespace Ndb8.Web.Ndb
{
	/// <summary>
	/// Summary description for MyReportList.
	/// </summary>
	public partial class MyReportList : NdbPageBase 
	{
		

		protected string reportId;
		private int UserReportId;
		protected string userId="";
		protected string dateTime="";
		protected DateTime dt = new DateTime(1800,01,01);
		protected DateTime dt1 = new DateTime(1800,01,01);
		protected DateTime dt2 = new DateTime(1800,01,31);
		string[] dts = new string[2];
	
		NdbReportManager report = new NdbReportManager();

		protected void Page_Load(object sender, System.EventArgs e) 
		{

			if (IsSignIn) 
			{
				
				databaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();
				//databaseName = Request.QueryString["db"];
				SetupPage(databaseName);
				
				Header.Title = Header.Title + " Saved Specs";
				
				if (!IsPostBack) 
				{

					GetReportList();

					reportId = reportList.SelectedItem.Value;
					
					UpdateGrid();					
				}
				else
					reportId = reportList.SelectedItem.Value; // act as ViewState, otherwise reportId becomes null

			}

		}

		private void GetReportList()
		{
			reportList.DataSource = report.GetReportList();
			reportList.DataTextField = "Display";
			reportList.DataValueField = "ReportId";
			reportList.DataBind();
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
			this.gridMyReport.ItemCommand += new System.Web.UI.WebControls.DataGridCommandEventHandler(this.gridMyReport_ItemCommand);
			this.gridMyReport.PageIndexChanged += new System.Web.UI.WebControls.DataGridPageChangedEventHandler(this.gridMyReport_PageIndexChange);
			this.gridShareReport.PageIndexChanged += new System.Web.UI.WebControls.DataGridPageChangedEventHandler(this.gridShareReport_PageIndexChange);

		}
		#endregion

		protected void ItemDataBound(object sender, DataGridItemEventArgs e) 
		{
			DataGridItem item = e.Item;
			string backColor = (item.ItemType == ListItemType.Item) ? "white" : "#F7F7F7";
			if ((item.ItemType == ListItemType.Item) || (item.ItemType == ListItemType.AlternatingItem)) 
			{
				LinkButton lb = (LinkButton)e.Item.FindControl("deleteButton");
				if(lb != null ) lb.Attributes.Add("onClick", "return ConfirmDelete();");

				item.Attributes.Add("onmouseover", "this.style.cursor='default'");
				//item.Attributes.Add("onmouseover", "this.style.backgroundColor='#738A9C';this.style.color='#F7F7F7';this.style.cursor='pointer'");
				//item.Attributes.Add("onmouseout", "this.style.backgroundColor='" + backColor + "';this.style.color='#4A3C8C'");
				//item.Attributes.Add("onclick", "window.location.href='getsubmission.aspx?id=" + item.Cells[0].Text + "'");

			}
		}

		protected void ItemCreated(object sender, DataGridItemEventArgs e) 
		{

			/*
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
			*/
		}


		protected void gridMyReport_PageIndexChange(object sender, DataGridPageChangedEventArgs e) 
		{
			gridMyReport.CurrentPageIndex = e.NewPageIndex;
			UpdateGrid();
		}

		protected void gridShareReport_PageIndexChange(object sender, DataGridPageChangedEventArgs e) 
		{
			gridShareReport.CurrentPageIndex = e.NewPageIndex;
			
			reportId = reportList.SelectedItem.Value;
			userId =  userIdTxt.Text;
			dateTime = dateTimeTxt.Text;
			
			if(dateTime.Length==4)
			{
				dt = DateTime.ParseExact (dateTime, "yyyy", CultureInfo.InvariantCulture);
			}
			else if(dateTime.Length==6)
			{
				try
				{
					dt = DateTime.ParseExact (dateTime, "yyyyMM", CultureInfo.InvariantCulture);
				}
				catch
				{
				Label1.Text="Incorrect Date";
				}
			}
			
			else if(dateTime.Length>6)
			{
				dts = dateTime.ToString().Split('-');
				try
				{
					dt1=DateTime.ParseExact(dts[0],"yyyyMM",CultureInfo.InvariantCulture);
					dt2=DateTime.ParseExact(dts[1],"yyyyMM",CultureInfo.InvariantCulture);
					dt2=DateTime.ParseExact(dts[1]+"28235959","yyyyMMddHHmmss",CultureInfo.InvariantCulture);
					if((dt2.Month==1)||(dt2.Month==3)||(dt2.Month==5)||(dt2.Month==7)||(dt2.Month==8)||(dt2.Month==10)||(dt2.Month==12))
					{dt2=DateTime.ParseExact(dts[1]+"31235959","yyyyMMddHHmmss",CultureInfo.InvariantCulture);}	
					if((dt2.Month==4)||(dt2.Month==6)||(dt2.Month==9)||(dt2.Month==11))
					{dt2=DateTime.ParseExact(dts[1]+"30235959","yyyyMMddHHmmss",CultureInfo.InvariantCulture);}	
				}
				catch
				{
					Label1.Text="Incorrect Date";
				}
			}

           
                UpdateGrid();
           
        
               
		}


	/*	private void reportList_SelectedIndexChanged(object sender, System.EventArgs e) 
		{
			gridMyReport.CurrentPageIndex = 0; //don't know why the built-in pager doesn't set CurrentPageIndex automatically
			gridShareReport.CurrentPageIndex = 0;
			
			reportId = reportList.SelectedItem.Value;
			
			UpdateGrid();
		}*/


			
		private void UpdateGrid() 
		{
			DataSet dsMy, dsShare;
			/*
			if (reportId.ToUpper() == "ALL") 
			{
				dsMy = report.GetMyReportSpecification(NdbUser.UserId);
				dsShare = report.GetShareReportSpecification();
			} 
			else */
			
			
			dsMy = report.GetMyReportSpecification(NdbUser.UserId, "ALL");
			dsShare = report.GetShareReportSpecification(reportId,userId,dateTime,dt,dt1,dt2);
				
			
			gridMyReport.DataSource = dsMy.Tables[0].DefaultView;
			gridMyReport.DataBind();
			gridShareReport.DataSource = dsShare.Tables[0].DefaultView;
			gridShareReport.DataBind();

			

		}


		private void gridMyReport_ItemCommand(object source, System.Web.UI.WebControls.DataGridCommandEventArgs e)
		{
			

			if(e.CommandName == "delete")
			{
				UserReportId = Int32.Parse(gridMyReport.Items[e.Item.ItemIndex].Cells[0].Text);
				
				report.DeleteReportSpecification(UserReportId);
										
				//update reportList accordingly
				GetReportList();
				
				if(reportId != "ALL")
				{
					bool stillInList = false;
					for(int i=0; i < reportList.Items.Count; i++ )
					{
						if(reportList.Items[i].Value == reportId)
						{
							stillInList = true;
							reportList.SelectedIndex = i;
							break;
						}
					}

					if(!stillInList)
					{ 
						reportList.SelectedIndex = 0;
						reportId = reportList.SelectedItem.Value;
					}
				}

				gridMyReport.CurrentPageIndex = 0; //don't know why the built-in pager doesn't set CurrentPageIndex automatically
				gridShareReport.CurrentPageIndex = 0;
				
				UpdateGrid();
			}
		
		}

		

		protected void Button1_Click(object sender, System.EventArgs e)
		{
			Label1.Text="";

			gridMyReport.CurrentPageIndex = 0; //don't know why the built-in pager doesn't set CurrentPageIndex automatically
			gridShareReport.CurrentPageIndex = 0;
			
			reportId = reportList.SelectedItem.Value;
			userId =  userIdTxt.Text;
			dateTime = dateTimeTxt.Text;
			
			if(dateTime.Length==4)
			{
				dt = DateTime.ParseExact (dateTime, "yyyy", CultureInfo.InvariantCulture);
			}
			else if(dateTime.Length==6)
			{
				try
				{
					dt = DateTime.ParseExact (dateTime, "yyyyMM", CultureInfo.InvariantCulture);
				}
				catch
				{Label1.Text="Incorrect Date";}
			}
			
			else if(dateTime.Length>6)
			{
				dts = dateTime.ToString().Split('-');
				try
				{
					dt1=DateTime.ParseExact(dts[0],"yyyyMM",CultureInfo.InvariantCulture);
					dt2=DateTime.ParseExact(dts[1]+"28235959","yyyyMMddHHmmss",CultureInfo.InvariantCulture);
					if((dt2.Month==1)||(dt2.Month==3)||(dt2.Month==5)||(dt2.Month==7)||(dt2.Month==8)||(dt2.Month==10)||(dt2.Month==12))
					{dt2=DateTime.ParseExact(dts[1]+"31235959","yyyyMMddHHmmss",CultureInfo.InvariantCulture);}	
					if((dt2.Month==4)||(dt2.Month==6)||(dt2.Month==9)||(dt2.Month==11))
					{dt2=DateTime.ParseExact(dts[1]+"30235959","yyyyMMddHHmmss",CultureInfo.InvariantCulture);}	
				}
				catch
				{
					Label1.Text="Incorrect Date";
				}
				}

            //Critical Vuls
            if (userId.Length == 0)
            {

                UpdateGrid();
            }
            else if (userId.Contains("%"))
            {

                UpdateGrid();
            }

            else if ((userId.Length > 2) && (userId.Substring(0, 3).ToUpper() == "FNS"))
            {
                UpdateGrid();
            }
            else
            {
                Label1.Text = "Incorrect User Id";
            }

            //UpdateGrid();

        }

        protected void Button2_Click(object sender, System.EventArgs e)
		{
			Label1.Text="";
			
			gridMyReport.CurrentPageIndex = 0; //don't know why the built-in pager doesn't set CurrentPageIndex automatically
			gridShareReport.CurrentPageIndex = 0;
			
			reportList.SelectedIndex= 0;
					
			reportId = reportList.SelectedItem.Value;
			userId =  "";
			dateTime = "";
			
			userIdTxt.Text="";
			dateTimeTxt.Text="";

			UpdateGrid();
		}

		protected void gridMyReport_SelectedIndexChanged(object sender, System.EventArgs e)
		{
		
		}

        protected void userIdTxt_TextChanged(object sender, EventArgs e)
        {

        }
    }
}
