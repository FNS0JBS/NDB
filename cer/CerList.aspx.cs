/*
 * CER.CerList
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/cer/CerList.aspx.cs 2     6/03/13 3:08p Jshi $
 */

using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;

using SoftArtisans.OfficeWriter.ExcelWriter;
using Ndb8.Business;
using Ndb8.Web;
using Ndb8.Common;
using System.Configuration;


namespace Ndb8.Web.Cer
{
	/// <summary>
	/// Summary description for CERList.
	/// </summary>
	public partial class CerList : PageBase {
		new protected Ndb8.Web.Header Header;

		CerLookup lookup = new CerLookup();

		string strPageIndex;
        protected string CRSummaryReportUrl;


        protected void Page_Load(object sender, System.EventArgs e) 
		{
			// Put user code to initialize the page here
			if (IsSignIn) 
			{
                //if (Request.QueryString["show"] == null)
                //{
                //	strPageIndex = "CER_Personal_PageIndex";
                //	Header.Title = "CR List - Personal";
                //}
                //else
                //            { 
                //	strPageIndex = "CER_" + Request.QueryString["show"].Trim() + "_PageIndex";
                //	Header.Title = "CR List - " + 
                //		            Request.QueryString["show"].Substring(0,1).ToUpper() +
                //		            Request.QueryString["show"].Substring(1);
                //}
                //Session["CER_List_Type"] = Request.QueryString["show"];


                //if (!IsPostBack) 
                //{ 

                //	   UpdateGrid();
                //}

                CRSummaryReportUrl = ConfigurationManager.AppSettings["CRSummaryReportPath"];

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

		//private void CerListGrid_SelectedIndexChanged(object sender, System.EventArgs e)
		//{
		   
		//}

		//protected void ItemDataBound(object sender, DataGridItemEventArgs e) 
		//{
		//	DataGridItem item = e.Item;
		//	string backColor = (item.ItemType == ListItemType.Item) ? "white" : "#F7F7F7";

		//}

		//protected void PageIndexChange(object sender, DataGridPageChangedEventArgs e) 
		//{
		//	CerListGrid.CurrentPageIndex = e.NewPageIndex;
		//	UpdateGrid();
		//}
		
		//private void UpdateGrid() 
		//{
		//	DataSet ds = null;

		//	if  (Request.QueryString["show"] != null) 
		//	{
		//		switch (Request.QueryString["show"])
		//		{
		//			case "all" : 
		//						ds = lookup.GetCerListGrid_All();
		//						break;
		//			case "outstanding" :
		//						ds = lookup.GetCerListGrid_Outstanding();
		//						break;
		//		}
		//		CerListGrid.DataSource = ds.Tables[0].DefaultView;
		//		CerListGrid.DataBind();
		//	}
		//	else
		//	{
		//		ds = lookup.GetCerListGrid_User(NdbUser.UserId);
		//		CerListGrid.DataSource = ds.Tables[0].DefaultView;
		//		CerListGrid.DataBind();
		//	}

		//	if (ds.Tables[0].Rows.Count == 0) btnSummary.Enabled = false;
		//}

		//protected void ItemCreated(object sender, DataGridItemEventArgs e) 
		//{
		//}

		//protected void ItemDelete(Object sender, DataGridCommandEventArgs e) 
		//{
		//	if ( e.CommandName == "Delete") 
		//	{		
		//			TableCell itemCell = e.Item.Cells[6];
		//			string item = itemCell.Text;
		//			UpdateGrid();
		//	}
		//}

		//protected void btnSummary_Click(object sender, System.EventArgs e)
		//{
		//	string ReportLabel = "CR Summary - ";

		//	try
		//	{
		//		SAExcelTemplateDotNet xlw = new SAExcelTemplateDotNet();
		//		SAExcelApplication xlApp;

		//		DataSet ds = null;
		//		if  (Request.QueryString["show"] != null) 
		//		{
		//			switch (Request.QueryString["show"])
		//			{
		//				case "all" : 
		//					ReportLabel += "All";
		//					ds = lookup.GetCerExcelReport_All();
		//					break;
		//				case "outstanding" :
		//					ReportLabel += "Outstanding";
		//					ds = lookup.GetCerExcelReport_Outstanding();
		//					break;
		//			}
		//		}
		//		else
		//		{
		//			ReportLabel += "Personal";
		//			ds = lookup.GetCerExcelReport_User(NdbUser.UserId);
		//		}

		//		string reportTemplatePath = System.Web.HttpContext.Current.Request.MapPath(".") + @"\CER.xlsx";
		//		xlw.Open(reportTemplatePath);

		//		xlw.set_DataSource("dataSR1", 65000, ds);

		//		// convert to application
		//		xlApp = xlw.Process("out.xlsx", SAProcessMethod.saProcessOpenForScripting, 0);
		//		SACells cells = xlApp.Worksheets[1].Cells;
		//		cells[2, 1].Value = ReportLabel;
		//		//cells[3, 1].Value = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString();
		//		SARange rangeData = xlApp.Worksheets[1].Cells.get_Range(4, 1, ds.Tables[0].Rows.Count + 3, 9);
		//		rangeData.AutofitHeight();
		//		xlApp.Save("report.xlsx", Page.Response, SASaveMethod.saOpenInExcel, SAFileFormat.saFileFormatExcel2000);
		//		//System.Runtime.InteropServices.Marshal.ReleaseComObject(xlApp);
		//	}
		//	catch (Exception ex) 
		//	{
		//		Page.Response.Write(ex.ToString());
		//	} 
		//	finally 
		//	{
		//		Response.End();
		//	}
		//}
	}
}
