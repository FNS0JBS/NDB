/*
 * TabMenu
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/TabMenu.ascx.cs 1     6/03/13 2:01p Jshi $
 */

using System;
using System.Data;
using System.Drawing;
using System.Web;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;

using Ndb8.Presentation;
using Ndb8.Web;

namespace Ndb8.Web {
	/// <summary>
	///		Summary description for tabmenu.
	/// </summary>
	public partial  class TabMenu : ModuleBase {

		public string Title;
		public int TabId;
		public string FocusField = "";
		public string BodyEvent = "";
		
		protected string tabHtml, menuHtml, onLoadFocus;
		protected string signOutLink = "";
		protected string myShortCut = "";
		
			
		protected void Page_Load(object sender, System.EventArgs e) {

			//CER 1402
			if((TabId == 4||TabId == 5||TabId == 6||TabId == 7||TabId == 8||TabId == 9 || TabId == 11) &&Session ["passwordgood"].ToString().Equals("false"))
			{
				Session["TabIdgood"] = TabId.ToString();
				Response.Redirect(Ndb8.Web.PageBase.UrlBase + "/Admin/AdminSignIn.aspx");
			}

			

			if (FocusField.Length > 0)
				onLoadFocus = "onload='document." + FocusField + ".focus()'";

			if (NdbUser == null) {
				tabHtml = Ndb8.Presentation.TabMenu.Instance.GetTabHtml(0);
				//tabHtml = new Ndb8.Presentation.TabMenu() .GetTabHtml(0);

			} else {
				signOutLink = "<a class='topLink' title='Back to SignIn page' href='" + Request.ApplicationPath + "/default.aspx'>" + NdbUser.Name + " Sign Out</a>";
			//	myShortCut = "<div class='webfx-menu-bar'><a href='#' onmouseover='webFXMenuHandler.showMenu(myMenu, this)' onmouseout='webFXMenuHandler.hideMenu(this)'>My Shortcuts&nbsp;<img class='arrow' src='" + Request.ApplicationPath + "/images/arrow.down.png' align='absMiddle'></a></div>";

				//tabHtml = new Ndb8.Presentation.TabMenu().GetTabHtml(TabId);
				//menuHtml = new Ndb8.Presentation.TabMenu().GetMenuHtml(TabId);
				tabHtml = Ndb8.Presentation.TabMenu.Instance.GetTabHtml(TabId);
				menuHtml = Ndb8.Presentation.TabMenu.Instance.GetMenuHtml(TabId);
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
		
		///		Required method for Designer support - do not modify
		///		the contents of this method with the code editor.
		/// </summary>
		private void InitializeComponent() {
		}
		#endregion
	}
}
