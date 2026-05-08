/*
 * MenuList
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Common/MenuList.aspx.cs 1     6/03/13 2:02p Jshi $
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

using Ndb8.Presentation;

namespace Ndb8.Web {
	/// <summary>
	/// Summary description for MenuList.
	/// </summary>
	public partial class MenuList : PageBase {

		protected Ndb8.Web.TabMenu TabMenu;
		new protected Ndb8.Web.Header Header;
		protected string menuLink;

		protected void Page_Load(object sender, System.EventArgs e) {

			if (IsSignIn) {
				string menuParent1 = Request.QueryString["m"].ToString();
				string menuParent2 = (Request.QueryString["m2"] == null) ? "!@#$%" : Request.QueryString["m2"].ToString();

				NdbMenu menu = Ndb8.Presentation.TabMenu.Instance.GetMenu(Convert.ToInt32(menuParent1));

				TabMenu.Title = menu.ToolTipText;
				TabMenu.TabId = menu.TabId;
				
				Header.Title = menu.ToolTipText;

				System.Text.StringBuilder str = new System.Text.StringBuilder();
				ArrayList reportList = Ndb8.Presentation.TabMenu.Instance.GetMenuList(TabMenu.TabId, menuParent1, menuParent2);
				reportList.Sort();
				for (int i = 0; i < reportList.Count; i++) {
					Ndb8.Presentation.NdbMenu cm = ((Ndb8.Presentation.NdbMenu)reportList[i]);
					switch (cm.MenuType) {
						case "T":
							str.Append("<br><b>" + cm.DisplayText + "</b><br>");
							break;
						case "M":
							str.Append("<a href='" + cm.Url + "' title='" + cm.ToolTipText + "' onmouseover=\"window.status='" + cm.StatusText + "';return true;\" onmouseout=\"window.status='';return true;\" class='menuLink'><img src='../images/bullet.gif' border=0><img src='../images/1pix.gif' width=2 border=0>" + cm.ToolTipText + "</a><br>");
							break;
					}
				}
				menuLink = str.ToString();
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
	}
}
