/*
 * TabMenu
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Components/Presentation/TabMenu.cs 1     6/03/13 2:02p Jshi $
 */

using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Presentation {

	/// <summary>
	/// Summary description for TabMenu.
	/// </summary>
	public sealed class TabMenu : DAO {

		//string con = System.Configuration.ConfigurationSettings.AppSettings["Ndb8.DataAccess.ConnectionString"].ToString();
		//string con = NdbConfiguration.ConnectionString;

		public string imagePath = System.Web.HttpContext.Current.Request.ApplicationPath + "/images";

		private static ArrayList tabs = new ArrayList();
		private static ArrayList menus = new ArrayList();
		private static Tab tabSignIn;

		private static readonly TabMenu instance = new TabMenu();

		private TabMenu() {
			string sqlTab = "SELECT TabId, DisplayText, ToolTipText, StatusText FROM TXFrontTab";
			using (SqlDataReader reader = SqlAccess.ExecuteReader(con, CommandType.Text, sqlTab)) {
				while (reader.Read()) {
					if (Convert.ToInt32(reader["TabId"].ToString()) == 0) { //SignIn
						tabSignIn = new Tab(Convert.ToInt32(reader["TabId"].ToString()), reader["DisplayText"].ToString(), reader["ToolTipText"].ToString(), reader["StatusText"].ToString());
					} else {
						tabs.Add(new Tab(Convert.ToInt32(reader["TabId"].ToString()), reader["DisplayText"].ToString(), reader["ToolTipText"].ToString(), reader["StatusText"].ToString()));
					}
				}
				reader.Close();
			}

			string sqlMenu = @"
				SELECT MenuId, MenuParent, MenuType, DisplayText, ToolTipText, StatusText, Url, (SELECT COUNT(1) FROM TXFrontMenu C WHERE C.MenuParent = M.MenuId) ChildCount, TabId 
				FROM TXFrontMenu M
				ORDER BY MenuParent DESC, MenuId ASC
			";
			using (SqlDataReader reader = SqlAccess.ExecuteReader(con, CommandType.Text, sqlMenu)) {
				while (reader.Read()) {
					menus.Add(new NdbMenu(Convert.ToInt32(reader["MenuId"].ToString()), reader["MenuParent"].ToString(), reader["MenuType"].ToString(), reader["DisplayText"].ToString(), reader["ToolTipText"].ToString(), reader["StatusText"].ToString(), reader["Url"].ToString(), Convert.ToInt32(reader["ChildCount"].ToString()), Convert.ToInt32(reader["TabId"].ToString())));
				}
				reader.Close();
			}

		}

		public static TabMenu Instance {
			get { return instance; }
		}

		public string GetTabHtml(int tabId) {
			/*
			string sqlTab = "SELECT TabId, DisplayText, ToolTipText, StatusText, Url FROM TXFrontTab";

			if (tabId == 0) { //SignIn
				tabs.Add(new Tab(0, "SignIn", "SignIn", "SignIn", "/Home/SignIn.aspx"));
			} else {
				using (SqlDataReader reader = SqlAccess.ExecuteReader(con, CommandType.Text, sqlTab)) {
					while (reader.Read()) {
						tabs.Add(new Tab(Convert.ToInt32(reader["TabId"].ToString()), reader["DisplayText"].ToString(), reader["ToolTipText"].ToString(), reader["StatusText"].ToString(), reader["Url"].ToString()));
					}
					reader.Close();
				}
			}
			*/

			StringBuilder tab = new StringBuilder();
			tab.Append("<table cellspacing='0' cellpadding='0' width='100%' border='0'><tr><td>");
			if (tabId == 0) {
				tab.Append(tabSignIn.GetHtml(tabId, "/Home/SignIn.aspx"));
			} else {

				string KEY_CACHEUSER = "Cache:User:";
				Ndb8.Business.User user = (Ndb8.Business.User)(System.Web.HttpContext.Current.Session[KEY_CACHEUSER]);
				
				for (int i = 0; i < tabs.Count; i++) {
					//For Development, show all
					//tab.Append(((Tab)tabs[i]).GetHtml(tabId, "#"));
					if (user.Tab.ContainsKey(((Tab)tabs[i]).TabId.ToString()))
					{
						if (((Tab)tabs[i]).DisplayText.IndexOf("Admin") >= 0)
						{
							/*
							 * For the Admin. tab, hard-code the AdminSignIn.aspx url.  
							 * This url should not be specified at the menu level in the 
							 * TXFrontMenu table.
							 */
							tab.Append(((Tab)tabs[i]).GetHtml(tabId, "Admin/AdminSignIn.aspx"));
						}
						else
						{
							tab.Append(((Tab)tabs[i]).GetHtml(tabId, user.Tab[((Tab)tabs[i]).TabId.ToString()].ToString()));
						}
					}
				}
			}
			tab.Append("</td><td width='100%'></td></tr></table>");
			return tab.ToString();;
		}

		public string GetMenuHtml(int tabId) {
			/*
			string sqlMenu = @"
				SELECT MenuId, MenuParent, DisplayText, ToolTipText, StatusText, Url, (SELECT COUNT(1) FROM TXFrontMenu C WHERE C.MenuParent = M.MenuId) ChildCount 
				FROM TXFrontMenu M
				WHERE TabId = @tabId ORDER BY MenuParent DESC, MenuId ASC
			";
			SqlParameter[] parm = {new SqlParameter("@tabId", SqlDbType.Int)};
			parm[0].Value = tabId;
			using (SqlDataReader reader = SqlAccess.ExecuteReader(con, CommandType.Text, sqlMenu, parm)) {
				while (reader.Read()) {
					menus.Add(new Menu(Convert.ToInt32(reader["MenuId"].ToString()), reader["MenuParent"].ToString(), reader["DisplayText"].ToString(), reader["ToolTipText"].ToString(), reader["StatusText"].ToString(), reader["Url"].ToString(), Convert.ToInt32(reader["ChildCount"].ToString())));
				}
				reader.Close();
			}
			*/

			string KEY_CACHEUSER = "Cache:User:";
			Ndb8.Business.User user = (Ndb8.Business.User)(System.Web.HttpContext.Current.Session[KEY_CACHEUSER]);

			StringBuilder menu = new StringBuilder();
			//menu.Append("var menu = new WebFXMenuBar;");

			string previousVarName = "";
			int menuWidth = 150;
			for (int i = 0; i < menus.Count; i++) {
				NdbMenu cm = ((NdbMenu)menus[i]);
				if (cm.TabId == tabId && user.Menu.ContainsKey(cm.MenuId.ToString())) {
				//if (cm.TabId == tabId) { //For Development, see all menu
					string varName = "menu" + cm.MenuParent;
					if (cm.MenuParent == "") {
						if (varName != previousVarName) {
							menu.Append("var menu = new WebFXMenuBar;");
							previousVarName = varName;
						}

							if (cm.ChildCount > 0)
								menu.Append("menu.add(new WebFXMenuButton('" + cm.DisplayText + "', '" + cm.Url + "', '" + cm.ToolTipText + "', menu" + cm.MenuId.ToString() + "));");
							else
								menu.Append("menu.add(new WebFXMenuButton('" + cm.DisplayText + "', '" + cm.Url + "', '" + cm.ToolTipText + "'));");

					} else {
						if (varName != previousVarName) {
							menuWidth = 150;
							menu.Append("var " + varName + " = new WebFXMenu;");
							menu.Append(varName + ".width = " + menuWidth.ToString() + ";");
							previousVarName = varName;
						}

						switch (cm.MenuType) {
							case "S":
								menu.Append(varName + ".add(new WebFXMenuSeparator());");
								break;
							case "T":
								menu.Append(varName + ".add(new WebFXMenuTitle('" + cm.DisplayText + "'));");
								break;
							default:

								int curWidth = 150 + (Convert.ToInt32(((cm.DisplayText.Length - 15) / 7)) * 50);
								if (curWidth > menuWidth) {
									menuWidth = curWidth;
									menu.Append(varName + ".width = " + menuWidth.ToString() + ";");
								}
								
								menu.Append(varName + ".add(new WebFXMenuItem('" + cm.DisplayText + "','" + cm.Url + "','" + cm.ToolTipText + "'));");
								break;
						}
					}
				}
			}
			return menu.ToString();
		}

		public ArrayList GetMenuList(int tabId, string menuParent1, string menuParent2) {
			ArrayList menuList = new ArrayList();
			string KEY_CACHEUSER = "Cache:User:";
			Ndb8.Business.User user = (Ndb8.Business.User)(System.Web.HttpContext.Current.Session[KEY_CACHEUSER]);
			for (int i = 0; i < menus.Count; i++) {
				NdbMenu cm = ((NdbMenu)menus[i]);
				if (cm.TabId == tabId && (cm.MenuParent == menuParent1 || cm.MenuParent == menuParent2) && user.Menu.ContainsKey(cm.MenuId.ToString()))
					menuList.Add(cm);
			}
			return menuList;
		}

		public NdbMenu GetMenu(int menuId) {
			NdbMenu m = null;
			for (int i = 0; i < menus.Count; i++) {
				if (((NdbMenu)menus[i]).MenuId == menuId) {
					m = (NdbMenu)menus[i];
					break;
				}
			}
			return m;
		}


	}

	public class Tab {
		public int TabId;
		public string DisplayText;
		public string ToolTipText;
		public string StatusText;
		//public string Url;
		public string imagePath = System.Web.HttpContext.Current.Request.ApplicationPath + "/images";

		public Tab() {}
		/*
		public Tab(int tabId, string displayText, string toolTipText, string statusText, string url) {
			this.TabId = tabId;
			this.DisplayText = displayText;
			this.ToolTipText = (toolTipText == "") ? displayText : toolTipText;
			this.StatusText = (statusText == "") ? displayText : statusText;
			this.Url = System.Web.HttpContext.Current.Request.ApplicationPath + url;
		}
		*/

		//public string GetHtml(int tabId) {
			/*
			string className = (this.TabId == tabId) ? "onTab" : "offTab";
			StringBuilder tab = new StringBuilder();

			tab.Append("<table class='" + className + "' cellspacing='0' cellpadding='0' width='100%' border='0'>");
			tab.Append("<tr><td><img src='" + imagePath + "/left_curve.gif' height='20' width='10'></td>");
			tab.Append("<td class='" + className + "' nowrap><a name='Tab" + this.TabId.ToString() + "' class='" + className + "' href='" + this.Url + "' title='" + this.ToolTipText + "' onMouseOver=\"window.status='" + this.StatusText + "';return true;\" onMouseOut=\"window.status='';return true;\">" + this.DisplayText + "</a></td>");
			tab.Append("<td><img src='" + imagePath + "/right_curve.gif' height='20' width='10'></td>");
			tab.Append("</tr></table>");
			tab.Append("</td><td bgcolor='#ffffff'><img src='" + imagePath + "/1pix.gif' width='3'></td><td>");

			return tab.ToString();
			*/
			//return GetHtml(tabId, this.Url);
		//}

		public Tab(int tabId, string displayText, string toolTipText, string statusText) {
			this.TabId = tabId;
			this.DisplayText = displayText;
			this.ToolTipText = (toolTipText == "") ? displayText : toolTipText;
			this.StatusText = (statusText == "") ? displayText : statusText;
			//this.Url = System.Web.HttpContext.Current.Request.ApplicationPath + url;
		}

		public string GetHtml(int tabId, string url) {
			string className = (this.TabId == tabId) ? "onTab" : "offTab";
			StringBuilder tab = new StringBuilder();

			tab.Append("<table class='" + className + "' cellspacing='0' cellpadding='0' width='100%' border='0'>");
//			if (this.DisplayText.ToUpper().IndexOf("<BR>") > 0)
				tab.Append("<tr><td><img src='" + imagePath + "/left_curve.gif' height='26' width='10'></td>");
//			else
//				tab.Append("<tr><td><img src='" + imagePath + "/left_curve.gif' height='20' width='10'></td>");
			tab.Append("<td class='" + className + "' nowrap><a name='Tab" + this.TabId.ToString() + "' class='" + className + "' href='" + System.Web.HttpContext.Current.Request.ApplicationPath + "/" + url + "' title='" + this.ToolTipText + "' onMouseOver=\"window.status='" + this.StatusText + "';return true;\" onMouseOut=\"window.status='';return true;\">" + this.DisplayText + "</a></td>");
//			if (this.DisplayText.ToUpper().IndexOf("<BR>") > 0)
				tab.Append("<td><img src='" + imagePath + "/right_curve.gif' height='26' width='10'></td>");
//			else
//				tab.Append("<td><img src='" + imagePath + "/right_curve.gif' height='20' width='10'></td>");
			tab.Append("</tr></table>");
			tab.Append("</td><td bgcolor='#ffffff'><img src='" + imagePath + "/1pix.gif' width='3'></td><td>");

			return tab.ToString();
		}

	}

	public class NdbMenu : IComparable {
		/*
		public int MenuId;
		public string MenuParent;
		public string MenuType;
		public string DisplayText;
		public string ToolTipText;
		public string StatusText;
		public string Url;
		public int ChildCount;
		public int TabId;
		//public int Width = 200;
		*/

		private int _menuId;
		private string _menuParent;
		private string _menuType;
		private string _displayText;
		private string _toolTipText;
		private string _statusText;
		private string _url;
		private int _childCount;
		private int _tabId;
		//private int _width = 200;

		public NdbMenu() {}
		public NdbMenu(int menuId, string menuParent, string menuType, string displayText, string toolTipText, string statusText, string url, int childCount, int tabId) {
			this.MenuId = menuId;
			this.MenuParent = menuParent;
			this.MenuType = menuType;
			this.DisplayText = displayText;
			this.ToolTipText = (toolTipText == "") ? displayText : toolTipText;
			this.StatusText = (statusText == "") ? displayText : statusText;
			this.Url = (url.Length > 0) ? System.Web.HttpContext.Current.Request.ApplicationPath + "/" + url : "/#";
			this.ChildCount = childCount;
			this.TabId = tabId;
		}

		public int MenuId {
			get { return _menuId; }
			set { _menuId = value; }
		}
		public string MenuParent {
			get { return _menuParent; }
			set { _menuParent = value; }
		}
		public string MenuType {
			get { return _menuType; }
			set { _menuType = value; }
		}
		public string DisplayText {
			get { return _displayText; }
			set { _displayText = value; }
		}
		public string ToolTipText {
			get { return _toolTipText; }
			set { _toolTipText = value; }
		}
		public string StatusText {
			get { return _statusText; }
			set { _statusText = value; }
		}
		public string Url {
			get { return _url; }
			set { _url = value; }
		}
		public int ChildCount {
			get { return _childCount; }
			set { _childCount = value; }
		}
		public int TabId {
			get { return _tabId; }
			set { _tabId = value; }
		}

		public int CompareTo(Object rhs) {
			NdbMenu m = (NdbMenu) rhs;
			return this.MenuId.CompareTo(m.MenuId);
		}
	}
}
