/*
 * PageBase
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/PageBase.cs 1     6/03/13 2:01p Jshi $
 */

using System;
using System.Web;
using System.Web.UI;
using System.ComponentModel;
using System.Data;
using System.Collections;

using Ndb8.Business;
using Ndb8.Common;

namespace Ndb8.Web {
	/// <summary>
	///     The code-behind base class for all pages.
	///     <remarks>
	///         This class derives off of System.Web.UI.Page.
	///     </remarks>
	/// </summary>
	public class PageBase : System.Web.UI.Page {

		private const String UNHANDLED_EXCEPTION = "Unhandled Exception:";
		private const String KEY_CACHEUSER = "Cache:User:";
		private const String KEY_CACHERETURNURL = "Cache:ReturnUrl:";

		//private static String pageSecureUrlBase;
		private static String pageUrlBase;
		private static String urlSuffix;


		/// <summary>
		///     Constructor for PageBase. 
		///     <remarks>Initialize private members.</remarks>
		/// </summary>
		public PageBase () {
			try {
				urlSuffix =  Context.Request.Url.Authority + Context.Request.ApplicationPath;
				pageUrlBase = @"https://" + urlSuffix;
			} catch {}
		}
        
		/// <value>
		///     Property UrlBase is used to get the prefix for URLs.
		/// </value>
		public static String UrlBase { 
			get { return pageUrlBase; }
		}

		public User NdbUser {
			get {
				try {
					return (User)(Session[KEY_CACHEUSER]);
				} catch {
					return (null);  // for design time
				}
			}
			set {
				if ( null == value ) {
					Session.Remove(KEY_CACHEUSER);
				} else {
					Session[KEY_CACHEUSER] = value;
				}
			}
		}

		public bool IsSignIn {
			get {

				//For Development Only
				//NdbUser = new User();
				//NdbUser.SignIn("test", "password");
				string currentPage = Request.Path.ToUpper().Replace(Request.ApplicationPath.ToUpper() + "/", "");

				if (NdbUser == null) 
				{
					Session[KEY_CACHERETURNURL] = Context.Request.RawUrl;
					Response.Redirect(pageUrlBase + "/Home/SignIn.aspx", true);
					return false;
				} 
				else if (NdbUser.PasswordExpired)
				{
					//Response.Redirect(pageUrlBase + "/Home/SignIn.aspx?Mode=ChangePassword", true); //CER 1402
					//return false;
					return true;
				}
				//	CER 1402
				else if(Session["TabIdgood"].ToString().Equals("4")||Session["TabIdgood"].ToString().Equals("5")
					||Session["TabIdgood"].ToString().Equals("6")||Session["TabIdgood"].ToString().Equals("7")
					||Session["TabIdgood"].ToString().Equals("8")||Session["TabIdgood"].ToString().Equals("9"))
					return true;
				else 
				{
					//For Development
					//Session.Remove(KEY_CACHERETURNURL);
					//return true;
					string permitPage;
					
					foreach (DictionaryEntry de in NdbUser.PermitPage)
					{
						permitPage = de.Key.ToString().ToUpper();
						//if (NdbUser.PermitPage.ContainsKey(Request.Path.Replace(Request.ApplicationPath + "/", "")) == false)
						
						if (permitPage.IndexOf(currentPage) >= 0)
						{
							Session.Remove(KEY_CACHERETURNURL);
							return true;
						}
					}

					Response.Redirect(pageUrlBase + "/Common/Error_NoPermission.aspx", true);
					return false;
				}
			}
		}

		public string ReturnUrl {
			get {
				try {
					return (string)Session[KEY_CACHERETURNURL];
				} catch {
					return (null);
				}
			}
			set {
				if (null == value) {
					Session.Remove(KEY_CACHERETURNURL);
				} else {
					Session[KEY_CACHERETURNURL] = value;
				}
			}
		}


		/*
		public UserModel NdbUser {
			get {
				try {
					return (UserModel)(Session[KEY_CACHEUSER]);
				} catch {
					return (null);  // for design time
				}
			}
			set {
				if ( null == value ) {
					Session.Remove(KEY_CACHEUSER);
				} else {
					Session[KEY_CACHEUSER] = value;
				}
			}
		}
 
		public bool IsSignIn(string returnUrl) {
			if (NdbUser == null) {
				Session[KEY_CACHERETURNURL] = returnUrl;
				Response.Redirect("../signin/signin.aspx", true);
				return false;
			} else {
				Session.Remove(KEY_CACHERETURNURL);
				return true;
			}
		}

		public bool IsSignIn() {
			// for development
			//			NdbUser = new UserModel("ssuksmith", "password", "Smith Suksmith", (TabRoleEnum)1023, "0692501", 6, 7);
			//			NdbUser = new UserModel("ssuksmith", "password", "Smith Suksmith", (TabRoleEnum)1023, null);
			//			NdbUser = new UIManager().SignIn("FNS0SXS", "password");

			// for development, uncomment this
			NdbUser = new UIManager().SignIn("TEST", "password");

			if (NdbUser == null) {
				Session[KEY_CACHERETURNURL] = Request.RawUrl;
				Response.Redirect("../signin/signin.aspx", true);
				return false;
			} else {
				Session.Remove(KEY_CACHERETURNURL);
				return true;
			}

		}
		*/

		/// <summary>
		///     Handles errors that may be encountered when displaying this page.
		///     <param name="e">An EventArgs that contains the event data.</param>
		/// </summary>
		protected override void OnError(EventArgs e) {
			//NdbLog.WriteError(NdbLog.FormatException(Server.GetLastError(), UNHANDLED_EXCEPTION));
			base.OnError(e);
		}
	} // class PageBase


	/// <summary>
	///     The code-behind base class for all user control modules.
	///     <remarks>
	///         This class derives off of UserControl. 
	///     </remarks>
	/// </summary>
	public class ModuleBase : System.Web.UI.UserControl {

		private const String UNHANDLED_EXCEPTION = "Unhandled Exception:";
		private const String KEY_CACHECART = "Cache:ShoppingCart:";
		private const String KEY_CACHEUSER = "Cache:User:";
    
		private String basePathPrefix;

		/// <value>
		///     Property PathPrefix is used to get or set the file path prefix to be used by the control.
		///     <remarks> 
		///         Sets the value PathPrefix. 
		///         Gets the value PathPrefix. 
		///     </remarks>
		/// </value>
		public String PathPrefix {
			get {
				if (null == basePathPrefix) {
					basePathPrefix = PageBase.UrlBase;
				}
				return basePathPrefix;
			}
			set {
				basePathPrefix = value;
			}
		}

		public User NdbUser {
			get {
				try {
					return (User)(Session[KEY_CACHEUSER]);
				} catch {
					return (null);  // for design time
				}
			}
			set {
				if ( null == value ) {
					Session.Remove(KEY_CACHEUSER);
				} else {
					Session[KEY_CACHEUSER] = value;
				}
			}
		}

		/*
		/// <value>
		///     Property Customer is used to get or set the data for the logged on customer.
		///     <remarks> 
		///         Sets the value Customer. 
		///         Gets the value Customer. 
		///     </remarks>
		/// </value>
		public UserModel NdbUser {
			get {
				try {
					return (UserModel)(Session[KEY_CACHEUSER]);
				} catch {
					return (null);  // for design time
				}
			}
			set {
				if ( null == value ) {
					Session.Remove(KEY_CACHEUSER);
				}
				else {
					Session[KEY_CACHEUSER] = value;
				}
			}
		}
		*/
        
	} // class ModuleBase

}
