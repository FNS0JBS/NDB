/*
 * Default
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Default.aspx.cs 1     6/03/13 2:01p Jshi $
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

namespace Ndb8.Web {
	/// <summary>
	/// Summary description for Default.
	/// </summary>
	public partial class Default : PageBase {

		protected void Page_Load(object sender, System.EventArgs e) {
			//NdbUser = null;
			Response.Cookies["ASP.NET_SessionId"].Value = "";
            Response.Cookies["ASP.NET_SessionId"].Secure = true;
            Response.Redirect("Home/SignIn.aspx");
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
