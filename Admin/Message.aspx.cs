/*
 * Message
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Admin/Message.aspx.cs 1     6/03/13 2:01p Jshi $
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
	/// Summary description for Message.
	/// </summary>
	public partial class Message : PageBase
	{

		protected void Page_Load(object sender, System.EventArgs e)
		{
			if (IsSignIn) 
			{
				if (!IsPostBack) 
				{
					lblGrid.Text = "";
					switch(Request["ShowQueue"])
					{
						case "Q":				
							lblGrid.Text += @"The system is currently busy loading other data. 
								Your job is queued.</br></br>";
							break;
						case "S":
							lblGrid.Text += @"Your jobs are successfuly executing.</br></br>";
							break;
						case "N":
							lblGrid.Text += @"Your nightly gate settings are saved to database.</br></br>";
							break;
						case "F":	
							lblGrid.Text += @"<h3>Login to PCIMS Mainframe failed. The job is not added.</h3><br></br>";
							break;
						case "E":	
							lblGrid.Text += @"<h3>A PCIMS job has been queued now. Please wait until it is done. The job is not added.</h3><br></br>";
							break;
					}

					if (Request["RefId"] != "0")
						lblGrid.Text += @"Your job reference ID is " + Request["RefId"].ToString() + ".</br></br>";
				
					
				}
			}
		}

		protected void OK_Click(object sender, System.EventArgs e) 
		{
			Response.Redirect("../Common/MenuList.aspx?m=211");				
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
