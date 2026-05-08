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
using Ndb8.Common;
using Ndb8.Business;

namespace  Ndb8.Web.Ndb {
	/// <summary>
	/// Summary description for ElementDefinition.
	/// </summary>
	public partial class ElementDefinition : NdbPageBase
	{
		protected System.Web.UI.WebControls.Table Table1;
	
		protected string elementId,elementDescription,elementDefinition,elementNote,programName;
		Lookup ui = new Lookup();

		protected void Page_Load(object sender, System.EventArgs e)
		{
			if (Request.QueryString["ElementId"]!= null){
				elementId = Request.QueryString["ElementId"].ToString();
				ui.GetElementDefinition(elementId,out programName,out elementDescription,out elementDefinition,out elementNote);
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
	}
}
