/*
 * ConfirmJob
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Admin/ConfirmJob.aspx.cs 1     6/03/13 2:01p Jshi $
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
using System.Text;

using Ndb8.Web;
using Ndb8.Business;
using Ndb8.Common;

namespace Ndb8.Web.Admin
{
	/// <summary>
	/// Summary description for ConfirmJob.
	/// </summary>
	public partial class ConfirmJob : PageBase 
	{

		protected System.Web.UI.WebControls.Button ButtonCancel;

		Lookup lookup = new Lookup();

		protected void Page_Load(object sender, System.EventArgs e)
		{
			if (IsSignIn) 
			{
				if (!IsPostBack) 
				{
					lblGrid.Text = "<h3>Do you want to update Preload per program and form immediately?</h3><br>";
				}
			}
		}

		protected void OK_Click(object sender, System.EventArgs e) 
		{
			// Get new journal id.
			int referenceId =  0;	
			DataSet	dsRefId = lookup.GetJobReferenceId();
			DataTable	dtRefId = dsRefId.Tables[0];
			DataRow		drRefId = dtRefId.Rows[0];
			referenceId = (int)drRefId["MaxRefId"] + 1;			
	
			// Update database
			DataSet dsGate = (DataSet)Session["dsGate"];
			DataSet dsGateOld = (DataSet)Session["dsGateOld"];

			// Don't overwrite the LoadNow column if the original database value is true.
			VerifyDataSet(dsGate, dsGateOld);
			string selectQuery = @"SELECT * FROM TGate WHERE IsSelectable = '1' ORDER BY MainProgramId, FormId ASC";
			int rowUpdated = lookup.UpdateTable(dsGateOld, selectQuery);
			Session["dsGate"] = null;

			// add job to job table.
			int result = lookup.AddJob(referenceId, "S2..PLoadS2", "Update per Program Form");
			
			DataSet		dsProcess = lookup.GetProcessStatus();
			DataTable	dtProcess = dsProcess.Tables[0];
			DataRow		drProcess = dtProcess.Rows[0];

			if (drProcess["Status"].ToString() == "1") 
			{
				Response.Redirect("Message.aspx?ShowQueue=Q&RefId=" + referenceId.ToString());
			}
			else
			{
				// Start job
				StartProcessJobs();
				Response.Redirect("Message.aspx?ShowQueue=S&RefId=" + referenceId.ToString());
			}	
		}

		protected void No_Click(object sender, System.EventArgs e) 
		{
			Response.Redirect("UpdateDB.aspx");				
		}

		public int StartProcessJobs() 
		{
			int result = lookup.StartProcessJobs("spStartProcess");
			return (result);
		}

		protected void VerifyDataSet(DataSet dsGate, DataSet dsGateOld)
		{
			DataTable dtGate = dsGate.Tables[0];
			DataTable dtGateOld = dsGateOld.Tables[0];
			int nGateRowCount = dtGate.Rows.Count;
			
			for(int i = 0; i<nGateRowCount; i++)
			{
				if(dtGateOld.Rows[i]["LoadNow"].ToString() != "True")
				{
					if ((bool)dtGateOld.Rows[i]["LoadNow"] != (bool)dtGate.Rows[i]["LoadNow"])
					{
						dtGateOld.Rows[i]["LoadNow"] = dtGate.Rows[i]["LoadNow"];
						dtGateOld.Rows[i]["LastUpdateUserId"] = NdbUser.UserId;
					}
				}

				if ((bool)dtGateOld.Rows[i]["IsClosed"] != (bool)dtGate.Rows[i]["IsClosed"])
				{
					dtGateOld.Rows[i]["IsClosed"] = dtGate.Rows[i]["IsClosed"];
					dtGateOld.Rows[i]["LastUpdateUserId"] = NdbUser.UserId;
				}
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
