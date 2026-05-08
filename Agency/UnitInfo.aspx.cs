/*
 * UnitInfo
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Agency/UnitInfo.aspx.cs 1     6/03/13 2:01p Jshi $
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

namespace Ndb8.Web.Agency 
{
	/// <summary>
	/// Summary description for UnitInfo.
	/// </summary>
	public partial class UnitInfo : PageBase 
	{
		protected System.Web.UI.WebControls.Button ButtonCancel;


	

		private string stateId, agencyId, programId, programType;
		
		protected Ndb8.Web.TabMenu TabMenu;

		Lookup lookup = new Lookup();

		protected void Page_Load(object sender, System.EventArgs e) 
		{
			if (IsSignIn) 
			{
				string tabName = (Request.QueryString["tab"] == null) ? "SUBMISSION" : Request.QueryString["tab"].ToUpper();
				if (tabName == "FORMVIEW")
					TabMenu.TabId = 3;

				ltrAgencyName.Visible = false;
				ltrPhone.Visible = false;
				ltrAgencyType.Visible = false;
				ltrAddress.Visible = false;
				ltrCity.Visible = false;
				ltrState.Visible = false;
				ltrZip.Visible = false;
				ltrProgramDate.Visible = false;
				ltrParent.Visible = false;
				
				lblAgencyName.Visible = false;
				lblPhone.Visible = false;
				lblAgencyType.Visible = false;
				lblAddress.Visible = false;
				lblCity.Visible = false;
				lblState.Visible = false;
				lblZip.Visible = false;
				lblProgramDate.Visible = false;
				lblParent.Visible = false;

				if (!IsPostBack) 
				{
					stateList.DataSource = lookup.GetStateList();
					stateList.DataTextField = "Display";
					stateList.DataValueField = "StateId";
					stateList.DataBind();

					stateList.Enabled = true;
					agencyList.Enabled = true;
					RadioALL.Checked = true;

					UpdateProgram();
				} 
				else
				{
					//ViewState["programId"] = programList.SelectedItem.Value.Trim();
				    //ViewState["agencyId"] = agencyList.SelectedItem.Value.Trim();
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


		protected void ItemDataBound(object sender, DataGridItemEventArgs e) 
		{
			DataGridItem item = e.Item;
			string backColor = (item.ItemType == ListItemType.Item) ? "white" : "#F7F7F7";
			if ((item.ItemType == ListItemType.Item) || (item.ItemType == ListItemType.AlternatingItem)) 
			{
				item.Attributes.Add("onmouseover", "this.style.backgroundColor='#738A9C';this.style.color='#F7F7F7'");
				item.Attributes.Add("onmouseout", "this.style.backgroundColor='" + backColor + "';this.style.color='#4A3C8C'");
			}
		}

		protected void PageIndexChange(object sender, DataGridPageChangedEventArgs e) 
		{
			gridForm.CurrentPageIndex = e.NewPageIndex;
			UpdateGrid();
		}

		protected void ButtonSearch_Click(object sender, System.EventArgs e) 
		{
            
            UpdateGrid();
            gridForm.Visible = true;
		}

	/*	private void ButtonCancel_Click(object sender, System.EventArgs e) 
		{
			Response.Redirect("AgencySearch.aspx");
		}
	*/

		private void UpdateAgency() 
		{
			stateId = stateList.SelectedItem.Value;
			if (ViewState["programId"] != null) 
			{
				programId =programList.SelectedItem.Value;
				
				agencyList.DataSource = lookup.GetProgramAgencyList(Convert.ToInt32(stateId), programId);
				agencyList.DataTextField = "Display";
				agencyList.DataValueField = "AgencyId";
				agencyList.DataBind();

				if (agencyList.Items.Count > 0) 
				{
					agencyList.Enabled = true;
				{
					if (ViewState["agencyId"] != null) 
					{
						for (int i = 0; i < agencyList.Items.Count; i++) 
						{
							if (agencyList.Items[i].Value.Trim() == (string)ViewState["agencyId"]) 
								agencyList.SelectedIndex = i;
						}
					}
					ViewState["agencyId"] = agencyList.SelectedItem.Value;
				}
				}
			}
            gridForm.Visible = false;
            gridForm.CurrentPageIndex = 0;
						
		}

		private void UpdateProgram() 
		{
			stateId = stateList.SelectedItem.Value;
			if(RadioFSP.Checked)
				programType = "FSP";
			else if(RadioSNP.Checked)
				programType = "SNP";
			else programType = "ALL";
		
//			programList.DataSource = lookup.GetStateProgramList(Convert.ToInt32(stateId), programType);
////			DataSet dsProgram = lookup.GetStateProgramList(Convert.ToInt32(stateId), programType);
////			dsProgram = ConvertDisplay.UpdateDataSet(dsProgram, "Display", 0);
////			programList.DataSource = dsProgram;

			DataSet dsProgram = lookup.GetStateProgramList(Convert.ToInt32(stateId), programType);
			DataView dv = ConvertDisplay.UpdateDataSetView(dsProgram, "Display", 0, "ProgramId");
			programList.DataSource = dv;

			programList.DataTextField = "Display";
			programList.DataValueField = "ProgramId";
			programList.DataBind();

			if (programList.Items.Count > 0) 
			{
				programList.Enabled = true;
				if (ViewState["programId"] != null) 
				{
					for (int i = 0; i < programList.Items.Count; i++) 
					{
						if (programList.Items[i].Value.Trim() == (string)ViewState["programId"]) 
							programList.SelectedIndex = i;
					}				
				}
				ViewState["programId"] = programList.SelectedItem.Value;
				lblGrid.Text = "";
				UpdateAgency();
			}
			else 
			{
			 lblGrid.Text = "<BR><BR>&nbsp;No agencies found.";
			 agencyList.Items.Clear();
			 agencyList.Enabled = false;
			}           
			
		}

		protected void stateList_SelectedIndexChanged(object sender, System.EventArgs e) 
		{
			UpdateProgram();
            
		}

		protected void programList_SelectedIndexChanged(object sender, System.EventArgs e) 
		{
			UpdateAgency();
            
		}

        protected void agencyList_SelectedIndexChanged(object sender, System.EventArgs e)
        {
            gridForm.Visible = false;
            gridForm.CurrentPageIndex = 0; 
 
        }

		private void UpdateGrid() 
		{
			ltrAgencyName.Visible = true;
			ltrPhone.Visible = true;
			ltrAgencyType.Visible = true;
			ltrAddress.Visible = true;
			ltrCity.Visible = true;
			ltrState.Visible = true;
			ltrZip.Visible = true;
			ltrProgramDate.Visible = true;
			ltrParent.Visible = true;

			lblAgencyName.Visible = true;
			lblPhone.Visible = true;
			lblAgencyType.Visible = true;
			lblAddress.Visible = true;
			lblCity.Visible = true;
			lblState.Visible = true;
			lblZip.Visible = true;
			lblProgramDate.Visible = true;
			lblParent.Visible = true;

			if (programList.Items.Count > 0) 
			{
				agencyId = agencyList.SelectedItem.Value;
				programId = programList.SelectedItem.Value.Trim();
				//}
				lblGrid.Text = "";//added now
			
				DataSet		ds;
				DataTable	dt;
				DataRow		dr;
				ds = lookup.GetAgencyInfo(agencyId);
				dt = ds.Tables[0];
				dr = dt.Rows[0]; 
				lblAgencyName.Text = dr["Name"].ToString();
				lblAgencyType.Text = dr["AgencyTypeId"].ToString();
				if(dr["DistributionAgencyId"].ToString() != "0" && 
					(programId == "FD" || programId == "FDPIR" || programId == "CSFP"))
				{
					lblAgencyType.Text = "DA&nbsp;" + "Code:&nbsp;" + dr["DistributionAgencyId"].ToString();
					lblParent.Text = dr["AgencyParent"].ToString();
				}
				else
				{
					if(dr["AgencyTypeId"].ToString().Trim() == "SA")
						lblParent.Text = dr["ShortName"].ToString();
					else
						lblParent.Text = dr["AgencyParent"].ToString();
				}
				lblPhone.Text = dr["PhoneNumber"].ToString();
				lblAddress.Text = dr["Address1"].ToString();
				if(dr["Address2"].ToString() != "")
					lblAddress.Text += "</br>" + dr["Address2"].ToString();
				if(dr["Address3"].ToString() != "")
					lblAddress.Text += "</br>" + dr["Address3"].ToString();
				if(dr["Address4"].ToString() != "")
					lblAddress.Text += "</br>" + dr["Address4"].ToString();
				lblCity.Text = dr["City"].ToString();
				lblState.Text = dr["State"].ToString();
				lblZip.Text = dr["ZipCode"].ToString();

				ds = lookup.GetAgencyProgramTime(agencyId, programId);
				dt = ds.Tables[0];
				if (dt.Rows.Count == 0)
					lblProgramDate.Text = "Start: " + "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;End: " ;
				else
				{
					dr = dt.Rows[0];
					lblProgramDate.Text = "Start: " + dr["StartDate"] + "&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;End: " + dr["EndDate"];
				}

				ds = lookup.GetFormList(agencyId, programId);
				gridForm.DataSource = ds.Tables[0].DefaultView;
				gridForm.DataBind();
			}
			else 
			{
				lblGrid.Text = "<BR><BR>&nbsp;No agencies found.";
				agencyList.Enabled = false;	
	
				ltrAgencyName.Visible = false;
				ltrPhone.Visible = false;
				ltrAgencyType.Visible = false;
				ltrAddress.Visible = false;
				ltrCity.Visible = false;
				ltrState.Visible = false;
				ltrZip.Visible = false;
				ltrProgramDate.Visible = false;
				ltrParent.Visible = false;

				lblAgencyName.Visible = false;
				lblPhone.Visible = false;
				lblAgencyType.Visible = false;
				lblAddress.Visible = false;
				lblCity.Visible = false;
				lblState.Visible = false;
				lblZip.Visible = false;
				lblProgramDate.Visible = false;
				lblParent.Visible = false;
			}
		}

		protected void OnCheckedChanged(object sender, System.EventArgs e) 
		{
			
            UpdateProgram();
            gridForm.CurrentPageIndex = 0;
        }
	}
}
