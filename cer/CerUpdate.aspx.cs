using System;
using System.Collections;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;
//using System.Web.Mail;
using System.IO;
using System.Configuration;
using System.Diagnostics;
using System.Net.Mail;

using Ndb8.Business;
using Ndb8.DataAccess;
using Ndb8.Web;

namespace Ndb8.Web.Cer
{
	/// <summary>
	/// Summary description for CerAdd.
	/// </summary>
	public partial class CerUpdate : PageBase
//		System.Web.UI.Page
	{
//		protected System.Web.UI.HtmlControls.HtmlTable Table1;
		protected System.Web.UI.WebControls.TextBox			NDBtables;
		
		CerLookup lookup = new CerLookup();

		private const string DISTRIBUTE_TO_NONE = "--- None ---";

		private const byte TEXTTYPE_INSTRUCTION = 0;
		private const byte TEXTTYPE_SUCCESS = 1;
		private const byte TEXTTYPE_ERROR = 2;

		private string CerId = null;
		private static string Originator = null;
        
		protected void Page_Load(object sender, System.EventArgs e)
		{
			/* 
			 * YL
			 * Create the link between the client-side button clicks and the
			 * corresponding JavaScript functions
			 */
			this.CER_delete.Attributes.Add("onClick", "return Confirm_CER_Deletion();");
			this.Submit.Attributes.Add("onClick", "return ValidateSubmit();");

			CerId = Request.QueryString["CerId"];
			if (IsSignIn) { 
			 	if (!IsPostBack) { 
				 	DataSet ds = lookup.GetvCerUpdateData(CerId);
					if  (ds.Tables[0].Rows.Count > 0 ) 
					{
						DataTable dt = ds.Tables[0];
						DataRow dr= dt.Rows[0];
						Originator = dr["Originator"].ToString().Trim().ToUpper();
						dDateText.Text						= dr["CerDate"].ToString();
						CerNumber.Text						= dr["CerId"].ToString();
						CerNumber.Visible					= true;
						ServiceRequested_load(dr["ServiceRequest"].ToString());
						SRPCERNo.Text						= dr["SRPControlNumber"].ToString();
						PreviousCERNo.Text					= dr["PreviousServiceRequestNumber"].ToString();
						DateRequired.Text					= dr["DateRequire"].ToString();
						OtherSystemAffected.Text			= dr["OtherSystemAffect"].ToString();
						PriorityOfRequest_load(dr["PriorityOfRequest"].ToString());
						ReferredBy_load(dr["ReferBy"].ToString().Trim());
						Division.Text						= dr["Division"].ToString();
						EmailAddress.Text					= dr["EmailAddress"].ToString();
						Phone.Text							= dr["Phone"].ToString();
						ProgramReportNumber.Text			= dr["ProgramReportNumber"].ToString();
						Frequency_load(dr["Frequency"].ToString().Trim());
						c_yr.Text							= dr["Year"].ToString();
						FNSforms.Text						= dr["FNSForm"].ToString();
						DataElements.Text					= dr["DataElement"].ToString();
						SourceDocument.Text					= dr["SourceDocument"].ToString();
						BriefSummary.Text					= dr["BriefSummary"].ToString();
						Details.Text						= dr["Detail"].ToString();
						//						Attachment_text.Text				= dr["Attachment"].ToString();
						//						Attachment_Hyperlink.NavigateUrl    = dr["Attachment_HyperlinkNavigateUrl"].ToString();
						//						Attachment_Hyperlink.Text			= dr["Attachment_HyperlinkText"].ToString();
						if (dr["Attachment"].ToString().Length > 0)
						{
							Attachment_text.Text = dr["Attachment"].ToString();
							Attachment_Hyperlink.NavigateUrl = "GetDoc.aspx?CerId=" + CerId;
							Attachment_Hyperlink.Text = "View Attachment";
						}
						else
						{
							Attachment_text.Text = "None provided";
							Attachment_Hyperlink.NavigateUrl = "";
							Attachment_Hyperlink.Text = "";
						}
						RetestCommentDate.Text				= dr["RetestCommentDate"].ToString();
						RetestComment.Text					= dr["RetestComment"].ToString();
						RetestedBy.Text						= dr["RetestBy"].ToString();
						ApprovedBy.Text						= dr["ApproveBy"].ToString();
						ApprovedDate.Text					= dr["ApproveDate"].ToString();
						DateReceived.Text					= dr["DateReceive"].ToString();
						DistributeTo_load(dr["DistributeTo"].ToString().Trim());
						Stati_load(dr["Status"].ToString().Trim());
						MainFrameDate.Text = dr["MainFrameDate"].ToString();
						MainFrameResolution.Text = dr["MainFrameResolution"].ToString();
						PIDDate.Text = dr["PIDDate"].ToString();
						PIDResolution.Text = dr["PIDResolution"].ToString();
						BackendDate.Text = dr["BackendDate"].ToString();
						BackendResolution.Text = dr["BackendResolution"].ToString();
						FrontendDate.Text = dr["FrontendDate"].ToString();
						FrontendResolution.Text = dr["FrontendResolution"].ToString();
						ConclusionDate.Text = dr["ConclusionDate"].ToString();
						Conclusion.Text = dr["Conclusion"].ToString();

						ViewState["DistributeTo"] = dr["DistributeTo"].ToString().Trim();
						ViewState["Status"] = dr["Status"].ToString().Trim();

						if ( Originator != NdbUser.UserId.Trim().ToUpper()) 
						{
							Disable_User_Edits();
							//CER_delete.Visible = false;
						}

						if (!NdbUser.Contractor)
						{
							Disable_Contractor_Edits();
						}

						if ((Originator != NdbUser.UserId.Trim().ToUpper()) && 
							(!NdbUser.Contractor))
						{
							Submit.Enabled = false;
						}
					}
					else
					{
						InstructionText_Set(TEXTTYPE_ERROR, "Error:  Unable to retrieve data for CR No. " + CerId);
					}
				}
//				else {
//					Process_data();
//				}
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

		private void ServiceRequested_load(string Service)
		{
			DataSet ds = lookup.GetServiceRequested();
			ServiceRequested.DataTextField   = "ServiceRequest";
			ServiceRequested.DataValueField  = "Id";
			ServiceRequested.DataSource      = ds.Tables[0].DefaultView;
			ServiceRequested.RepeatLayout    = System.Web.UI.WebControls.RepeatLayout.Flow;
			ServiceRequested.RepeatDirection = RepeatDirection.Horizontal;
			ServiceRequested.DataBind();
			for (int i = 0; i < ServiceRequested.Items.Count; i++) 
				if (ServiceRequested.Items[i].Text == Service)
					ServiceRequested.SelectedIndex = i;
		}

		private void PriorityOfRequest_load(string Priority)
		{
			DataSet ds = lookup.GetPriorityOfRequest();
			PriorityOfRequest.DataTextField   = "Priority";
			PriorityOfRequest.DataValueField  = "ID";
			PriorityOfRequest.DataSource      = ds.Tables[0].DefaultView;
			PriorityOfRequest.RepeatLayout    = System.Web.UI.WebControls.RepeatLayout.Flow;
			PriorityOfRequest.RepeatDirection = RepeatDirection.Horizontal;
			PriorityOfRequest.DataBind();
			for (int i = 0; i < PriorityOfRequest.Items.Count; i++) 
				if (PriorityOfRequest.Items[i].Text == Priority)
					PriorityOfRequest.SelectedIndex = i;
		}

		private void Frequency_load(string Freq)
		{
			DataSet ds = lookup.GetFrequency();
			Frequency.DataTextField   = "Frequency";
			Frequency.DataValueField  = "ID";
			Frequency.DataSource      = ds.Tables[0].DefaultView;
			Frequency.RepeatLayout    = System.Web.UI.WebControls.RepeatLayout.Flow;
			Frequency.RepeatDirection = RepeatDirection.Horizontal;
			Frequency.DataBind();
			for (int i = 0; i < Frequency.Items.Count; i++) 
				if (Frequency.Items[i].Text.Trim() == Freq)
					Frequency.SelectedIndex = i;
		}

		private void ReferredBy_load(string Referrer)
		{
			ReferredBy.DataSource     = lookup.GetReferredBy();
			ReferredBy.DataTextField  = "Name";
			ReferredBy.DataValueField = "UserId";
			ReferredBy.DataBind();
			for (int i = 0; i < ReferredBy.Items.Count; i++) 
				if (ReferredBy.Items[i].Text.Trim() == Referrer)
					ReferredBy.SelectedIndex = i;
		}

		private void DistributeTo_load(string whom)
		{
			DistributeTo.DataSource     = lookup.GetDistributeTo();
			DistributeTo.DataTextField  = "email";
			DistributeTo.DataValueField = "email";
			DistributeTo.DataBind();
			for (int i = 0; i < DistributeTo.Items.Count; i++) 
				if (DistributeTo.Items[i].Text.Trim() == whom)
					DistributeTo.SelectedIndex = i;
		}

		private void Stati_load(string status)
		{
//			DataSet ds = lookup.GetStati();
//			Stati.DataTextField   = "Status";
//			Stati.DataValueField  = "ID";
//			Stati.DataSource      = ds.Tables[0].DefaultView;
//			Stati.RepeatLayout    = System.Web.UI.WebControls.RepeatLayout.Flow;
//			Stati.RepeatDirection = RepeatDirection.Horizontal;
//			Stati.DataBind();
//			for (int i = 0; i < Stati.Items.Count; i++) 
//				if (Stati.Items[i].Text == status)
//					Stati.SelectedIndex = i;

			if (status.ToUpper() == "NOT REVIEWED") Status1.Checked = true;
			else if (status.ToUpper() == "PENDING") Status2.Checked = true;
			else if (status.ToUpper() == "IN PROGRESS") Status3.Checked = true;
			else if (status.ToUpper() == "WAIT FOR RETEST") Status4.Checked = true;
            else if (status.ToUpper() == "COMPLETED") 
			{
				Status5.Checked = true;
				Status1.Enabled = false;
				Status2.Enabled = false;
				Status3.Enabled = false;
				Status4.Enabled = false;
				Status5.Enabled = false;
				ApprovedBy.Enabled = false;
			}

            //by default, all check box are enabled. so we need to disable them.
            //if not AcuSys contractors, all check boxes will be disabled in a later procedure, so no worries here.
            //here we only consider Acusys contractors other than Jerry and JB.
            if ((NdbUser.UserId != "FNS0JHK") && (NdbUser.UserId != "FNS0JBS"))
            {
                //allow contractors to see status 1,2,3 checkbox if in "Wait for Retest" status
				if (Status4.Checked)
				{
					Status1.Enabled = NdbUser.Contractor;
					Status2.Enabled = NdbUser.Contractor;
					Status3.Enabled = NdbUser.Contractor;
				}
				Status4.Enabled = !Status5.Checked && NdbUser.Contractor;
				Status5.Enabled = false;    //by default, no one can complete the CR except JB and Jerry.
			}
            

            

		}

		private void Disable_User_Edits()
		{
			SRPCERNo.Enabled = false;
			ServiceRequested.Enabled = false;
			PreviousCERNo.Enabled = false;
			DateRequired.Enabled = false;
			OtherSystemAffected.Enabled = false;
			PriorityOfRequest.Enabled = false;
			ReferredBy.Enabled = false;
			Division.Enabled = false;
			EmailAddress.Enabled = false;
			Phone.Enabled = false;
			ProgramReportNumber.Enabled = false;
			Frequency.Enabled = false;
			c_yr.Enabled = false;
			FNSforms.Enabled = false;
			DataElements.ReadOnly = true;
			//NDBtables.ReadOnly = true;
			SourceDocument.ReadOnly = true;
			BriefSummary.ReadOnly = true;
			Details.ReadOnly = true;
//			txtFileContents.Text= dr[""].ToString();
			Attachment_text.Enabled = false;
		    RetestCommentDate.Enabled = false;
			RetestComment.ReadOnly = true;
			RetestedBy.Enabled = false;
			ApprovedBy.Enabled = false;
			ApprovedDate.Enabled = false;
		}

		private void Disable_Contractor_Edits()
		{
			CER_delete.Visible = false;
			DistributeTo.Enabled = false;
			DateReceived.Enabled = false;
			//Stati.Enabled = false;
			Status1.Enabled = false;
			Status2.Enabled = false;
			Status3.Enabled = false;
			Status4.Enabled = false;
			Status5.Enabled = false;
			MainFrameDate.Enabled = false;
			MainFrameResolution.ReadOnly = true;
			PIDDate.Enabled = false;
			PIDResolution.ReadOnly = true;
			BackendDate.Enabled = false;
			BackendResolution.ReadOnly = true;
			FrontendDate.Enabled = false;
			FrontendResolution.ReadOnly = true;
			ConclusionDate.Enabled = false;
			Conclusion.ReadOnly = true;
		}

		protected void Submit_Click(object sender, System.EventArgs e)
		{
			Process_data();
		}

		private void Process_data()
		{
			bool blnSuccess;
			string strDistributeTo = "";
			string strStatus = "";
            

			if (DistributeTo.SelectedItem.Text == DISTRIBUTE_TO_NONE)
				strDistributeTo = "";
			else
				strDistributeTo = DistributeTo.SelectedItem.Text;
			/*
			 * If the Approved By field contains text, then the user has approved the
			 * resolution of the CER.  Convert the CER's status to "Completed".
			 */
			if (ApprovedBy.Text.Trim() == "")
			{
				//strStatus = Stati.SelectedItem.Text;
				if (Status1.Checked) strStatus = "Not Reviewed";
				else if (Status2.Checked) strStatus = "Pending";
				else if (Status3.Checked) strStatus = "In Progress";
				else if (Status4.Checked) strStatus = "Wait for Retest";
				else if (Status5.Checked) strStatus = "Completed";
			}
			else
				strStatus = "Completed";

			string sql  = "UPDATE " + SqlAccess.SqlDB_UserData + "..TCer SET ";
			sql += "SRPControlNumber = " + DBConvert_Numeric(SRPCERNo.Text) + ", ";
			sql += "ServiceRequest = " + DBConvert_Text(ServiceRequested.SelectedItem.Text, false) + ", ";
			sql += "PreviousServiceRequestNumber = " + DBConvert_Numeric(PreviousCERNo.Text) + ", ";
			sql += "DateRequire = " + DBConvert_Date(DateRequired.Text) + ", ";
			sql += "OtherSystemAffect = " + DBConvert_Text(OtherSystemAffected.Text, true) + ", ";
			sql += "PriorityOfRequest = " + DBConvert_Text(PriorityOfRequest.SelectedItem.Text, true) + ", ";
			sql += "ReferBy = " + DBConvert_Text(ReferredBy.SelectedItem.Text, true) + ", ";
			sql += "Division = " + DBConvert_Text(Division.Text, true) + ", ";
			sql += "EmailAddress = " + DBConvert_Text(EmailAddress.Text, true) + ", ";
			sql += "Phone = " + DBConvert_Text(Phone.Text, true) + ", ";
			sql += "ProgramReportNumber = " + DBConvert_Text(ProgramReportNumber.Text, true) + ", ";
			sql += "Frequency = " + DBConvert_Text(Frequency.SelectedItem.Text, true) + ", ";
			sql += "[Year] = " + DBConvert_Text(c_yr.Text, true) + ", ";
			sql += "FNSForm = " + DBConvert_Text(FNSforms.Text, true) + ", ";
			sql += "DataElement = " + DBConvert_Text(DataElements.Text, true) + ", ";
			sql += "SourceDocument = " + DBConvert_Text(SourceDocument.Text, true) + ", ";
			sql += "BriefSummary = " + DBConvert_Text(BriefSummary.Text, true) + ", ";
			sql += "Detail = " + DBConvert_Text(Details.Text, true) + ", ";
			sql += "Status = " + DBConvert_Text(strStatus, false) + ", ";
			sql += "RetestCommentDate = " + DBConvert_Date(RetestCommentDate.Text) + ", ";
			sql += "RetestComment = " + DBConvert_Text(RetestComment.Text, true) + ", ";
			sql += "RetestBy = " + DBConvert_Text(RetestedBy.Text, true) + ", ";
			sql += "ApproveBy = " + DBConvert_Text(ApprovedBy.Text, true) + ", ";
			sql += "ApproveDate = " + DBConvert_Date(ApprovedDate.Text) + ", ";
			sql += "DistributeTo = " + DBConvert_Text(strDistributeTo, true) + ", ";
			sql += "DateReceive = " + DBConvert_Date(DateReceived.Text) + ", ";
			sql += "MainFrameDate = " + DBConvert_Date(MainFrameDate.Text) + ", ";
			sql += "MainFrameResolution = " + DBConvert_Text(MainFrameResolution.Text, true) + ", ";
			sql += "PIDDate = " + DBConvert_Date(PIDDate.Text) + ", ";
			sql += "PIDResolution = " + DBConvert_Text(PIDResolution.Text, true) + ", ";
			sql += "BackendDate = " + DBConvert_Date(BackendDate.Text) + ", ";
			sql += "BackendResolution = " + DBConvert_Text(BackendResolution.Text, true) + ", ";
			sql += "FrontendDate = " + DBConvert_Date(FrontendDate.Text) + ", ";
			sql += "FrontendResolution = " + DBConvert_Text(FrontendResolution.Text, true) + ", ";
			sql += "ConclusionDate = " + DBConvert_Date(ConclusionDate.Text) + ", ";
			sql += "Conclusion = " + DBConvert_Text(Conclusion.Text, true) + ", ";
            sql += "UpdateDateTime = GETDATE()" + " ";
			sql += "WHERE CerId = " + CerId;
			SqlConnection con = new SqlConnection(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"]);
			con.Open();
			SqlCommand cmd = new SqlCommand(sql, con);
			cmd.CommandType = CommandType.Text;
			try 
			{
				int RowsAffected = cmd.ExecuteNonQuery();
				InstructionText_Set(TEXTTYPE_SUCCESS, "CR updated successfully.");
				blnSuccess = true;
			}
			catch (Exception ex)
			{
				InstructionText_Set(TEXTTYPE_ERROR, "Submit command failed - " + ex.Message);
				blnSuccess = false;
			}
			finally
			{
				con.Close();
			}

			//if (blnSuccess && (DistributeTo.SelectedIndex > 0))
			//{
			//	NotifyContractorByEmail();
			//}
			if (blnSuccess)
			{
				string strViewStateDistributeTo = ViewState["DistributeTo"].ToString();
				string strViewStateStatus = ViewState["Status"].ToString();

				if ( Originator == NdbUser.UserId.Trim().ToUpper()) 
				{
					if ((strViewStateStatus != strStatus) &&
						(strStatus.ToUpper() == "COMPLETED"))
					{
						Status5.Checked = true;
						Status1.Checked = false;
						Status2.Checked = false;
						Status3.Checked = false;
						Status4.Checked = false;
						EmailCERCompleted();
					}
					else if (strStatus.ToUpper() == "IN PROGRESS")
                    {
                        EmailCERAssigned();
                    }
                    else
					{
						EmailCERUpdated();
					}
				}
				else
				{
					if ((strViewStateStatus != strStatus) &&
						(strStatus.ToUpper() == "COMPLETED"))
					{
						Status5.Checked = true;
						Status1.Checked = false;
						Status2.Checked = false;
						Status3.Checked = false;
						Status4.Checked = false;
						EmailCERCompleted();
					}
                    else if ((strViewStateStatus != strStatus) &&
						(strStatus.ToUpper() == "WAIT FOR RETEST"))
					{
						EmailCERWaitForRetest();
					}
                    else if (strStatus.ToUpper() == "PENDING")
                    {
                        EmailCERUpdated();
                    }
                    else
                    {
                        EmailCERAssigned();
                    }
				}
			}

//			byte[] DocBuffer  = new byte[0];
//			//int DocLen = 0;
//			int IdCer  = CerLookup.INVALID_CER_ID;
//			IdCer = lookup.CerAdd(CerId,
//				NdbUser.UserId,
//				SRPCERNo.Text,
//				ServiceRequested.SelectedItem.Text,
//				PreviousCERNo.Text,
//				DateRequired.Text,
//				OtherSystemAffected.Text,
//				PriorityOfRequest.SelectedItem.Text,
//				ReferredBy.SelectedItem.Text,
//				Division.Text,
//				EmailAddress.Text,
//				Phone.Text,
//				ProgramReportNumber.Text,
//				Frequency.SelectedItem.Text,
//				c_yr.Text,
//				FNSforms.Text,
//				DataElements.Text,
//				NDBtables.Text,
//				SourceDocument.Text,
//				BriefSummary.Text,
//				Details.Text,
//				Stati.SelectedItem.Text,
//				"",     //strDocName; in Update mode attached document can't be modified
//				0,      //DocLen,   
//				"",     //strDocType
//				DocBuffer,
//				RetestCommentDate.Text,
//				RetestComment.Text,
//				RetestedBy.Text,
//				ApprovedBy.Text,
//				ApprovedDate.Text,
//				DistributeTo.SelectedItem.Text,
//				DateReceived.Text,
//				MainFrameDate.Text,
//				MainFrameResolution.Text,
//				PIDDate.Text,
//				PIDResolution.Text,
//				BackendDate.Text,
//				BackendResolution.Text,
//				FrontendDate.Text,
//				FrontendResolution.Text,
//				ConclusionDate.Text,
//				Conclusion.Text
//				);
//
//			if ((IdCer !=  CerLookup.INVALID_CER_ID) && (DistributeTo.SelectedIndex > 0))
//			{
//			    NotifyContractorByEmail();
//			}
		}

		private void EmailCERAssigned()
		{
			
            MailAddress from = new MailAddress(NdbUser.Email);
            if (DistributeTo.SelectedItem.Text == DISTRIBUTE_TO_NONE)
                DistributeTo.SelectedItem.Text = "Jianbai.Shi@usda.gov";

            MailAddress to = new MailAddress(DistributeTo.SelectedItem.Text);
            MailMessage msgMail = new MailMessage(from, to);

            msgMail.CC.Add("FNNDBTeam@usda.gov");
            


			msgMail.Subject = "CR No. " + CerId.ToString() + " Has Been Assigned and Forwarded to " + DistributeTo.SelectedItem.Text;
			msgMail.Body = "CR No. " + CerId.ToString() + "\n\n\n";
			if (FNSforms.Text.Trim() != "")	msgMail.Body += "FNS Form(s):  " + FNSforms.Text + "\n\n";
			if (DataElements.Text.Trim() != "")	msgMail.Body += "Data Element(s):  " + DataElements.Text + "\n\n";
			if (BriefSummary.Text.Trim() != "") msgMail.Body += "Brief Summary:  " + BriefSummary.Text + "\n\n";
			if (Details.Text.Trim() != "") msgMail.Body += "Details:  " + Details.Text + "\n";
			//SmtpMail.SmtpServer = ConfigurationSettings.AppSettings["Ndb8.CER.SMTPServer"];
            string SmtpServer = ConfigurationManager.AppSettings["Ndb8.CER.SMTPServer"];
            SmtpClient client = new SmtpClient(SmtpServer);
			try 
			{ 
				//SmtpMail.Send(msgMail); 
                client.Send(msgMail); 
			}
			catch (Exception ex)
			{
				//InstructionText_Set(TEXTTYPE_ERROR, "CER e-mail notification failed - " + ex.Message);
				string errMsg = "CR e-mail notification failed - " + ex.Message + ".  ";
				while (ex.InnerException != null)
				{
					errMsg += "InnerException:  " + ex.InnerException.ToString() + "  ";
					ex = ex.InnerException;
				}
				InstructionText_Set(TEXTTYPE_ERROR, errMsg);			}
		}

		private void EmailCERCompleted()
		{
			MailAddress from = new MailAddress(EmailAddress.Text);
            MailAddress to = new MailAddress("FNNDBTeam@usda.gov");
            MailMessage msgMail = new MailMessage(from, to);

           if (DistributeTo.SelectedItem.Text.Trim() != DISTRIBUTE_TO_NONE)
           {
               msgMail.To.Add(DistributeTo.SelectedItem.Text);
               
           }
           else
           {
           }
		   msgMail.CC.Add("Tim.Kreh@usda.gov");           
           
			msgMail.Subject = "CR No. " + CerId.ToString() + " Has Been Updated by an NDB User. Status: Completed";
			msgMail.Body = "CR No. " + CerId.ToString() + " has been updated by an NDB user and is now completed.\n\n\n";
			if (FNSforms.Text.Trim() != "")	msgMail.Body += "FNS Form(s):  " + FNSforms.Text + "\n\n";
			if (DataElements.Text.Trim() != "")	msgMail.Body += "Data Element(s):  " + DataElements.Text + "\n\n";
			if (BriefSummary.Text.Trim() != "") msgMail.Body += "Brief Summary:  " + BriefSummary.Text + "\n\n";
			if (Details.Text.Trim() != "") msgMail.Body += "Details:  " + Details.Text + "\n";
			//SmtpMail.SmtpServer = ConfigurationSettings.AppSettings["Ndb8.CER.SMTPServer"];
            string SmtpServer = ConfigurationManager.AppSettings["Ndb8.CER.SMTPServer"];
            SmtpClient client = new SmtpClient(SmtpServer);
			try 
			{ 
				//SmtpMail.Send(msgMail); 
                client.Send(msgMail);
			}
			catch (Exception ex)
			{
				//InstructionText_Set(TEXTTYPE_ERROR, "CER e-mail notification failed - " + ex.Message);
				string errMsg = "CR e-mail notification failed - " + ex.Message + ".  ";
				while (ex.InnerException != null)
				{
					errMsg += "InnerException:  " + ex.InnerException.ToString() + "  ";
					ex = ex.InnerException;
				}
				InstructionText_Set(TEXTTYPE_ERROR, errMsg);			}
		}


		private void EmailCERUpdated()
		{
			MailAddress from = new MailAddress(EmailAddress.Text);
            MailAddress to = new MailAddress("FNNDBTeam@usda.gov");
            MailMessage msgMail = new MailMessage(from, to);

            if (DistributeTo.SelectedItem.Text.Trim() != DISTRIBUTE_TO_NONE)
            {
                msgMail.To.Add(DistributeTo.SelectedItem.Text);
            }
            else
            {

            }
            
			msgMail.Subject = "CR No. " + CerId.ToString() + " Has Been Updated by an NDB User";
			msgMail.Body = "CR No. " + CerId.ToString() + " has been updated by an NDB user.\n\n\n";
			if (FNSforms.Text.Trim() != "")	msgMail.Body += "FNS Form(s):  " + FNSforms.Text + "\n\n";
			if (DataElements.Text.Trim() != "")	msgMail.Body += "Data Element(s):  " + DataElements.Text + "\n\n";
			if (BriefSummary.Text.Trim() != "") msgMail.Body += "Brief Summary:  " + BriefSummary.Text + "\n\n";
			if (Details.Text.Trim() != "") msgMail.Body += "Details:  " + Details.Text + "\n";
			//SmtpMail.SmtpServer = ConfigurationSettings.AppSettings["Ndb8.CER.SMTPServer"];
            string SmtpServer = ConfigurationManager.AppSettings["Ndb8.CER.SMTPServer"];
            SmtpClient client = new SmtpClient(SmtpServer);
			try 
			{ 
				//SmtpMail.Send(msgMail); 
                client.Send(msgMail); 
			}
			catch (Exception ex)
			{
				//InstructionText_Set(TEXTTYPE_ERROR, "CER e-mail notification failed - " + ex.Message);
				string errMsg = "CR e-mail notification failed - " + ex.Message + ".  ";
				while (ex.InnerException != null)
				{
					errMsg += "InnerException:  " + ex.InnerException.ToString() + "  ";
					ex = ex.InnerException;
				}
				InstructionText_Set(TEXTTYPE_ERROR, errMsg);			}
		}

		private void EmailCERWaitForRetest()
		{
			MailAddress from;

			
            if (NdbUser.Email.Trim() != "")
                {
                    from = new MailAddress(NdbUser.Email);    
                    
                }
                else
                {
                    from = new MailAddress("Jerry.Kuo@usda.gov");
                   
                }

			MailAddress to = new MailAddress(EmailAddress.Text.Trim());
            MailMessage msgMail = new MailMessage(from, to);
            msgMail.CC.Add("FNNDBTeam@usda.gov");
            msgMail.CC.Add("Tim.Kreh@usda.gov");

            if (DistributeTo.SelectedItem.Text != DISTRIBUTE_TO_NONE)
                //msgMail.Cc += ";" + DistributeTo.SelectedItem.Text;
			msgMail.Subject = "CR No. " + CerId.ToString() + " Has Been Fixed. Please Retest";
			msgMail.Body = "CR No. " + CerId.ToString() + " has been fixed and is ready for retest.\n\n\n";
			if (FNSforms.Text.Trim() != "")	msgMail.Body += "FNS Form(s):  " + FNSforms.Text + "\n\n";
			if (DataElements.Text.Trim() != "")	msgMail.Body += "Data Element(s):  " + DataElements.Text + "\n\n";
			if (BriefSummary.Text.Trim() != "") msgMail.Body += "Brief Summary:  " + BriefSummary.Text + "\n\n";
			if (Details.Text.Trim() != "") msgMail.Body += "Details:  " + Details.Text + "\n";
			//SmtpMail.SmtpServer = ConfigurationSettings.AppSettings["Ndb8.CER.SMTPServer"];
            string SmtpServer = ConfigurationManager.AppSettings["Ndb8.CER.SMTPServer"];
            SmtpClient client = new SmtpClient(SmtpServer);
            
			try 
			{ 
				//SmtpMail.Send(msgMail); 
                client.Send(msgMail);
			}
			catch (Exception ex)
			{
				//InstructionText_Set(TEXTTYPE_ERROR, "CER e-mail notification failed - " + ex.Message);
				string errMsg = "CR e-mail notification failed - " + ex.Message + ".  ";
				while (ex.InnerException != null)
				{
					errMsg += "InnerException:  " + ex.InnerException.ToString() + "  ";
					ex = ex.InnerException;
				}
				InstructionText_Set(TEXTTYPE_ERROR, errMsg);
			}
		}

//		private void NotifyContractorByEmail()
//		{
//			MailMessage msgMail = new MailMessage();
//			msgMail.From = EmailAddress.Text;
//			msgMail.To = DistributeTo.SelectedItem.Text;
//			msgMail.Subject = "CER No. " + CerId.ToString();
//			msgMail.Body = "Please review CER No. " + CerNumber.Text + "\n\n";
//			if (SRPCERNo.Text.Trim() != "")	msgMail.Body += "SRP CER No.:  " + SRPCERNo.Text + "\n";
//			msgMail.Body += "Service Requested:  " + ServiceRequested.SelectedItem.Text + "\n";
//			if (PreviousCERNo.Text.Trim() != "") msgMail.Body += "Previous CER No.:  " + PreviousCERNo.Text + "\n";
//			if (DateRequired.Text.Trim() != "")	msgMail.Body += "Date Required:  " + DateRequired.Text + "\n";
//			if (OtherSystemAffected.Text.Trim() != "") msgMail.Body += "Other System(s) Affected:  " + OtherSystemAffected.Text + "\n";
//			msgMail.Body += "Priority of Request:  " + PriorityOfRequest.SelectedItem.Text + "\n";
//			if (ReferredBy.SelectedItem.Text.Trim() != "")
//			{
//				msgMail.Body += "Referred By:  " + ReferredBy.SelectedItem.Text + "\n";
//				if (Division.Text.Trim() != "") msgMail.Body += "Division:  " + Division.Text + "\n";
//				if (Phone.Text.Trim() != "") msgMail.Body += "Phone:  " + Phone.Text + "\n";
//			}
//			if (ProgramReportNumber.Text.Trim() != "")
//			{
//				msgMail.Body += "Program/Report No.:  " + ProgramReportNumber.Text + ", "; 
//				switch (Frequency.SelectedItem.Text.ToUpper())
//				{
//					case "MON": msgMail.Body += "monthly"; break;
//					case "QTR": msgMail.Body += "quarterly"; break;
//					case "YR":  msgMail.Body += "yearly"; break;
//					case "FY":  msgMail.Body += "yearly"; break;
//				}
//				if (c_yr.Text.Trim() != "") msgMail.Body += " " + c_yr.Text + "\n";
//				else msgMail.Body += "\n";
//			}
//			if (FNSforms.Text.Trim() != "")	msgMail.Body += "FNS Form(s):  " + FNSforms.Text + "\n";
//			if (DataElements.Text.Trim() != "")	msgMail.Body += "Data Element(s):  " + DataElements.Text + "\n";
//			if (SourceDocument.Text.Trim() != "") msgMail.Body += "Source Document:  " + SourceDocument.Text + "\n";
//			if (BriefSummary.Text.Trim() != "") msgMail.Body += "Brief Summary:  " + BriefSummary.Text + "\n";
//			if (Details.Text.Trim() != "") msgMail.Body += "Details:  " + Details.Text + "\n";
////			if (Attachment_text.Text.Length > 0) 
////			{
////				if (Attachment_text.Text.Trim().ToUpper() != "NONE PROVIDED")
////				{
////					string strAttachmentDir = ConfigurationSettings.AppSettings["Ndb8.CER.AttachmentDirectory"];
////					string strFileNamePrefix = "CER" + CerId + "_";
////					string strPathName = strAttachmentDir + strFileNamePrefix + Attachment_text.Text.Trim();
////					MailAttachment atcItem = new MailAttachment(strPathName);
////					msgMail.Attachments.Add(atcItem);
////				}
////			}
//			SmtpMail.SmtpServer = ConfigurationSettings.AppSettings["Ndb8.CER.SMTPServer"];
//			//try 
//			//{ 
//				SmtpMail.Send(msgMail); 
//			//}
//			//catch (Exception e)
//			//{
//			//	string ok_txt = e.ToString();
//			//}
//		}

		protected void CER_delete_Click(object sender, System.EventArgs e)
		{
			string message = null;
			message = CerLookup.CER_Delete(CerId);
			/* 
			 * YL
			 * After deleting a CER, return to the particular CER List screen 
			 * from which the user originally navigated
			 */
			if (Session["CER_List_Type"] == null) 
			   Response.Redirect("CerList.aspx");
			else
			   Response.Redirect("CerList.aspx?show=" + Session["CER_List_Type"].ToString());
		}

		private void InstructionText_Set(byte TextType, string Text)
		{
			switch (TextType)
			{
				case TEXTTYPE_INSTRUCTION:
					lblMessage.Text = Text;
					lblMessage.ForeColor = Color.DarkBlue;
					//hiddenMessage.Value = Text;
					break;

				case TEXTTYPE_SUCCESS:
					lblMessage.Text = Text;
					lblMessage.ForeColor = Color.DarkGreen;
					//hiddenMessage.Value = Text;
					break;

				case TEXTTYPE_ERROR:
					lblMessage.Text = Text;
					lblMessage.CssClass = "ndbError";
					//hiddenMessage.Value = Text;
					break;
			}
		}

		private static string DBConvert_Date(string Text)
		{
			if (Text.Trim().Length == 0)
				return "NULL";
			else
				return "'" + Text.Trim() + "'";
		}

		private static string DBConvert_Numeric(string Text)
		{
			if (Text.Trim().Length == 0)
				return "NULL";
			else
				return Text.Trim();
		}

		private static string DBConvert_Text(string Text, bool NullAllowed)
		{
			if (Text.Trim().Length > 0)
				return "'" + Text.Trim().Replace("'", "''") + "'";
			else if (NullAllowed) 
				return "NULL";
			else
				return "''";
		}
	}
}
