using System;
using System.Collections;
using System.ComponentModel;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.Web;
//using System.Web.Mail;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;
using System.IO;
using System.Net;
using System.Net.Mail;

using Ndb8.Business;
using Ndb8.DataAccess;
using Ndb8.Web;

namespace Ndb8.Web.Cer
{
	/// <summary>
	/// Summary description for CerAdd.
	/// </summary>
	/// 
	public partial class CerAdd : PageBase
//		System.Web.UI.Page
	{
		new protected Ndb8.Web.Header Header;
//		protected System.Web.UI.HtmlControls.HtmlTable Table1;

		CerLookup lookup = new CerLookup();
		
		private const byte TEXTTYPE_INSTRUCTION = 0;
		private const byte TEXTTYPE_SUCCESS = 1;
		private const byte TEXTTYPE_ERROR = 2;

		private string CerId = null;
		

		protected void Page_Load(object sender, System.EventArgs e)
		{
			/* 
			 * YL
			 * Create the link between the client-side button click and the
			 * ValidateSubmit() JavaScript function for the Submit button
			 */
			this.Submit.Attributes.Add("onClick", "return ValidateSubmit();");
			

			CerId = Request.QueryString["CerId"];
			if (IsSignIn) 
			{
					if (!IsPostBack) 
				{
						FormFields_User_Init();
					if  (CerId == null) 
					{
						CerNumber_l.Visible = false;
						dDateText.Text = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToShortDateString();

                        //Changed the default implementation time from 7 days to 28 days
						DateRequired.Text = DateTimeConversion.UTCConversion.ConvertUTCToEST().AddDays(28).ToShortDateString(); //DateTime.Today.ToShortDateString();
						//DateRequiredCompareValidator.ValueToCompare = DateTime.Today.ToShortDateString();
						ServiceRequested_load("New");	// default value
						PriorityOfRequest_load("High");	// default value
						Frequency_load("MON");			// default value
						ReferredBy_load(NdbUser.Name);
					}
					else 
					{
						DataSet ds = lookup.GetvCerUpdateData(Request.QueryString["CerId"]);
						DataTable dt = ds.Tables[0];
						DataRow dr= dt.Rows[0];
						dDateText.Text						= dr["dDateText"].ToString();
						CerNumber.Text						= dr["CerNumber"].ToString();
						CerNumber.Visible					= true;
						ServiceRequested_load(dr["ServiceRequest"].ToString());
						SRPCERNo.Text				= dr["SRPControlNumber"].ToString();
						PreviousCERNo.Text	= dr["PreviousServiceRequestNumber"].ToString();
						DateRequired.Text					= dr["DateRequire"].ToString();
						//DateRequiredCompareValidator.ValueToCompare = DateTime.Today.ToShortDateString();
						OtherSystemAffected.Text			= dr["OtherSystemAffect"].ToString();
						PriorityOfRequest_load(dr["PriorityOfRequest"].ToString());
						ReferredBy_load(dr["ReferredBy"].ToString().Trim());
						Division.Text						= dr["Division"].ToString();
						EmailAddress.Text					= dr["EmailAddress"].ToString();
						Phone.Text							= dr["Phone"].ToString();
						ProgramReportNumber.Text			= dr["ProgramReportNumber"].ToString();
						Frequency_load(dr["Frequency"].ToString().Trim());
						c_yr.Text							= dr["Year"].ToString();
						FNSforms.Text						= dr["FNSForm"].ToString();
						DataElements.Text					= dr["DataElement"].ToString();
						//NDBtables.Text						= dr["NDBtables"].ToString();
						SourceDocument.Text					= dr["SourceDocument"].ToString();
						BriefSummary.Text					= dr["BriefSummary"].ToString();
						Details.Text						= dr["Detail"].ToString();
						Attachment_Hyperlink.NavigateUrl    = dr["Attachment_HyperlinkNavigateUrl"].ToString();
						Attachment_Hyperlink.Text			= dr["Attachment_HyperlinkText"].ToString();
						if  (Attachment_Hyperlink.NavigateUrl.Length > 0 )
							 Attachment_Hyperlink.Visible = true;
						Submit.Text = "Update";
						Header.Title = "Update CR";
					}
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

		private void FormFields_User_Init()
		{
			SRPCERNo.Text = "";
			PreviousCERNo.Text = "";
			DateRequired.Text = "";
			OtherSystemAffected.Text = "";
			Division.Text = "";
			EmailAddress.Text = "";
			Phone.Text = "";
			ProgramReportNumber.Text = "";
			c_yr.Text = "";
			FNSforms.Text = "";
			DataElements.Text = "";
			//NDBtables.Text = "";
			SourceDocument.Text = "";
			BriefSummary.Text = "";
			Details.Text = "";
		}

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

		protected void EmailAddress_load(object sender, System.EventArgs e)
		{	
			EmailAddress.Text = NdbUser.Email;
		}


//		private void CustomValidator1_ServerValidate(object source, System.Web.UI.WebControls.ServerValidateEventArgs args)
//		{
//			if ((SRPCERNo.Text == "") 
//			    && (PreviousCERNo.Text  == "") 
//				&& (OtherSystemAffected.Text   == "") 
//				&& (Division.Text == "") 
//				&& (Phone.Text == "") 
//				&& (ProgramReportNumber.Text   == "") 
//				&& (c_yr.Text == "") 
//				&& (FNSforms.Text == "") 
//				&& (DataElements.Text  == "") 
//				&& (SourceDocument.Text == "") 
//				&& (BriefSummary.Text == "") 
//				&& (Details.Text  == "") 
//				&& (ReferredBy.SelectedItem.Text == "")
//				&& (Frequency.SelectedItem.Text == "")
//				&& (txtFileContents.PostedFile.FileName == "")
//			   )
//				args.IsValid = false;
//			else
//				args.IsValid = true;
//		}

		protected void Submit_Click(object sender, System.EventArgs e)
		{
			Process_data();
		}

		private void Process_data()
		{
			string sql = "";
			string strCerId = "";
			string strDocName = "";
			string strDocExt  = "";
			string strDocType = "";
			int    intDocLen  = 0;
			int    intDocExtDotIndex;
			int    intBackslashIndex;
			int    RowsAffected;
			bool   blnSuccess;

			if ((txtFileContents.PostedFile != null) && (txtFileContents.PostedFile.ContentLength > 0))
			{
				strDocName = txtFileContents.PostedFile.FileName;
				intBackslashIndex = strDocName.LastIndexOf(@"\");
				if (intBackslashIndex > 0) 
				{
					strDocName = strDocName.Substring(intBackslashIndex+1);
				}
				intDocExtDotIndex = strDocName.LastIndexOf(@".");
				if (intDocExtDotIndex > 0)
				{
					strDocExt = strDocName.Substring(intDocExtDotIndex);
				}
				strDocType = CerLookup.DocType(strDocExt);
				intDocLen     = txtFileContents.PostedFile.ContentLength;
				byte[] DocBuffer  = new byte[intDocLen];
				Stream objStream;
				objStream = txtFileContents.PostedFile.InputStream;
				//objStream.Read(DocBuffer,0,intDocLen);
				int numBytesToRead = intDocLen;
				int numBytesRead = 0;
				while (numBytesToRead > 0) 
				{
					// Read may return anything from 0 to numBytesToRead.
					int n = objStream.Read(DocBuffer, numBytesRead, numBytesToRead);
					// The end of the file is reached.
					if (n==0)
						break;
					numBytesRead += n;
					numBytesToRead -= n;
				}

				strCerId = lookup.GetNextCerId();
				sql  = "INSERT INTO " + SqlAccess.SqlDB_UserData  + "..TCer ";
				sql += "(CerId, Originator, CerDate, SRPControlNumber, ServiceRequest,";
				sql += " PreviousServiceRequestNumber, DateRequire, OtherSystemAffect,";
				sql += " PriorityOfRequest, ReferBy, Division, EmailAddress, Phone,";
				sql += " ProgramReportNumber, Frequency, [Year], FNSForm, DataElement,";
				sql += " SourceDocument, BriefSummary, Detail, Attachment, Status,";
				sql += " RetestCommentDate, RetestComment, RetestBy, ApproveBy, ApproveDate,";
				sql += " DistributeTo, DateReceive, MainFrameDate, MainFrameResolution,";
				sql += " PIDDate, PIDResolution, BackendDate, BackendResolution,";
				sql += " FrontendDate, FrontendResolution, ConclusionDate, Conclusion) ";
				sql += "VALUES (";
				sql += strCerId + ", ";
				sql += DBConvert_Text(NdbUser.UserId, false) + ", ";
				sql += "GETDATE(), ";
				sql += DBConvert_Numeric(SRPCERNo.Text) + ", ";
				sql += DBConvert_Text(ServiceRequested.SelectedItem.Text, false) + ", ";
				sql += DBConvert_Numeric(PreviousCERNo.Text) + ", ";
				sql += DBConvert_Date(DateRequired.Text) + ", ";
				sql += DBConvert_Text(OtherSystemAffected.Text, true) + ", ";
				sql += DBConvert_Text(PriorityOfRequest.SelectedItem.Text, true) + ", ";
				sql += DBConvert_Text(ReferredBy.SelectedItem.Text, true) + ", ";
				sql += DBConvert_Text(Division.Text, true) + ", ";
				sql += DBConvert_Text(EmailAddress.Text, true) + ", ";
				sql += DBConvert_Text(Phone.Text, true) + ", ";
				sql += DBConvert_Text(ProgramReportNumber.Text, true) + ", ";
				sql += DBConvert_Text(Frequency.SelectedItem.Text, true) + ", ";
				sql += DBConvert_Text(c_yr.Text, true) + ", ";
                sql += DBConvert_Text(FNSforms.Text, true) + ", ";
				sql += DBConvert_Text(DataElements.Text, true) + ", ";
				sql += DBConvert_Text(SourceDocument.Text, true) + ", ";
				sql += DBConvert_Text(BriefSummary.Text, true) + ", ";
				sql += DBConvert_Text(Details.Text, true) + ", ";
				sql += DBConvert_Text(strDocName, true) + ", ";
				sql += "'Not Reviewed', ";
				sql += "NULL, NULL, NULL, NULL, NULL, NULL, NULL, NULL, NULL, ";
				sql += "NULL, NULL, NULL, NULL, NULL, NULL, NULL, NULL);";
				sql += "INSERT INTO " + SqlAccess.SqlDB_UserData + "..TCerAttachment ";
				sql += "(CerId, AttachmentLength, AttachmentContentType, AttachmentImage, UpdateDateTime) ";
				sql += "VALUES (";
				sql += strCerId + ", ";
				sql += intDocLen.ToString() + ", ";
				sql += DBConvert_Text(strDocType, true) + ", ";
				sql += "@AttachmentImage, GETDATE())";
				SqlConnection con = new SqlConnection(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"]);
				con.Open();
				SqlTransaction trans = con.BeginTransaction("AddCer");
				SqlCommand cmd = new SqlCommand(sql, con);
				cmd.CommandType = CommandType.Text;
				cmd.Parameters.Add(new SqlParameter("@AttachmentImage", SqlDbType.Image)).Value	= DocBuffer;
				cmd.Transaction = trans;
				try 
				{
					RowsAffected = cmd.ExecuteNonQuery();
					trans.Commit();
					blnSuccess = true;
				}
				catch (Exception ex)
				{
					trans.Rollback("AddCer");
					InstructionText_Set(TEXTTYPE_ERROR, "Submit command failed - " + ex.Message);
					blnSuccess = false;
				}
				finally
				{
					con.Close();
				}

				if (blnSuccess)
				{
					EmailNewCER(strCerId);
					Response.Redirect("CerUpdate.aspx?CerId=" + strCerId);
				}


//				IdCer = lookup.CerAdd(CerId,
//					NdbUser.UserId,
//					SRPCERNo.Text,
//					ServiceRequested.SelectedItem.Text,
//					PreviousCERNo.Text,
//					DateRequired.Text,
//					OtherSystemAffected.Text,
//					PriorityOfRequest.SelectedItem.Text,
//					ReferredBy.SelectedItem.Text,
//					Division.Text,
//					EmailAddress.Text,
//					Phone.Text,
//					ProgramReportNumber.Text,
//					Frequency.SelectedItem.Text,
//					c_yr.Text,
//					FNSforms.Text,
//					DataElements.Text,
//					"",		//NDBtables.Text,
//					SourceDocument.Text,
//					BriefSummary.Text,
//					Details.Text,
//					"Not Reviewed",
//					strDocName	,
//					intDocLen,
//					strDocType,
//					DocBuffer,
//					null,null,null,null,null,null,null,null,null,null,null,
//					null,null,null,null,null,null
//					);
//
//				if (IdCer != CerLookup.INVALID_CER_ID) 
//				{
//					//try
//					//{
//						/*
//						 * Save attachment file to disk.
//						 * Each attachment file's name is prefixed with the string
//						 *      CER#_
//						 * where # is the ID number of the corresponding CER.
//						 */
////						strAttachmentDir = ConfigurationSettings.AppSettings["Ndb8.CER.AttachmentDirectory"];
////						if (!Directory.Exists(strAttachmentDir))
////						{
////						   Directory.CreateDirectory(strAttachmentDir);
////						}
////						strFileNamePrefix = "CER" + IdCer.ToString()+ "_";
////						txtFileContents.PostedFile.SaveAs(strAttachmentDir + strFileNamePrefix + strFileName);
//						Server.Transfer("CerUpdate.aspx?CerId="+IdCer);
//					//}
//					//catch (System.IO.DirectoryNotFoundException e)
//					//{
//					//	string strMsg;
//					//	strMsg = Lookup.LookupCer.CER_Delete(IdCer.ToString());
//					//}
//				}
			}
  			else
  			{
				strCerId = lookup.GetNextCerId();
				sql  = "INSERT INTO " + SqlAccess.SqlDB_UserData + "..TCer ";
				sql += "(CerId, Originator, CerDate, SRPControlNumber, ServiceRequest,";
				sql += " PreviousServiceRequestNumber, DateRequire, OtherSystemAffect,";
				sql += " PriorityOfRequest, ReferBy, Division, EmailAddress, Phone,";
				sql += " ProgramReportNumber, Frequency, [Year], FNSForm, DataElement,";
				sql += " SourceDocument, BriefSummary, Detail, Attachment, Status,";
				sql += " RetestCommentDate, RetestComment, RetestBy, ApproveBy, ApproveDate,";
				sql += " DistributeTo, DateReceive, MainFrameDate, MainFrameResolution,";
				sql += " PIDDate, PIDResolution, BackendDate, BackendResolution,";
				sql += " FrontendDate, FrontendResolution, ConclusionDate, Conclusion) ";
				sql += "VALUES (";
				sql += strCerId + ", ";
				sql += DBConvert_Text(NdbUser.UserId, false) + ", ";
				sql += "GETDATE(), ";
				sql += DBConvert_Numeric(SRPCERNo.Text) + ", ";
				sql += DBConvert_Text(ServiceRequested.SelectedItem.Text, false) + ", ";
				sql += DBConvert_Numeric(PreviousCERNo.Text) + ", ";
				sql += DBConvert_Date(DateRequired.Text) + ", ";
				sql += DBConvert_Text(OtherSystemAffected.Text, true) + ", ";
				sql += DBConvert_Text(PriorityOfRequest.SelectedItem.Text, true) + ", ";
				sql += DBConvert_Text(ReferredBy.SelectedItem.Text, true) + ", ";
				sql += DBConvert_Text(Division.Text, true) + ", ";
				sql += DBConvert_Text(EmailAddress.Text, true) + ", ";
				sql += DBConvert_Text(Phone.Text, true) + ", ";
				sql += DBConvert_Text(ProgramReportNumber.Text, true) + ", ";
				sql += DBConvert_Text(Frequency.SelectedItem.Text, true) + ", ";
				sql += DBConvert_Text(c_yr.Text, true) + ", ";
				sql += DBConvert_Text(FNSforms.Text, true) + ", ";
				sql += DBConvert_Text(DataElements.Text, true) + ", ";
				sql += DBConvert_Text(SourceDocument.Text, true) + ", ";
				sql += DBConvert_Text(BriefSummary.Text, true) + ", ";
				sql += DBConvert_Text(Details.Text, true) + ", ";
				sql += DBConvert_Text(strDocName, true) + ", ";
				sql += "'Not Reviewed', ";
				sql += "NULL, NULL, NULL, NULL, NULL, NULL, NULL, NULL, NULL, ";
				sql += "NULL, NULL, NULL, NULL, NULL, NULL, NULL, NULL);";
				SqlConnection con = new SqlConnection(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"]);
				con.Open();
				SqlCommand cmd = new SqlCommand(sql, con);
				cmd.CommandType = CommandType.Text;
				try 
				{
					RowsAffected = cmd.ExecuteNonQuery();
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

				if (blnSuccess)
				{
					EmailNewCER(strCerId);
					Response.Redirect("CerUpdate.aspx?CerId=" + strCerId);
				}

//				byte[] Docbuffer  = new byte[0];
//				IdCer = lookup.CerAdd(CerId,
//					NdbUser.UserId,
//					SRPCERNo.Text,
//					ServiceRequested.SelectedItem.Text,
//					PreviousCERNo.Text,
//					DateRequired.Text,
//					OtherSystemAffected.Text,
//					PriorityOfRequest.SelectedItem.Text,
//					ReferredBy.SelectedItem.Text,
//					Division.Text,
//					EmailAddress.Text,
//					Phone.Text,
//					ProgramReportNumber.Text,
//					Frequency.SelectedItem.Text,
//					c_yr.Text,
//					FNSforms.Text,
//					DataElements.Text,
//					"",		//NDBtables.Text
//					SourceDocument.Text,
//					BriefSummary.Text,
//					Details.Text,
//					"Not Reviewed",
//					"",		//strDocName
//					0,      //DocLen,
//					"",		//strDocType,
//					Docbuffer,
//					null,null,null,null,null,null,null,null,null,null,null,
//					null,null,null,null,null,null
//					);
//
//				if (IdCer != CerLookup.INVALID_CER_ID)
//					Server.Transfer("CerUpdate.aspx?CerId="+IdCer);
			}
		}

		private void EmailNewCER(string CerId)
		{
			
            MailAddress from = new MailAddress(EmailAddress.Text);
            MailAddress to = new MailAddress("FNNDBTeam@usda.gov");
            MailMessage msgMail = new MailMessage(from, to);
            msgMail.CC.Add("Tim.Kreh@usda.gov");            
            msgMail.CC.Add(EmailAddress.Text);
            
			msgMail.Subject = "CR No. " + CerId + " Is Submitted by an NDB User";
			//msgMail.Body = "CER submitted.  Note:  This notification also serves as receipt to CER sender.";
			msgMail.Body = "CR No. " + CerId + " has been submitted.\n\n\n";
			if (FNSforms.Text.Trim() != "")	msgMail.Body += "FNS Form(s):  " + FNSforms.Text + "\n\n";
			if (DataElements.Text.Trim() != "")	msgMail.Body += "Data Element(s):  " + DataElements.Text + "\n\n";
			if (BriefSummary.Text.Trim() != "") msgMail.Body += "Brief Summary:  " + BriefSummary.Text + "\n\n";
			if (Details.Text.Trim() != "") msgMail.Body += "Details:  " + Details.Text + "\n\n";
			msgMail.Body += "\nNote:  This notification also serves as receipt to CR sender.";
			string SmtpServer = ConfigurationManager.AppSettings["Ndb8.CER.SMTPServer"];
            SmtpClient client = new SmtpClient(SmtpServer);
			try 
			{ 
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
