/*
 * CER.CerList
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Ndb/FilterOutputReport.aspx.cs 1     6/03/13 2:06p Jshi $
 */

using System;
using System.Collections;
using System.ComponentModel;
using System.Configuration;
using System.Data;
using System.Drawing;
using System.Web;
//using System.Web.Mail;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;
using System.Text;
using System.Net.Mail;

using Ndb8.Common;
using Ndb8.Business;
using Ndb8.DataAccess;


namespace Ndb8.Web.Ndb
{
	/// <summary>
	/// Summary description for CERList.
	/// </summary>
	public partial class FilterOutputReport : PageBase {
		protected Ndb8.Web.TabMenu TabMenu;
		new protected Ndb8.Web.Header Header;

		private string reportId;
		private string reportType; 
		Lookup lookup = new Lookup();
		
		private const byte TEXTTYPE_INSTRUCTION = 0;
		private const byte TEXTTYPE_SUCCESS = 1;
		private const byte TEXTTYPE_ERROR = 2;


		protected void Page_Load(object sender, System.EventArgs e) 
		{
//			if (IsSignIn) 
//			{

				reportId = (Request.QueryString["r"] == null) ? "" : Request.QueryString["r"];
				//CER1620 Francis add one more parameter to distinguish Word from Excel
				reportType = (Request.QueryString["t"] == null) ? "" : Request.QueryString["t"]; 

				if (reportId.ToUpper() == "FSPA004R1")
					Header.Title = "Canned Report - " + reportId;

				if (!IsPostBack)
				{
					string databaseName = (Session["databaseName"] == null) ? NdbConstant.DB_ANALYSIS : Session["databaseName"].ToString();
					string locationIn = Session["LocationIn"].ToString();
					string timeIn = Session["TimeIn"].ToString();
					string projectIn = (Session["ProjectIn"] == null) ? "" : Session["ProjectIn"].ToString();
					locationIn = locationIn.Replace("," , "");
					timeIn = timeIn.Replace("," , "");

					
					//if ((locationIn.IndexOf("X") >= 0) 
					//	&&
     //                   ((reportId.ToUpper() == "FSFA012R1") ||
     //                    (reportId.ToUpper() == "FSPA015R2") ||
     //                    (reportId.ToUpper() == "FSPA015R5") ||
     //                    (reportId.ToUpper() == "FSPA016R2") ||
     //                    (reportId.ToUpper() == "FSPA018R1")
     //                   )
     //                   && 
     //                   ((!NdbUser.SystemAdmin) && (!NdbUser.Contractor))
					//	)
					//{
					//	lblReport2.Text = reportId;
					//	lblTime2.Text = timeIn;
					//	if (projectIn != "")
					//	{
					//		projectIn = projectIn.Replace("," , "");
					//		lblProject2.Text = projectIn;
					//	}
					//	else
					//	{
					//		lblProject1.Visible = false;
					//		lblProject2.Visible = false;
					//	}
					//}
					//else 
     //               if ((reportId.ToUpper() == "FSPA004R1") 
					//	     &&
					//	     ((!NdbUser.SystemAdmin) && (!NdbUser.Contractor))
					//	    )
					//{
					//	int WorksheetCount = lookup.GetFSPA004R1WorksheetCount(SqlAccess.SqlDB_Analysis, locationIn, timeIn);
					//	if (WorksheetCount > 50)
					//	{
					//		lblExplanation.Text = "The " + reportId + " canned report you are requesting requires long processing time.<br>" +
					//			"You may submit this request to an NDB Contact Person for processing.";
					//		lblReport2.Text =reportId;
					//		lblLocation2.Text = GetLocationName(locationIn);
					//		lblTime2.Text = timeIn;
					//		lblProject1.Visible = false;
					//		lblProject2.Visible = false;
					//	}
					//	else
					//		// CER1620 to add report type
					//		//Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]);
					//		Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]+"&t="+reportType);
					//}
//					else if ((reportId.ToUpper() == "FSPA015R2")
//						     &&
//						     ((!NdbUser.SystemAdmin) && (!NdbUser.Contractor))
//						    )
//					{
//						if ((Convert.ToInt32(locationIn) < 0) ||
//							((1 <= Convert.ToInt32(locationIn)) && (Convert.ToInt32(locationIn) <= 99))
//							)
//						{
//							/*
//							 * For FSPA015-R2, the location requested is either a region or a state.
//							 * Determine if large number of state agencies are to be processed.
//							 */
//							int WorksheetCount = lookup.GetFSPA015R2WorksheetCount(SqlAccess.SqlDB_Analysis, locationIn, timeIn);
//							if (WorksheetCount > 50)
//							{
//								lblExplanation.Text = "The " + reportId + " canned report you are requesting requires long processing time.<br>" +
//									"You may submit this request to an NDB Contact Person for processing.";
//								lblReport2.Text =reportId;
//								lblLocation2.Text = GetLocationName(locationIn);
//								lblTime2.Text = timeIn;
//								if (projectIn != "")
//								{
//									projectIn = projectIn.Replace("," , "");
//									lblProject2.Text = projectIn;
//								}
//								else
//								{
//									lblProject1.Visible = false;
//									lblProject2.Visible = false;
//								}							
//							}
//							else
//								// CER1620 to add report type
//								//Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]);
//								Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]+"&t="+reportType);
//						}
//						else
//						{
//							/*
//							 * The location selected for FSP015-R2 is either US or a single state agency.
//							 */
//							// CER1620 to add report type
//							//Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]);
//							Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]+"&t="+reportType);
//						}
//					}
////					else if ((reportId.ToUpper() == "SNCT013R1") ||
////						     (reportId.ToUpper() == "SNCT014R1"))
////					{
////						int WorksheetCount = lookup.GetSNCT013R1WorksheetCount(locationIn, timeIn);
////						if (WorksheetCount > 30)
////						{
////							lblExplanation.Text = "The " + reportId + " canned report you are requesting contains " +
////												  WorksheetCount.ToString() + " Excel worksheets and requires at least " +
////												  Math.Ceiling(WorksheetCount/30.0) + " minutes " +
////												  Convert.ToInt32(WorksheetCount*2) + " seconds to generate.<br>" +
////								                  "Click on the Get Canned Report button below if you want to proceed.";
////							lblReport2.Text = reportId;
////							lblLocation2.Text = GetLocationName(locationIn);
////							lblTime2.Text = timeIn;
////							lblProject1.Visible = false;
////							lblProject2.Visible = false;
////							ButtonRequest.Text = "Get Canned Report";
////						}
////						else
////						{
////							Response.Redirect("GetReport.aspx?db=internal&R="+Request.QueryString["r"]);
////						}
////					}
                    //else CR 2426
                    if (reportId.ToString().Substring(0,3).ToUpper().Equals("NDB"))
                    {
                        Response.Redirect("GetOfficeWriterReport.aspx?db=internal&r=" + Request.QueryString["r"] + "&t=" + reportType);
                    }
                    else
                    {
                        // CER1620 to add report type
                        //Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]);
                        Response.Redirect("GetReport.aspx?db=internal&r=" + Request.QueryString["r"] + "&t=" + reportType);
                    }
				}
			}
//		}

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

		protected void ButtonRequest_Click(object sender, System.EventArgs e)
		{
			reportType = (Request.QueryString["t"] == null) ? "" : Request.QueryString["t"]; 

			if (ButtonRequest.Text == "Request Canned Report")
			{
				
                MailAddress from = new MailAddress(NdbUser.Email);
                MailAddress to = new MailAddress("Nadine.Nichols@usda.gov");
                MailMessage msgMail = new MailMessage(from, to);
                msgMail.Bcc.Add("Jianbai.Shi@usda.gov");
				if (lblReport2.Text.ToUpper() == "FSPA004R1")
					msgMail.Subject = "Request for FSPA004R1 Canned Report Is Submitted by an NDB User";
				else
					msgMail.Subject = "Request for ALL Locations Canned Report Is Submitted by an NDB User";
				//msgMail.Body = "CER submitted.  Note:  This notification also serves as receipt to CER sender.";
				msgMail.Body = "Request for the following Canned Report has been submitted:\n\n\n";
				msgMail.Body += "Report:  " + lblReport2.Text + "\n\n";
				if (lblLocation2.Text != "") msgMail.Body += "Location:  " + lblLocation2.Text + "\n\n";
				if (lblTime2.Text != "") msgMail.Body += "Time:  " + lblTime2.Text + "\n\n";
				if (lblProject2.Text != "") msgMail.Body += "Project:  " + lblProject2.Text + "\n\n";
				msgMail.Body += "\nNote:  This notification also serves as receipt to sender.";
				//SmtpMail.SmtpServer = ConfigurationSettings.AppSettings["Ndb8.CER.SMTPServer"];
                string SmtpServer = ConfigurationManager.AppSettings["Ndb8.CER.SMTPServer"];
                SmtpClient client = new SmtpClient(SmtpServer);
				try 
				{ 
					//SmtpMail.Send(msgMail); 
                    client.Send(msgMail); 
					InstructionText_Set(TEXTTYPE_SUCCESS, "Request for Canned Report submitted successfully.");
					ButtonRequest.Enabled = false;
				}
				catch (Exception ex)
				{
					InstructionText_Set(TEXTTYPE_ERROR, "Request for Canned Report e-mail notification failed - " + ex.Message);
				}
			}
			else
			{
				// CER1620 to add report type
				//Response.Redirect("GetReport.aspx?db=internal&R="+Request.QueryString["r"]);
				Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]+"&t="+reportType);
			}
		}

		protected void ButtonCancel_Click(object sender, System.EventArgs e)
		{
			reportType = (Request.QueryString["t"] == null) ? "" : Request.QueryString["t"];
			// CER1620 to add report type
			//Response.Redirect("GetOutputReport.aspx?r=" + Request.QueryString["r"]);
			Response.Redirect("GetReport.aspx?db=internal&r="+Request.QueryString["r"]+"&t="+reportType);
		}

		private string GetLocationName(string locationIn)
		{
			string sql; 

			if (locationIn.IndexOf("-") >= 0)
				sql = "SELECT ShortName FROM TRegion WHERE RegionId = " + locationIn;
			else
				sql = "SELECT Name FROM TState WHERE StateId = " + locationIn;

			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
			return ds.Tables[0].Rows[0][0].ToString();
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
	}
}
