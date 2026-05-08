/*
 * GetSubmission
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Submission/GetSubmission.aspx.cs 1     6/03/13 2:11p Jshi $
 */

using System;
using System.Web;
using System.Web.SessionState;
using System.Xml;
using System.Xml.Xsl;
using System.Xml.XPath;

using Ndb8.Business;
using Ndb8.Common;
using Ndb8.DataAccess;
using SoftArtisans.OfficeWriter.ExcelWriter;


namespace Ndb8.Web.Submission {
	/// <summary>
	/// Summary description for GetSubmission.
	/// </summary>
	public partial class GetSubmission : System.Web.UI.Page {

		protected void Page_Load(object sender, System.EventArgs e) {

			Ndb8.Business.Submission submission;

			string formId = Request["form"] != null ? Request["form"] : "";
            if (formId.Length > 10)
                formId = formId.Substring(0, 10);
			formId = formId.Trim();
			string version = Request["version"] != null ? Request["version"] : "";
            if (version.Length > 6)
                version = version.Substring(0, 6);
			string xslFileName = (version != "") ? "../xsl/form" + formId + "_v" + version + ".xsl" : "";
			string type = Request["type"] != null ? Request["type"].ToLower() : "f";

			//string submissionId = Request["id"] != null ? Request["id"] : "";
			string submissionId, timeId, locationId, programId, tabName;
			int onCYmonth;
            
			tabName = (Request.QueryString["tab"] == null) ? "SUBMISSION" : Request.QueryString["tab"].ToUpper();

            if (formId == "640")
            {
                LinkButtonSheetA.Text = "Sheet A - FNS 640A";
                LinkButtonSheetB.Text = "Sheet B - FNS 640B";
                Label1.Text = "Please click on the link to download specific sheet";
                LinkButtonSheetA.Visible = true;
                LinkButtonSheetB.Visible = true;
                //LinkButtonSheetA.PostBackUrl = "getsubmission.aspx?id=" + Request["id"] + "&program=" + Request["program"] + "&form=" + Request["form"] + "&onCYMonth=" + Request["onCYmonth"] + "&version=" + Request["version"] + "&tab="+ Request["tab"]+ "&tab640=A";
                LinkButtonSheetA.PostBackUrl = "getsubmission.aspx?id=" + Request["id"] + "&program=" + Request["program"] + "&form=" + 640 + "&onCYMonth=" + Request["onCYmonth"] + "&version=" + version + "&tab=" + Request["tab"] + "&tab640=A";
                //LinkButtonSheetB.PostBackUrl = "getsubmission.aspx?id=" + Request["id"] + "&program=" + Request["program"] + "&form=" + Request["form"] + "&onCYMonth=" + Request["onCYmonth"] + "&version=" + Request["version"] + "&tab=" + Request["tab"] + "&tab640=B"; ;
                LinkButtonSheetB.PostBackUrl = "getsubmission.aspx?id=" + Request["id"] + "&program=" + Request["program"] + "&form=" + 640 + "&onCYMonth=" + Request["onCYmonth"] + "&version=" + version + "&tab=" + Request["tab"] + "&tab640=B"; 
                return;

            }
            else
            {
                LinkButtonSheetA.Visible = false;
                LinkButtonSheetB.Visible = false;
            }
            ///////template method ///////////////////
            if (ExcelReport.UseTemplate(formId, version))
            {

                ExcelReport report = ExcelReportFactory.LoadExcelReport(formId);
                report.Initialization(formId, version, Request["id"], tabName.ToUpper() == "FORMVIEW" ? SqlAccess.SqlDB_FormView :SqlAccess.SqlDB_Submission);
                //report.Initialization(formId, version, Request["id"]);
                report.ConfigureExcelTemplate(Request["id"], formId);
                Workbook wb = report.GenerateWorkbook();

                ExcelApplication xlApp = new ExcelApplication();
                xlApp.Save(wb, HttpContext.Current.Response, "report.xlsx", false);


                return;

            }

            //////////////////////////////////////////

			if (type == "h") { //history

				Response.ContentType = "application/vnd.ms-excel";
				XmlDocument xdocBlank = new XmlDocument();
				XPathNavigator navBlank = xdocBlank.CreateNavigator();
				XslCompiledTransform xsltBlank = new XslCompiledTransform();
				xsltBlank.Load(Server.MapPath(xslFileName));
				//xsltBlank.Transform(xdocBlank, null, Response.OutputStream, new XmlUrlResolver());
                xsltBlank.Transform(xdocBlank, null, Response.OutputStream);
				return;

			} else {

				if (Request["id"] != null) { //Single
					submissionId = Request["id"];
					onCYmonth=Convert.ToInt32(Request["onCYMonth"]);
                    programId = Request["program"].Trim();

					if( programId.ToUpper().Equals("FDPIR") && formId.ToUpper().Equals("101") && version.Equals("200812"))
					{												
							xslFileName="../xsl/form101_FDPIR_v200812.xsl";						
					}
                   
					if(formId.ToUpper().Equals("269S") && onCYmonth==200909)
					{
						xslFileName="../xsl/form269S_v198804a.xsl";
					}
					else if(formId.ToUpper().Equals("269S") && onCYmonth>200909)
					{
						xslFileName="../xsl/form269S_v198804b.xsl";
					}

					if (tabName.ToUpper() == "FORMVIEW")
					{
						//submission = new Ndb8.Business.Submission(Convert.ToInt64(submissionId), formId);
						submission = new Ndb8.Business.Submission();
						submission.SubmissionFormView(Convert.ToInt64(submissionId), formId);
					}
					else
						submission = new Ndb8.Business.Submission(Convert.ToInt64(submissionId), formId);

				} else { //Aggregate
					programId = Request["program"];
					timeId = Request["time"];
					locationId = Request["location"];
					if(programId.ToUpper().Equals("FSP")&&formId.Equals("292"))
					{
						programId="FSP.292";
					}
					if (tabName == "FormView")
					{
						submission = new Ndb8.Business.Submission();
						submission.SubmissionFormView(programId, formId, timeId, locationId);
					}
					else
						submission = new Ndb8.Business.Submission(programId, formId, timeId, locationId);
				}
			
				//Ndb8.Business.Submission submission = new Ndb8.Business.Submission(Convert.ToInt64(submissionId), formId);
				XmlDocument xdoc = new XmlDocument();
				xdoc.LoadXml(submission.GetXml());
				/*
				UIManager ui = new UIManager();
				XmlDocument xdoc = ui.GetSubmissionXml(submissionId, formId);
				*/


				if (type == "f") {
					if (Ndb8.Common.NdbConfiguration.DisplayFormFormat.ToUpper() == "EXCEL") {
                        //Response.ContentType = "application/vnd.ms-excel";
                        Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
                        Response.AddHeader("content-disposition", "attachment;  filename=ExcelReport.xls");
                       
                    } else {
						Response.ContentType = "text/html";
					}
					XPathNavigator nav = xdoc.CreateNavigator();
					//XslTransform xslt = new XslTransform();
                    XslCompiledTransform xslt = new XslCompiledTransform();
					xslt.Load(Server.MapPath(xslFileName));
					//xslt.Transform(xdoc, null, Response.OutputStream, new XmlUrlResolver());
                    xslt.Transform(xdoc, null, Response.OutputStream); 
                 

				} else {
					Response.ContentType = "text/html";
					XmlTextWriter xw = new XmlTextWriter(Response.OutputStream, System.Text.Encoding.UTF8);
					//xw.WriteProcessingInstruction("xml","version='1.0'");
					xdoc.WriteContentTo(xw);
					xw.Close();
				}
			}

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

        protected void LinkButtonSheetA_Click(object sender, EventArgs e)
        {
            Ndb8.Business.Submission submission;
            string tab640;
            tab640 = Request["tab640"];
            string formId = Request["form"] != null ? Request["form"] : "";
            if (formId.Length > 10)
                formId = formId.Substring(0, 10);
            formId = formId.Trim();
            string version = Request["version"] != null ? Request["version"] : "";
            if (version.Length > 6)
                version = version.Substring(0, 6);
            string xslFileName = (version != "") ? "../xsl/form" + formId + "_v" + version + "_" + tab640 + ".xsl" : "";
            string type = Request["type"] != null ? Request["type"].ToLower() : "f";
           

            //string submissionId = Request["id"] != null ? Request["id"] : "";
            string submissionId, timeId, locationId, programId, tabName;
            int onCYmonth;

            tabName = (Request.QueryString["tab"] == null) ? "SUBMISSION" : Request.QueryString["tab"].ToUpper();
            
            if (type == "h")
            { //history

                Response.ContentType = "application/vnd.ms-excel";
                XmlDocument xdocBlank = new XmlDocument();
                XPathNavigator navBlank = xdocBlank.CreateNavigator();
                XslCompiledTransform xsltBlank = new XslCompiledTransform();
                xsltBlank.Load(Server.MapPath(xslFileName));
                //xsltBlank.Transform(xdocBlank, null, Response.OutputStream, new XmlUrlResolver());
                xsltBlank.Transform(xdocBlank, null, Response.OutputStream);
                return;

            }
            else
            {

                if (Request["id"] != null)
                { //Single
                    submissionId = Request["id"];
                    onCYmonth = Convert.ToInt32(Request["onCYMonth"]);
                    programId = Request["program"].Trim();

                    if (tabName.ToUpper() == "FORMVIEW")
                    {
                        //submission = new Ndb8.Business.Submission(Convert.ToInt64(submissionId), formId);
                        submission = new Ndb8.Business.Submission();
                        submission.SubmissionFormView(Convert.ToInt64(submissionId), formId,tab640);
                    }
                    else
                        submission = new Ndb8.Business.Submission(Convert.ToInt64(submissionId), formId,tab640);

                }
                else
                { //Aggregate
                    programId = Request["program"];
                    timeId = Request["time"];
                    locationId = Request["location"];
                    if (programId.ToUpper().Equals("FSP") && formId.Equals("292"))
                    {
                        programId = "FSP.292";
                    }
                    if (tabName == "FormView")
                    {
                        submission = new Ndb8.Business.Submission();
                        submission.SubmissionFormView(programId, formId, timeId, locationId);
                    }
                    else
                        submission = new Ndb8.Business.Submission(programId, formId, timeId, locationId);
                }

                //Ndb8.Business.Submission submission = new Ndb8.Business.Submission(Convert.ToInt64(submissionId), formId);
                XmlDocument xdoc = new XmlDocument();
                xdoc.LoadXml(submission.GetXml());
                /*
                UIManager ui = new UIManager();
                XmlDocument xdoc = ui.GetSubmissionXml(submissionId, formId);
                */


                if (type == "f")
                {
                    if (Ndb8.Common.NdbConfiguration.DisplayFormFormat.ToUpper() == "EXCEL")
                    {
                        //Response.ContentType = "application/vnd.ms-excel";
                        Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
                        Response.AddHeader("content-disposition", "attachment;  filename=ExcelReport.xls");
                    }
                    else
                    {
                        Response.ContentType = "text/html";
                    }
                    XPathNavigator nav = xdoc.CreateNavigator();
                    //XslTransform xslt = new XslTransform();
                    XslCompiledTransform xslt = new XslCompiledTransform();
                    xslt.Load(Server.MapPath(xslFileName));
                    //xslt.Transform(xdoc, null, Response.OutputStream, new XmlUrlResolver());
                    xslt.Transform(xdoc, null, Response.OutputStream);


                }
                else
                {
                    Response.ContentType = "text/html";
                    XmlTextWriter xw = new XmlTextWriter(Response.OutputStream, System.Text.Encoding.UTF8);
                    //xw.WriteProcessingInstruction("xml","version='1.0'");
                    xdoc.WriteContentTo(xw);
                    xw.Close();
                }
            }

        }

        protected void LinkButtonSheetB_Click(object sender, EventArgs e)
        {
            Ndb8.Business.Submission submission;
            string tab640;
            tab640 = Request["tab640"];
            string formId = Request["form"] != null ? Request["form"] : "";
            if (formId.Length > 10)
                formId = formId.Substring(0, 10);
            formId = formId.Trim();
            string version = Request["version"] != null ? Request["version"] : "";
            if (version.Length > 6)
                version = version.Substring(0, 6);
            string xslFileName = (version != "") ? "../xsl/form" + formId + "_v" + version + "_"+ tab640+ ".xsl" : "";
            string type = Request["type"] != null ? Request["type"].ToLower() : "f";
           

            //string submissionId = Request["id"] != null ? Request["id"] : "";
            string submissionId, timeId, locationId, programId, tabName;
            int onCYmonth;

            tabName = (Request.QueryString["tab"] == null) ? "SUBMISSION" : Request.QueryString["tab"].ToUpper();
            
            if (type == "h")
            { //history

                Response.ContentType = "application/vnd.ms-excel";
                XmlDocument xdocBlank = new XmlDocument();
                XPathNavigator navBlank = xdocBlank.CreateNavigator();
                XslCompiledTransform xsltBlank = new XslCompiledTransform();
                xsltBlank.Load(Server.MapPath(xslFileName));
                //xsltBlank.Transform(xdocBlank, null, Response.OutputStream, new XmlUrlResolver());
                xsltBlank.Transform(xdocBlank, null, Response.OutputStream);
                return;

            }
            else
            {

                if (Request["id"] != null)
                { //Single
                    submissionId = Request["id"];
                    onCYmonth = Convert.ToInt32(Request["onCYMonth"]);
                    programId = Request["program"].Trim();

                    if (tabName.ToUpper() == "FORMVIEW")
                    {
                        //submission = new Ndb8.Business.Submission(Convert.ToInt64(submissionId), formId);
                        submission = new Ndb8.Business.Submission();
                        submission.SubmissionFormView(Convert.ToInt64(submissionId), formId,tab640);
                    }
                    else
                        submission = new Ndb8.Business.Submission(Convert.ToInt64(submissionId), formId,tab640);

                }
                else
                { //Aggregate
                    programId = Request["program"];
                    timeId = Request["time"];
                    locationId = Request["location"];
                    if (programId.ToUpper().Equals("FSP") && formId.Equals("292"))
                    {
                        programId = "FSP.292";
                    }
                    if (tabName == "FormView")
                    {
                        submission = new Ndb8.Business.Submission();
                        submission.SubmissionFormView(programId, formId, timeId, locationId);
                    }
                    else
                        submission = new Ndb8.Business.Submission(programId, formId, timeId, locationId);
                }

                //Ndb8.Business.Submission submission = new Ndb8.Business.Submission(Convert.ToInt64(submissionId), formId);
                XmlDocument xdoc = new XmlDocument();
                xdoc.LoadXml(submission.GetXml());
                /*
                UIManager ui = new UIManager();
                XmlDocument xdoc = ui.GetSubmissionXml(submissionId, formId);
                */


                if (type == "f")
                {
                    if (Ndb8.Common.NdbConfiguration.DisplayFormFormat.ToUpper() == "EXCEL")
                    {
                        //Response.ContentType = "application/vnd.ms-excel";
                        Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
                        Response.AddHeader("content-disposition", "attachment;  filename=ExcelReport.xls");
                    }
                    else
                    {
                        Response.ContentType = "text/html";
                    }
                    XPathNavigator nav = xdoc.CreateNavigator();
                    //XslTransform xslt = new XslTransform();
                    XslCompiledTransform xslt = new XslCompiledTransform();
                    xslt.Load(Server.MapPath(xslFileName));
                    //xslt.Transform(xdoc, null, Response.OutputStream, new XmlUrlResolver());
                    xslt.Transform(xdoc, null, Response.OutputStream);


                }
                else
                {
                    Response.ContentType = "text/html";
                    XmlTextWriter xw = new XmlTextWriter(Response.OutputStream, System.Text.Encoding.UTF8);
                    //xw.WriteProcessingInstruction("xml","version='1.0'");
                    xdoc.WriteContentTo(xw);
                    xw.Close();
                }
            }
        }
	}
}
