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
//using System.Web.Mail;
using Ndb8.Web;
using Ndb8.Business;
using Ndb8.Common;
using Ndb8.Business.Query;
using System.Net.Mail;

using SoftArtisans.OfficeWriter.ExcelWriter;
using System.Text;
using Ndb8.DataAccess;
using System.IO;
using System.Data.OleDb;
using System.Security.Principal;
using System.Data.SqlClient;
using System.Configuration;
using System.Threading;

namespace Ndb8.Web.Admin
{
	/// <summary>
	/// Summary description for CopyDataBase.
	/// </summary>
	public partial class CopyDataBase : PageBase
	{
		protected const string ACTION_LLU = "LLU";
		//Start to Added ACTION_LLUPIDB = "LLUPIDB" for PIDB function 
		protected const string ACTION_LLUPIDB = "LLUPIDB";
		//End to Added ACTION_LLUPIDB = "LLUPIDB" for PIDB function 
        //Commented by SZheng 
		protected const string ACTION_PCIMS = "PCIMS";
		protected const string ACTION_WBSCM = "WBSCM";

		protected const string ACTION_PCIMS_DATACHECK = "PCIMSDATAOK";

        protected const string ACTION_GREENSHEET = "GREENSHEETS";
		protected const string ACTION_PUBLIC = "PUBLIC";
		protected const string ACTION_HLIGHT = "HLIGHT";
		protected bool HLIGHT = false;
		protected bool GS = false;

		new protected Ndb8.Web.Header Header;
		protected Ndb8.Web.TabMenu TabMenu;

		private string action;		
        private string Label1;

		Lookup lookup = new Lookup();

		protected void Page_Load(object sender, System.EventArgs e)
		{
			if (IsSignIn) 
			{
				action = (Request.QueryString["action"] == null) ? "" : Request.QueryString["action"].ToUpper();
				lblToDo.Text = action.ToUpper();
				string sqlStatement = @"select CYMONTHEND FROM TNdbDatabase where NdbDatabaseid = 'PUBLIC'";
				DataSet ds = Ndb8.Business.NdbSC2.executeSQLDataSet(sqlStatement);
				string month = ds.Tables[0].Rows[0][ds.Tables[0].Columns[0]].ToString().Substring(5,1);
				if(month.Equals("8"))
					GS = true;

				switch (action.ToUpper())
				{
					case ACTION_LLU:
						Header.Title = "Load Lowest Level Data";
						TabMenu.Title = "Load Lowest Level Data";
						break;
					//Start to Add ACTION_LLUPIDB Condition 
					case ACTION_LLUPIDB:
						Header.Title = "Load PIDB Data";
						TabMenu.Title = "Load PIDB Data";
						break;
                    //End to Add ACTION_LLUPIDB Condition 
					//Commented by SZheng 
					case ACTION_PCIMS:
						Header.Title = "Prepare PCIMS";
						TabMenu.Title = "Prepare PCIMS";
						break;
					case ACTION_WBSCM:
						Header.Title = "Prepare WBSCM";
                        TabMenu.Title = "Prepare WBSCM";
						break;
					case ACTION_GREENSHEET:
						Header.Title = "Update Greensheets";
						TabMenu.Title = "Update Greensheets";
						break;

					case ACTION_PUBLIC:
						
							if(GS)
							{
								Header.Title = "Update Public Use and Greensheets";
								TabMenu.Title = "Update Public Use and Greensheets";
                                
							}
							else
							{
								Header.Title = "Update Public Use";
								TabMenu.Title = "Update Public Use";
                                
							}
						
						break;

					case ACTION_HLIGHT:
						Header.Title = "Prepare Highlights Report";
						TabMenu.Title = "Prepare Highlights Report";
						break;
					
					default:
						lblTxt.Text = "Please choose one action.<br>";
						break;
				}

				if (!IsPostBack) 
				{
					switch (action.ToUpper())
					{
						case ACTION_LLU:
							lblTxt.Text = "<h3>Do you want to load Lowest Level Update to Preload immediately?</h3><br>";
							UpdateGrid();
							break;
						//Start to Add ACTION_LLUPIDB Condtion 
						case ACTION_LLUPIDB:
							lblTxt.Text = "<h3>Do you want to load PIDB Update to Analysis immediately?</h3><br>";
							UpdateGrid();
							break;
                       //End to Add ACTION_LLUPIDB Condtion 
					   //Commented by SZheng 
						case ACTION_PCIMS:
							lblTxt.Text = "<h3>Do you want to prepare PCIMS files to S1 and S2 tonight?</h3><br>";
							break;
                        case ACTION_WBSCM:
							lblTxt.Text = "<h3>Do you want to prepare WBSCM files to S1 and S2 tonight?</h3><br>";
							break;
						case ACTION_PCIMS_DATACHECK:
							
							string msg = (Request.QueryString["pm"] == null) ? "" : Request.QueryString["pm"].ToUpper();
							msg = msg.Replace(@"\N","<br><br>");
							msg = msg.Replace(@"\n","<br><br>");
							lblTxt.Text = "<h3>Please find the time span information as follows:</h3><br><br><h4>" + msg + "</h4>"
								+ "<h3>Do you want to add PCIMS job?</h3><br>";
							break;

						case ACTION_GREENSHEET:
							/*int currentDate = DateTimeConversion.UTCConversion.ConvertUTCToEST().Month*100 + DateTimeConversion.UTCConversion.ConvertUTCToEST().Day;
							if(1123 <= currentDate && currentDate <= 1210)
							{
								lblTxt.Text = "<h3>Do you want to update Greensheets from Public immediately?</h3><br>";
							}
							else
							{*/
								lblTxt.Text = "<h3>Greensheets is updated automatically from Public Use once September Public Use is updated.</h3><br>";
								//ButtonNo.Text = "OK";
								ButtonNo.Visible = false;
								ButtonOK.Visible = false;
							//}
								
							break;

						case ACTION_PUBLIC:	
						
								if(GS)
									lblTxt.Text = "<h3>September Public Use update will also update Greensheets from Public Use. Do you want to update Public Use from Preload immediately?</h3><br>";
								else
									lblTxt.Text = "<h3>Do you want to update Public Use from Preload immediately?</h3><br>";
							
							break;
						
						case ACTION_HLIGHT:
							int currentDate = DateTimeConversion.UTCConversion.ConvertUTCToEST().Month*100 + DateTimeConversion.UTCConversion.ConvertUTCToEST().Day;
							lblTxt.Text = "<h3>Do you want to prepare Highlights report now?</h3><br>";
							break;
						
						default:
							lblTxt.Text = "Please choose one action.<br>";
							break;
					}
				}
				else
				{
					//Comment the original source
					//Commented by SZheng 
					//if(lblToDo.Text.ToString() == ACTION_LLU)
					//	UpdateGrid();

					//Add new Source code 
					//Commented by SZheng 
					if(lblToDo.Text.ToString() == ACTION_LLU || lblToDo.Text.ToString() == ACTION_LLUPIDB)
						UpdateGrid();
				}
			}
		}

       
		protected void OK_Click(object sender, System.EventArgs e) 
		{
			string emailAddress = System.Configuration.ConfigurationManager.AppSettings["Ndb8.Job.EmailAddress"];
			
			// Get new referrence id.	
			DataSet	dsRefId = lookup.GetJobReferenceId();
			DataTable	dtRefId = dsRefId.Tables[0];
			DataRow		drRefId = dtRefId.Rows[0];
			int	referenceId = (int)drRefId["MaxRefId"] + 1;			
			int result;
			string jobDescription="";

			string PCIMS_Message = "OK";

			switch(lblToDo.Text)
			{
				case ACTION_LLU:
					result = lookup.AddJob(referenceId, "S2..PProcessLowLevelUpdate", "Lowest Level Update");
					jobDescription = ACTION_LLU;
					break;
                //Start to Add ACTION_LLUPIDB Condition 
				case ACTION_LLUPIDB:					
					result = lookup.AddJob(referenceId, "P1..PProcessPIDBLLU", "PIDB Update");
                    break;
				case ACTION_PCIMS:
					//result = lookup.AddJob(referenceId, "P1..PLoadPCIMS", "Prepare PCIMS");
					PCIMS_Message = CheckPCIMS();
					jobDescription = ACTION_PCIMS;
					break;
				
				case ACTION_PCIMS_DATACHECK:

					result = ProcessPCIMS(referenceId);
					jobDescription = ACTION_PCIMS;
					break;

				case ACTION_WBSCM:
					result = lookup.AddJob(referenceId, "P1.dbo.PLoadWBSCM", "Prepare WBSCM");
                    jobDescription = ACTION_WBSCM;
					break;

				case ACTION_GREENSHEET:
					result = lookup.AddJob(referenceId, "S2..PUpdateGreensheets", "Update Greensheets");
					jobDescription = ACTION_GREENSHEET;
					break;

				case ACTION_PUBLIC:
                    if (!Calendar2.Visible)
                    {
                        Header.Title = "Next Public Database Update Date";
                        TabMenu.Title = "Next Public Database Update Date";
                        lblTxt.Text = "<h3>Please select the next scheduled Public Database Update Date</h3><br>";
                        Calendar1.Visible = true;
                        Calendar2.Visible = true;
                        ButtonOK.Enabled = false;
                        if (Calendar1.TodaysDate.Month==12)
                            Calendar2.VisibleDate = new DateTime(Calendar1.TodaysDate.Year+1,
                                                  1,
                                                  1);
                        else
                        Calendar2.VisibleDate = new DateTime(Calendar1.TodaysDate.Year,
                                              Calendar2.TodaysDate.Month + 1,
                                              1);

                        break;
                    }
                    else
                    if (lblGateAction.Text.Length==0)
                    {		
						
                            Header.Title = "Update Gate Control";
                            TabMenu.Title = "Update Gate Control";						
                            lblTxt.Text = "<h3>Do you want to automatically open all gates after Public Use updated?</h3><br>";												
                             lblGateAction.Text="1";
                             Calendar1.Visible = false;
                             Calendar2.Visible = false;                          

                        //if(GS)
                        //		 result = lookup.AddJob(referenceId, "S2..PUpdatePublic", "Update Public and Greensheets");
                        //else
                        //result = lookup.AddJob(referenceId, "S2..PUpdatePublic", "Update Public");
                    }

                    break;

				case ACTION_HLIGHT:
					NdbReport report = NdbReportFactory.GetNdbReport("HLIGHT");
					//report.DataBaseName = "PRELOAD";
					//report.ReportName = "HLIGHT";
					//report.TimeIn = "200803";
					//report.LocationIn = "0";
					//report.ElementList = "5712";
					//report.NdbUser = NdbUser;
					
					try 
					{
						SAExcelApplication xlApp = report.GenerateWorkBook();
                        xlApp.Save("report.xlsx", Page.Response, SASaveMethod.saOpenInExcel, SAFileFormat.saFileFormatExcel2000);
                        //System.Runtime.InteropServices.Marshal.ReleaseComObject(xlApp);
					} 
					catch (Exception ex) 
					{
						Page.Response.Write(ex.ToString());
					} 
					finally 
					{
						//System.Runtime.InteropServices.Marshal.ReleaseComObject(xlApp);
						Response.End();
					}
					HLIGHT = true;
					break;
				    default:
					break;
			}
			
			if(!HLIGHT)
			{

				if(action.Equals(ACTION_PUBLIC))
				{
				   if(lblGateAction.Text.Equals("1"))
					{
						if (lblOpenGate.Text.Length==0)
						{
							lblOpenGate.Text="1"; 
							ButtonOK.Text="Yes";
							ButtonNo.Text="No";
						}
						else 
						{
                            //-------BEGIN Load Census Data------------                           
                            try
                            {
                                //Load Census data only in the month specified in web.config
                                if (!String.IsNullOrEmpty(ConfigurationManager.AppSettings["CensusLoadMonth"]))
                                {
                                    int month = 0;
                                    if (Int32.TryParse(ConfigurationManager.AppSettings["CensusLoadMonth"], out month) && month == System.DateTime.Today.Month)
                                    {

                                        //Response.Write("Load Census Data...");
                                        UpdateCensus uc = new UpdateCensus();
                                        int rowsUpdated = uc.UpdateCensusData(NdbUser.UserId);
                                        //Response.Write("Rows updated:" + rowsUpdated);
                                        //if census data loaded, then send e-mail.
                                        try
                                        {
                                            string mailBodyCensus = "Census Data Loaded:" + rowsUpdated;
                                            string mailSubjectCensus = "Census Data Loaded successfully";
                                            string mailRecipientCensus = "";   
                                            SendMail(mailRecipientCensus, mailSubjectCensus, mailBodyCensus);
                                        }
                                        catch { }
                                    }

                                }

                            }
                            catch (Exception ex)
                            {
                                try
                                {   //if census data loading failed, send e-mail.
                                    string mailBodyCensus = "Loading Census data failed because:" + ex.Message;
                                    string mailSubjectCensus = "Loading Census data failed";
                                    string mailRecipientCensus = "";    //send to NDB Team
                                    SendMail(mailRecipientCensus, mailSubjectCensus, mailBodyCensus);
                                }
                                catch { }
                                //Response.Write("Exception:" + ex.Message);
                            }
                            //----------END Load Census--------------
                            
                            //---------BEGIN new thread to get and save data for USDA Data Lake
                            try
                            {
                                string strDrive = System.Web.HttpContext.Current.Request.MapPath(".");
                                GetAndSaveUSDADataLakeData(strDrive);
                            }
                            catch (Exception ex)
                            {
                                try
                                {   //if fail, send e-mail.
                                    string mailBody = "AutoGen Data Lake data failed because:" + ex.Message;
                                    string mailSubject = "AutoGen data for Data Lake failed";
                                    string mailRecipient = "";
                                    SendMail(mailRecipient, mailSubject, mailBody);
                                }
                                catch { }
                            }
                            //--------END save data for USDA Data Lake

                            try
                            {

                                int endMonth = getPreloadEndMonth();
                                generateDashBoard(endMonth);
                            }
                            catch
                            {
                                string mailBodyDashBoard = "Generate Dashboard failed";

                                string mailSubjectDashBoard = "DashBoard generated is failed ";

                                SendMailforDashBoard("", mailSubjectDashBoard, mailBodyDashBoard);
                            }
                            finally
                            {
                                DataSet dsRefIdpublic = lookup.GetJobReferenceId();
                                DataTable dtRefIdpublic = dsRefId.Tables[0];
                                DataRow drRefIdpublic = dtRefId.Rows[0];
                                int referenceIdpublic = (int)drRefIdpublic["MaxRefId"] + 1;

                                string mailSubject, mailBody;

                                if (GS)
                                {
                                    result = lookup.AddJob(referenceIdpublic, "S2..PUpdatePublic  1, ", "Update Public and Greensheets");
                                    mailSubject = "Public and Greensheets Update";
                                }
                                else
                                {
                                    result = lookup.AddJob(referenceIdpublic, "S2..PUpdatePublic  1, ", "Update Public");
                                    mailSubject = "Public Update";
                                }

                                DataSet dsProcess = lookup.GetProcessStatus();
                                DataTable dtProcess = dsProcess.Tables[0];
                                DataRow drProcess = dtProcess.Rows[0];
                                if (drProcess["Status"].ToString() == "1")
                                {
                                    lblGateAction.Text = "";
                                    lblOpenGate.Text = "";

                                    mailBody = "A job (created by " + NdbUser.Name;
                                    mailBody = mailBody + ") is queued for " + mailSubject;
                                    mailBody = mailBody + ", user chose to open all gates after the update, please check and monitor the process.";
                                    mailSubject = "Job (Created by " + NdbUser.Name + ") Queued for " + mailSubject;

                                    SendMail("", mailSubject, mailBody);

                                    Response.Redirect("Message.aspx?ShowQueue=Q&RefId=" + referenceId.ToString());
                                }
                                else
                                {
                                    int rowUpdated = StartProcessJobs();
                                    lblGateAction.Text = "";
                                    lblOpenGate.Text = "";

                                    mailBody = "A job has been created by " + NdbUser.Name;
                                    mailBody = mailBody + " for " + mailSubject;
                                    mailBody = mailBody + ", user chose to open all gates after the update, please check and monitor the process.";
                                    mailSubject = "Job Created by " + NdbUser.Name + " for " + mailSubject;

                                    SendMail("", mailSubject, mailBody);
                                    Response.Redirect("Message.aspx?ShowQueue=S&RefId=" + referenceId.ToString());
                                }
                            }
                        }

					}
				}
					#region New PCIMS added by Francis on 06/22/2010
				else if (action.Equals(ACTION_PCIMS) && PCIMS_Message.ToUpper() == "FAILED")
				{
					//string emailAddress = System.Configuration.ConfigurationSettings.AppSettings["Ndb8.Job.EmailAddress"];
					SendMail(emailAddress, jobDescription, false);
					//lblTxt.Text = "<h3>Login to PCIMS Mainframe failed. The job is not added.</h3><br>";
					//Response.Redirect("Message.aspx?PCIMSCheck=C");
					Response.Redirect("Message.aspx?ShowQueue=F&RefId=0");
				}
					#endregion
					#region New PCIMS added by Francis on 06/22/2010
				else if (action.Equals(ACTION_PCIMS) && PCIMS_Message.ToUpper() == "FILEFOUND")
				{
					//string emailAddress = System.Configuration.ConfigurationSettings.AppSettings["Ndb8.Job.EmailAddress"];
					SendMail(emailAddress, jobDescription, false);
					//lblTxt.Text = "<h3>Login to PCIMS Mainframe failed. The job is not added.</h3><br>";
					//Response.Redirect("Message.aspx?PCIMSCheck=C");
					Response.Redirect("Message.aspx?ShowQueue=E&RefId=0");
				}
					#endregion
					#region New PCIMS added by Francis on 06/22/2010
				else if (action.Equals(ACTION_PCIMS) && (PCIMS_Message.ToUpper() != "FAILED" || PCIMS_Message != "OK"))
				{
					//string emailAddress = System.Configuration.ConfigurationSettings.AppSettings["Ndb8.Job.EmailAddress"];
					//SendMail(emailAddress, jobDescription);
					Response.Redirect("CopyDataBase.aspx?action=PCIMSDATAOK&pm="+Server.UrlEncode(PCIMS_Message));
					lblTxt.Text = "<h3>" + PCIMS_Message + "</h3><br>";
				}
					#endregion
				else
				{
					SendMail(emailAddress, jobDescription, true);
					// is system busy?
					DataSet		dsProcess = lookup.GetProcessStatus();
					DataTable	dtProcess = dsProcess.Tables[0];
					DataRow		drProcess = dtProcess.Rows[0];

					if (drProcess["Status"].ToString() == "1") 
					{
						lblGateAction.Text="";
						lblOpenGate.Text="";
						Response.Redirect("Message.aspx?ShowQueue=Q&RefId=" + referenceId.ToString());
					}
					else
					{
						int rowUpdated = StartProcessJobs();					
						Response.Redirect("Message.aspx?ShowQueue=S&RefId=" + referenceId.ToString());
					}
				}
									
			}
		}

		protected void No_Click(object sender, System.EventArgs e) 
		{
			if(action.Equals(ACTION_PUBLIC))
			{
				if (lblGateAction.Text.Length==0)
				{
					Response.Redirect("../Common/MenuList.aspx?m=211");
				}
				else 
				{

                    //-------BEGIN Load Census Data------------                           
                    try
                    {
                        //Load Census data only in the month specified in web.config
                        if (!String.IsNullOrEmpty(ConfigurationManager.AppSettings["CensusLoadMonth"]))
                        {
                            int month = 0;
                            if (Int32.TryParse(ConfigurationManager.AppSettings["CensusLoadMonth"], out month) && month == System.DateTime.Today.Month)
                            {

                                //Response.Write("Load Census Data...");
                                UpdateCensus uc = new UpdateCensus();
                                int rowsUpdated = uc.UpdateCensusData(NdbUser.UserId);
                                //Response.Write("Rows updated:" + rowsUpdated);
                                //if census data loaded, then send e-mail.
                                try
                                {
                                    string mailBodyCensus = "Census Data Loaded:" + rowsUpdated;
                                    string mailSubjectCensus = "Census Data Loaded successfully";
                                    string mailRecipientCensus = "";
                                    SendMail(mailRecipientCensus, mailSubjectCensus, mailBodyCensus);
                                }
                                catch { }
                            }

                        }

                    }
                    catch (Exception ex)
                    {
                        try
                        {   //if census data loading failed, send e-mail.
                            string mailBodyCensus = "Loading Census data failed because:" + ex.Message;
                            string mailSubjectCensus = "Loading Census data failed";
                            string mailRecipientCensus = "";    
                            SendMail(mailRecipientCensus, mailSubjectCensus, mailBodyCensus);
                        }
                        catch { }
                        //Response.Write("Exception:" + ex.Message);
                    }
                    //----------END Load Census--------------

                    //---------BEGIN new thread to get and save data for USDA Data Lake
                    try
                    {
                        string strDrive = System.Web.HttpContext.Current.Request.MapPath(".");
                        GetAndSaveUSDADataLakeData(strDrive);
                    }
                    catch (Exception ex)
                    {
                        try
                        {   //if fail, send e-mail.
                            string mailBody = "AutoGen Data Lake data failed because:" + ex.Message;
                            string mailSubject = "AutoGen data for Data Lake failed";
                            string mailRecipient = "";
                            SendMail(mailRecipient, mailSubject, mailBody);
                        }
                        catch { }
                    }
                    //--------END save data for USDA Data Lake


                    try
                    {
                        int endMonth = getPreloadEndMonth();
                        generateDashBoard(endMonth);
                    }
                    catch (Exception ex)
                    {
                        string mailBodyDashBoard = "Generate Dashboard failed";

                        string mailSubjectDashBoard = "DashBoard generated is failed ";

                        SendMailforDashBoard("", mailSubjectDashBoard, mailBodyDashBoard);
                    }
                    finally
                    {
                        DataSet dsRefId = lookup.GetJobReferenceId();
                        DataTable dtRefId = dsRefId.Tables[0];
                        DataRow drRefId = dtRefId.Rows[0];
                        int referenceId = (int)drRefId["MaxRefId"] + 1;
                        int result;
                        string mailSubject, mailBody;
                        string emailAddress = System.Configuration.ConfigurationManager.AppSettings["Ndb8.Job.EmailAddress"];

                        if (GS)
                        {
                            result = lookup.AddJob(referenceId, "S2..PUpdatePublic 0, ", "Update Public and Greensheets");
                            mailSubject = "Public and Greensheets Update";
                        }
                        else
                        {
                            result = lookup.AddJob(referenceId, "S2..PUpdatePublic  0, ", "Update Public");
                            mailSubject = "Public Update";
                        }

                        DataSet dsProcess = lookup.GetProcessStatus();
                        DataTable dtProcess = dsProcess.Tables[0];
                        DataRow drProcess = dtProcess.Rows[0];

                        if (drProcess["Status"].ToString() == "1")
                        {
                            lblGateAction.Text = "";
                            lblOpenGate.Text = "";
                            mailBody = "A job (created by " + NdbUser.Name;
                            mailBody = mailBody + ") is queued for " + mailSubject;
                            mailBody = mailBody + ", user chose to keep the gates closed after the update, please check and monitor the process.";
                            mailSubject = "Job (Created by " + NdbUser.Name + ") Queued for " + mailSubject;

                            SendMail("", mailSubject, mailBody);

                            Response.Redirect("Message.aspx?ShowQueue=Q&RefId=" + referenceId.ToString());
                        }
                        else
                        {
                            int rowUpdated = StartProcessJobs();
                            lblGateAction.Text = "";
                            mailBody = "A job has been created by " + NdbUser.Name;
                            mailBody = mailBody + " for " + mailSubject;
                            mailBody = mailBody + ", user chose to keep the gates closed after the update, please check and monitor the process.";
                            mailSubject = "Job Created by " + NdbUser.Name + " for " + mailSubject;

                            SendMail("", mailSubject, mailBody);

                            Response.Redirect("Message.aspx?ShowQueue=S&RefId=" + referenceId.ToString());
                        }
                    }
                }			    
			}
			else if (action.Equals(ACTION_PCIMS_DATACHECK))
			{
				string sql = "EXEC P1..PDeletePCIMSFile ";
				DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
				Response.Redirect("../Common/MenuList.aspx?m=211");	
			}
			else 
			{
				Response.Redirect("../Common/MenuList.aspx?m=211");				
			}
		}

		public int StartProcessJobs() 
		{
			int result = lookup.StartProcessJobs("spStartProcess");
			return (result);
		}

		protected void PageIndexChange(object sender, DataGridPageChangedEventArgs e) 
		{
			gridForm.CurrentPageIndex = e.NewPageIndex;
			UpdateGrid();
		}

        protected void Selection_Change(Object sender, EventArgs e)
        {
            lblTxt.Text = "<h3>Next scheduled Public Database Update Date is </h3><br><h3>" + Calendar2.SelectedDate.ToShortDateString()+ "</h3>";
            ButtonOK.Enabled = true;

            string sql;
            sql = "UPDATE M1..TNdbDatabase SET Note = '";
            sql += Calendar2.SelectedDate.ToShortDateString();
            sql += "' WHERE NdbDatabaseId = 'PUBLIC'";


            SqlConnection con = new SqlConnection(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"]);
            con.Open();
            SqlCommand cmd = new SqlCommand(sql, con);
            cmd.CommandType = CommandType.Text;
            cmd.ExecuteNonQuery();
            con.Close();
           
        }

		private void UpdateGrid() 
		{
			DataSet ds;
			//Comment the original source code.
			//Commented by SZheng 
			//ds = lookup.GetLLUData();

            //Add new source code 
			//Commented by SZheng 
			ds = (lblToDo.Text==ACTION_LLU)?lookup.GetLLUData():lookup.GetPIDBData();

			gridForm.DataSource = ds.Tables[0].DefaultView;
			gridForm.DataBind();
		}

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

		private int ProcessPCIMS(int referenceId)
		{
		
			int result = 0;
			result = lookup.AddJob(referenceId, "P1..PLoadPCIMS", "Prepare PCIMS");			

			return result;		
		}

		private string CheckPCIMS()
		{
		
			string result = "";
			string sql = "EXEC P1..PCheckPCIMS ";
			DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);

			if (ds.Tables[0].Rows.Count>0)
			{			
				string returnCheck;
				returnCheck = ds.Tables[0].Rows[0]["LoginInfo"].ToString().ToUpper();
				/*if (returnCheck == "FAILED")
				{
					result = returnCheck;
				}
				else 
				{
					result = 1;
				}*/
				result = returnCheck;
			}	

			return result;		
		}

        private bool SendMailforDashBoard(string EmailAddress, string subject, string body)
        {
            bool returnValue = false;

            MailAddress from = new MailAddress("SM.FN.NDBAdmin@usda.gov");
            MailAddress to = new MailAddress("FNNDBTeam@usda.gov");

            MailMessage message = new MailMessage(from, to);

            if (EmailAddress.Trim().Length > 0) { 
                foreach (var address in EmailAddress.Split(';'))
                {
                    message.To.Add(new MailAddress(address));
                }
            }
            message.Subject = subject;
            message.IsBodyHtml = true;
            message.Body = body;
            string SmtpServer = System.Configuration.ConfigurationManager.AppSettings["Ndb8.CER.SMTPServer"];
            SmtpClient client = new SmtpClient(SmtpServer);
            try
            {
                client.Send(message);
                returnValue = true;
            }
            catch
            {
                returnValue = false;
            }

            return returnValue;

        }


		private bool SendMail(string EmailAddress, string subject, string body){
			bool returnValue = false;

            MailAddress from = new MailAddress("SM.FN.NDBAdmin@usda.gov");
            MailAddress to = new MailAddress("FNNDBTeam@usda.gov");
            
            MailMessage message = new MailMessage(from, to);

            if (EmailAddress.Trim().Length > 0) { 
                foreach (var address in EmailAddress.Split(';'))
                {
                    message.To.Add(new MailAddress(address));
                }
            }
            message.Subject = subject;
			message.IsBodyHtml = true;	
			message.Body = body;
			//SmtpMail.SmtpServer = System.Configuration.ConfigurationSettings.AppSettings["Ndb8.CER.SMTPServer"];
            string SmtpServer = System.Configuration.ConfigurationManager.AppSettings["Ndb8.CER.SMTPServer"];
            SmtpClient client = new SmtpClient(SmtpServer);
			try {
				//SmtpMail.Send(message);
                client.Send(message); 
				returnValue = true;
			}
			catch {
				returnValue = false;
			}

			return returnValue;

		}

		private bool SendMail(string EmailAddress, string subject, bool jobFlag)
		{
			bool returnValue = false;
			//MailMessage message = new MailMessage();
			string FROMEMAILADDRESS = "SM.FN.NDBAdmin@usda.gov";
			string SMTPCLIENT = System.Configuration.ConfigurationManager.AppSettings["Ndb8.CER.SMTPServer"];	

			//if (!ValidateEmailAddress(EmailAddress.Trim()))
			//	return returnValue;

			try
			{
				string messageBody = BuildMessageBody(subject, jobFlag);
                SmtpClient client = new SmtpClient(SMTPCLIENT);
                MailAddress from = new MailAddress(FROMEMAILADDRESS);
                //MailAddress to = new MailAddress(EmailAddress);

                MailAddress to = new MailAddress("FNNDBTeam@usda.gov");            

                MailMessage message = new MailMessage(from, to);

                foreach (var address in EmailAddress.Split(';'))
                {
                    message.To.Add(new MailAddress(address));
                }

				//message.To = EmailAddress.Trim();
				message.Subject = subject;
				//message.From = FROMEMAILADDRESS;
				//message.BodyFormat = MailFormat.Html;	
                message.IsBodyHtml = true;	
				message.Body = messageBody.ToString();
 
				//SmtpMail.SmtpServer = SMTPCLIENT;
				//SmtpMail.Send(message);
                client.Send(message);

				returnValue = true;
			}
			catch 
			{
				returnValue = false;
			}

			return returnValue;
		}

       
		private string BuildMessageBody(string whatJob, bool jobFlag)
		{
			string appPath = HttpContext.Current.Request.PhysicalApplicationPath;
			StringBuilder mBody = new StringBuilder();    
			mBody.Append("<span style='color:Navy'>");
			mBody.Append("Dear NDB Team: <br /><br /></u>");
			mBody.Append(whatJob);
			if (jobFlag)
			{
				if (whatJob == ACTION_LLU)
				{
					mBody.Append(@" has been added by " + NdbUser.Name + ". Please check details as follows:<br /><br />" + GetLLUElementInfo() + "<br />");
				}
				else 
				{
					mBody.Append(@" has been added by " + NdbUser.Name + ". Please check.<br />");
				}
			}
			else 
			{
				mBody.Append(@" has NOT been added by " + NdbUser.Name + ". Please check.<br />");
			}
			mBody.Append("<br /> <br />Thanks.<br /> <br />NDB Team");
			mBody.Append("</span>");
			return mBody.ToString();
		}

		private string GetLLUElementInfo()
		{
			DataSet		dsLLUInfo = lookup.GetLowestLevelUpdateInfo();
			DataTable	dtLLUInfo = dsLLUInfo.Tables[0];
			string elementId, agencyId, cyMonth, cellValue, elementInfo;
			elementInfo = "<table border=1 cellspacing=2 cellpadding=2 width=528 bordercolor='Navy'>";
					
			elementInfo = elementInfo + "<tr>";
			elementId = " <td width=400 align=center><span style='font-size:10.0pt;color:Navy;'>Element ID</span></td>";
			agencyId = " <td width=400 align=center><span style='font-size:10.0pt;color:Navy;'>Agency ID</span></td>";
			cyMonth = " <td width=400 align=center><span style='font-size:10.0pt;color:Navy;'>CYMonth</span></td>";
			cellValue = " <td width=400 align=center><span style='font-size:10.0pt;color:Navy;'>CellValue</span></td>";
			elementInfo = elementInfo + elementId + agencyId + cyMonth + cellValue;

			elementInfo = elementInfo + "</tr>";

			foreach (DataRow row in dtLLUInfo.Rows)
			{
				elementInfo = elementInfo + "<tr>";
				elementId = " <td width=400 align=center><span style='font-size:10.0pt;color:Navy;'>" + row["ElementId"].ToString() + "</span></td>";
				agencyId = " <td width=400 align=center><span style='font-size:10.0pt;color:Navy;'>" + row["AgencyId"].ToString() + "</span></td>";
				cyMonth = " <td width=400 align=center><span style='font-size:10.0pt;color:Navy;'>" + row["CYMonth"].ToString() + "</span></td>";
				cellValue = " <td width=400 align=center><span style='font-size:10.0pt;color:Navy;'>" + row["CellValue"].ToString() + "</span></td>";
				elementInfo = elementInfo + elementId + agencyId + cyMonth + cellValue;

				elementInfo = elementInfo + "</tr>";
			}

			elementInfo = elementInfo + "</table>";
			return elementInfo;

		}

        protected void CovertExcelToCsv(string excelFilePath, string csvOutputFile, int worksheetNumber)
        {
            if (!File.Exists(excelFilePath)) throw new FileNotFoundException(excelFilePath);
            //if (File.Exists(csvOutputFile)) throw new ArgumentException("File exists: " + csvOutputFile);


            string cnnStr = String.Format("Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + excelFilePath + @";Extended Properties=""Excel 12.0 XML;HDR=Yes;""");

            OleDbConnection cnn = new OleDbConnection(cnnStr);

            // get schema, then data
            DataTable dt = new DataTable();
            try
            {
                cnn.Open();
                DataTable  schemaTable = cnn.GetOleDbSchemaTable(OleDbSchemaGuid.Tables, null);
                if (schemaTable.Rows.Count < worksheetNumber) throw new ArgumentException("The worksheet number provided cannot be found in the spreadsheet");
                string worksheet = schemaTable.Rows[worksheetNumber - 1]["table_name"].ToString().Replace("'", "");
                string sql = String.Format("select * from [{0}]", worksheet);
                OleDbDataAdapter da = new OleDbDataAdapter(sql, cnn);
                da.Fill(dt);

            }
            catch (Exception e)
            {

                throw e;
            }
            finally
            {
                cnn.Close();
            }

            // write out CSV data
            using (var wtr = new StreamWriter(csvOutputFile))
            {
                try
                {
                    string ColumnString = "";
                    foreach (DataColumn col in dt.Columns)
                    {
                        ColumnString += "\"" + col.ColumnName + "\",";
                    }
                    wtr.WriteLine(ColumnString);

                    for (int x = 0; x < dt.Rows.Count; x++)
                    {

                        string rowString = "";

                        for (int y = 0; y < dt.Columns.Count; y++)
                        {

                            rowString += "\"" + dt.Rows[x][y].ToString() + "\",";

                        }

                        wtr.WriteLine(rowString);

                    }
                    wtr.Flush();
                }
                catch (Exception e)
                {
                    throw e;
                }
            }

        }

        public void GetAndSaveUSDADataLakeData(string destfolder)
        {
            Thread worker = new Thread(() => Work(destfolder));
            worker.Start();
        }

        public static void Work(string strDrive)
        {
            try
            {
              
                GetDataLakeData getter2 = new GetDataLakeData();
                getter2.datafolder = strDrive;
                getter2.DataBaseName = "PRELOAD";

                getter2.savedata();
            }
            catch (Exception ex)
            {
                try
                {
                    string mailBody = "AutoGen Data Lake data failed because:" + ex.Message;
                    string mailSubject = "AutoGen data for Data Lake failed";
                    
                    
                    MailAddress from = new MailAddress("SM.FN.NDBAdmin@usda.gov");
                    MailAddress to = new MailAddress("FNNDBTeam@usda.gov");

                    MailMessage message = new MailMessage(from, to);

                    message.Subject = mailSubject;
                    message.IsBodyHtml = true;
                    message.Body = mailBody;
                    //SmtpMail.SmtpServer = System.Configuration.ConfigurationSettings.AppSettings["Ndb8.CER.SMTPServer"];
                    string SmtpServer = System.Configuration.ConfigurationManager.AppSettings["Ndb8.CER.SMTPServer"];
                    SmtpClient client = new SmtpClient(SmtpServer);

                    client.Send(message);
                }
                catch (Exception e)
                {
                }
            }
        }



        protected int getPreloadEndMonth()
        {
            int endMonth;
            string sqlMonth = "select CYMonthEnd  from M1..TNDbDatabase where NdbDatabaseID='preload' ";
            endMonth = Convert.ToInt32(SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sqlMonth));
            return endMonth;
        }
        protected void generateDashBoard(int endMonth)
        {
            
             string strDrive = System.Web.HttpContext.Current.Request.MapPath(".");
             string strLocal = strDrive.Split(':')[0];
            string destFile = strLocal+ @":\\data\GeneralProgramsData.csv";
            string myfile = strLocal + @":\\data\GeneralProgramsData.xlsx";
            int worksheetName;
            worksheetName = 1;
            string sql;
            try
            {
                if (File.Exists(myfile))
                {
                    File.Delete(myfile);
                }

                if (File.Exists(destFile))
                {
                    File.SetAttributes(destFile, FileAttributes.Normal);
                    File.Delete(destFile);
                }
             
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlw = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            string reportTemplatePath =System.Web.HttpContext.Current.Request.MapPath(".") + @"/GeneralProgramsDataDashBoard.xlsx";
            xlw.Open(reportTemplatePath);

            sql = @"declare @CYmonth int
                 declare @Year int 
                 declare @beginYear int
 
                 select @beginYear=2010
                 select @CYMonth=" +endMonth.ToString()+
                 @" from M1..TNDbDatabase
                 where NdbDatabaseID='preload'
 
                 if CAST(Substring(CAST(@CYMonth as varchar(6)),5,2) as int)>9
                      select @Year=CAST(Substring(CAST(@CYMonth as varchar(6)),0,5) as int)+1  
                  else  
                   select @Year=CAST(Substring(CAST(@CYMonth as varchar(6)),0,5) as int)
   
                select F.[Program Name], F.FiscalYear as [Fiscal Year], CAST(F.[Funds Spent] as decimal(18,0))  [Funds Spent], Isnull(CAST(P.Participation as decimal(18,0)),0) Participation
                from 

                (SELECT [Program Name], FiscalYear,
                CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
	                      ELSE SUM(M.CellValue) END [Funds Spent], M.AggregateMethod  	
                from 
                (SELECT 'NSLP' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                      SUM(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                FROM S2.dbo.TMeasure001 M
                where elementID=1725 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
                ) M
                group by  [Program Name],M.fiscalYear, M.AggregateMethod 

                union 

                SELECT [Program Name], FiscalYear,
                CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
	                      ELSE SUM(M.CellValue) END [Funds Spent], M.AggregateMethod  	
                from 
                (SELECT 'SBP' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                      SUM(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                FROM S2.dbo.TMeasure001 M
                where elementID=1742 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
                ) M
                group by [Program Name],M.fiscalYear, M.AggregateMethod 

                Union 

                SELECT [Program Name], FiscalYear,
                CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
	                      ELSE SUM(M.CellValue) END [Funds Spent], M.AggregateMethod  	
                from 
                (SELECT 'SFSP' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                      SUM(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                FROM S2.dbo.TMeasure060 M
                where elementID=60014 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
                ) M
                group by [Program Name],M.fiscalYear, M.AggregateMethod 

                Union

                SELECT [Program Name], FiscalYear,
                CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
                WHEN M.AggregateMethod = 'A' THEN AVG(M.CellValue) 
                ELSE SUM(M.CellValue) END [Funds Spent], M.AggregateMethod  	
                from 
                (SELECT 'SNAP' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                     Sum(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                FROM S2.dbo.TMeasure060 M
                where elementID=60002 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
                ) M
                group by [Program Name],M.fiscalYear, M.AggregateMethod 

                Union

                SELECT [Program Name], FiscalYear,
                CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
                WHEN M.AggregateMethod = 'A' THEN AVG(M.CellValue) 
                ELSE SUM(M.CellValue) END [Funds Spent], M.AggregateMethod  	
                from 
                (SELECT 'WIC' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                     Sum(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                FROM S2.dbo.TMeasure060 M
                where elementID=60013 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                GROUP BY  M.elementID, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
                ) M
                group by [Program Name],M.fiscalYear, M.AggregateMethod 
                ) F

                left join
                (SELECT [Program Name], FiscalYear,
                CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
	                      ELSE SUM(M.CellValue) END Participation, M.AggregateMethod  	
                from 
                (SELECT 'NSLP' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                      SUM(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                FROM S2.dbo.TMeasure001 M
                where elementID=1713 and  fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
                ) M
                group by [Program Name],M.fiscalYear, M.AggregateMethod 

                union 

                SELECT [Program Name], FiscalYear,
                CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
	                      ELSE SUM(M.CellValue) END Participation, M.AggregateMethod  	
                from 
                (SELECT 'SBP' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                      SUM(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                FROM S2.dbo.TMeasure001 M
                where elementID=1743 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
                ) M
                group by [Program Name],M.fiscalYear, M.AggregateMethod 

                Union 

                SELECT [Program Name], FiscalYear,
                CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
	                      ELSE SUM(M.CellValue) END Participation, M.AggregateMethod  	
                from 
                (SELECT 'SFSP' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                      SUM(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                FROM S2.dbo.TMeasure004 M
                where elementID=4085 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
                ) M
                group by [Program Name],M.fiscalYear, M.AggregateMethod 

                Union

                SELECT [Program Name], FiscalYear,
                CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
                WHEN M.AggregateMethod = 'A' THEN AVG(M.CellValue) 
                ELSE SUM(M.CellValue) END Participation, M.AggregateMethod  	
                from 
                (SELECT 'SNAP' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                     Sum(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                FROM S2.dbo.TMeasure030 M
                where elementID=30706 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
                ) M
                group by [Program Name],M.fiscalYear, M.AggregateMethod 

                Union

                SELECT [Program Name], FiscalYear,
                CASE WHEN M.AggregateMethod = 'A9' THEN AVG(CASE M.IsA9 WHEN 0 THEN NULL ELSE M.CellValue END) 
                WHEN M.AggregateMethod = 'A' THEN AVG(M.CellValue) 
                ELSE SUM(M.CellValue) END Participation, M.AggregateMethod  	
                from 
                (SELECT 'WIC' as [Program Name], M.ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, 
                     Sum(M.CellValue) CellValue,M.AggregateMethod, IsS10, IsA9
                FROM S2.dbo.TMeasure048 M
                where elementID=48755 and fiscalYear<=@Year and M.cyMonth<=@CYmonth and fiscalYear>=@beginYear
                GROUP BY ElementId, M.FiscalYear, M.FiscalQuarter, M.FiscalMonth, M.CYMonth, M.AggregateMethod, IsS10, IsA9
                ) M
                group by [Program Name],M.fiscalYear, M.AggregateMethod 

                ) P
 

                on P.[Program Name]=F.[Program Name] and P.FiscalYear=F.FiscalYear ";

           
                DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
                DataBindingProperties dataProps = xlw.CreateDataBindingProperties();
                xlw.BindData(ds, "dataSR1", dataProps);
                xlw.Process();
                xlw.Save(myfile);

                if (File.Exists(myfile))
                {

                    CovertExcelToCsv(myfile, destFile, worksheetName);

                }
            }
            catch (Exception e)
            {
                throw e;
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
