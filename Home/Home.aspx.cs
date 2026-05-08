/*
 * Home.Home
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Home/Home.aspx.cs 1     6/03/13 2:05p Jshi $
 */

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
using System.Text;
using System.Diagnostics;
using Ndb8.Home;
using Ndb8.Web;
using Ndb8.Business;
using Ndb8.Common;

namespace Ndb8.Web.Home 
{
	/// <summary>
	/// Summary description for Home.
	/// </summary>
	public partial class Home : PageBase 
	{
		protected System.Web.UI.WebControls.DropDownList yearList;
		protected System.Web.UI.WebControls.Label lblReleaseNoteUpdate;
		protected string descriptionText;
		protected GateCheck gateCh = new GateCheck();
		int flag = 1;
		protected string NoteG="";
		protected string date = "";
	
		//private int noteYear;

		Lookup lookup = new Lookup();
		AdminUserLookup AdminLookup = new AdminUserLookup();

		private void Page_Load(object sender, System.EventArgs e) 
		{
			if (IsSignIn) 
			{
				if(!IsPostBack)
				{
					if (!NdbUser.PasswordSecurityAdminExempt)
					{
						/*
						 * If login user's password will expire in 13 days or less and
						 * the user is not an administrator who is exempt from password
						 * expiration requirements, then display instructional message.
						 */
						//CER 1402
						/*int daysPasswordExpires = 60 - NdbUser.PasswordAgeInDays;
						if (daysPasswordExpires <= 13)
						{
							if (1 < daysPasswordExpires)
								lblPasswordExpire.Text = "*** Your password will expire in " + daysPasswordExpires.ToString() + " days.&nbsp;&nbsp;You can select the Change Password menu above to enter a new password. ***<br><br>";
							else
								lblPasswordExpire.Text = "*** Your password will expire in 1 day.&nbsp;&nbsp;Please select the Change Password menu above to enter a new password. ***<br><br>";
							lblPasswordExpire.Visible = true;
						}
						else
						{
							lblPasswordExpire.Visible = false;
						}*/
					}

					StringBuilder str = new StringBuilder();
					StringBuilder str2 = new StringBuilder();
					bool blnAllHelp = false;
					bool blnSubmissionHelp = false;
					bool blnDatabaseHelp = false;
					/*
					 * Retrieve the user group(s) to which the user has been assigned
					 * and customize the help file to be displayed based on the user's
					 * access level.
					 */
					SqlDataReader dr = AdminLookup.GetUserGroupByUserId(NdbUser.UserId);
					if (dr.HasRows)
					{
						while (dr.Read())
						{
							switch (dr.GetString(0))
							{
								case "070": //Security Officer
								case "080": //Program Division User
								case "090": //PRAMB Analyst
								case "100": //System Administrator
								case "110": //AcuSys Contractor
									blnAllHelp = true;
									break;

								case "030": //Submission
								case "040": //Analysis
									blnSubmissionHelp = true;
									break;

								case "010": //Public Use
								case "020":	//Preload
								case "050": //Greensheets
								case "060": //Year End
									blnDatabaseHelp = true;
									break;
							}
						}
					}
					dr.Close();
                    //str.Append("&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;");

                    //if (blnAllHelp)
                    //    str.Append(@"<B>Click</B> <a href=""../Help/Version1.3/1.2_What_Is_New.htm"" target=""_blank"">here</a> for summary of what is new in NDB version 8.2");
                    //else if (blnSubmissionHelp)
                    //    str.Append(@"<B>Click</B> <a href=""../Help/Version1.3A/1.2_What_Is_New.htm"" target=""_blank"">here</a> for summary of what is new in NDB version 8.2");
                    //else if (blnDatabaseHelp)
                    //    str.Append(@"<B>Click</B> <a href=""../Help/Version1.3B/1.2_What_Is_New.htm"" target=""_blank"">here</a> for summary of what is new in NDB version 8.2");

                    //str.Append(" -- Last updated on 06/17/2011.");

                    /*
					 * Check if all gates are closed
					 */
                    try
					{
						flag= gateCh.GetFlag();
						date = gateCh.GetDate();
					}
					catch(Exception e1)
					{Debug.WriteLine(e1.StackTrace.ToString());}

                    DataSet ds2 = lookup.GetDataBaseUpdateTime(NdbConstant.DB_PUBLIC);
                    DataRow dr2 = ds2.Tables[0].Rows[0];
                    //string UText = dr2["LastUpdate"].ToString().Substring(0, 9) + ".";
                    //string UText2 = dr2["Note"].ToString() + ".";
                    //string UText = dr2["LastUpdate"].ToString().Substring(0, 10);
                    String[] UText11 = dr2["LastUpdate"].ToString().Split(' ');
                    String UText = UText11[0];
                    string UText2 = dr2["Note"].ToString();

					if(flag==1)
					{
                        //						str2.Append(@"<table id=TableSignIn cellPadding=3 align=left border=0><tr><td><STRONG><font color=Red size='4'>Attention All NDB Users:</font><p></p>Preload Database:</STRONG> <font color=Red>ALL GATES ARE CLOSED</font> – The Preload Database is Temporarily Not Being Updated Daily as of "+date+".</td></tr></table>");
                        //CR 2495
                        str2.Append(@"<table id=TableSignIn cellPadding=3 align=left border=0><tr><td><STRONG><font color=Red size='4'>Attention All NDB Users:</font><p></p>Public Database:</STRONG> UPDATED " + UText + "<p></p<STRONG>Public Database:</STRONG> NEXT UPDATE: " + UText2 + "<p></p><STRONG>Preload Database:</STRONG> <font color=Red>ALL GATES ARE CLOSED</font> – The Preload Database is Temporarily Not Being Updated Daily as of " + date + ".</td></tr></table>");			
						NoteG=str2.ToString();
					}
					else
					{
                        //						str2.Append(@"<table id=TableSignIn cellPadding=3 align=left border=0><tr><td><STRONG>Preload Database:</STRONG> UPDATED DAILY.</td></tr></table>");								
                        //str2.Append(@"<table id=TableSignIn cellPadding=3 align=left border=0><tr><td><STRONG><font size='4'>Attention All NDB Users:</font><p></p>Public Database:</STRONG> UPDATED " + UText + "<p></p><STRONG>Public Database:</STRONG> NEXT UPDATE: " + UText2 + "<p></p><STRONG>Preload Database:</STRONG> UPDATED DAILY.</td></tr></table>");
                        str2.Append(@"<table id=TableSignIn cellPadding=3 align=left border=0><tr><td><STRONG><font size='4'>Attention All NDB Users:</font><p></p>Public Database:</STRONG> UPDATED " + UText + "<p></p><STRONG>Public Database:</STRONG> NEXT UPDATE " + UText2 + "<p></p><STRONG>Preload Database:</STRONG> UPDATED DAILY</td></tr></table>");
                        NoteG =str2.ToString();
					}
				

					/*
					 * Display summary of database(s) in bullet style 
					 */
					str.Append("<ul>");		
					for (int tabId = 1; tabId <= 13; tabId++)
					{
						if(((User)(Session["Cache:User:"])).Tab.ContainsKey(tabId.ToString()))
						{
							switch(tabId)
							{
								case 2:
									str.Append(@"<li> <STRONG>Public Use</STRONG> Database - UPDATED MONTHLY.&nbsp;&nbsp;
                                                 Data in this database is releasable to the general public.&nbsp;&nbsp;
                                                 It is the official source of Food and Nutrition Service (FNS) participation and program data submitted by grantees.<p></p>");
									break;
								case 3:
									str.Append(@"<li> <STRONG>Form View</STRONG> Database - UPDATED MONTHLY.&nbsp;&nbsp;
                                                 This database represents a view of the actual reporting form submitted by grantees.&nbsp;&nbsp;Data in this database comes from the Public Use Database.<p></p>");
									break;
								case 4:
									str.Append(@"<li> <STRONG>Preload</STRONG> Database - "); 
										if(flag==0){str.Append(@"UPDATED DAILY*.&nbsp;&nbsp;");}
										else
										{
											str.Append(@"<font color=Red>ALL GATES ARE CLOSED*</font>– The Preload Database is Temporarily Not Being Updated Daily as of "+date+"&nbsp;&nbsp;<p></p>");}
											
                                                str.Append(@" This database provides access to preliminary data that has been certified by the State Agencies and posted by the Regional Offices.&nbsp;&nbsp;
                                                 This database is mainly used by authorized Budget and Program Staff to review and evaluate data accuracy prior to releasing the data to the Public Database.<p></p>
												*Note: Each month for a few days, the Preload Database is closed to daily updates to allow the
												Budget and Program Staff to validate releasable data to the “Public Use” database. During this
												period, the “gates” which allow data updates are closed, hence the message, “All Gates are
												Closed.” Once the Public Database has been updated, the Preload Database will resume being
												updated daily.<p></p>");
									break;
								case 5:
									str.Append(@"<li> <STRONG>Submission</STRONG> Database - UPDATED DAILY.&nbsp;&nbsp;
                                                 Provides user with the actual form submissions from each grantee (State/ITO/Local Agency).&nbsp;&nbsp;
                                                 It also provides a history for all FNS Program Form versions since 1989.&nbsp;&nbsp;
                                                 User may access actual validated forms populated with data or access blank forms according to the desired version.<p></p>");
									break;
								case 6:
									str.Append(@"<li> <STRONG>Canned Reports</STRONG> - This database contains specialized reports covering all programs.&nbsp;&nbsp;  
												 Depending on the amount of data requested, these reports may take several minutes to run.<p></p>");
													
									break;
								case 7:
									str.Append(@"<li> <STRONG>Analysis</STRONG> Database - UPDATED DAILY.&nbsp;&nbsp;
                                                 This database provides access to the latest raw data that has been certified by the State Agencies and posted by the Regional Offices.&nbsp;&nbsp;
                                                 This database is mainly used by authorized Budget and Program Staff to analyze the data submitted by the grantees.<p></p>");
									break;
								case 8:
									str.Append(@"<li> <STRONG>Greensheets</STRONG> Database - The data residing in this database is 
                                                 program participation and cost data as of September of the current fiscal year.&nbsp;&nbsp;
                                                 Data is ""locked"" for a year and it is used as part of the publication of yearly ""Budget Greensheets"".<p></p>");
									break;
								case 9:
									str.Append(@"<li> <STRONG>Year End</STRONG> Database -  This database is a subset of Preload Database data that contains estimated values through the end of the fiscal year.&nbsp;&nbsp;
                                    The purpose of this database is to support program planning.<p></p>");
									break;

								case 10:
									str.Append(@"<li> <STRONG>CR</STRONG> Module - Used by Budget Staff to electronically submit questionable data or functionality problems to contractors.<p></p>");
									break;

								case 11:
									str.Append(@"<li> <STRONG>Admin.</STRONG> Module - Used by Budget Staff to maintain the administrative functions of NDB 8.<p></p>");
									break;

								case 13:
									str.Append(@"<li> <STRONG>Help</STRONG> Module - Includes a User Guide with a glossary of common terms, a ""FNS & SF Program Forms Handbook"", and a ""Form Data Elements Description & Definition by Program Summary Report.""
                                               <p></p>");
									break;

							}
						}
					}
					str.Append(@"<li><STRONG>NDB Contacts by Program:</Strong><br><i>(Click on the contact name to initiate an e-mail)</i><br><br>");
					str.Append(@"<table cols=3 cellPadding=""1"" width=""600"" align=""left"" border=""1"" style=""border-top: 1px solid #F0F0F0; border-left: 1px solid #F0F0F0; border-right: 1px solid #A0A0A0;border-bottom: 1px solid #A0A0A0;"">");
                    //str.Append(@"<TR align=""center"">
                    //				<TD bgColor=""activeborder"" height=""51"" style=""border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;"">Program</TD>
                    //				<TD width=""148"" bgColor=""activeborder"" height=""51"" style=""border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;"">Contact</TD>
                    //				<TD bgColor=""activeborder"" height=""51"" style=""border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;"">Phone Number/<br />
                    //                                   Fax Number</TD>
                    //			</TR>");
                    str.Append(@"<TR align=""center"">
									<TD bgColor=#C0C0C0 height=""51"" style=""border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;"">Program</TD>
									<TD width=""148"" bgColor=#C0C0C0 height=""51"" style=""border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;"">Contact</TD>
									
								</TR>");
                    str.Append(@"<TR align=""center"">
									<TD width=""180"" height=""48"" style=""border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;"">Child Nutrition <b>(CN)</b></TD>
									<TD width=""148"" height=""48"" style=""border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;""><font color=""darkblue""><A href=""mailto:Karen.meade@usda.gov"">Karen Meade</A></font></TD>
									
                                   
								</TR>");
					str.Append(@"<TR align=""center"">
									<TD width=""180"" height=""82"" style=""border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;"">Supplemental Nutrition<br>
										Assistance Program <b>(SNAP)</b>
										<br>
									</TD>
									<TD width=""148"" height=""82"" style=""border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;""><font color=""darkblue""><A href=""mailto:Angela.truax@usda.gov"">Angela Truax</A></font></TD>
									
                                    
								    </TR>");
					str.Append(@"<TR align=""center"">
									<TD width=""180"" height=""85"" style=""border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;""> Women, Infants and Children
										<br>
										<b>(WIC, FMNP & SFMNP)</b>
										<br>
									</TD>
									<TD width=""148"" height=""85"" style=""border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;""><A href=""mailto:candy.mountjoy@usda.gov"">Candy Mountjoy</A></FONT></TD>
									
                                   
								</TR>");

					str.Append(@"<TR align=""center"">
									<TD width=""180"" height=""85"" style=""border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;""> Food Distribution  
										<br>
										<b>(CSFP, FDPIR & TEFAP)</b>										
										<br>										
									</TD>
									<TD width=""148"" height=""40"" style=""border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;""><A href=""mailto:Tim.Kreh@usda.gov"">Tim Kreh</A></FONT></TD>
									
                                    
								</TR>");
					str.Append(@"<TR align=""center"">
									<TD width=""180"" style=""border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;"">NDB System Administrator-
										<br>
										NDB General
										System Issues and Enhancement suggestions.
									</TD>
									<TD width=""148"" style=""border-left: 1px solid #A0A0A0; border-top: 1px solid #A0A0A0; border-right: 1px solid #F0F0F0;border-bottom: 1px solid #F0F0F0;""><font color=""darkblue""><A href=""mailto:Tim.Kreh@usda.gov"">Tim Kreh</A></font></TD>
									
								</TR>");

					str.Append(@"</table>");
					str.Append("</ul>");

					descriptionText = str.ToString();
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
	}
}
