/*
 * UserGuide
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Help/UserGuide.aspx.cs 1     6/03/13 2:02p Jshi $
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

using Ndb8.Business;
using Ndb8.DataAccess;
using Ndb8.Common;



namespace Ndb8.Web.Help {
	/// <summary>
	/// Summary description for UserGuide.
	/// </summary>
	public partial class UserGuide : PageBase {
		 protected string UserGuideLink;
       

        AdminUserLookup AdminLookup = new AdminUserLookup();

		protected void Page_Load(object sender, System.EventArgs e) {
			if (IsSignIn)
			{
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

                //Change Below are made for CR 2114; author: Yue 
				if (blnAllHelp)
				{

//                    hiddenURL.Value = "./Version1.3/NDB_8.2_User_Guide_Version_1_2_2_Admin_User.htm";
//                    UserGuideLink = @"<a href=""./Version1.2/NDB_8.2_User_Guide_Version_1_2_2_Admin_User.htm"" target=""_blank"">NDB User Guide</a>";

                      hiddenURL.Value = "./Version1.3/index.htm";
                      UserGuideLink = @"<a href=""./Version1.3/index.htm"" target=""_blank"">NDB User Guide</a>";
                       
                }
				else if (blnSubmissionHelp)
				{
					//hiddenURL.Value = "./Version1.2A/NDB_8.2_User_Guide_Version_1_2_2_Advanced_User.htm";
					//UserGuideLink=@"<a href=""./Version1.2A/NDB_8.2_User_Guide_Version_1_2_2_Advanced_User.htm"" target=""_blank"">NDB User Guide</a>";

                    hiddenURL.Value = "./Version1.3A/index.htm";
                    UserGuideLink = @"<a href=""./Version1.3A/index.htm"" target=""_blank"">NDB User Guide</a>";
				}

				else if (blnDatabaseHelp)
				{
					//hiddenURL.Value = "./Version1.2B/NDB_8.2_User_Guide_Version_1_2_1_Basic_User.htm";
					//UserGuideLink=@"<a href=""./Version1.2B/NDB_8.2_User_Guide_Version_1_2_1_Basic_User.htm"" target=""_blank"">NDB User Guide</a>";

                    hiddenURL.Value = "./Version1.3B/index.htm";
                    UserGuideLink = @"<a href=""./Version1.3B/index.htm"" target=""_blank"">NDB User Guide</a>";

                }
			}

            gvCodebook_DataBind();
        }

        private void gvCodebook_DataBind()
        {
            string sql = @"select EC.ElementCategoryId, EC.Description from D2I.[dbo].[TElementCategoryRelation] ECR
inner join D2I..TElementCategory EC on EC.ElementCategoryId = ECR.ElementCategoryId
where ElementCategoryParent = 'Program' and EC.IsS1Selectable = 1
order by EC.SortOrder";

            DataSet dsCodebook = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);
            gvCodebook.DataSource = dsCodebook;
            gvCodebook.DataBind();

        }

        protected void gvCodebook_Click(object sender, CommandEventArgs e)
        {
            getNDBCodebook(e.CommandArgument.ToString());
        }
        private void getNDBCodebook(string elementCategoryId)
        {

            string sql = "select Description as Title from D2I..TelementCategory where ElementCategoryId = '" + elementCategoryId + "'";
            string title = (string)SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql);
            
            DataSet treeDS = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString,CommandType.StoredProcedure, "PGetElementTreeAndDefinition", new SqlParameter[]{ new SqlParameter("elementCategoryId", elementCategoryId)});
            SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate xlt = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelTemplate();
            SoftArtisans.OfficeWriter.ExcelWriter.DataBindingProperties dp = xlt.CreateDataBindingProperties();
            
            string path = System.Web.HttpContext.Current.Request.MapPath(".");
            xlt.Open(System.Web.HttpContext.Current.Request.MapPath(".") + "/CodebookTemplate.xlsx");

            xlt.BindData(treeDS, "D", dp);
            xlt.BindCellData(title, "Title", dp);
            xlt.Process();

            //xlt.Save(HttpContext.Current.Response, "out.xlsx", false);  //This is working.
            //return;


            SoftArtisans.OfficeWriter.ExcelWriter.ExcelApplication xlapp = new SoftArtisans.OfficeWriter.ExcelWriter.ExcelApplication();
            SoftArtisans.OfficeWriter.ExcelWriter.Workbook wb = xlapp.Open(xlt);

            SoftArtisans.OfficeWriter.ExcelWriter.Area populatedArea = wb.Worksheets[0].PopulatedCells;
            populatedArea.AutoFitHeight();

            //makes the header line higher
            populatedArea.SetRowHeight(0, 50);


            int offset = 2; //data starts from line 2
            for (int i = 0; i < treeDS.Tables[0].Rows.Count; i++)
            {
                int rownumber = i + offset;
                double h = populatedArea.GetRowHeight(rownumber);
                //Increase height by 20pts for each row after AutoFitHight() to avoid wrapped text being cut. 
                populatedArea.SetRowHeight(rownumber, h + 20);

                //Indentation: works if save as Excel but doesn't work if saveAsPDF using OfficeWriter.
                wb.Worksheets[0].Cells[rownumber, 0].Style.IndentLevel = Convert.ToInt16(treeDS.Tables[0].Rows[i]["levelID"]);
            }

            xlapp.Save(wb, HttpContext.Current.Response, "codebook.xlsx", false);

            //needs to include using SoftArtisans.OfficeWriter.ExcelWriter.Imaging
            //wb.Worksheets.Select(new object[] { 0 });
            //wb.SavePdf(false, "c:\\temp\\codebook.pdf"); return;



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
