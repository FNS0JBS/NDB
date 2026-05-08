using System;
using System.Collections;
using System.ComponentModel;
using System.Configuration;
using System.Data;
using System.Drawing;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;

using System.Data.SqlClient;
using Ndb8.Web;
using Ndb8.Business;
using Ndb8.DataAccess;

namespace Ndb8.Web.Admin {
	/// <summary>
	/// Summary description for EditStatusMessage.
	/// </summary>
	public partial class EditStatusMessage : PageBase {
		new protected Ndb8.Web.Header Header;
		protected System.Web.UI.WebControls.Button ButtonEditStatusMessage;

		AdminUserLookup AdminLookup = new AdminUserLookup();

//		private string UserId;

		private string paragraph1;
		private string paragraph2;
		private string[,] lineText = new string[3,4];


		private const byte TEXTTYPE_INSTRUCTION = 0;
		private const byte TEXTTYPE_SUCCESS = 1;
		private const byte TEXTTYPE_ERROR = 2;

		protected void Page_Load(object sender, System.EventArgs e) 
		{

			//this.ButtonResetPassword.Attributes.Add("onClick", "return ValidateSave();");

			if (IsSignIn)
			{
				paragraph1 = ConfigurationManager.AppSettings["Ndb8.StatusMessage.Paragraph1"].Replace("MM/dd/yyyy", DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
                paragraph2 = ConfigurationManager.AppSettings["Ndb8.StatusMessage.Paragraph2"];
                lineText[0, 0] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.Success.Line1"];
                lineText[0, 1] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.Success.Line2"];
                lineText[0, 2] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.Success.Line3"];
                lineText[0, 3] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.Success.Line4"];
                lineText[1, 0] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.Corrected.Line1"];
                lineText[1, 1] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.Corrected.Line2"];
                lineText[1, 2] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.Corrected.Line3"];
                lineText[1, 3] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.Corrected.Line4"];
                lineText[2, 0] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.LoadError.Line1"];
                lineText[2, 1] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.LoadError.Line2"];
                lineText[2, 2] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.LoadError.Line3"];
                lineText[2, 3] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.LoadError.Line4"];
				
				string preloadCutoffDate = AdminLookup.GetPreloadCutoffDate();
				lineText[0,0] = lineText[0,0].Replace("MM/dd/yyyy", preloadCutoffDate);
				lineText[1,1] = lineText[1,1].Replace("MM/dd/yyyy", preloadCutoffDate);
				lineText[2,1] = lineText[2,1].Replace("MM/dd/yyyy", preloadCutoffDate);

				if (!IsPostBack)
				{
					string sql = "SELECT LineNumber, LineText FROM TMessage " +
						"WHERE ScreenName = 'SignIn' " +
						"AND MessageId = 1" +
						" ORDER BY LineNumber";
					using (SqlDataReader dr = SqlAccess.ExecuteReader(Ndb8.Common.NdbConfiguration.ConnectionString, CommandType.Text, sql))
					{
						if (dr.HasRows)
						{
							lblMessageStatus.Text = "The system is currently displaying custom message regarding nightly data load, as shown below.<BR>" +
								                    "To resume display of automated default message, clear all textboxes and then click the Save button.";
							lblMessageStatus.ForeColor = txtLineText1.ForeColor;

							int i = 0;
							while (dr.Read())
							{
								if (i == 0) 
									txtLineText1.Text = dr[1].ToString();
								else if (i == 1)
									txtLineText2.Text = dr[1].ToString();
								else if (i == 2)
									txtLineText3.Text = dr[1].ToString();
								else if (i == 3)
									txtLineText4.Text = dr[1].ToString();
								else if (i == 4)
									txtLineText5.Text = dr[1].ToString();
								else if (i == 5)
									txtLineText6.Text = dr[1].ToString();

								i++;
							}
						}
						else
						{
							lblMessageStatus.Text = "The system is currently displaying automated, default status message to indicate successful nightly data load.";
							lblMessageStatus.ForeColor = Color.DarkBlue;

							txtLineText1.Text = paragraph1.Replace("MM/dd/yyyy", DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
							txtLineText2.Text = paragraph2;
							txtLineText3.Text = lineText[0,0];
							//statusType.SelectedIndex = 0;
						}
					}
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

		protected void statusType_SelectedIndexChanged(object sender, System.EventArgs e)
		{
			if (txtLineText1.Text.Length == 0)
				txtLineText1.Text = paragraph1;
			if (txtLineText2.Text.Length == 0)
				txtLineText2.Text = paragraph2;
			
			int arrayIndex = 0;
			switch (statusType.SelectedValue)
			{
				case "Normal":			arrayIndex = 0; break;
				case "Data Load Fixed":	arrayIndex = 1; break;
				case "Data Load Error": arrayIndex = 2; break;
			}
			txtLineText3.Text = lineText[arrayIndex, 0];
			txtLineText4.Text = lineText[arrayIndex, 1];
			txtLineText5.Text = lineText[arrayIndex, 2];
			txtLineText6.Text = lineText[arrayIndex, 3];
		}

		protected void ButtonClear_Click(object sender, System.EventArgs e)
		{
			txtLineText1.Text = "";
			txtLineText2.Text = "";
			txtLineText3.Text = "";
			txtLineText4.Text = "";
			txtLineText5.Text = "";
			txtLineText6.Text = "";

			statusType.ClearSelection();
        }

        protected void ButtonSave_Click(object sender, EventArgs e)
        {
            string connectionString = ConfigurationManager.AppSettings.Get("Ndb8.DataAccess.ConnectionString");
            bool blnCustomMessage = false;

            using (SqlConnection cn = new SqlConnection(connectionString))
            {
                cn.Open();
                SqlTransaction trans = cn.BeginTransaction("UpdateSignInStatusMessage");

                string sql = "DELETE M1..TMessage " +
                         "WHERE ScreenName = 'SignIn' " +
                         "AND MessageId = 1";
                SqlCommand cmd = new SqlCommand(sql, cn, trans);
                cmd.ExecuteNonQuery();

                try
                {
                    for (int i = 1; i <= 6; i++)
                    {
                        TextBox txtBox = (TextBox)FindControl("txtLineText" + i);
                        string LineText = txtBox?.Text.Trim();

                        if (!string.IsNullOrEmpty(LineText))
                        {
                            using (cmd = new SqlCommand(
                                "INSERT INTO M1..TMessage (ScreenName, MessageId, LineNumber, LineText) VALUES (@ScreenName, @MessageId, @LineNumber, @LineText)", cn, trans))
                            {
                                cmd.Parameters.AddWithValue("@ScreenName", "SignIn");
                                cmd.Parameters.AddWithValue("@MessageId", 1);
                                cmd.Parameters.AddWithValue("@LineNumber", i);
                                cmd.Parameters.AddWithValue("@LineText", LineText);

                                cmd.ExecuteNonQuery();
                                blnCustomMessage = true;
                            }
                        }
                    }

                    trans.Commit();
                    tableInstruction.Visible = false;
                    lblMessageStatus.Text = "";

                    if (blnCustomMessage)
                        MessageText_Set(TEXTTYPE_SUCCESS, "Status message has been updated successfully.");
                    else
                        MessageText_Set(TEXTTYPE_SUCCESS, "System is now set to display automated default message.");
                }
                catch (SqlException ex)
                {
                    trans.Rollback();
                    MessageText_Set(TEXTTYPE_ERROR, "Save command failed - Error Number " + ex.Number + " (" + ex.Message + ")");
                }
                finally
                {
                    cn.Close();
                }
            }
        }


        //protected void ButtonSave_Click(object sender, System.EventArgs e)
        //{
        //    bool blnCustomMessage = false;
        //    string sql = "DELETE $DB$..TMessage " +
        //                 "WHERE ScreenName = 'SignIn' " +
        //                 "AND MessageId = 1";
        //    if (txtLineText1.Text.Trim().Length > 0)
        //    {
        //        sql += ";INSERT INTO $DB$..TMessage VALUES ('SignIn', 1, 1, " +
        //               DBConvert_Text(txtLineText1.Text.Trim()) + ")";
        //        blnCustomMessage = true;
        //    }
        //    if (txtLineText2.Text.Trim().Length > 0)
        //    {
        //        sql += ";INSERT INTO $DB$..TMessage VALUES ('SignIn', 1, 2, " +
        //               DBConvert_Text(txtLineText2.Text.Trim()) + ")";
        //        blnCustomMessage = true;
        //    }
        //    if (txtLineText3.Text.Trim().Length > 0)
        //    {
        //        sql += ";INSERT INTO $DB$..TMessage VALUES ('SignIn', 1, 3, " +
        //               DBConvert_Text(txtLineText3.Text.Trim()) + ")";
        //        blnCustomMessage = true;
        //    }
        //    if (txtLineText4.Text.Trim().Length > 0)
        //    {
        //        sql += ";INSERT INTO $DB$..TMessage VALUES ('SignIn', 1, 4, " +
        //               DBConvert_Text(txtLineText4.Text.Trim()) + ")";
        //        blnCustomMessage = true;
        //    }
        //    if (txtLineText5.Text.Trim().Length > 0)
        //    {
        //        sql += ";INSERT INTO $DB$..TMessage VALUES ('SignIn', 1, 5, " +
        //               DBConvert_Text(txtLineText5.Text.Trim()) + ")";
        //        blnCustomMessage = true;
        //    }
        //    if (txtLineText6.Text.Trim().Length > 0)
        //    {
        //        sql += ";INSERT INTO $DB$..TMessage VALUES ('SignIn', 1, 6, " +
        //               DBConvert_Text(txtLineText6.Text.Trim()) + ")";
        //        blnCustomMessage = true;
        //    }
        //    sql = sql.Replace("$DB$", SqlAccess.SqlDB_UserData);

        //    //SqlConnection con = new SqlConnection(System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"]);
        //    //con.Open();
        //    //SqlTransaction trans = con.BeginTransaction("UpdateSignInStatusMessage");
        //    //SqlCommand cmd = new SqlCommand(sql, con);

        //    using (SqlConnection cn = new SqlConnection(ConfigurationManager.AppSettings.Get("Ndb8.DataAccess.ConnectionString")))
        //    {

        //        using (SqlCommand cmd = new SqlCommand())
        //        {
        //            cmd.Connection = cn;
        //            cmd.CommandText = sql.Replace("$DB$", SqlAccess.SqlDB_UserData);

        //            cn.Open();

        //            SqlTransaction trans = cn.BeginTransaction("UpdateSignInStatusMessage");
        //            cmd.Transaction = trans;

        //            try
        //            {
        //                int rowsAffected = cmd.ExecuteNonQuery();
        //                trans.Commit();
        //                tableInstruction.Visible = false;
        //                lblMessageStatus.Text = "";
        //                if (blnCustomMessage)
        //                    MessageText_Set(TEXTTYPE_SUCCESS, "Status message has been updated successfully.");
        //                else
        //                    MessageText_Set(TEXTTYPE_SUCCESS, "System is now set to display automated default message.");
        //            }
        //            catch (SqlException ex)
        //            {
        //                trans.Rollback();
        //                MessageText_Set(TEXTTYPE_ERROR, "Save command failed - Error Number " + ex.Number + " (" + ex.Message + ")");
        //            }
        //            finally
        //            {
        //                cn.Close();
        //            }
        //        }
        //    }
        //}


        private void ButtonCancel_Click(object sender, System.EventArgs e)
        {
            Response.Redirect("MenuList.aspx?m=215");
        }

        private void MessageText_Set(byte TextType, string Text)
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

		private static string DBConvert_Text(string Text)
		{
			if (Text.Trim().Length > 0)
			{
				Text = Text.Replace("'", "''");
				return "'" + Text.Trim() + "'";
			}
			else
				return "NULL";
		}
	}
}
