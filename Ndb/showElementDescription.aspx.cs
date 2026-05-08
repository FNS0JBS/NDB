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
using Ndb8.Common;
using Ndb8.Business;
using Ndb8.DataAccess;
using System.Text;
using System.Configuration;

namespace Ndb8.Web.Ndb
{
	/// <summary>
	/// Summary description for update Element Description.
	/// </summary>
	public partial class showElementDescription : NdbPageBase 
	{


		string elementId, elementDefinition, parentElementID = "", EmaiRecipient = "";
		static string oldDescription = "";
		int maxDescriptionLength = 0;

		protected void Page_Load(object sender, System.EventArgs e)
		{
			if (IsSignIn) 
			{
				elementId = Request["id"] != null ? Request["id"] : "1001";
				parentElementID = Request["pid"] != null ? Request["pid"] : "410101";
								
				if (!IsPostBack )
				{
                    string el = elementId.Trim();
                    if (el.Contains("'"))
                        el = "";
                    loadElementInfo(el, parentElementID.Trim());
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

		protected void ButtonUpdate_Click(object sender, System.EventArgs e)
		{
			if (updateElementInfo(elementId))
			{
				lblMessage.Text = "Update succeeded, please reopen the element folder to display updated description.";
				lblMessage.ForeColor = Color.Green;
				hideComponent();
			}
		}

		private void loadElementInfo(string elementId, string parentElementID)
		{
			//string sql = @"Select Definition, Isnull(Description, '') As Description From tElement_ElementCategory, 
			//			   TElementDefinition Where tElement_ElementCategory.ElementID = 
			//			   TElementDefinition.ElementID And TElementDefinition.ElementID = '" +
			//			   elementId + @"' And ElementCategoryID = '" + parentElementID + "'"
			//			  ;	

			//DataSet ds = SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql);


            string sql = @"Select Definition, Isnull(Description, '') As Description From tElement_ElementCategory, 
						   TElementDefinition Where tElement_ElementCategory.ElementID = 
						   TElementDefinition.ElementID And TElementDefinition.ElementID = '" +
                           @elementId + "' And ElementCategoryID = '" + @parentElementID + "'"
                          ;
            SqlParameter[] parmReport = new SqlParameter[] { new SqlParameter("@elementId", SqlDbType.VarChar, 10),
                                        new SqlParameter("@parentElementID", SqlDbType.VarChar, 10) };
            parmReport[0].Value = elementId;
            parmReport[1].Value = parentElementID;

            DataSet ds =  SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parmReport);

            try
			{
				DataTable dt = ds.Tables[0];
				elementDefinition = dt.Rows[0]["Definition"].ToString();
				txtDefinition.Text = dt.Rows[0]["Description"].ToString();
				oldDescription = txtDefinition.Text;
			}
			catch 
				/*
				 * Unused so comment it to avoid compiling warning 
				 * Commented by SZheng 
			//(Exception e1)
			 */
			{
			}

			lblMessage.Text= "";
			lblDefinition.Text = "Description"; 
		}

		private bool updateElementInfo(string ElementId)
		{
			maxDescriptionLength = GetMaxDescriptionLength("Description");

			if (txtDefinition.Text.Trim().Length == 0)
			{
				lblElement.Text = "Element description can’t be empty.";
				lblElement.ForeColor = Color.Red;
				return false;
			}
			else if (txtDefinition.Text.Trim().Length > maxDescriptionLength)
			{
				lblElement.Text = @"Element description is maximum " + maxDescriptionLength.ToString() + " chars.";
				lblElement.ForeColor = Color.Red;
				return false;
			}

			string sql = @"Update tElement_ElementCategory Set Description = '" + 
						   txtDefinition.Text.Trim().Replace("'", "''") + "', UpdateDatetime = '" +	DateTimeConversion.UTCConversion.ConvertUTCToEST() + "', " +
						  "LastUpdateBy = '" + NdbUser.UserId + "' " +
						  "Where ElementID = " + int.Parse(ElementId)  
						  ;

			SqlAccess.ExecuteNonQuery (NdbConfiguration.ConnectionString, CommandType.Text, sql);

			Lookup lookup = new Lookup();
			EmaiRecipient = ConfigurationManager.AppSettings.Get("Ndb8.Code.NoticeEmailList");
			lookup.SendMail("SM.FN.NDBSupport@usda.gov", EmaiRecipient, "NDB Element " + elementId + " description updated!", BuildMessageBody());

			return true;
		}

		private void hideComponent()
		{
			lblElement.Visible = false;
			lblDefinition.Visible = false;
			lblNote.Visible = false;
		    ButtonUpdate.Visible = false;
			ButtonConfirm.Visible = false;
			txtNote.Visible = false;
			txtDefinition.Visible = false;
		}

		protected int GetMaxDescriptionLength(string FieldName)
		{
			int returnValue = 0;
			SqlConnection cn = new SqlConnection();
			SqlCommand cmd = new SqlCommand();
			SqlDataReader dr;
			DataTable dt = new DataTable();

			cn.ConnectionString = System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"];

			try
			{
				cn.Open();

				cmd.Connection = cn;
				cmd.CommandText = "Select * From TElement_ElementCategory";
				dr = cmd.ExecuteReader(CommandBehavior.SchemaOnly | CommandBehavior.CloseConnection);
				dt = dr.GetSchemaTable();

				for (int i = 0; i < dt.Rows.Count; i++)
				{
					if (dt.Rows[i][0].ToString().Trim() == FieldName)
					{
						returnValue = int.Parse(dt.Rows[i][2].ToString());
						break;
					}
				}
				dr.Close();
                cn.Close();
			}
			catch 
				
			 /*
			 * Unused so comment it to avoid compiling warning 
			 * Commented by SZheng 
			//(Exception eMax)
				*/
			{
				return returnValue;
			}

			return returnValue;
		}

		//CR 1838 added for sending email out when element description changed.
		private string BuildMessageBody()
		{
			StringBuilder mesgBody = new StringBuilder();

			mesgBody.Append("<b>Modified by:</b> " + NdbUser.Name + "<br/><br/>");
			mesgBody.Append("<b>ElementId:</b> " + elementId + ". <b>ElementCategoryId:</b> " + parentElementID + "<br/><br/>");
			mesgBody.Append("<b>Current Description:</b> " + oldDescription + "<br/><br/>");
			mesgBody.Append("<b>Updated Description:</b> " + txtDefinition.Text);

			return mesgBody.ToString();
		}
	}
}
