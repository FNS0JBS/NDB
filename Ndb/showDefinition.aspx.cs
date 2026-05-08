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
using Ndb8.Common;
using Ndb8.Business;
using Ndb8.DataAccess;
using System.Configuration;

namespace Ndb8.Web.Ndb
{
	/// <summary>
	/// Summary description for updateDefinition.
	/// </summary>
	public partial class showDefinition : NdbPageBase 
	{


		string elementId, elementDefinition, elementNote, oldelementDefinition = "", EmaiRecipient = "";

		protected void Page_Load(object sender, System.EventArgs e)
		{
			// Put user code to initialize the page here
			if (IsSignIn) 
			{
				elementId =Request["id"] != null ? Request["id"] : "1001";
				
				if (!IsPostBack )
				{
					loadElementInfo(elementId);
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
			updateElementInfo(elementId , txtDefinition.Text , txtNote.Text );
			lblMessage.Text= "Update succeeded. This element is now awaiting confirmation.(The element list will reflect this status the next time it is opened)";
			hideComponent();

		}


		protected void ButtonConfirm_Click(object sender, System.EventArgs e)
		{
			confirmElementInfo(elementId);
			lblMessage.Text= "Confirm Succeeded.(The element list will reflect this status the next time it is opened)";
			hideComponent();

		}

		private void loadElementInfo(string elementId)
		{
			string sql = @"
				SELECT * FROM (
				SELECT E.Definition Definition, E.Note Note, 1 Temp, UserId, UpdateDateTime
				FROM   TElementDefinitionWork E 
				WHERE  ElementId = @elementId  

				UNION  

				SELECT E.Definition Definition, E.Note Note, 0 Temp, UserId, UpdateDateTime
				FROM   TElementDefinition E  
				WHERE  ElementId = @elementId 
				) M
				ORDER BY Temp DESC
			";

			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@elementId", SqlDbType.VarChar, 10)};
			parms[0].Value = elementId;
			DataSet ds =  SqlAccess.ExecuteDataset(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);

			DataTable dt = ds.Tables[0];
			elementDefinition = dt.Rows[0]["Definition"].ToString();
			elementNote = dt.Rows[0]["Note"].ToString();

			if (Convert.ToInt32 (dt.Rows[0]["Temp"].ToString ()) > 0 && NdbUser.ConfirmDataDefinition == true)
				ButtonConfirm.Visible = true;
			else
				ButtonConfirm.Visible = false;


			lblElement.Text= "Last Updated By " + dt.Rows[0]["UserId"].ToString() + " On " + dt.Rows[0]["UpdateDateTime"].ToString();
			txtDefinition.Text=elementDefinition;
			txtNote.Text = elementNote;
			lblMessage.Text= "";
			lblDefinition.Text = "Definition";
			lblNote.Text = "Note";
		}


		private void updateElementInfo(string elementId, string definition, string note)
		{
			string sql = @"
				UPDATE TElementDefinition
				SET  Status = 'Review'
				WHERE ElementId = @elementId

				IF (SELECT elementId FROM TElementDefinitionWork WHERE ElementId = @elementId) > 0 
					UPDATE TElementDefinitionWork
					SET  Definition = @definition, Note = @note, UserId = @userId, UpdateDateTime = d2i.dbo.FGetEasternTime()
					WHERE ElementId = @elementId
                ELSE
					INSERT INTO TElementDefinitionWork (ElementId, Definition, Note, UserId, UpdateDateTime) VALUES (@elementId, @definition, @note, @userId, d2i.dbo.FGetEasternTime())
				";

			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@elementId", SqlDbType.VarChar, 10),
														  new SqlParameter("@definition", SqlDbType.VarChar, 3000),
														  new SqlParameter("@note", SqlDbType.VarChar, 3000),
														  new SqlParameter("@userId", SqlDbType.VarChar, 50)};
			parms[0].Value = elementId;
			parms[1].Value = definition;
			parms[2].Value = note;
			parms[3].Value = NdbUser.UserId;

			SqlAccess.ExecuteNonQuery (NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);
		}


		private void confirmElementInfo(string elementId)
		{
			//CER 1838, get previous Element Definition
			SqlDataReader dr;

			string sql0 = "Select Isnull(Definition, '') As Definition From TElementDefinition Where ElementId = " + elementId;

			dr = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql0);
	
			if (dr.Read())
				oldelementDefinition = dr[0].ToString();
			dr.Close();

			string sql = @"
					UPDATE TElementDefinition 
					SET  Status = 'Complete', Definition = W.Definition, Note= W.Note , UserId = W.UserId, UpdateDateTime = W.UpdateDateTime
					FROM  TElementDefinition D, TElementDefinitionWork W 
					WHERE W.ElementId = @elementId AND D.elementId = W.ElementId   

					DELETE TElementDefinitionWork WHERE ElementId = @elementId   		
            ";

			SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@elementId", SqlDbType.VarChar, 10)};
			parms[0].Value = elementId;

			SqlAccess.ExecuteNonQuery (NdbConfiguration.ConnectionString, CommandType.Text, sql, parms);

			Lookup lookup = new Lookup();
			EmaiRecipient = ConfigurationManager.AppSettings.Get("Ndb8.Code.NoticeEmailList");
			lookup.SendMail("SM.FN.NDBSupport@usda.gov", EmaiRecipient, "NDB Element " + elementId + " definition updated!", BuildMessageBody());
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

		//CR 1838 added for sending email out when element definition changed.
		private string BuildMessageBody()
		{
			StringBuilder mesgBody = new StringBuilder();

			mesgBody.Append("<b>Modified by:</b> " + NdbUser.Name + "<br/><br/>");
			mesgBody.Append("<b>ElementId:</b> " + elementId + "<br/><br/>");
			mesgBody.Append("<b>Current Definition:</b> " + oldelementDefinition + "<br/><br/>");
			mesgBody.Append("<b>Updated Definition:</b> " + txtDefinition.Text);

			return mesgBody.ToString();
		}
	}
}
