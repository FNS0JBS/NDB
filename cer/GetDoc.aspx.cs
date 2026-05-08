using System;
using System.Collections;
using System.ComponentModel;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.IO;
using System.Web;
using System.Web.SessionState;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Web.UI.HtmlControls;

using Ndb8.DataAccess;

namespace Ndb8.Web.Cer
{
	/// <summary>
	/// Summary description for GetPicture.
	/// </summary>
	public partial class GetDoc : System.Web.UI.Page
	{
		protected void Page_Load(object sender, System.EventArgs e)
		{
			SqlCommand    command;
			SqlConnection connection = new SqlConnection(ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"]); 
			command = new SqlCommand("SELECT AttachmentImage, AttachmentContentType from " + SqlAccess.SqlDB_UserData + "..TCerAttachment where CerId = "+Request.QueryString["CerId"],connection);
			Response.BufferOutput =  false;
			connection.Open();
			SqlDataReader reader = command.ExecuteReader(CommandBehavior.CloseConnection | CommandBehavior.SingleRow);
			while (reader.Read())
			{
				Response.Buffer = true;
				Response.ContentType  = reader.GetValue(1).ToString();
				byte[] image = (byte[])reader[0];
				Response.BinaryWrite(image);         
			}      
			reader.Close();
            connection.Close();
			Response.End();

			
//			FileStream MyFileStream;
//			long FileSize;
//			string strAttachmentDir, strFileNamePrefix, strPathName, strFileExtension;
//			string strFileName = "";
//			string strCER_ID;
//
//			strCER_ID = Request.QueryString["CerId"];
//
//			SqlConnection objConn = new SqlConnection(ConfigurationSettings.AppSettings["Ndb8.DataAccess.ConnectionString"]); 
//			objConn.Open();
//			SqlCommand objCommand = new SqlCommand("select Attachment from TCer where CerId = " + strCER_ID, objConn);
//            SqlDataReader objReader = objCommand.ExecuteReader(CommandBehavior.CloseConnection | CommandBehavior.SingleRow);
//			while (objReader.Read())
//			{
//				strFileName = (string)objReader[0];
//			}
//			objReader.Close();
//
//			strAttachmentDir = ConfigurationSettings.AppSettings["Ndb8.CER.AttachmentDirectory"];
//			strFileNamePrefix = "CER" + strCER_ID + "_";
//			strPathName = strAttachmentDir + strFileNamePrefix + strFileName;
// 
//			MyFileStream = new FileStream(strPathName, FileMode.Open);
//			FileSize = MyFileStream.Length;
//			byte[] Buffer = new byte[(int)FileSize];
//			MyFileStream.Read(Buffer, 0, (int)FileSize);
//			MyFileStream.Close();
//
//			Response.Buffer = true;
//			if (strFileName.LastIndexOf(".") >= 0 )
//			{
//			   string strFileType = "";
//               strFileExtension = strFileName.Substring(strFileName.LastIndexOf("."));
//			   strFileType = CER.Lookup.LookupCer.DocType(strFileExtension);
//			   if (strFileType != "")
//				  Response.ContentType = strFileType;
//			}
//			Response.BinaryWrite(Buffer);
//			Response.End();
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
