/*
 * CerLookup
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Components/Business/CerLookup.cs 1     6/03/13 2:02p Jshi $
 */

using System;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Data.OleDb;
using System.IO;
using System.Text;
using System.Diagnostics;

using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {
	/// <summary>
	/// Summary description for Lookup.
	/// </summary>
	public class CerLookup : DAO {

		//string con = System.Configuration.ConfigurationSettings.AppSettings["Ndb8.SqlAccess.ConnectionString"].ToString();
		public const int INVALID_CER_ID = -9;


		static CerLookup() {}

		public DataSet GetCerListGrid_All() 
		{
			string sql = "SELECT t.CerId AS vCerId, ";
			sql +=              "t.SRPControlNumber AS vSRPControlNumber, ";
			sql +=              "t.BriefSummary AS vBriefSummary, ";
			sql +=              "convert(varchar, t.CerDate, 101) AS vCerDateString, ";
			sql +=              "t.CerDate AS vCerDate, ";
			sql +=              "ts.Status AS vStatus, ";
			sql +=              "ts.Id AS vStatusId, ";
			sql +=              "tp.Id AS vServiceRequestId, ";
			sql +=              "t.ServiceRequest AS vServiceRequest, ";
			sql +=              "tu.Name AS vName, ";
			sql +=              "'CerUpdate.aspx?CerId='+rtrim(CerId) AS CerListUpdate, ";
			sql +=              "t.* ";
			sql +=       "FROM TCer t, TCerServiceRequest tp, ";
			sql +=            "TCerStatus ts, TNdbUser tu ";
			sql +=       "WHERE ts.Status = t.Status AND ";
			sql +=             "tp.ServiceRequest = t.ServiceRequest AND ";
			sql +=             "tu.UserId = t.Originator ";
			sql +=       "ORDER BY t.CerDate DESC, t.CerId DESC";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet GetCerListGrid_Outstanding() 
		{
			string sql = "SELECT t.CerId AS vCerId, ";
			sql +=              "t.SRPControlNumber AS vSRPControlNumber, ";
			sql +=              "t.BriefSummary AS vBriefSummary, ";
			sql +=              "convert(varchar, t.CerDate, 101) AS vCerDateString, ";
			sql +=              "t.CerDate AS vCerDate, ";
			sql +=              "ts.Status AS vStatus, ";
			sql +=              "ts.Id AS vStatusId, ";
			sql +=              "tp.Id AS vServiceRequestId, ";
			sql +=              "t.ServiceRequest AS vServiceRequest, ";
			sql +=              "tu.Name AS vName, ";
			sql +=              "'CerUpdate.aspx?CerId='+rtrim(CerId) AS CerListUpdate, ";
			sql +=              "t.* ";
			sql +=       "FROM TCer t, TCerServiceRequest tp, ";
			sql +=            "TCerStatus ts, TNdbUser tu ";
			sql +=       "WHERE ts.Status = t.Status AND ";
			sql +=             "tp.ServiceRequest = t.ServiceRequest AND ";
			sql +=             "tu.UserId = t.Originator AND ";
			sql +=             "ts.Status <> 'Completed' ";
			sql +=       "ORDER BY t.CerDate DESC, t.CerId DESC";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet GetCerListGrid_User(string UserId) 
		{
			string sql = "SELECT t.CerId AS vCerId, ";
			sql +=              "t.SRPControlNumber AS vSRPControlNumber, ";
			sql +=              "t.BriefSummary AS vBriefSummary, ";
			sql +=              "convert(varchar, t.CerDate, 101) AS vCerDateString, ";
			sql +=              "t.CerDate AS vCerDate, ";
			sql +=              "ts.Status AS vStatus, ";
			sql +=              "ts.Id AS vStatusId, ";
			sql +=              "tp.Id AS vServiceRequestId, ";
			sql +=              "t.ServiceRequest AS vServiceRequest, ";
			sql +=              "tu.Name AS vName, ";
			sql +=              "'CerUpdate.aspx?CerId='+rtrim(CerId) AS CerListUpdate, ";
			sql +=              "t.* ";
			sql +=       "FROM TCer t, TCerServiceRequest tp, ";
			sql +=            "TCerStatus ts, TNdbUser tu ";
			sql +=       "WHERE ts.Status = t.Status AND ";
			sql +=             "tp.ServiceRequest = t.ServiceRequest AND ";
			sql +=             "tu.UserId = t.Originator AND ";
			sql +=             "tu.UserId = '" + UserId + "' ";
			sql +=       "ORDER BY t.CerDate DESC, t.CerId DESC";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet GetCerExcelReport_All()
		{
			string sql = "SELECT t.CerId, ";
			sql +=              "t.SRPControlNumber, ";
			sql +=              "convert(varchar, t.CerDate, 101) AS CerDate_MMDDYYYY, ";
			sql +=              "t.FNSForm, ";
			sql +=              "t.NdbTable, ";
			sql +=              "t.BriefSummary, ";
			sql +=              "ts.Status, ";
			sql +=              "tu1.Name AS Originator, ";
			sql +=              "tu2.Name AS DistributeTo, ";
			sql +=              "t.CerDate ";
			sql +=       "FROM ((TCer t INNER JOIN TCerStatus ts ON t.Status = ts.Status) ";
			sql +=             "INNER JOIN TNdbUser tu1 ON t.Originator = tu1.UserId) ";
			sql +=             "LEFT JOIN TNdbUser tu2 ON t.DistributeTo = tu2.Email ";
			sql +=       "ORDER BY t.CerDate DESC, t.CerId DESC";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet GetCerExcelReport_Outstanding()
		{
			string sql = "SELECT t.CerId, ";
			sql +=              "t.SRPControlNumber, ";
			sql +=              "convert(varchar, t.CerDate, 101) AS CerDate_MMDDYYYY, ";
			sql +=              "t.FNSForm, ";
			sql +=              "t.NdbTable, ";
			sql +=              "t.BriefSummary, ";
			sql +=              "ts.Status, ";
			//sql +=              "ts.Id AS vStatusId, ";
			//sql +=              "tp.Id AS vServiceRequestId, ";
			//sql +=              "t.ServiceRequest AS vServiceRequest, ";
			sql +=              "tu1.Name AS Originator, ";
			sql +=              "tu2.Name AS DistributeTo, ";
			//sql +=              "'CerUpdate.aspx?CerId='+rtrim(CerId) AS CerListUpdate, ";
			//sql +=              "t.* ";
			sql +=              "t.CerDate ";
			//sql +=       "FROM TCer t, TCerServiceRequest tp, ";
			//sql +=            "TCerStatus ts, TNdbUser tu ";
			sql +=       "FROM ((TCer t INNER JOIN TCerStatus ts ON t.Status = ts.Status AND ts.Status <> 'Completed') ";
			sql +=             "INNER JOIN TNdbUser tu1 ON t.Originator = tu1.UserId) ";
			sql +=             "LEFT JOIN TNdbUser tu2 ON t.DistributeTo = tu2.Email ";
			sql +=       "ORDER BY t.CerDate DESC, t.CerId DESC";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet GetCerExcelReport_User(string UserId)
		{
			string sql = "SELECT t.CerId, ";
			sql +=              "t.SRPControlNumber, ";
			sql +=              "convert(varchar, t.CerDate, 101) AS CerDate_MMDDYYYY, ";
			sql +=              "t.FNSForm, ";
			sql +=              "t.NdbTable, ";
			sql +=              "t.BriefSummary, ";
			sql +=              "ts.Status, ";
			sql +=              "tu1.Name AS Originator, ";
			sql +=              "tu2.Name AS DistributeTo, ";
			sql +=              "t.CerDate ";
			sql +=       "FROM ((TCer t INNER JOIN TCerStatus ts ON t.Status = ts.Status) ";
			sql +=             "INNER JOIN TNdbUser tu1 ON t.Originator = '" + UserId + "' AND t.Originator = tu1.UserId) ";
			sql +=             "LEFT JOIN TNdbUser tu2 ON t.DistributeTo = tu2.Email ";
			sql +=       "ORDER BY t.CerDate DESC, t.CerId DESC";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

//		public DataSet GetTcerTypes      () 
//		{
//			string sql = @"Select CerTypeID, Certype from TcerType order by CerTypeID" ;
//			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
//		}
		public DataSet GetServiceRequested()
		{
			string sql = @"Select Id, ServiceRequest from TCerServiceRequest ORDER BY Id";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}
		public DataSet GetPriorityOfRequest() 
		{
			string sql = @"Select ID, Priority from TCerPriority order by id desc" ;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}
		public DataSet GetFrequency() 
		{
			string sql = @"Select ID,Frequency from TCerFrequency order by id" ;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}
		public DataSet GetReferredBy() 
		{
			string sql = @"Select UserID, Name from TNdbUser Where Active = 1 order by Name asc " ;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}
		public DataSet GetvCerUpdateData(string CerId) 
		{
			string sql = "SELECT Originator, CONVERT(VARCHAR, CerDate, 101) AS CerDate, ";
			sql += "CerId, SRPControlNumber, ServiceRequest, PreviousServiceRequestNumber, ";
			sql += "CONVERT(VARCHAR, DateRequire, 101) AS DateRequire, OtherSystemAffect, ";
			sql += "PriorityOfRequest, ReferBy, Division, EmailAddress, Phone, ";
			sql += "ProgramReportNumber, Frequency, Year, FNSForm, DataElement, NdbTable, ";
			sql += "SourceDocument, BriefSummary, Detail, Attachment, ";
			sql += "CONVERT(VARCHAR, RetestCommentDate, 101) AS RetestCommentDate, ";
			sql += "RetestComment, RetestBy, ApproveBy, ";
			sql += "CONVERT(VARCHAR, ApproveDate, 101) AS ApproveDate, ";
			sql += "CONVERT(VARCHAR, DateReceive, 101) AS DateReceive, ";
			sql += "DistributeTo, Status, ";
			sql += "MainFrameResolution, CONVERT(VARCHAR, MainFrameDate, 101) AS MainFrameDate, ";
			sql += "PIDResolution, CONVERT(VARCHAR, PIDDate, 101) AS PIDDate, ";
			sql += "BackendResolution, CONVERT(VARCHAR, BackendDate, 101) AS BackendDate, ";
			sql += "FrontendResolution, CONVERT(VARCHAR, FrontendDate, 101) AS FrontendDate, ";
			sql += "Conclusion, CONVERT(VARCHAR, ConclusionDate, 101) AS ConclusionDate ";
			sql += "FROM TCer ";
			sql += "WHERE CerId = " + CerId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet GetDistributeTo() 
		{
			string sql = "SELECT '--- None ---' AS Email ";
			sql +=       "UNION ";
			sql +=       "(SELECT tu.Email ";
			sql +=       "FROM TNdbUser tu ";
			sql +=       "INNER JOIN TNdbUser_UserGroup tuug ON tu.UserId = tuug.UserId ";
			sql +=       "INNER JOIN d2i..TUserGroup tug ON tug.UserGroupId = tuug.UserGroupId ";
			sql +=       "WHERE tu.Active = 1 AND ";
			sql +=       "UPPER(tug.Description) = 'ACUSYS CONTRACTOR' AND ";
			sql +=       "tu.Email IS NOT NULL)";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet GetStati()
		{	string sql = @"Select * from tCerStatus" ;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

//		public string GetEmailAddress(string auser) // used to be called from CerAdd.aspx.cs
//		{
//			string sql = @"Select email from TNdbUser where name = '"+auser+"' " ;
//			return (string)SqlAccess.ExecuteScalar(con,CommandType.Text,sql).ToString();
//		}

		public string GetNextCerId()
		{
//			string sql  = "SELECT isnull(X.NextCerId, 1) ";
//			sql        += "FROM (SELECT MAX(ISNULL(CerId,0)) + 1 AS NextCerId FROM TCer) X";
			string sql = "SELECT MAX(CerId) FROM TCer";
			SqlDataReader dr = SqlAccess.ExecuteReader(con, CommandType.Text, sql);
			dr.Read();
			if (dr.IsDBNull(0))
			{
				return "1";
			}
			else
			{
				int NextCerId = dr.GetInt32(0) + 1;
				return NextCerId.ToString();
			}
		}

//		public int CerAdd(  string IdCer,
//							string UserId,
//							string SRPControlNumber,
//							string ServiceRequested,
//							string PreviousServiceRequestNumber,
//							string DateRequired,
//							string OtherSystemAffected,
//							string PriorityOfRequest,
//							string ReferredBy,
//							string Division,
//							string EmailAddress,
//							string Phone,
//							string ProgramReportNumber,
//							string Frequency,
//							string c_yr,
//							string FNSforms,
//							string DataElements,
//							string NDBtables,
//							string SourceDocument,
//							string BriefSummary,
//							string Details,
//							string Status,
//							string AttachmentName,
//							int	   AttachmentLength,
//							string AttachmentContentType,
//							byte[] AttachmentImage,
//							string RetestCommentDate,
//							string RetestComment,
//							string RetestedBy,
//							string ApprovedBy,
//							string ApprovedDate,
//							string DistributeTo,
//							string DateReceived,
//							string MainFrameDate,
//							string MainFrameResolution,
//							string PIDDate,
//							string PIDResolution,
//							string BackendDate,
//							string BackendResolution,
//							string FrontendDate,
//							string FrontendResolution,
//							string ConclusionDate,
//							string Conclusion
//			)
//		{	int CerId = INVALID_CER_ID;
//
//			DBConvert_DateTextbox(ref DateRequired);
//			DBConvert_DateTextbox(ref RetestCommentDate);
//			DBConvert_DateTextbox(ref ApprovedDate);
//			DBConvert_DateTextbox(ref DateReceived);
//			DBConvert_DateTextbox(ref MainFrameDate);
//			DBConvert_DateTextbox(ref PIDDate);
//			DBConvert_DateTextbox(ref BackendDate);
//			DBConvert_DateTextbox(ref FrontendDate);
//			DBConvert_DateTextbox(ref ConclusionDate);
//
//			SqlConnection con = new SqlConnection(System.Configuration.ConfigurationSettings.AppSettings["Ndb8.DataAccess.ConnectionString"]);
//			SqlCommand    cmd = new SqlCommand("PCerAdd", con);
//			cmd.CommandType = CommandType.StoredProcedure;
//			con.Open();
//			//try
//			//{	
//			    SqlParameter  prm;
//				prm = cmd.Parameters.Add("@Return_Value", SqlDbType.Int);
//				prm.Direction = ParameterDirection.ReturnValue;
//				prm = cmd.Parameters.Add("@CerId"     ,SqlDbType.Int);
//				prm.Direction = ParameterDirection.Output;
//				cmd.Parameters.Add(new SqlParameter("@IdCer"						, SqlDbType.VarChar,20)).Value  = IdCer;
//				cmd.Parameters.Add(new SqlParameter("@Originator"					, SqlDbType.VarChar,10)).Value	= UserId; 
//				cmd.Parameters.Add(new SqlParameter("@SRPControlNumber"				, SqlDbType.VarChar,200)).Value	= SRPControlNumber;
//  				cmd.Parameters.Add(new SqlParameter("@ServiceRequest"				, SqlDbType.VarChar,15)).Value	= ServiceRequested;
//   				cmd.Parameters.Add(new SqlParameter("@PreviousServiceRequestNumber"	, SqlDbType.VarChar,12)).Value	= PreviousServiceRequestNumber;
//				cmd.Parameters.Add(new SqlParameter("@DateRequire"					, SqlDbType.VarChar,20)).Value	= DateRequired;
//  				cmd.Parameters.Add(new SqlParameter("@OtherSystemAffect"			, SqlDbType.VarChar,100)).Value	= OtherSystemAffected;
//  				cmd.Parameters.Add(new SqlParameter("@PriorityOfRequest"			, SqlDbType.VarChar,10)).Value	= PriorityOfRequest;
//				cmd.Parameters.Add(new SqlParameter("@ReferBy"						, SqlDbType.VarChar,50)).Value	= ReferredBy;
//				cmd.Parameters.Add(new SqlParameter("@Division"						, SqlDbType.VarChar,20)).Value	= Division;
//				cmd.Parameters.Add(new SqlParameter("@EmailAddress"					, SqlDbType.VarChar,50)).Value	= EmailAddress;
//				cmd.Parameters.Add(new SqlParameter("@Phone"						, SqlDbType.VarChar,20)).Value	= Phone;
//				cmd.Parameters.Add(new SqlParameter("@ProgramReportNumber"			, SqlDbType.VarChar,50)).Value	= ProgramReportNumber;
//				cmd.Parameters.Add(new SqlParameter("@Frequency"					, SqlDbType.VarChar,7)).Value	= Frequency;
//				cmd.Parameters.Add(new SqlParameter("@Year"							, SqlDbType.VarChar,20)).Value	= c_yr;
//				cmd.Parameters.Add(new SqlParameter("@FNSForm"						, SqlDbType.VarChar,70)).Value	= FNSforms;
//				cmd.Parameters.Add(new SqlParameter("@DataElement"					, SqlDbType.VarChar,250)).Value	= DataElements;
//				cmd.Parameters.Add(new SqlParameter("@NdbTable"						, SqlDbType.VarChar,250)).Value	= NDBtables;
//				cmd.Parameters.Add(new SqlParameter("@SourceDocument"				, SqlDbType.VarChar,250)).Value	= SourceDocument;
//				cmd.Parameters.Add(new SqlParameter("@BriefSummary"					, SqlDbType.VarChar,250)).Value	= BriefSummary;
//				cmd.Parameters.Add(new SqlParameter("@Detail"						, SqlDbType.VarChar,1000)).Value	= Details;
//				cmd.Parameters.Add(new SqlParameter("@Attachment"					, SqlDbType.VarChar,100)).Value = AttachmentName;
//				cmd.Parameters.Add(new SqlParameter("@AttachmentLength"				, SqlDbType.Int)).Value			= AttachmentLength;
//				if  (AttachmentLength > 0)
//				{
//					cmd.Parameters.Add(new SqlParameter("@AttachmentContentType", SqlDbType.VarChar,50)).Value	= AttachmentContentType;
//					cmd.Parameters.Add(new SqlParameter("@AttachmentImage", SqlDbType.Image)).Value	= AttachmentImage;
//				}
//				else 
//				{
//					cmd.Parameters.Add(new SqlParameter("@AttachmentContentType", SqlDbType.VarChar,50)).Value	= null;
//					cmd.Parameters.Add(new SqlParameter("@AttachmentImage", SqlDbType.Image)).Value	= null;
//				}
//				cmd.Parameters.Add(new SqlParameter("@Status"						, SqlDbType.VarChar,20)).Value	= Status;
//				cmd.Parameters.Add(new SqlParameter("@RetestCommentDate"			, SqlDbType.VarChar,20 )).Value = RetestCommentDate;
//				cmd.Parameters.Add(new SqlParameter("@RetestComment"				, SqlDbType.VarChar,500)).Value = RetestComment;
//				cmd.Parameters.Add(new SqlParameter("@RetestBy"						, SqlDbType.VarChar,30 )).Value = RetestedBy;
//				cmd.Parameters.Add(new SqlParameter("@ApproveBy"					, SqlDbType.VarChar,30 )).Value = ApprovedBy;
//				cmd.Parameters.Add(new SqlParameter("@ApproveDate"					, SqlDbType.VarChar,20 )).Value = ApprovedDate;
//				cmd.Parameters.Add(new SqlParameter("@DistributeTo"					, SqlDbType.VarChar,50 )).Value = DistributeTo;
//				cmd.Parameters.Add(new SqlParameter("@DateReceive"					, SqlDbType.VarChar,20 )).Value = DateReceived;
//				cmd.Parameters.Add(new SqlParameter("@MainFrameDate"				, SqlDbType.VarChar,20 )).Value = MainFrameDate;
//				cmd.Parameters.Add(new SqlParameter("@MainFrameResolution"			, SqlDbType.VarChar,500)).Value = MainFrameResolution;
//				cmd.Parameters.Add(new SqlParameter("@PIDDate"						, SqlDbType.VarChar,20)).Value = PIDDate;
//				cmd.Parameters.Add(new SqlParameter("@PIDResolution"				, SqlDbType.VarChar,500)).Value = PIDResolution;
//				cmd.Parameters.Add(new SqlParameter("@BackendDate"					, SqlDbType.VarChar,20 )).Value = BackendDate;
//				cmd.Parameters.Add(new SqlParameter("@BackendResolution"			, SqlDbType.VarChar,500)).Value = BackendResolution;
//				cmd.Parameters.Add(new SqlParameter("@FrontendDate"					, SqlDbType.VarChar,20 )).Value = FrontendDate;
//				cmd.Parameters.Add(new SqlParameter("@FrontendResolution"			, SqlDbType.VarChar,500)).Value = FrontendResolution;
//				cmd.Parameters.Add(new SqlParameter("@ConclusionDate"				, SqlDbType.VarChar,20 )).Value = ConclusionDate;
//				cmd.Parameters.Add(new SqlParameter("@Conclusion"					, SqlDbType.VarChar,500)).Value = Conclusion;
//				cmd.ExecuteNonQuery();
//				CerId = (int)cmd.Parameters["@CerId"].Value;
//				Int32  return_value = (Int32) cmd.Parameters["@return_Value"].Value;
//				con.Close();
//			//}
//			//catch (SqlException SQLexc)
//			//{
//			//	string ok_txt = SQLexc.ToString();
//			//}
//			return (CerId);
//		}

		public static string DocType(string strDocExt)
		{
			string strDocType;
			switch(strDocExt.ToLower())
			{
				case ".bmp": strDocType = "image/bmp";                      break;
				case ".doc": strDocType = "application/msword";             break;
				case ".docx": strDocType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";  break;
				case ".gif": strDocType = "image/gif";                      break;
				case ".htm": strDocType = "text/webviewhtml";               break;
				case ".html":strDocType = "text/webviewhtml";               break;
				case ".jpeg":strDocType = "image/jpeg";						break;
				case ".jpg": strDocType = "image/jpeg";                     break;
				case ".mdb": strDocType = "application/msaccess";			break;
				case ".mpp": strDocType = "application/vnd.ms-project";	    break;
				case ".mht": strDocType = "message/rfc822";                 break;
				case ".pdf": strDocType = "application/pdf";                break;
				case ".png": strDocType = "image/x-png";					break;
				case ".ppt": strDocType = "application/vnd.ms-powerpoint";  break;
				case ".ps":  strDocType = "application/postscript";			break;
				case ".rtf": strDocType = "application/msword";				break;
				case ".swf": strDocType = "application/x-shockwave-flash";  break;
				case ".tif": strDocType = "image/tiff";                     break;
				case ".txt": strDocType = "application/msword";				break;
				case ".vdx": strDocType = "application/vnd.ms-visio.vwc";   break;
				case ".vsd": strDocType = "application/vnd.visio";          break;
				case ".xml": strDocType = "application/xml";				break;
				case ".xls": strDocType = "application/vnd.ms-excel";	    break;
				case ".xlsx": strDocType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";	    break;
				case ".zip": strDocType = "application/zip";                break;
				default:	 strDocType = "";								break;
				//default:     strDocType = "application/msword";				break;
			}
			return(strDocType);
		}
		public static string CER_Delete(string CerId)
		{
			string con = "Provider=SQLOLEDB;" + System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"];
			string cmd;
			int cmdresults;
			cmd = "DELETE FROM " + SqlAccess.SqlDB_UserData + "..TCerAttachment WHERE CerID = " + CerId + ";";
			cmd += "DELETE FROM " + SqlAccess.SqlDB_UserData + "..TCer WHERE CerID = " + CerId;
			//cmd = "DELETE FROM TCer WHERE CerId = " + CerId;
			OleDbConnection myConnection = new OleDbConnection(con);
			OleDbCommand myCommand = new OleDbCommand(cmd, myConnection);
			myConnection.Open();
			cmdresults = myCommand.ExecuteNonQuery();
			myConnection.Close();

//			string strAttachmentDir = ConfigurationSettings.AppSettings["Ndb8.CER.AttachmentDirectory"];
//			string[] dirs = Directory.GetFiles(strAttachmentDir, "CER"+CerId.ToString()+"_*");
//			foreach (string dir in dirs) 
//			{
//				//try 
//				//{
//					File.Delete(dir);
//				//}
//				//catch(IOException)
//				//{
//				//	//Do nothing
//				//}
//			}
			return("Record No:"+CerId+" has been deleted");
		}

		private static void DBConvert_DateTextbox(ref string DateTextboxValue)
		{
			if (DateTextboxValue != null)
				if (DateTextboxValue.Trim().Length == 0)
					DateTextboxValue = null;
		}
	}
}
