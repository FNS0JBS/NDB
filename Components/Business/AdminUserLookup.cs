/*
 * Lookup.Cer
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Components/Business/AdminUserLookup.cs 1     6/03/13 2:02p Jshi $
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
	public class AdminUserLookup : DAO 
	{

		public AdminUserLookup() {}

		public SqlDataReader GetAdminDefaultPage()
		{
			/*
			 * Use the following sql if default page starts at main menu level
			 */
			string sql = "SELECT A.MenuId, A.Url FROM TXFrontMenu A INNER JOIN TXFrontTab B ON ";
			sql += "A.TabId = B.TabId AND ";
			sql += "B.DisplayText LIKE 'Admin%' ";
			sql += "ORDER BY A.TabId, A.MenuParent, A.MenuId";
			/*
			 * Use the following sql if default page starts at sub-menu level
			 */
			//			string sql = "SELECT A.MenuId, A.Url FROM TXFrontMenu A INNER JOIN TXFrontTab B ON ";
			//			sql += "A.TabId = B.TabId AND ";
			//			sql += "B.DisplayText LIKE 'Admin%' AND ";
			//			sql += "A.MenuParent IS NOT NULL ";
			//			sql += "ORDER BY A.TabId, A.MenuParent, A.MenuId";
			return SqlAccess.ExecuteReader(con, CommandType.Text, sql);
		}

		public DataSet GetAdminUsers()
		{
			string sql  = "SELECT DISTINCT UUG.UserId ";
			sql += "FROM TNdbUser_UserGroup UUG INNER JOIN TUserGroup_Menu UGM ";
			sql += "ON UUG.UserGroupId = UGM.UserGroupId ";
			sql += "INNER JOIN TXFrontMenu FM ON UGM.MenuId = FM.MenuId ";
			sql += "INNER JOIN TXFrontTab FT ON FM.TabId = FT.TabId ";
			sql += "WHERE FT.DisplayText = 'Admin.' ";
			sql += "ORDER BY UUG.UserId";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public SqlDataReader GetPasswordHistorySummary(string UserId)
		{
			string sql  = "SELECT COUNT(*), MIN(PasswordStartDate) ";
			sql += "FROM TNdbPasswordHistory ";
			sql += "WHERE UserId = " + DBConvert_Text(UserId);
			return SqlAccess.ExecuteReader(con, CommandType.Text, sql);
		}

		public SqlDataReader GetPasswordHistorySummaryM(string UserId)
		{
			string sql  = "SELECT COUNT(*), MIN(UpdateDateTime), Right(convert(varchar(50), MIN(UpdateDateTime), 113), 3) ";
			sql += " FROM TNdbPasswordHistory ";
			sql += "WHERE UserId = " + DBConvert_Text(UserId);
			return SqlAccess.ExecuteReader(con, CommandType.Text, sql);
		}

		public string GetPreloadCutoffDate()
		{
//			string sql = "SELECT DATEADD(day, -1, LastUpdate) " +
			// backend already takes care of saving correct update day info, so no need to -1
            string sql = "SELECT LastUpdate " +
						 "FROM TNdbDatabase " +
				         "WHERE NdbDatabaseId = 'PRELOAD'";
			using (SqlDataReader dr = SqlAccess.ExecuteReader(con, CommandType.Text, sql))
			{
				if (dr.HasRows)
				dr.Read();
				if (dr.IsDBNull(0))
					return "";
				else
					return Convert.ToDateTime(dr[0]).ToString("MM/dd/yyyy");
			}
		}

		public string GetScreenMessage(string ScreenName, int MessageId)
		{
			string sql  = "SELECT LineText ";
				   sql += "FROM TMessage ";
			       sql += "WHERE ScreenName = '" + ScreenName + "' ";
			       sql += "AND MessageId = " + MessageId;
			using (SqlDataReader dr = SqlAccess.ExecuteReader(con, CommandType.Text, sql))
			{
				if (dr.HasRows)
				{
					int lineIndex = 1;
					string lineText = "";
					while (dr.Read())
					{
						lineText += dr[0].ToString();
						switch (lineIndex)
						{
							case 1:
							case 2:		lineText += "<BR><BR>";
										break;
							default:	lineText += "<BR>";
										break;
						}
						lineIndex++;
					}

					if (lineIndex <= 3)
						lineText = lineText.Substring(0, lineText.Length-8);
					else
						lineText = lineText.Substring(0, lineText.Length-4);

					return lineText;
				}
				else
					return GetScreenMessageForNormalDataLoad();
			}
		}

		public string GetScreenMessageForNormalDataLoad()
		{
			string msg = "";
			string [] lineText = new string [6];
			lineText[0] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.Paragraph1"];
            lineText[1] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.Paragraph2"];
            lineText[2] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.Success.Line1"];
            lineText[3] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.Success.Line2"];
            lineText[4] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.Success.Line3"];
            lineText[5] = ConfigurationManager.AppSettings["Ndb8.StatusMessage.Success.Line4"];
			int i;
			for (i=0; i<6; i++)
			{
				if (lineText[i].Length > 0)
				{
					msg += lineText[i];
					switch (i)
					{
						case 0:		msg = msg.Replace("MM/dd/yyyy", DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString("MM/dd/yyyy"));
									msg += "<BR><BR>";
									break;
						case 1:		msg += "<BR><BR>";
									break;
						case 2:		msg = msg.Replace("MM/dd/yyyy", GetPreloadCutoffDate());
									msg += "<BR>";
									break;
						default:	msg += "<BR>";
									break;
					}
				}
				else
					break;
			}
			
			if (msg.Length > 0)
			{
				if (i <= 1)
					msg = msg.Substring(0, msg.Length-8);
				else
					msg = msg.Substring(0, msg.Length-4);
			}

			return msg;
		}

		public SqlDataReader GetTabByUserGroup(string UserGroupId)
		{
			string sql = "SELECT DISTINCT a.UserGroupId, c.DisplayText ";
			      sql += "FROM TUserGroup_menu a, txfrontmenu b, txfronttab c ";
				  sql += "WHERE a.menuid = b.menuid AND b.tabid = c.tabid AND ";
			      sql += "a.UserGroupId = " + DBConvert_Text(UserGroupId);
			return SqlAccess.ExecuteReader(con, CommandType.Text, sql);
		}

		public SqlDataReader GetUserLocationGroup(bool IncludeNullEntry) 
		{
			string sql = "";
			if (IncludeNullEntry)
			{
				sql = "(SELECT -666 AS UserLocationGroupId, '--- All ---') UNION ";
			}
			sql += "(SELECT UserLocationGroupId, Shortname+' - '+Name FROM TUserLocationGroup) ORDER BY UserLocationGroupId";
  			return SqlAccess.ExecuteReader(con, CommandType.Text, sql);
		}
		public DataSet GetUserBySearch(string sql)
		{
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public SqlDataReader GetUserByUserId(string UserId)
		{
			string sql = @"SELECT UserId, Name, Password, Email, UserLocationGroupId, PasswordStartDate FROM TNdbUser WHERE UserId = " + DBConvert_Text(UserId);
			return SqlAccess.ExecuteReader(con, CommandType.Text, sql);
		}

		public DataSet GetUserGroup() 
		{
			//string sql = @"SELECT CAST(UserGroupID AS varchar)+' - '+Description AS UserGroupIdDesc, UserGroupId FROM TUserGroup ORDER BY UserGroupId";
			string sql = @"SELECT UserGroupId, Description, ShowEstimate FROM TUserGroup ORDER BY UserGroupId";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public SqlDataReader GetUserGroup(string UserGroupId)
		{
			string sql = @"SELECT UserGroupId, Description, ShowEstimate FROM TUserGroup WHERE UserGroupId = " + DBConvert_Text(UserGroupId);
			return SqlAccess.ExecuteReader(con, CommandType.Text, sql);
		}

		public SqlDataReader GetUserGroupByUserId(string UserId)
		{
			string sql = @"SELECT UserGroupId FROM TNdbUser_UserGroup WHERE UserId = " + DBConvert_Text(UserId);
			return SqlAccess.ExecuteReader(con, CommandType.Text, sql);
		}

		public DataSet GetUserGroup(bool IncludeNullEntry)
		{
			string sql = ""; 
			if (IncludeNullEntry)
			{
				sql = "(SELECT '' AS UserGroupId, '--- All ---' AS Description, 0 AS ShowEstimate) UNION ";
			}
			sql += "(SELECT UserGroupId, UserGroupId + ' - ' + Description AS Description, ShowEstimate FROM TUserGroup) ";
			sql += "ORDER BY Description";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet GetUserGroup_HQAdmin(bool IncludeNullEntry)
		{
			string sql = ""; 
			if (IncludeNullEntry)
			{
				sql = "(SELECT '' AS UserGroupId, '--- All ---' AS Description, 0 AS ShowEstimate) UNION ";
			}
			sql += "(SELECT UserGroupId, UserGroupId + ' - ' + Description AS Description, ShowEstimate ";
			sql += "FROM TUserGroup ";
			sql += "WHERE UserGroupId <> '" + Ndb8.Common.UserGroupId.UserGroupId_AcuSysContractor + "') ";
			sql += "ORDER BY Description";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

//		public DataSet GetUserGroup_RegionAdmin(bool IncludeNullEntry)
//		{
//			string sql = ""; 
//			if (IncludeNullEntry)
//			{
//				sql = "(SELECT '' AS UserGroupId, '--- All ---' AS Description, 0 AS ShowEstimate) UNION ";
//			}
//			sql += "(SELECT UserGroupId, UserGroupId + ' - ' + Description AS Description, ShowEstimate ";
//			sql += "FROM TUserGroup ";
//			//sql += "WHERE UserGroupId IN ('10', '30', '35')) ORDER BY Description";
//			sql += "WHERE UserGroupId IN ('" + Ndb8.Common.UserGroupId.UserGroupId_Production + "', ";
//			sql +=                       "'" + Ndb8.Common.UserGroupId.UserGroupId_SecurityAdmin + "')) ";
//			sql += "ORDER BY Description";
//			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
//		}

		public DataSet GetUsersByLocationGroup(string UserLocationGroupId)
		{
			string sql = @"SELECT * FROM TNdbUser WHERE UserLocationGroupId = " + UserLocationGroupId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public SqlDataReader GetUserLocationGroup(string UserLocationGroupId)
		{
			string sql = @"SELECT Name, Shortname FROM TUserLocationGroup WHERE UserLocationGroupId = " + UserLocationGroupId;
			return SqlAccess.ExecuteReader(con, CommandType.Text, sql);
		}

		public bool IsPasswordDuplicate(string UserId, string EncryptedPassword)
		{
			string sql  = "SELECT PasswordStartDate FROM TNdbPasswordHistory ";           
			       sql += "WHERE UserId = " + DBConvert_Text(UserId) + " AND ";
			       sql += "Password = " + DBConvert_Text(EncryptedPassword);
			SqlDataReader dr = SqlAccess.ExecuteReader(con, CommandType.Text, sql);
			return (dr.HasRows);
		}

		public bool IsPasswordMinimumAge(string UserId)
		{
			int intPasswordAge = 0;
			bool blnAdminPasswordReset = false;

			string sql  = "SELECT DATEDIFF(day, PasswordStartDate, GETDATE()) AS DaysSinceLastPasswordUpdate, ";
			       sql += "AdminPasswordReset ";
			       sql += "FROM TNdbUser ";
			       sql += "WHERE UserId = " + DBConvert_Text(UserId);
			using (SqlDataReader dr = SqlAccess.ExecuteReader(con, CommandType.Text, sql))
			{
				if (dr.HasRows)
					if (dr.Read())
					{
						intPasswordAge = dr.GetInt32(0);
						if (!dr.IsDBNull(1)) blnAdminPasswordReset = dr.GetBoolean(1);
					}
			}

			/*
			 * If the existing password is one that is reset by an administrator, then
			 * allow user to change password regardless of the 7-day minimum password age
			 * rule.
			 */
			//to apply CER 1425, the minimum days from 7 to 1.
			if (blnAdminPasswordReset)
				return true;
			else
			{
//				return (intPasswordAge >= 7);
				return (intPasswordAge >= 1);	//CER 1425
			}
		}

		public bool IsUserAdmin(string UserId)
		{
			string sql = "SELECT COUNT(*) FROM ";
			sql += "TNdbUser_UserGroup UUG INNER JOIN TUserGroup_Menu UGM ON UUG.UserGroupId = UGM.UserGroupId ";
			sql += "INNER JOIN TXFrontMenu FM ON UGM.MenuId = FM.MenuId ";
			sql += "INNER JOIN TXFrontTab FT ON FM.TabId = FT.TabId ";
			sql += "WHERE FT.DisplayText = 'Admin.' ";
			sql += "AND UUG.UserId = " + DBConvert_Text(UserId);
			/*
			 * This procedure is called from within a DataGrid's ItemDataBound() event.
			 * Must close and dispose of database connection explicitly to avoid creating
			 * a sleeping db connection that lingers and ultimately causes connection
			 * pool to max out with other sleeping connections.
			 */
			SqlConnection cn = new SqlConnection(con);
			cn.Open();
			SqlCommand cmd = new SqlCommand(sql, cn);
			cmd.CommandType = CommandType.Text;
			SqlDataReader dr = cmd.ExecuteReader();
			dr.Read();
			int count = dr.GetInt32(0);
			dr.Close();
			cn.Close();
			cn.Dispose();
			if (count > 0) return true;
			else return false;
		}

		public bool IsUserGroupAdminBudgetInterface(string UserGroupId)
		{
			string sql = "SELECT COUNT(*) FROM TXFrontMenu FM INNER JOIN TUserGroup_Menu UGM ";
			sql += "ON FM.MenuId = UGM.MenuId ";
			sql += "WHERE FM.DisplayText = 'Budget Interface' ";
			sql += "AND UGM.UserGroupId = " + DBConvert_Text(UserGroupId);
			/*
			 * This procedure is called from within a DataGrid's ItemDataBound() event.
			 * Must close and dispose of database connection explicitly to avoid creating
			 * a sleeping db connection that lingers and ultimately causes connection
			 * pool to max out with other sleeping connections.
			 */
			SqlConnection cn = new SqlConnection(con);
			cn.Open();
			SqlCommand cmd = new SqlCommand(sql, cn);
			cmd.CommandType = CommandType.Text;
			SqlDataReader dr = cmd.ExecuteReader();
			dr.Read();
			int count = dr.GetInt32(0);
			dr.Close();
			cn.Close();
			cn.Dispose();
			if (count > 0) return true;
			else return false;
		}

		public bool IsUserGroupAdminUpdateDB(string UserGroupId)
		{
			string sql = "SELECT COUNT(*) FROM TXFrontMenu FM INNER JOIN TUserGroup_Menu UGM ";
			sql += "ON FM.MenuId = UGM.MenuId ";
			sql += "WHERE FM.DisplayText = 'Update DB' ";
			sql += "AND UGM.UserGroupId = " + DBConvert_Text(UserGroupId);
			/*
			 * This procedure is called from within a DataGrid's ItemDataBound() event.
			 * Must close and dispose of database connection explicitly to avoid creating
			 * a sleeping db connection that lingers and ultimately causes connection
			 * pool to max out with other sleeping connections.
			 */
			SqlConnection cn = new SqlConnection(con);
			cn.Open();
			SqlCommand cmd = new SqlCommand(sql, cn);
			cmd.CommandType = CommandType.Text;
			SqlDataReader dr = cmd.ExecuteReader();
			dr.Read();
			int count = dr.GetInt32(0);
			dr.Close();
			cn.Close();
			cn.Dispose();
			if (count > 0) return true;
			else return false;
		}

		public bool IsUserGroupInUse(string UserGroupId)
		{
			string sql = @"SELECT COUNT(*) FROM TNdbUser_UserGroup WHERE UserGroupId = " + DBConvert_Text(UserGroupId);
			/*
			 * This procedure is called from within a DataGrid's ItemDataBound() event.
			 * Must close and dispose of database connection explicitly to avoid creating
			 * a sleeping db connection that lingers and ultimately causes connection
			 * pool to max out with other sleeping connections.
			 */
			SqlConnection cn = new SqlConnection(con);
			cn.Open();
			SqlCommand cmd = new SqlCommand(sql, cn);
			cmd.CommandType = CommandType.Text;
			SqlDataReader dr = cmd.ExecuteReader();
			dr.Read();
			int count = dr.GetInt32(0);
			dr.Close();
			cn.Close();
			cn.Dispose();
			if (count > 0) return true;
			else return false;
		}

		private static string DBConvert_Text(string Text)
		{
			if (Text.Trim().Length > 0)
				return "'" + Text.Trim().Replace("'", "''") + "'";
			else
				return "NULL";
		}
	}
}
