/*
 * Lookup.Cer
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Admin/Lookup.AdminUser.cs 1     6/03/13 2:01p Jshi $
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

//namespace Admin.Lookup {
namespace Ndb8.Web.Admin {
	/// <summary>
	/// Summary description for Lookup.
	/// </summary>
	public class LookupAdminUser : DAO {

		public LookupAdminUser() {}

		public SqlDataReader GetUserLocationGroup(bool IncludeNullEntry) 
		{
			string sql = "";
			if (IncludeNullEntry)
			{
				sql = "(SELECT -666 AS UserLocationGroupId, '') UNION ";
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
			string sql = @"SELECT UserId, Name, Password, Email, UserLocationGroupId FROM TNdbUser WHERE UserId = '" + UserId + "'";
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
			string sql = @"SELECT UserGroupId, Description, ShowEstimate FROM TUserGroup WHERE UserGroupId = '" + UserGroupId + "'";
			return SqlAccess.ExecuteReader(con, CommandType.Text, sql);
		}

		public SqlDataReader GetUserGroupByUserId(string UserId)
		{
			string sql = @"SELECT UserGroupId FROM TUser_UserGroup WHERE UserId = '" + UserId + "'";
			return SqlAccess.ExecuteReader(con, CommandType.Text, sql);
		}

		public DataSet GetUserGroup(bool IncludeNullEntry)
		{
			string sql = ""; 
			if (IncludeNullEntry)
			{
				sql = "(SELECT '' AS UserGroupId, '' AS Description, 0 AS ShowEstimate) UNION ";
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
				sql = "(SELECT '' AS UserGroupId, '' AS Description, 0 AS ShowEstimate) UNION ";
			}
			sql += "(SELECT UserGroupId, UserGroupId + ' - ' + Description AS Description, ShowEstimate ";
			sql += "FROM TUserGroup ";
			sql += "WHERE UserGroupId <> '90') ORDER BY Description";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet GetUserGroup_RegionAdmin(bool IncludeNullEntry)
		{
			string sql = ""; 
			if (IncludeNullEntry)
			{
				sql = "(SELECT '' AS UserGroupId, '' AS Description, 0 AS ShowEstimate) UNION ";
			}
			sql += "(SELECT UserGroupId, UserGroupId + ' - ' + Description AS Description, ShowEstimate ";
			sql += "FROM TUserGroup ";
			sql += "WHERE UserGroupId IN ('10', '30', '35')) ORDER BY Description";
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet GetUsersByLocationGroup(string UserLocationGroupId)
		{
			string sql = @"SELECT * FROM TNdbUser WHERE UserLocationGroupId = " + UserLocationGroupId;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public bool IsUserGroupInUse(string UserGroupId)
		{
			string sql = @"SELECT Count(*) FROM TUser_UserGroup WHERE UserGroupId = '" + UserGroupId + "'";
			SqlDataReader dr = SqlAccess.ExecuteReader(con, CommandType.Text, sql);
			dr.Read();
			return (dr.GetInt32(0) > 0) ? true : false;
		}

	}
}
