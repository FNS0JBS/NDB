/*
 * User
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Components/Business/User.cs 1     6/03/13 2:02p Jshi $
 */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Security.Cryptography;
using System.Collections;
using System.Collections.Specialized;
using System.Xml.Serialization;

using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {
	/// <summary>
	/// Summary description for User.
	/// </summary>
	public class User : DAO {

		internal static string key = "keyPassword12345";
		internal static string iv = "ivPassword123456";

		private string _userId;
		private string _encryptedPassword;
		private string _name;
		private string _email = "";
		private int    _userLocationGroupId;
		private string _agencyId = "";
		private DateTime _passwordStartDate;
		private bool   _active;
		//private bool   _regionSecurityAdmin;
		//private bool   _HQSecurityAdmin;
		private bool   _securityOfficer;
		private bool   _systemAdmin;
		private bool   _contractor;
		private string _firstPage;
		private bool   _showEstimate;
		private bool   _confirmDataDefinition;
		private int	   _passwordAgeInDays;
		private bool   _passwordExpired;
		private bool   _passwordSecurityAdminExempt;
		private int    _failedLoginCount;
		private bool   _adminPasswordReset;
        private string _workPhone;

		[XmlIgnoreAttribute] public Hashtable Preference = new Hashtable();
		[XmlIgnoreAttribute] public StringDictionary Tab = new StringDictionary();
		[XmlIgnoreAttribute] public StringDictionary Menu = new StringDictionary();
		[XmlIgnoreAttribute] public StringDictionary PermitPage = new StringDictionary();

		internal static int SignIn_OK = 0;
		internal static int SignIn_InvalidUserId = 1;
		internal static int SignIn_InvalidPassword = 2;
		internal static int SignIn_3FailedLogins = 3;
//		internal static int SignIn_60DaysInactive = 4;
//		internal static int SignIn_90DaysInactive = 4;	//CER 1425
		internal static int SignIn_60DaysInactive = 4;	//CER 1466
		internal static int SignIn_InactiveUser = 5;
		internal static int SignIn_ChangePasswordAfterReset = 6;
		internal static int SignIn_5FailedLogins = 7;	//CER 1466

		public User() {}

		public User(string userId, string name, string email, string agencyId) {
			this.UserId = userId;
			this.Name = name;
			this.Email = email;
			this.AgencyId = agencyId;
		}

        public User(string userId, string name, string email)
        {
            this.UserId = userId;
            this.Name = name;
            this.Email = email;  
        }

        [XmlAttribute] public string WorkPhone { get { return _workPhone; } set { _workPhone = value; } }

		[XmlAttribute]
		public string UserId {
			get { return _userId; }
			set { _userId = value; }
		}

		[XmlAttribute]
		public string Name {
			get { return _name; }
			set { _name = value; }
		}


		
		[XmlIgnoreAttribute]
		public string Password {
			get { return Decrypt(_encryptedPassword, key, iv); }
			set { _encryptedPassword = Encrypt(value, key, iv); }
		}

		[XmlIgnoreAttribute]
		public string EncryptedPassword {
			get { return _encryptedPassword; }
			set { _encryptedPassword = value; }
		}

		[XmlAttribute]
		public DateTime PasswordStartDate {
			get { return _passwordStartDate; }
			set { _passwordStartDate = value; }
		}

		[XmlAttribute]
		public int PasswordAgeInDays {
			get { return _passwordAgeInDays; }
			set { _passwordAgeInDays = value; }
		}

		[XmlAttribute]
		public bool PasswordSecurityAdminExempt {
			get { return _passwordSecurityAdminExempt; }
		}

		[XmlAttribute]
		public string Email {
			get { return _email; }
			set { _email = value; }
		}

		[XmlAttribute]
		public int UserLocationGroupId 	{
			get { return _userLocationGroupId; }
			set { _userLocationGroupId = value; }
		}

		[XmlAttribute]
		public string AgencyId {
			get { return _agencyId; }
			set { _agencyId = value; }
		}

		[XmlAttribute]
		public bool Active {
			get { return _active; }
		}

//		[XmlIgnoreAttribute]
//		public bool RegionSecurityAdmin {
//			get { return _regionSecurityAdmin; }
//		}
//
//		[XmlIgnoreAttribute]
//		public bool HQSecurityAdmin 
//		{
//			get { return _HQSecurityAdmin; }
//		}
		[XmlIgnoreAttribute]
		public bool SecurityOfficer
		{
			get { return _securityOfficer; }
		}

		[XmlIgnoreAttribute]
		public bool SystemAdmin
		{
			get { return _systemAdmin; }
			set { _systemAdmin = value; }
		}


		[XmlIgnoreAttribute]
		public bool Contractor 
		{
			get { return _contractor; }
			set { _contractor = value; }
		}

		[XmlIgnoreAttribute]
		public string FirstPage {
			get { return _firstPage; }
			set { _firstPage = value; }
		}

		[XmlIgnoreAttribute]
		public bool ShowEstimate {
			get { return _showEstimate; }
			set { _showEstimate = value; }
		}

		[XmlIgnoreAttribute]
		public bool ConfirmDataDefinition
		{
			get { return _confirmDataDefinition; }
		}

		[XmlIgnoreAttribute]
		public bool PasswordExpired 
		{
			get { return _passwordExpired; }
			set {_passwordExpired = value; }
		}

		[XmlIgnoreAttribute]
		public bool AdminPasswordReset 
		{
			get { return _adminPasswordReset; }
			set {_adminPasswordReset = value; }
		}



		//CER 1680
		[XmlIgnoreAttribute]
		public int FailedLoginCount 
		{
			get { return _failedLoginCount; }
			set {_failedLoginCount = value; }
		}

		//public int SignIn(string userId, string password) 
		public int SignIn(string userId) 
		{
			int minutesSinceLastLogin = 0;
			int daysSinceLastLogin = 0;
//			int failedLoginCount = 0;
			//bool adminPasswordReset = false;
			bool changePasswordAfterReset = false;
//			bool signIn = false;

			string sqlUser = @"
				SELECT UserId, Name, Password, Email, AgencyId, UserLocationGroupId, 
                       PasswordStartDate, Active,
                       DATEDIFF(minute, ISNULL(LoginDateTime, d2i.dbo.FGetEasternTime()), d2i.dbo.FGetEasternTime()) AS MinutesSinceLastLogin,
                       DATEDIFF(day, ISNULL(LoginDateTime, d2i.dbo.FGetEasternTime()), d2i.dbo.FGetEasternTime()) AS DaysSinceLastLogin,
                       DATEDIFF(day, PasswordStartDate, d2i.dbo.FGetEasternTime()) AS DaysSinceLastPasswordUpdate,
                       ISNULL(FailedLoginCount, 0),
                       ISNULL(AdminPasswordReset, 0)
				FROM TNdbUser WHERE UserId = @userId
			";
			SqlParameter[] parmUser = new SqlParameter[] {new SqlParameter("@userId", SqlDbType.VarChar, 10)};
			parmUser[0].Value = userId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlUser, parmUser)) 
			{
				if (reader.HasRows)
				{
					if (reader.Read()) 
					{
						_userId = reader.GetString(0);
						if (!reader.IsDBNull(1)) _name = reader.GetString(1);
						if (!reader.IsDBNull(2)) _encryptedPassword = reader.GetString(2);
						if (!reader.IsDBNull(3)) _email = reader.GetString(3);
						if (!reader.IsDBNull(4)) _agencyId = reader.GetString(4);
						if (!reader.IsDBNull(5)) _userLocationGroupId = reader.GetInt16(5);
						if (!reader.IsDBNull(6)) _passwordStartDate = reader.GetDateTime(6);
						if (!reader.IsDBNull(7)) _active = reader.GetBoolean(7);
						if (!reader.IsDBNull(8)) minutesSinceLastLogin = reader.GetInt32(8);
						if (!reader.IsDBNull(9)) daysSinceLastLogin = reader.GetInt32(9);
						if (!reader.IsDBNull(10)) _passwordAgeInDays = reader.GetInt32(10);
						if (!reader.IsDBNull(11)) _failedLoginCount = reader.GetInt16(11);
						if (!reader.IsDBNull(12)) _adminPasswordReset = reader.GetBoolean(12);
					}
				}
				else 
				{
					return SignIn_InvalidUserId;
				}
			}

			_passwordSecurityAdminExempt = IsPasswordSecurityAdminExempt(userId);

			if (!_active)
				return SignIn_InactiveUser;
//			else if ((90 <= daysSinceLastLogin) && (!_passwordSecurityAdminExempt))	//CER 1425 from 60 to 90
			else if ((60 < daysSinceLastLogin) && (!_passwordSecurityAdminExempt))	//CER 1466
			{
				/*
				 * If login user is one of the four system administrators, do not enforce
				 * the "60-day inactivity lock-out" policy. 
				 */
				//CER 1425 from 60 days to 90 days
//				CER 1466 from 90 days to 60 days
//				return SignIn_60DaysInactive;
//				return SignIn_90DaysInactive;	//CER 1425
				return SignIn_60DaysInactive;	//CER 1466
			}
			/*else if (3 <= failedLoginCount)
			{
				if ((minutesSinceLastLogin < 60) && (!adminPasswordReset))
				{
					/*
					 * It has been less than 60 minutes since the 3 failed logins,
					 * and no administrator has reset the password.
					 
					return SignIn_3FailedLogins;
				}
				/*else
				{
					if (Encrypt(password, key, iv) == _encryptedPassword)
					{
						if (adminPasswordReset)
						{
							
							 * 1) 3 failed login
							 * 2) Administrator has reset the password
							 * 3) The correct password is entered
							 * ==> THIS LOGIN IS VALID, but need to force the user to
							 *	enter a new password. 
							 
							string sql  = "UPDATE TNdbUser ";
							sql += "SET FailedLoginCount = 0, ";
							sql +=     "LoginDateTime = d2i.dbo.FGetEasternTime(), ";
							sql +=     "UpdateDateTime = d2i.dbo.FGetEasternTime() ";
							sql += "WHERE UserId = '" + userId + "'";
							SqlAccess.ExecuteNonQuery(NdbConfiguration.ConnectionString, CommandType.Text, sql);

							changePasswordAfterReset = true;
						}
						else
						{
							
							 * 1) 3 failed login
							 * 2) 60 minutes have elapsed
							 * 3) The correct password is entered
							 * ==> THIS LOGIN IS VALID
							 
							string sql  = "UPDATE TNdbUser ";
							sql += "SET FailedLoginCount = 0, ";
							sql +=     "LoginDateTime = d2i.dbo.FGetEasternTime(), ";
							sql +=     "UpdateDateTime = d2i.dbo.FGetEasternTime() ";
							sql += "WHERE UserId = '" + userId + "'";
							SqlAccess.ExecuteNonQuery(NdbConfiguration.ConnectionString, CommandType.Text, sql);
						}
					}
					else
					{
						/*
						 * 1) 3 failed login
						 * 2) Either 60 minutes have elapsed or admin. has reset the password
						 * 3) An incorrect password is entered
						 * ==> THIS LOGIN IS INVALID
						 
						string sql  = "UPDATE TNdbUser ";
						sql += "SET FailedLoginCount = 1, ";
						sql +=     "LoginDateTime = GETDATE(), ";
						sql +=     "UpdateDateTime = GETDATE() ";
						sql += "WHERE UserId = '" + userId + "'";
						SqlAccess.ExecuteNonQuery(NdbConfiguration.ConnectionString, CommandType.Text, sql);

						return SignIn_InvalidPassword;
					}
				}*/
			//}
			/*else
			{
				if (Encrypt(password, key, iv) != _encryptedPassword)
				{
					/*
					 * Login failed due to invalid password
					 * 1) Increment FailedLoginCount by 1
					 * 2) Update LoginDateTime
					 
					failedLoginCount++;
					
					string sql = "";
					if (failedLoginCount < 3)
					{
						sql  = "UPDATE TNdbUser ";
						sql += "SET FailedLoginCount = " + failedLoginCount.ToString() + ", ";
						sql +=     "LoginDateTime = GETDATE(), UpdateDateTime = GETDATE() ";
						sql += "WHERE UserId = '" + userId + "'";
					}
					else
					{
						sql  = "UPDATE TNdbUser ";
						sql += "SET FailedLoginCount = " + failedLoginCount.ToString() + ", ";
						sql +=     "AdminPasswordReset = 0, ";
						sql +=     "LoginDateTime = GETDATE(), UpdateDateTime = GETDATE() ";
						sql += "WHERE UserId = '" + userId + "'";
					}
  
					SqlAccess.ExecuteNonQuery(NdbConfiguration.ConnectionString, CommandType.Text, sql);

					if (failedLoginCount >= 3)
						return SignIn_3FailedLogins;
					else
						return SignIn_InvalidPassword;
				}*/
			else
			{
					/* 2008-02-07 JB
					 * Login is successful.
					 * 1) Reset FailedLoginCount to zero
					 * 2) Update LoginDateTime
					*/
					string sql  = "UPDATE TNdbUser ";
//					sql += "SET FailedLoginCount = 0, ";	//CER 1482 comment out
					sql += "Set LoginDateTime = d2i.dbo.FGetEasternTime(), UpdateDateTime = d2i.dbo.FGetEasternTime() "; //CER 1482 modified
					sql += "WHERE UserId = '" + userId + "'";
					SqlAccess.ExecuteNonQuery(NdbConfiguration.ConnectionString, CommandType.Text, sql);

					/*
					 * If adminPasswordReset is TRUE at this point, then
					 * 1) User had 3 failed logins
					 * 2) Admin. reset password
					 * 3) User failed login again with the newly reset password
					 * 4) User finally logins successfully
					 * Need to return status code to force the user to change password
					 
					changePasswordAfterReset = adminPasswordReset;
				}*/
			}

			/*if ((60 <= _passwordAgeInDays) && (!_passwordSecurityAdminExempt))
			{
				/*
				 * If login user is one of the four system administrators, do not enforce
				 * the "60-day password maximum age" policy. 
				 
				_passwordExpired = true;
			}
			else
				_passwordExpired = false;
			*/

			string sqlUserGroup = "SELECT UserGroupId FROM TNdbUser_UserGroup WHERE UserId = '" + userId + "'";
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlUserGroup)) 
			{
				while (reader.Read()) 
				{
					if (reader.GetString(0) == Ndb8.Common.UserGroupId.UserGroupId_SecurityOfficer)
					{
//							if (_userLocationGroupId == 0) 
//								_HQSecurityAdmin = true;
//							else
//								_regionSecurityAdmin = true;
							_securityOfficer = true;
					}
					else if (reader.GetString(0) == Ndb8.Common.UserGroupId.UserGroupId_AcuSysContractor)
					{
						_contractor  = true; 
						_confirmDataDefinition = true;
					}
					else if (reader.GetString(0) == Ndb8.Common.UserGroupId.UserGroupId_SystemAdmin)
					{
						_systemAdmin = true;
						_confirmDataDefinition = true;
					}
					else if (reader.GetString(0) == Ndb8.Common.UserGroupId.UserGroupId_PRAMBAnalyst)
					{
						_confirmDataDefinition = true;
					}
				}
			}


				string sqlPreference = "SELECT PreferenceId, PreferenceValue FROM TNdbUser_Preference WHERE UserId = @userId";
				SqlParameter[] parmPreference = new SqlParameter[] {new SqlParameter("@userId", SqlDbType.VarChar, 10)};
				parmPreference[0].Value = userId;
				using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlPreference, parmPreference)) {
					while (reader.Read()) {
						Preference.Add(reader["PreferenceId"].ToString(), reader["PreferenceValue"].ToString());
					}
				}

				string sqlShowEstimate = @"
					SELECT SUM(CAST(ShowEstimate AS int))
					FROM TNdbUser U
					INNER JOIN TNdbUser_UserGroup UUG ON U.UserId = UUG.UserId
					INNER JOIN TUserGroup UG ON UUG.UserGroupId = UG.UserGroupId
					WHERE U.UserId = @userId
				";
				SqlParameter[] parmShowEstimate = new SqlParameter[] {new SqlParameter("@userId", SqlDbType.VarChar, 10)};
				parmShowEstimate[0].Value = userId;
				_showEstimate = (int) SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sqlShowEstimate, parmShowEstimate) > 0 ? true : false;

				string sqlMenu = @"
					SELECT DISTINCT M.MenuId, M.TabId, M.Url, M.MenuOrder
					FROM TNdbUser U
					INNER JOIN TNdbUser_UserGroup UUG ON U.UserId = UUG.UserId
					INNER JOIN TUserGroup_Menu UGM ON UUG.UserGroupId = UGM.UserGroupId
					INNER JOIN TXFrontMenu M ON UGM.MenuId = M.MenuId
					WHERE U.UserId = @userId
					ORDER BY M.TabId ASC, M.MenuOrder ASC, M.MenuId ASC
				";
				//For Development, show all tab
				//string sqlMenu = "SELECT M.MenuId, M.TabId, M.Url, M.MenuOrder FROM TXFrontMenu M ORDER BY M.TabId ASC, M.MenuOrder ASC, M.MenuId ASC"; //For Development, show all

				SqlParameter[] parmMenu = new SqlParameter[] {new SqlParameter("@userId", SqlDbType.VarChar, 10)};
				parmMenu[0].Value = userId;
				using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlMenu, parmMenu)) {
					while (reader.Read()) {
						
						Menu.Add(reader["MenuId"].ToString(), reader["Url"].ToString());
						//if (!Tab.ContainsKey(reader["TabId"].ToString())) //For Development, show all menu
						if (!Tab.ContainsKey(reader["TabId"].ToString()) && (reader["Url"].ToString().Length > 0))
							Tab.Add(reader["TabId"].ToString(), reader["Url"].ToString());
					}
				}

//				string sqlPermitPage = @"
//					SELECT DISTINCT M.Url
//					FROM TNdbUser_UserGroup UUG
//					INNER JOIN TUserGroup_Menu UGM ON UUG.UserGroupId = UGM.UserGroupId
//					INNER JOIN TXFrontMenu M ON UGM.MenuId = M.MenuId
//					WHERE UUG.UserId = @userId AND M.Url IS NOT NULL
//					UNION
//					SELECT DISTINCT U.Url
//					FROM TNdbUser_UserGroup UUG
//					INNER JOIN TUserGroup_Menu UGM ON UUG.UserGroupId = UGM.UserGroupId
//					INNER JOIN TXFrontMenu M ON UGM.MenuId = M.MenuId
//					INNER JOIN TXFrontUrl U ON M.MenuId = U.MenuId
//					WHERE UUG.UserId = @userId AND U.Url IS NOT NULL
//				";
//				SqlParameter[] parmPermitPage = new SqlParameter[] {new SqlParameter("@userId", SqlDbType.VarChar, 10)};
//				parmPermitPage[0].Value = userId;
//				using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlPermitPage, parmPermitPage)) {
//					while (reader.Read()) {
//						if (reader["Url"].ToString().Length > 0)
//							PermitPage.Add(reader["Url"].ToString(), reader["Url"].ToString());
//					}
//				}
				SetPermitPage();

				if (changePasswordAfterReset)
					return SignIn_ChangePasswordAfterReset;
				else
					return SignIn_OK;
			}

		
		public int AdmSignIn(string userId, string password) 
		{
			int minutesSinceLastLogin = 0;
			int daysSinceLastLogin = 0;
			int failedLoginCount = 0;
			bool adminPasswordReset = false;
			bool changePasswordAfterReset = false;
//			bool signIn = false;

			string sqlUser = @"
				SELECT UserId, Name, Password, Email, AgencyId, UserLocationGroupId, 
                       PasswordStartDate, Active,
                       DATEDIFF(minute, ISNULL(LoginDateTime, d2i.dbo.FGetEasternTime()), d2i.dbo.FGetEasternTime()) AS MinutesSinceLastLogin,
                       DATEDIFF(day, ISNULL(LoginDateTime, d2i.dbo.FGetEasternTime()), d2i.dbo.FGetEasternTime()) AS DaysSinceLastLogin,
                       DATEDIFF(day, PasswordStartDate, d2i.dbo.FGetEasternTime()) AS DaysSinceLastPasswordUpdate,
                       ISNULL(FailedLoginCount, 0),
                       ISNULL(AdminPasswordReset, 0)
				FROM TNdbUser WHERE UserId = @userId
			";
			SqlParameter[] parmUser = new SqlParameter[] {new SqlParameter("@userId", SqlDbType.VarChar, 10)};
			parmUser[0].Value = userId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlUser, parmUser)) 
			{
				if (reader.HasRows)
				{
					if (reader.Read()) 
					{
						_userId = reader.GetString(0);
						if (!reader.IsDBNull(1)) _name = reader.GetString(1);
						if (!reader.IsDBNull(2)) _encryptedPassword = reader.GetString(2);
						if (!reader.IsDBNull(3)) _email = reader.GetString(3);
						if (!reader.IsDBNull(4)) _agencyId = reader.GetString(4);
						if (!reader.IsDBNull(5)) _userLocationGroupId = reader.GetInt16(5);
						if (!reader.IsDBNull(6)) _passwordStartDate = reader.GetDateTime(6);
						if (!reader.IsDBNull(7)) _active = reader.GetBoolean(7);
						if (!reader.IsDBNull(8)) minutesSinceLastLogin = reader.GetInt32(8);
						if (!reader.IsDBNull(9)) daysSinceLastLogin = reader.GetInt32(9);
						if (!reader.IsDBNull(10)) _passwordAgeInDays = reader.GetInt32(10);
						if (!reader.IsDBNull(11)) failedLoginCount = reader.GetInt16(11);
						if (!reader.IsDBNull(12)) adminPasswordReset = reader.GetBoolean(12);
					}
				}
				else 
				{
					return SignIn_InvalidUserId;
				}
			}

			_passwordSecurityAdminExempt = IsPasswordSecurityAdminExempt(userId);

			if (!_active)
				return SignIn_InactiveUser;
//			else if ((90 <= daysSinceLastLogin) && (!_passwordSecurityAdminExempt))	//CER 1425 from 60 to 90
			else if ((60 <= daysSinceLastLogin) && (!_passwordSecurityAdminExempt))	//CER 1466
			{
				/*
				 * If login user is one of the four system administrators, do not enforce
				 * the "60-day inactivity lock-out" policy. 
				 */
				//CER 1425 from 60 days to 90 days
//				CER 1466 from 90 days to 60 days
//				return SignIn_60DaysInactive;
//				return SignIn_90DaysInactive;	//CER 1425
				return SignIn_60DaysInactive;	//CER 1466
			}
//			else if (3 <= failedLoginCount)
			else if (5 <= failedLoginCount)	//CER 1466
			{
				if ((minutesSinceLastLogin < 60) && (!adminPasswordReset))
				{
					/*
					 * It has been less than 60 minutes since the 3 failed logins,
					 * and no administrator has reset the password.
					 */
//					return SignIn_3FailedLogins;
					return SignIn_5FailedLogins;	//CER 1466
				}
				else
				{
					if (Encrypt(password, key, iv) == _encryptedPassword)
					{
						if (adminPasswordReset)
						{
							
							 /* 1) 3 failed login
							 * 2) Administrator has reset the password
							 * 3) The correct password is entered
							 * ==> THIS LOGIN IS VALID, but need to force the user to
							 *	enter a new password. 
							 */
							//CER 1466 from 3 failed logins to 5 failed logins
							string sql  = "UPDATE TNdbUser ";
							sql += "SET FailedLoginCount = 0, ";
							sql +=     "LoginDateTime = d2i.dbo.FGetEasternTime(), ";
							sql +=     "UpdateDateTime = d2i.dbo.FGetEasternTime() ";
							sql += "WHERE UserId = '" + userId + "'";
							SqlAccess.ExecuteNonQuery(NdbConfiguration.ConnectionString, CommandType.Text, sql);

							changePasswordAfterReset = true;
						}
						else
						{
							
							 /* 1) 3 failed login
							 * 2) 60 minutes have elapsed
							 * 3) The correct password is entered
							 * ==> THIS LOGIN IS VALID
							 */
							//CER 1466 from 3 failed logins to 5 failed logins
							string sql  = "UPDATE TNdbUser ";
							sql += "SET FailedLoginCount = 0, ";
							sql +=     "LoginDateTime = d2i.dbo.FGetEasternTime(), ";
							sql +=     "UpdateDateTime = d2i.dbo.FGetEasternTime() ";
							sql += "WHERE UserId = '" + userId + "'";
							SqlAccess.ExecuteNonQuery(NdbConfiguration.ConnectionString, CommandType.Text, sql);
						}
					}
					else
					{
						/*
						 * 1) 3 failed login
						 * 2) Either 60 minutes have elapsed or admin. has reset the password
						 * 3) An incorrect password is entered
						 * ==> THIS LOGIN IS INVALID
						 */
						//CER 1466 from 3 failed logins to 5 failed logins
						string sql  = "UPDATE TNdbUser ";
						sql += "SET FailedLoginCount = 1, ";
						sql +=     "LoginDateTime = d2i.dbo.FGetEasternTime(), ";
						sql +=     "UpdateDateTime = d2i.dbo.FGetEasternTime() ";
						sql += "WHERE UserId = '" + userId + "'";
						SqlAccess.ExecuteNonQuery(NdbConfiguration.ConnectionString, CommandType.Text, sql);

						return SignIn_InvalidPassword;
					}
				}
			}
			else
			{
				if (Encrypt(password, key, iv) != _encryptedPassword)
				{
					/*
					 * Login failed due to invalid password
					 * 1) Increment FailedLoginCount by 1
					 * 2) Update LoginDateTime
					 */
					failedLoginCount++;
					
					string sql = "";
//					if (failedLoginCount < 3)
					if (failedLoginCount < 5)	//CER 1466
					{
						sql  = "UPDATE TNdbUser ";
						sql += "SET FailedLoginCount = " + failedLoginCount.ToString() + ", ";
						sql +=     "LoginDateTime = d2i.dbo.FGetEasternTime(), UpdateDateTime = d2i.dbo.FGetEasternTime() ";
						sql += "WHERE UserId = '" + userId + "'";
					}
					else
					{
						sql  = "UPDATE TNdbUser ";
						sql += "SET FailedLoginCount = " + failedLoginCount.ToString() + ", ";
						sql +=     "AdminPasswordReset = 0, ";
						sql +=     "LoginDateTime = d2i.dbo.FGetEasternTime(), UpdateDateTime = d2i.dbo.FGetEasternTime() ";
						sql += "WHERE UserId = '" + userId + "'";
					}
  
					SqlAccess.ExecuteNonQuery(NdbConfiguration.ConnectionString, CommandType.Text, sql);

//					if (failedLoginCount >= 3)
					if (failedLoginCount >= 5)			//CER 1466
//						return SignIn_3FailedLogins;
						return SignIn_5FailedLogins;	//CER 1466
					else
						return SignIn_InvalidPassword;
				}
				else
				{
					/*
					 * Login is successful.
					 * 1) Reset FailedLoginCount to zero
					 * 2) Update LoginDateTime
					 */
					string sql  = "UPDATE TNdbUser ";
					sql += "SET FailedLoginCount = 0, ";
					sql +=     "LoginDateTime = d2i.dbo.FGetEasternTime(), UpdateDateTime = d2i.dbo.FGetEasternTime() ";
					sql += "WHERE UserId = '" + userId + "'";
					SqlAccess.ExecuteNonQuery(NdbConfiguration.ConnectionString, CommandType.Text, sql);

					/*
					 * If adminPasswordReset is TRUE at this point, then
					 * 1) User had 3 failed logins
					 * 2) Admin. reset password
					 * 3) User failed login again with the newly reset password
					 * 4) User finally logins successfully
					 * Need to return status code to force the user to change password
					 */
					//CER 1466 from 3 failed logins to 5 failed logins
					changePasswordAfterReset = adminPasswordReset;
				}
			}

//			if ((60 <= _passwordAgeInDays) && (!_passwordSecurityAdminExempt))
//			if ((90 <= _passwordAgeInDays) && (!_passwordSecurityAdminExempt))  //CER 1425
			if ((60 <= _passwordAgeInDays) && (!_passwordSecurityAdminExempt))  //CER 1466
			{
				/*
				 * If login user is one of the four system administrators, do not enforce
				 * the "60-day password maximum age" policy. 
				 */
				//The above policy changed by the CER 1425 from 60 days to 90 days.
				//The above policy changed by the CER 1466 from 90 days to 60 days.
				_passwordExpired = true;
			}
			else
				_passwordExpired = false;
			

			string sqlUserGroup = "SELECT UserGroupId FROM TNdbUser_UserGroup WHERE UserId = '" + userId + "'";
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlUserGroup)) 
			{
				while (reader.Read()) 
				{
					if (reader.GetString(0) == Ndb8.Common.UserGroupId.UserGroupId_SecurityOfficer)
					{
						//							if (_userLocationGroupId == 0) 
						//								_HQSecurityAdmin = true;
						//							else
						//								_regionSecurityAdmin = true;
						_securityOfficer = true;
					}
					else if (reader.GetString(0) == Ndb8.Common.UserGroupId.UserGroupId_AcuSysContractor)
					{
						_contractor  = true; 
						_confirmDataDefinition = true;
					}
					else if (reader.GetString(0) == Ndb8.Common.UserGroupId.UserGroupId_SystemAdmin)
					{
						_systemAdmin = true;
						_confirmDataDefinition = true;
					}
					else if (reader.GetString(0) == Ndb8.Common.UserGroupId.UserGroupId_PRAMBAnalyst)
					{
						_confirmDataDefinition = true;
					}
				}
			}


			string sqlPreference = "SELECT PreferenceId, PreferenceValue FROM TNdbUser_Preference WHERE UserId = @userId";
			SqlParameter[] parmPreference = new SqlParameter[] {new SqlParameter("@userId", SqlDbType.VarChar, 10)};
			parmPreference[0].Value = userId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlPreference, parmPreference)) 
			{
				while (reader.Read()) 
				{
					Preference.Add(reader["PreferenceId"].ToString(), reader["PreferenceValue"].ToString());
				}
			}

			string sqlShowEstimate = @"
					SELECT SUM(CAST(ShowEstimate AS int))
					FROM TNdbUser U
					INNER JOIN TNdbUser_UserGroup UUG ON U.UserId = UUG.UserId
					INNER JOIN TUserGroup UG ON UUG.UserGroupId = UG.UserGroupId
					WHERE U.UserId = @userId
				";
			SqlParameter[] parmShowEstimate = new SqlParameter[] {new SqlParameter("@userId", SqlDbType.VarChar, 10)};
			parmShowEstimate[0].Value = userId;
			_showEstimate = (int) SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sqlShowEstimate, parmShowEstimate) > 0 ? true : false;

			string sqlMenu = @"
					SELECT DISTINCT M.MenuId, M.TabId, M.Url, M.MenuOrder
					FROM TNdbUser U
					INNER JOIN TNdbUser_UserGroup UUG ON U.UserId = UUG.UserId
					INNER JOIN TUserGroup_Menu UGM ON UUG.UserGroupId = UGM.UserGroupId
					INNER JOIN TXFrontMenu M ON UGM.MenuId = M.MenuId
					WHERE U.UserId = @userId
					ORDER BY M.TabId ASC, M.MenuOrder ASC, M.MenuId ASC
				";
			//For Development, show all tab
			//string sqlMenu = "SELECT M.MenuId, M.TabId, M.Url, M.MenuOrder FROM TXFrontMenu M ORDER BY M.TabId ASC, M.MenuOrder ASC, M.MenuId ASC"; //For Development, show all

			SqlParameter[] parmMenu = new SqlParameter[] {new SqlParameter("@userId", SqlDbType.VarChar, 10)};
			parmMenu[0].Value = userId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlMenu, parmMenu)) 
			{
				while (reader.Read()) 
				{
					if(!Menu.ContainsKey(reader["MenuId"].ToString())&&(reader["Url"].ToString().Length > 0 ))
					Menu.Add(reader["MenuId"].ToString(), reader["Url"].ToString());
					//if (!Tab.ContainsKey(reader["TabId"].ToString())) //For Development, show all menu
					if (!Tab.ContainsKey(reader["TabId"].ToString()) && (reader["Url"].ToString().Length > 0))
						Tab.Add(reader["TabId"].ToString(), reader["Url"].ToString());
				}
			}

			//				string sqlPermitPage = @"
			//					SELECT DISTINCT M.Url
			//					FROM TNdbUser_UserGroup UUG
			//					INNER JOIN TUserGroup_Menu UGM ON UUG.UserGroupId = UGM.UserGroupId
			//					INNER JOIN TXFrontMenu M ON UGM.MenuId = M.MenuId
			//					WHERE UUG.UserId = @userId AND M.Url IS NOT NULL
			//					UNION
			//					SELECT DISTINCT U.Url
			//					FROM TNdbUser_UserGroup UUG
			//					INNER JOIN TUserGroup_Menu UGM ON UUG.UserGroupId = UGM.UserGroupId
			//					INNER JOIN TXFrontMenu M ON UGM.MenuId = M.MenuId
			//					INNER JOIN TXFrontUrl U ON M.MenuId = U.MenuId
			//					WHERE UUG.UserId = @userId AND U.Url IS NOT NULL
			//				";
			//				SqlParameter[] parmPermitPage = new SqlParameter[] {new SqlParameter("@userId", SqlDbType.VarChar, 10)};
			//				parmPermitPage[0].Value = userId;
			//				using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlPermitPage, parmPermitPage)) {
			//					while (reader.Read()) {
			//						if (reader["Url"].ToString().Length > 0)
			//							PermitPage.Add(reader["Url"].ToString(), reader["Url"].ToString());
			//					}
			//				}
			SetPermitPage();

			if (changePasswordAfterReset)
				return SignIn_ChangePasswordAfterReset;
			else
				return SignIn_OK;
		}

		internal string Encrypt(string plainText, string key, string iv) {
			//RijndaelManaged rij = new RijndaelManaged();
            AesCryptoServiceProvider rij = new AesCryptoServiceProvider();
			rij.Key = ASCIIEncoding.ASCII.GetBytes(key);
			rij.IV = ASCIIEncoding.ASCII.GetBytes(iv);
			byte[] Buffer = ASCIIEncoding.ASCII.GetBytes(plainText);
			return Convert.ToBase64String(rij.CreateEncryptor().TransformFinalBlock(Buffer, 0, Buffer.Length));
		}

		internal string Decrypt(string encryptText, string key, string iv) {
			//RijndaelManaged rij = new RijndaelManaged();
            AesCryptoServiceProvider rij = new AesCryptoServiceProvider();
			rij.Key = ASCIIEncoding.ASCII.GetBytes(key);
			rij.IV = ASCIIEncoding.ASCII.GetBytes(iv);
			byte[] Buffer = Convert.FromBase64String(encryptText);
			return ASCIIEncoding.ASCII.GetString(rij.CreateDecryptor().TransformFinalBlock(Buffer, 0, Buffer.Length));
		}

		private bool IsPasswordSecurityAdminExempt(string UserId)
		{
			switch(UserId.ToUpper())
			{
				//case "FNS8AMR":		//Alan Rich
				//case "FNS8CMV":		//Celia Vila
				case "FNS8JVB":		//Jim Bernardo
				case "FNS8MMM":		//Maeve Myers
				case "FNS8NKN":		//Nadine Nichols
				
								return true;
								
				default:		return false;
								
			}
		}

		internal void SetPermitPage()
		{
			string sqlPermitPage = @"
					SELECT DISTINCT M.Url
					FROM TNdbUser_UserGroup UUG
					INNER JOIN TUserGroup_Menu UGM ON UUG.UserGroupId = UGM.UserGroupId
					INNER JOIN TXFrontMenu M ON UGM.MenuId = M.MenuId
					WHERE UUG.UserId = @userId AND M.Url IS NOT NULL
					UNION
					SELECT DISTINCT U.Url
					FROM TNdbUser_UserGroup UUG
					INNER JOIN TUserGroup_Menu UGM ON UUG.UserGroupId = UGM.UserGroupId
					INNER JOIN TXFrontMenu M ON UGM.MenuId = M.MenuId
					INNER JOIN TXFrontUrl U ON M.MenuId = U.MenuId
					WHERE UUG.UserId = @userId AND U.Url IS NOT NULL
				";
			SqlParameter[] parmPermitPage = new SqlParameter[] {new SqlParameter("@userId", SqlDbType.VarChar, 10)};
			parmPermitPage[0].Value = _userId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlPermitPage, parmPermitPage)) 
			{
				while (reader.Read()) 
				{
					if (!PermitPage.ContainsKey(reader["Url"].ToString())&&(reader["Url"].ToString().Length > 0 ))
						PermitPage.Add(reader["Url"].ToString(), reader["Url"].ToString());
				}
			}
		}

		internal bool ShowAnalysisToCurrentMonth()
		{
			switch(_userId.ToUpper())
			{
				case "FNS8NKN":		return true; 
				case "FNS8AXM":		return true;
				default:			return false;
			}
		}


        public bool IsAcuSysUser()
        {
            string sql = @"select count(*) from TNdbUser_UserGroup where UserGroupId = '110' and UserId = @userId";

            SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@userId", SqlDbType.VarChar, 10)};
			parms[0].Value = this._userId;

            return (int)SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms) > 0 ? true:false;

        }
        //CR2292 -- map NDB user to FPRS user based on e-mail address. isPost: if user has post right in FPRS
        public string GetMappedFPRSUserId(int isPost = 1)
        {
            //map all AcuSys users to the power user in FPRS
            if(this.IsAcuSysUser()) return "hq";            
            
            
            string sql = @"Select N.UserId, N.Name, N.Email,N.UserLocationGroupId, U.UserId as FPRSUserId, U.Email 
                               From M1..TNDBUser N
                               Left join FPRS..TUser U on Upper(LTrim(RTrim(N.Email))) = Upper(LTrim(RTrim(U.Email)))
                               Left join
                            ------Users in FPRS--
                            (
	                            select distinct U.UserId, U.UserName 
	                            from FPRS..TUser_Location_Program_Form ULPF
	                            inner join FPRS..TUser U on U.UserId = ULPF.UserId
	                            where (@IsPost = 1 and IsPost = 1) or (@IsPost != 1) and U.IsActive = 1
                            ) PO on U.UserId = PO.UserId
                            ------------------------
                            where U.Email is not null and PO.UserId is not null and N.UserId = @UserId";

            SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@UserId", SqlDbType.VarChar, 10),
                                                        new SqlParameter("@IsPost", SqlDbType.Bit)};
            parms[0].Value = this._userId;
            parms[1].Value = isPost;

            using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms))
            {
                if (!reader.HasRows) return null;
                while (reader.Read())
                {
                    return reader["FPRSUserId"].ToString();
                }
            }

            return null;
        }
    
    }
}
