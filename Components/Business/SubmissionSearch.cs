/*
 * SubmissionSearch
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Components/Business/SubmissionSearch.cs 1     6/03/13 2:02p Jshi $
 */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;

using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {
	/// <summary>
	/// Summary description for SubmissionSearch.
	/// </summary>
	public class SubmissionSearch : DAO {

		//string con = System.Configuration.ConfigurationSettings.AppSettings["Ndb8.DataAccess.ConnectionString"].ToString();

		public SubmissionSearch() {}

		public DataSet SearchSubmission(string programId, string formId, string agencyId, string forCYMonth, string onCYMonth, string submissionTypeId, string revision, bool includeEstimate) {
			String sql = GetSearchSubmissionSQL(formId, programId, agencyId, forCYMonth, onCYMonth, submissionTypeId, revision, includeEstimate);
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet SearchSubmission(string programId, string formId, string agencyId, string forCYMonth, string onCYMonth, string submissionTypeId, string revision, bool includeEstimate, string sortString) {
			String sql = GetSearchSubmissionSQL(formId, programId, agencyId, forCYMonth, onCYMonth, submissionTypeId, revision, includeEstimate, sortString);
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public DataSet SearchSubmissionByRegion(string programId, string formId, string regionId, string forCYMonth, string onCYMonth, string submissionTypeId, string revision, bool includeEstimate, string sortString) 
		{
			String sql = GetSearchSubmissionByRegionSQL(formId, programId, regionId, forCYMonth, onCYMonth, submissionTypeId, revision, includeEstimate, sortString);
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql);
		}

		public string GetSearchSubmissionSQL(string programId, string formId, string agencyId, string forCYMonth, string onCYMonth, string submissionTypeId, string revision, bool includeEstimate) {
			string sortString = "ProgramId, FormId, ForCYMonth DESC, OnCYMonth DESC, AgencyId, SubmissionTypeId DESC, Revision DESC";
			return GetSearchSubmissionSQL(formId, programId, agencyId, forCYMonth, onCYMonth, submissionTypeId, revision, includeEstimate, sortString);
		}

		public string GetSearchSubmissionSQL(string programId, string formId, string agencyId, string forCYMonth, string onCYMonth, string submissionTypeId, string revision, bool includeEstimate, string sortString) {
			StringBuilder sql = new StringBuilder();
			if (formId.Trim().Length > 0) sql.AppendFormat("S.FormId LIKE '{0}' AND ", formId.Trim());
            if (programId.Trim().Length > 0) sql.AppendFormat("(S.ProgramId LIKE '{0}' or S3.MainProgramId LIKE '{0}') AND ", programId.Trim());
			if (agencyId.Trim().Length > 0) sql.AppendFormat("S.AgencyId LIKE '{0}' AND ", agencyId.Trim());
			if (forCYMonth.Trim().Length > 0) sql.AppendFormat("S.ForCYMonth LIKE '{0}' AND ", forCYMonth.ToString());
			if (onCYMonth.Trim().Length > 0) sql.AppendFormat("S.OnCYMonth LIKE '{0}' AND ", onCYMonth.ToString());
			if (submissionTypeId.Trim().Length > 0) {
				sql.AppendFormat("(S.SubmissionTypeId LIKE '{0}' ", submissionTypeId.Trim());
				if (includeEstimate == true) sql.Append(" OR S.SubmissionTypeId = 'ESTIMATE') AND "); else sql.Append(") AND ");
			} else {
				if (includeEstimate == false) sql.Append("S.SubmissionTypeId <> 'ESTIMATE' AND ");
			}
			if (revision.Trim().Length > 0) sql.AppendFormat("S.Revision = {0} AND ", revision.ToString());
			if (sql.Length > 0) sql.Remove(sql.Length - 4, 4);
			//string selectStatement = "SELECT TOP 200 S.SubmissionId, S.AgencyId, S.FormId, S.Version, S.ProgramId, S.SubmissionTypeId, S.ForCYMonth, S.OnCYMonth, S.Revision, CONVERT(VARCHAR, S.SignDate, 101) AS SignDate, CONVERT(VARCHAR, S.StampDate, 101) AS StampDate, CONVERT(VARCHAR, S.ProcessDate, 101) AS ProcessDate, S.LastUpdateUserId, S.StatusId, S.Note, S.UpdateDateTime, S.JournalId FROM TSubmission S "; JB updated 20060315
			string selectStatement = "SELECT TOP 200 S.SubmissionId, S.AgencyId, S.FormId, S.Version, S.ProgramId, S.SubmissionTypeId, S.ForCYMonth, S.OnCYMonth, S.Revision, CONVERT(VARCHAR, S.SignDate, 101) AS SignDate, CONVERT(VARCHAR, S.StampDate, 101) AS StampDate, CONVERT(VARCHAR, S.ProcessDate, 101) AS ProcessDate, S.LastUpdateUserId, S.StatusId, S.Note, S.UpdateDateTime, S.JournalId, S2.FormName FROM TSubmission S, TForm S2, TProgram S3 ";
            if (includeEstimate == true)
            {
                if (sql.Length == 0)
                {
                    sql.Insert(0, selectStatement + "Where ", 1);
                    sql.Append(" S.FormId = S2.FormId AND S.PROGRAMID = S3.PROGRAMID ORDER BY " + sortString);
                }
                else
                {
                    sql.Insert(0, selectStatement + "WHERE (S.StatusId = 'P' OR S.StatusId IS NULL) AND " , 1);
                    sql.Append(" and S.FormId = S2.FormId AND S.PROGRAMID = S3.PROGRAMID ORDER BY " + sortString);
                }
            }
            else
            {
                sql.Insert(0, selectStatement + ((sql.Length > 0) ? "WHERE S.StatusId = 'P' AND " : ""), 1);
                //sql.Append("ORDER BY " + sortString);
                sql.Append(" And S.FormId = S2.FormId AND S.PROGRAMID = S3.PROGRAMID ORDER BY " + sortString);
               
            }
			//sql.Append("ORDER BY ProgramId, FormId, ForCYMonth DESC, OnCYMonth DESC, AgencyId, SubmissionTypeId DESC, Revision DESC");

			return sql.ToString();
		}

		public string GetSearchSubmissionByRegionSQL(string programId, string formId, string regionId, string forCYMonth, string onCYMonth, string submissionTypeId, string revision, bool includeEstimate, string sortString) 
		{
            string selectStatement = "SELECT TOP 200 S.SubmissionId, S.AgencyId, S.FormId, S.Version, " +
                "S.ProgramId, S.SubmissionTypeId, S.ForCYMonth, S.OnCYMonth, S.Revision, " +
                "CONVERT(VARCHAR, S.SignDate, 101) AS SignDate, " +
                "CONVERT(VARCHAR, S.StampDate, 101) AS StampDate, " +
                "CONVERT(VARCHAR, S.ProcessDate, 101) AS ProcessDate, " +
                "S.LastUpdateUserId, S.StatusId, S.Note, S.UpdateDateTime, S.JournalId " +
                //"FROM TSubmission S INNER JOIN TAgency A ON S.AgencyId = A.AgencyId " +  JB updated for FormName on March 22, 2006
                ", S2.FormName FROM TSubmission S INNER JOIN TForm S2 ON S.FORMID = S2.FORMID INNER JOIN TAgency A ON S.AgencyId = A.AgencyId " +
                "INNER JOIN TState ST ON ST.StateId = A.StateId "
                + " Join D2i..TProgram S3 on S3.ProgramId = s.ProgramId ";
			StringBuilder sql = new StringBuilder();
			if (formId.Trim().Length > 0) sql.AppendFormat("S.FormId LIKE '{0}' AND ", formId.Trim());
            if (programId.Trim().Length > 0) sql.AppendFormat("(S.ProgramId LIKE '{0}' or S3.MainProgramId LIKE '{0}') AND ", programId.Trim());
			if (regionId.Trim().Length > 0) sql.AppendFormat("ST.RegionId = '{0}' AND ", regionId.Trim());
			if (forCYMonth.Trim().Length > 0) sql.AppendFormat("S.ForCYMonth LIKE '{0}' AND ", forCYMonth.ToString());
			if (onCYMonth.Trim().Length > 0) sql.AppendFormat("S.OnCYMonth LIKE '{0}' AND ", onCYMonth.ToString());
			if (submissionTypeId.Trim().Length > 0) 
			{
				sql.AppendFormat("(S.SubmissionTypeId LIKE '{0}' ", submissionTypeId.Trim());
				if (includeEstimate == true) sql.Append(" OR S.SubmissionTypeId = 'ESTIMATE') AND "); else sql.Append(") AND ");
			} 
			else 
			{
				if (includeEstimate == false) sql.Append("S.SubmissionTypeId <> 'ESTIMATE' AND ");
			}
			if (revision.Trim().Length > 0) sql.AppendFormat("S.Revision = {0} AND ", revision.ToString());
			if (sql.Length > 0) sql.Remove(sql.Length - 4, 4);
			if (includeEstimate == true)
				sql.Insert(0, selectStatement + ((sql.Length > 0) ? "WHERE (S.StatusId = 'P' OR S.StatusId IS NULL) AND " : ""), 1);
			else
				sql.Insert(0, selectStatement + ((sql.Length > 0) ? "WHERE S.StatusId = 'P' AND " : ""), 1);
			sql.Append("ORDER BY " + sortString);
			//sql.Append("ORDER BY ProgramId, FormId, ForCYMonth DESC, OnCYMonth DESC, AgencyId, SubmissionTypeId DESC, Revision DESC");
			
			return sql.ToString();
		}

		public DataSet SearchSubmissionSpecific(string programId, string formId, string agencyId, string submissionFrequency, int programYear, int reportHalfYear, int reportQuarter, int reportMonth, bool includeEstimate) {
			int forCYMonth,forCYMonthStart,forCYMonthEnd;
			switch (submissionFrequency) {
				case SubmissionFrequency.ANNUAL :
					forCYMonth = (programYear * 100) + 9;
					forCYMonthStart = (programYear-1)*100 + 10;
					break;
				case SubmissionFrequency.SEMIANNUAL :
                    forCYMonth = (programYear * 100) + ((reportHalfYear == 1) ? 3 : 9);
					forCYMonthStart = (reportHalfYear == 1) ? (programYear-1)*100+10 : programYear*100+4;
					break;
				case SubmissionFrequency.QUARTER :
				switch (reportQuarter) {
					case 1 :
						forCYMonth = ((programYear - 1) * 100) + 12;
						forCYMonthStart = ((programYear - 1) * 100) + 10;
						break;
					default :
						forCYMonth = (programYear * 100) + ((reportQuarter - 1) * 3);
						forCYMonthStart = (programYear * 100) + (reportQuarter * 3 - 5);
						break;
				}
					break;
				default :
					forCYMonth = reportMonth;
					forCYMonthStart = forCYMonth;
					break;
			}
			forCYMonthEnd = forCYMonth;
			return SearchSubmissionSpecific(programId, formId, agencyId, forCYMonthStart, forCYMonthEnd, includeEstimate);
		}

		public DataSet SearchSubmissionSpecific(string programId, string formId, string agencyId, int forCYMonthStart, int forCYMonthEnd, bool includeEstimate) {
			/*StringBuilder sql = new StringBuilder(@"
				SELECT TOP 100 SubmissionId, AgencyId, FormId, Version, ProgramId, SubmissionTypeId, 
                ForCYMonth, OnCYMonth, Revision, 
                CONVERT(VARCHAR, SignDate, 101) AS SignDate, 
                CONVERT(VARCHAR, StampDate, 101) AS StampDate, 
                CONVERT(VARCHAR, ProcessDate, 101) AS ProcessDate, 
                LastUpdateUserId, StatusId, Note, UpdateDateTime, JournalId 
				FROM dbo.[$TSUBMISSION$] S ");*/ 
			//JB updated for FormName
			StringBuilder sql = new StringBuilder(@"
				SELECT TOP 100 S.SubmissionId, S.AgencyId, S.FormId, S.Version, S.ProgramId, S.SubmissionTypeId, 
                S.ForCYMonth, S.OnCYMonth, S.Revision, S2.FormName, 
                CONVERT(VARCHAR, S.SignDate, 101) AS SignDate, 
                CONVERT(VARCHAR, S.StampDate, 101) AS StampDate, 
                CONVERT(VARCHAR, S.ProcessDate, 101) AS ProcessDate, 
                S.LastUpdateUserId, S.StatusId, S.Note, S.UpdateDateTime, S.JournalId 
				FROM dbo.[$TSUBMISSION$] S , dbo.TForm S2 ");
			if (includeEstimate == true)
				sql.Append(@"WHERE (StatusId = 'P' OR StatusId IS NULL) ");
			else
				sql.Append(@"WHERE StatusId = 'P' "); 
			sql.Append(@"AND S.ProgramId = @programId AND S.FormId = @formId AND S2.FormId = @formId AND S.AgencyId = @agencyId AND S.forCYMonth BETWEEN @forCYMonthStart AND @forCYMonthEnd 
				ORDER BY S.ProgramId, S.FormId, S.ForCYMonth DESC, S.OnCYMonth DESC, S.AgencyId, S.SubmissionTypeId DESC, S.Revision DESC
			");
			sql.Replace("$TSUBMISSION$", "TSubmission" + ((includeEstimate == true) ? "" : formId));
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@formId", SqlDbType.VarChar, 10),
														  new SqlParameter("@agencyId", SqlDbType.VarChar, 10), 
														  new SqlParameter("@forCYMonthStart", SqlDbType.Int),
														  new SqlParameter("@forCYMonthEnd", SqlDbType.Int)
													  };
			parms[0].Value = programId;
			parms[1].Value = formId;
			parms[2].Value = agencyId;
			parms[3].Value = forCYMonthStart;
			parms[4].Value = forCYMonthEnd;
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql.ToString(), parms);
		}

        public DataSet SearchSubmissionSpecificFormView(string programId, string formId, string agencyId, string submissionFrequency, int programYear, int reportHalfYear, int reportQuarter, int reportMonth, bool includeEstimate, int reportYear) 
		{
			int forCYMonth,forCYMonthStart,forCYMonthEnd;
			switch (submissionFrequency) 
			{
				case SubmissionFrequency.ANNUAL :
					forCYMonth = (programYear * 100) + 9;
					forCYMonthStart = (programYear-1)*100 + 10;
					break;
				case SubmissionFrequency.SEMIANNUAL :
                    //forCYMonth = (programYear * 100) + ((reportHalfYear == 1) ? 3 : 9);
                    
                    //CR2226 fix
                    if ((formId.Trim() == "388A") || (formId.Trim() == "388APR"))
                        forCYMonth = (programYear * 100) + ((reportHalfYear == 1) ? 1 : 7);
                    else
                        forCYMonth = (programYear * 100) + ((reportHalfYear == 1) ? 3 : 9);

					forCYMonthStart = (reportHalfYear == 1) ? (programYear-1)*100+10 : programYear*100+4;
					break;
				case SubmissionFrequency.QUARTER :
				switch (reportQuarter) 
				{
					case 1 :
                        forCYMonth = ((reportYear - 1) * 100) + 12;
						forCYMonthStart = ((programYear - 1) * 100) + 10;
						break;
					default :
                        forCYMonth = (reportYear * 100) + ((reportQuarter - 1) * 3);
						forCYMonthStart = (programYear * 100) + (reportQuarter * 3 - 5);
						break;
				}
					break;
				default :
					forCYMonth = reportMonth;
					forCYMonthStart = forCYMonth;
					break;
			}
			forCYMonthEnd = forCYMonth;
			return SearchSubmissionSpecificFormView(programId, formId, agencyId, forCYMonthStart, forCYMonthEnd, includeEstimate);
		}

		
        public DataSet SearchSubmissionSpecificFormView(string programId, string formId, string agencyId, int forCYMonthStart, int forCYMonthEnd, bool includeEstimate) 
		{
			/*StringBuilder sql = new StringBuilder(@"
			SELECT TOP 100 SubmissionId, AgencyId, FormId, Version, ProgramId, SubmissionTypeId, 
                ForCYMonth, OnCYMonth, Revision, 
                CONVERT(VARCHAR, SignDate, 101) AS SignDate, 
                CONVERT(VARCHAR, StampDate, 101) AS StampDate, 
                CONVERT(VARCHAR, ProcessDate, 101) AS ProcessDate, 
                LastUpdateUserId, StatusId, Note, UpdateDateTime, JournalId 
				FROM $FORMVIEWDB$.dbo.[$TSUBMISSION$] S "); */
			//JB Updated for FormName
			StringBuilder sql = new StringBuilder(@"			
				SELECT TOP 100 S.SubmissionId, S.AgencyId, S.FormId, S.Version, S.ProgramId, 
				S.SubmissionTypeId, S.ForCYMonth, S.OnCYMonth, S.Revision, S2.FormName,
                CONVERT(VARCHAR, S.SignDate, 101) AS SignDate, 
                CONVERT(VARCHAR, S.StampDate, 101) AS StampDate, 
                CONVERT(VARCHAR, S.ProcessDate, 101) AS ProcessDate, 
                S.LastUpdateUserId, S.StatusId, S.Note, S.UpdateDateTime, S.JournalId 
				FROM $FORMVIEWDB$.dbo.[$TSUBMISSION$] S, D2I.dbo.TForm S2 ");
			if (includeEstimate == true)
				sql.Append(@"WHERE (StatusId = 'P' OR StatusId IS NULL) ");
			else
				sql.Append(@"WHERE StatusId = 'P' "); 
			sql.Append(@"AND S.ProgramId = @programId AND S.FormId = @formId AND S2.FormId = @formId 
			AND S.AgencyId = @agencyId AND S.forCYMonth BETWEEN @forCYMonthStart AND @forCYMonthEnd 
			ORDER BY S.ProgramId, S.FormId, S.ForCYMonth DESC, S.OnCYMonth DESC, S.AgencyId, S.SubmissionTypeId DESC, S.Revision DESC
			");
			
			sql.Replace("$FORMVIEWDB$", SqlAccess.SqlDB_FormView);
			sql.Replace("$TSUBMISSION$", "TSubmission" + ((includeEstimate == true) ? "" : formId));
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@programId", SqlDbType.VarChar, 12),
														  new SqlParameter("@formId", SqlDbType.VarChar, 10),
														  new SqlParameter("@agencyId", SqlDbType.VarChar, 10), 
														  new SqlParameter("@forCYMonthStart", SqlDbType.Int),
														  new SqlParameter("@forCYMonthEnd", SqlDbType.Int)
													  };
			
			parms[0].Value = programId;
			parms[1].Value = formId;
			parms[2].Value = agencyId;
			parms[3].Value = forCYMonthStart;
			parms[4].Value = forCYMonthEnd;
			
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql.ToString(), parms);
		}

		public DataSet SearchNewSubmission(string programId, string formId, string agencyId, string CYMonth,  int lastFY, string submissionTypeId, string sortString, string compareFlag) 
		{
			int modifyYear= Convert.ToInt32(CYMonth)/100;
			int modifyMonth = Convert.ToInt32(CYMonth) %100;
			string sFilter = "StatusId = 'P' AND ForCYMonth < " + lastFY.ToString() +" AND ";
			sFilter +=(compareFlag.Equals("Within"))?("Year(SignDate)=" +modifyYear.ToString()  + " AND Month(SignDate)=" + modifyMonth.ToString() + " ")
				:(" (Year(SignDate)>" +modifyYear.ToString()  + " OR  (Year(SignDate)=" +modifyYear.ToString() + "AND Month(SignDate)>" + modifyMonth.ToString() + ")) ");
			
			string sqlString = GetSearchSubmissionSQL(formId, programId, agencyId, "", "", submissionTypeId, "", false, sortString);
			int posOfOrder = sqlString.IndexOf ("ORDER BY");
			int posOfWhere = sqlString.IndexOf("WHERE");

			StringBuilder sql= new StringBuilder(sqlString);
			sql.Insert(posOfOrder, ((posOfWhere > 0) ? (" AND " + sFilter ): ( " WHERE " + sFilter)));
			
			return SqlAccess.ExecuteDataset(con, CommandType.Text, sql.ToString());
		}




	}
}
