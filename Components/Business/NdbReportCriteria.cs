/*
 * NdbReportCriteria
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Components/Business/NdbReportCriteria.cs 1     6/03/13 2:02p Jshi $
 */

using System;
using System.Data;
using System.Data.SqlClient;
using System.Text;
using System.Collections;

using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {
	/// <summary>
	/// Summary description for NdbReport.
	/// </summary>
	public class NdbReportCriteria {

		public string ReportId;
		public Hashtable TimeCriteria, LocationCriteria, ElementCriteria, ProjectCriteria;
		public Hashtable RelativeTimeCriteria;
		public double Percentage;

		public NdbReportCriteria() {
			TimeCriteria = new Hashtable();
			RelativeTimeCriteria = new Hashtable();
			LocationCriteria = new Hashtable();
			ElementCriteria = new Hashtable();
			ProjectCriteria = new Hashtable();
			Percentage = 0d;
		}

		public void AddTimeCriteria(string id, string name) {
			//Calculate the relative time here
			TimeCriteria.Add(id, name);
		}

		public void AddLocationCriteria(string id, string name) {
			LocationCriteria.Add(id, name);
		}

		public void AddElementCriteria(string id, string name) {
			ElementCriteria.Add(id, name);
		}

		public void AddProjectCriteria(string id, string name) {
			ProjectCriteria.Add(id, name);
		}

		public void ClearAllCriteria() {
			TimeCriteria.Clear();
			LocationCriteria.Clear();
			ElementCriteria.Clear();
			ProjectCriteria.Clear();
			Percentage = 0d;
		}
	}


	public class NdbReportSpecification {

		public string ReportId;
		public string Name;
		public string Description;
		public string TimeCriteria, LocationCriteria, ProjectCriteria;
		public int MinTime, MaxTime, MinLocation, MaxLocation, MinElement, MaxElement, MinProject, MaxProject;
		public string ElementList;
		public bool ShowPercentage, ShowProgram;
		public string TemplateFileName, PageName;

		public NdbReportSpecification() {}

		public bool Load(string reportId) {
			bool found = false;
			string sqlReport = @"
				SELECT ReportId, Name, Description, TimeCriteria, LocationCriteria, ProjectCriteria, MinTime, MaxTime, MinLocation, MaxLocation, MinElement, MaxElement, ElementList, MinProject, MaxProject, ShowPercentage, TemplateFileName, PageName
				FROM TReport WHERE ReportId = @reportId
			";
			SqlParameter[] parmReport = new SqlParameter[] {new SqlParameter("@reportId", SqlDbType.VarChar, 50)};
			parmReport[0].Value = reportId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlReport, parmReport)) {
				while (reader.Read()) {
					this.ReportId = reportId;
					this.Name = reader["Name"].ToString();
					this.Description = reader["Description"].ToString();
					this.TimeCriteria = reader["TimeCriteria"].ToString();
					this.LocationCriteria = reader["LocationCriteria"].ToString();
					this.ProjectCriteria = reader["ProjectCriteria"].ToString();
					this.MinTime = reader.GetInt32(6);
					this.MaxTime = reader.GetInt32(7);
					this.MinLocation = reader.GetInt32(8);
					this.MaxLocation = reader.GetInt32(9);
					this.MinElement = reader.GetInt32(10);
					this.MaxElement = reader.GetInt32(11);
					this.ElementList = reader["ElementList"].ToString();
					this.MinProject = reader.GetInt32(13);
					this.MaxProject = reader.GetInt32(14);
					this.ShowPercentage = reader.GetBoolean(15);
					//this.ShowProgram = reader.GetBoolean(13);
					this.TemplateFileName = reader["TemplateFileName"].ToString();
					this.PageName = reader["PageName"].ToString();

					found = true;
				}
			}
			return found;
		}
	}

}