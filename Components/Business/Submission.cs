/*
 * Submission
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Components/Business/Submission.cs 1     6/03/13 2:02p Jshi $
 */

using System;
using System.Text;
using System.Xml;
using System.Xml.Serialization;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using System.Collections;

using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business {
	/// <summary>
	/// Summary description for Submission.
	/// </summary>
	[XmlType(TypeName = "Submissions")]
	public class Submission : DAO {

		[XmlAttribute] public string GenerateDateTime = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString(NdbConfiguration.DateTimeFormat);
		public Form Form;
		public Program Program;
		public Geographic Geographic;
		public Time Time;

		[XmlElement("Submission", typeof(SubmissionItem))]
		public ArrayList SubmissionItem = new ArrayList();

        public string _tab640 = "";  //Release 6.22 CR28390 : RChandrawat on 2017/01/25

        
        //CR2160 we need to show 640 tabs A and B separately in the submission search
        public Submission(long submissionId, string formId, string tab640)
        {
            this._tab640 = tab640; //Release 6.22 CR28390 : RChandrawat on 2017/01/25

            this.GenerateDateTime = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString(NdbConfiguration.DateTimeFormat);
            this.Load(submissionId, formId);
            this.Program = ((SubmissionItem)this.SubmissionItem[0]).Program;
            this.Form = ((SubmissionItem)this.SubmissionItem[0]).Form;
            this.Geographic = ((SubmissionItem)this.SubmissionItem[0]).Geographic;
            this.Time = ((SubmissionItem)this.SubmissionItem[0]).Time;
        }


		public Submission() {
			this.GenerateDateTime = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString(NdbConfiguration.DateTimeFormat);
		}
		
		public Submission(long submissionId, string formId) {
			this.GenerateDateTime = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString(NdbConfiguration.DateTimeFormat);
			this.Load(submissionId, formId);
			this.Program = ((SubmissionItem)this.SubmissionItem[0]).Program;
			this.Form = ((SubmissionItem)this.SubmissionItem[0]).Form;
			this.Geographic = ((SubmissionItem)this.SubmissionItem[0]).Geographic;
			this.Time = ((SubmissionItem)this.SubmissionItem[0]).Time;
		}

		public Submission(string programId, string formId, string timeId, string locationId) {
			this.GenerateDateTime = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString(NdbConfiguration.DateTimeFormat);
			this.SubmissionItem.Add(new SubmissionItem(programId, formId, timeId, locationId));
			this.Program = ((SubmissionItem)this.SubmissionItem[0]).Program;
			this.Form = ((SubmissionItem)this.SubmissionItem[0]).Form;
			this.Geographic = ((SubmissionItem)this.SubmissionItem[0]).Geographic;
			this.Time = ((SubmissionItem)this.SubmissionItem[0]).Time;
		}

		public Submission(string programId, string formId, string agencyId, int fiscalYear) {
			this.GenerateDateTime = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString(NdbConfiguration.DateTimeFormat);
			this.SubmissionItem.Add(new SubmissionItem(programId, formId, agencyId, fiscalYear, 0));
			this.Program = ((SubmissionItem)this.SubmissionItem[0]).Program;
			this.Form = ((SubmissionItem)this.SubmissionItem[0]).Form;
			this.Geographic = ((SubmissionItem)this.SubmissionItem[0]).Geographic;
			this.Time = ((SubmissionItem)this.SubmissionItem[0]).Time;
		}

		public Submission(string programId, string formId, string agencyId, int fiscalYear, int fiscalQuarter) {
			this.GenerateDateTime = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString(NdbConfiguration.DateTimeFormat);
			this.SubmissionItem.Add(new SubmissionItem(programId, formId, agencyId, fiscalYear, fiscalQuarter));
			this.Program = ((SubmissionItem)this.SubmissionItem[0]).Program;
			this.Form = ((SubmissionItem)this.SubmissionItem[0]).Form;
			this.Geographic = ((SubmissionItem)this.SubmissionItem[0]).Geographic;
			this.Time = ((SubmissionItem)this.SubmissionItem[0]).Time;
		}

		public void SubmissionFormView(long submissionId, string formId) 
		{
			this.GenerateDateTime = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString(NdbConfiguration.DateTimeFormat);
			this.LoadFormView(submissionId, formId);
			this.Program = ((SubmissionItem)this.SubmissionItem[0]).Program;
			this.Form = ((SubmissionItem)this.SubmissionItem[0]).Form;
			this.Geographic = ((SubmissionItem)this.SubmissionItem[0]).Geographic;
			this.Time = ((SubmissionItem)this.SubmissionItem[0]).Time;
		}

        //CR2160 we need to show 640 tabs A and B separately in the submission search
        public void SubmissionFormView(long submissionId, string formId, string tab640)
        {
            this._tab640 = tab640;
            this.GenerateDateTime = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString(NdbConfiguration.DateTimeFormat);
            this.LoadFormView(submissionId, formId);
            this.Program = ((SubmissionItem)this.SubmissionItem[0]).Program;
            this.Form = ((SubmissionItem)this.SubmissionItem[0]).Form;
            this.Geographic = ((SubmissionItem)this.SubmissionItem[0]).Geographic;
            this.Time = ((SubmissionItem)this.SubmissionItem[0]).Time;
        }
		public void SubmissionFormView(string programId, string formId, string timeId, string locationId) 
		{
			this.GenerateDateTime = DateTimeConversion.UTCConversion.ConvertUTCToEST().ToString(NdbConfiguration.DateTimeFormat);
			this.SubmissionItem.Add(new SubmissionItem(programId, formId, timeId, locationId));
			this.Program = ((SubmissionItem)this.SubmissionItem[0]).Program;
			this.Form = ((SubmissionItem)this.SubmissionItem[0]).Form;
			this.Geographic = ((SubmissionItem)this.SubmissionItem[0]).Geographic;
			this.Time = ((SubmissionItem)this.SubmissionItem[0]).Time;
		}

		public string GetXml() 
		{
			XmlSerializer serializer = new XmlSerializer(typeof(Submission));
			StringWriter sw = new StringWriter();
			XmlSerializerNamespaces ns = new XmlSerializerNamespaces();
			ns.Add("", "");
			serializer.Serialize(sw, this, ns);
			return sw.ToString().Replace("utf-16", "utf-8");
		}

        //Release 6.22 CR28390 : RChandrawat on 2017/01/25
        public string GetXmlNew(string sessionId)
        {
            XmlSerializer serializer = new XmlSerializer(typeof(Submission));
            string path = AppDomain.CurrentDomain.BaseDirectory + "/temp/importTemp" + "/640_" + sessionId + ".txt";
            using (StreamWriter sw = new StreamWriter(path))
            {
                XmlSerializerNamespaces ns = new XmlSerializerNamespaces();
                ns.Add("", "");
                serializer.Serialize(sw, this, ns);
            }
            return path;
        }
		/*
		public XmlDocument GetXml() {
			XmlSerializer serializer = new XmlSerializer(typeof(Submission));
			MemoryStream ms = new System.IO.MemoryStream();

			XmlSerializerNamespaces ns = new XmlSerializerNamespaces();
			ns.Add("", "");
			serializer.Serialize(ms, this, ns);
			XmlDocument xdoc = new XmlDocument();
			ms.Position = 0;
			XmlTextReader rd = new XmlTextReader(ms);
			xdoc.Load(ms);
			return xdoc;
		}
		*/

        //CR2160 for form 640 requirement
		public void Load(long submissionId, string formId) {

            SubmissionItem submission;
			if (formId == "259") {
				this.Get259(submissionId);
			}
            if (formId == "640") { 
                submission = new SubmissionItem(submissionId, formId, _tab640);
                
            }
//			else if (formId == "388A") {
//				this.Get388A(submissionId);
//			} 
			else {
				submission = new SubmissionItem(submissionId, formId);
            }
            this.Geographic = submission.Geographic;
            this.Time = submission.Time;
            this.SubmissionItem.Add(submission);
            this.Program = ((SubmissionItem)this.SubmissionItem[0]).Program;
            this.Form = ((SubmissionItem)this.SubmissionItem[0]).Form;
		}
        //CR2160 for form 640 requirement
		public void LoadFormView(long submissionId, string formId) 
		{
            SubmissionItem submission;
			if (formId == "259") 
			{
				this.Get259FormView(submissionId);
			}
            if (formId == "640") { submission = new SubmissionItem(submissionId, formId, _tab640); }
//			else if (formId == "388A") 
//			{
//				this.Get388AFormView(submissionId);
//			} 
			else 
			{
				//SubmissionItem submission = new SubmissionItem(submissionId, formId);
				submission = new SubmissionItem();
				submission.LoadFormView(submissionId, formId);
            }
				this.Geographic = submission.Geographic;
				this.Time = submission.Time;
				this.SubmissionItem.Add(submission);
			    this.Program = ((SubmissionItem)this.SubmissionItem[0]).Program;
			    this.Form = ((SubmissionItem)this.SubmissionItem[0]).Form;
		}

		private void Get259(long submissionId) {

			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt)};
			parms[0].Value = submissionId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissions259, parms)) {
				while (reader.Read()) {
					SubmissionItem submission = new SubmissionItem(Convert.ToInt64(reader[0]), "259");
					this.SubmissionItem.Add(submission);
				}
			}

			this.Geographic = ((SubmissionItem)this.SubmissionItem[0]).Geographic;

			this.Time = new Time(NdbConstant.TimeQuarter);
			CYMonth cyMonth = new CYMonth();
			cyMonth.LoadQuarter(((SubmissionItem)this.SubmissionItem[0]).Time.ForCYMonth.TimeId);
			this.Time.ForCYMonth = cyMonth;
			this.Time.OnCYMonth = cyMonth;

		}

		private void Get259FormView(long submissionId) 
		{

			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt)};
			parms[0].Value = submissionId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissions259FormView(), parms)) 
			{
				while (reader.Read()) 
				{
					SubmissionItem submission = new SubmissionItem(Convert.ToInt64(reader[0]), "259");
					this.SubmissionItem.Add(submission);
				}
			}

			this.Geographic = ((SubmissionItem)this.SubmissionItem[0]).Geographic;

			this.Time = new Time(NdbConstant.TimeQuarter);
			CYMonth cyMonth = new CYMonth();
			cyMonth.LoadQuarter(((SubmissionItem)this.SubmissionItem[0]).Time.ForCYMonth.TimeId);
			this.Time.ForCYMonth = cyMonth;
			this.Time.OnCYMonth = cyMonth;

		}

		private void Get388A(long submissionId) {

			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt)};
			parms[0].Value = submissionId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(con, CommandType.Text, SubmissionSql.SqlSubmissions388A(), parms)) {
				while (reader.Read()) {
					SubmissionItem submission = new SubmissionItem(Convert.ToInt64(reader[0]), "388A");
					this.SubmissionItem.Add(submission);
				}
			}
			
			this.Time = ((SubmissionItem)this.SubmissionItem[0]).Time;

			this.Geographic = new Geographic(NdbConstant.LocationAgency);
			Agency agency = new Agency();
			agency.LoadParent(((SubmissionItem)this.SubmissionItem[0]).Geographic.Agency.AgencyId);
			this.Geographic.Agency = agency;

		}

		private void Get388AFormView(long submissionId) 
		{

			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt)};
			parms[0].Value = submissionId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(con, CommandType.Text, SubmissionSql.SqlSubmissions388AFormView(), parms)) 
			{
				while (reader.Read()) 
				{
					SubmissionItem submission = new SubmissionItem(Convert.ToInt64(reader[0]), "388A");
					this.SubmissionItem.Add(submission);
				}
			}
			
			this.Time = ((SubmissionItem)this.SubmissionItem[0]).Time;

			this.Geographic = new Geographic(NdbConstant.LocationAgency);
			Agency agency = new Agency();
			agency.LoadParent(((SubmissionItem)this.SubmissionItem[0]).Geographic.Agency.AgencyId);
			this.Geographic.Agency = agency;

		}
	}
}
