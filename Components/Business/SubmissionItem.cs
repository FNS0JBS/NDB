/*
 * SubmissionItem
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 *
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Components/Business/SubmissionItem.cs 1     6/03/13 2:02p Jshi $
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
	/// Summary description for SubmissionItem.
	/// </summary>
	[XmlType(TypeName = "Submission")]
	public class SubmissionItem : DAO {

		public long SubmissionId;
		public Form Form;
		public Program Program;
		public Geographic Geographic;
		public Time Time;

		///CER#1532; Changed By: MAbuAmara; Purpose: form292B excel report; List of other components affected: SubmissionItem.cs, SubmissionSql.cs, SubmissionService.cs
		public int MaxPage;
		int sortOrder=0;
		int oldRowOrder=-1;//EWu: as a flag for reseting sortOrder
		int newRowOrder;
		

		//For compat with previous version
		public Agency Agency;
		public DistributionAgency DistributionAgency;
		public CYMonth ForCYMonth;
		public CYMonth OnCYMonth;
		public int TotalRevision;

		[XmlElement("Status")] public SubmissionStatus SubmissionStatus;
		public SubmissionType SubmissionType;
		public LetterOfCredit LetterOfCredit;

		public int Revision;
		[XmlElement("Remarks")] public string Note;
		public string SignDate;
		public string StampDate;
		[XmlElement("LastUpdateDate")] public string ProcessDate;
		public User LastUpdateUser;
		[XmlElement("DataTransferDateTime")] public string UpdateDateTime;
		public int JournalId;

        //CER 22414; Changed By: Pai L; Purpose: form425 excel report
        public User Certifier;

		//public bool IsFinal;
		public int IsFinal;
		public LatestReport LatestReport;
		public bool Aggregated;
		public bool Estimated;
		public string CashBasis;

		[XmlArray(ElementName = "SubmissionData")]
		[XmlArrayItem(ElementName= "Row", IsNullable=true, Type = typeof(SubmissionData))]
		public ArrayList SubmissionData = new ArrayList();

		[XmlArray(ElementName = "Columns46")]
		[XmlArrayItem(ElementName= "Column", IsNullable=true, Type = typeof(Column46))]
		public ArrayList Columns46 = new ArrayList();

        #region FNS-46 (PR)
        // CR 18954 Release 6.5 - Added by Sasikumar J
        [XmlArray(ElementName = "Columns46PR")]
        [XmlArrayItem(ElementName = "Column", IsNullable = true, Type = typeof(Column46PR))]
        public ArrayList Columns46PR = new ArrayList();
        // CR 18954 Ends here

        #endregion  

        private string _tab640 = "";  //CR2160

		public SubmissionItem() {}
		public SubmissionItem(long submissionId, string formId) {
			this.Load(submissionId, formId);
		}
        //CR2160 for form 640
        public SubmissionItem(long submissionId, string formId, string tab640)
        {
            this._tab640 = tab640;
            this.Load(submissionId, formId);
        }
		public SubmissionItem(string programId, string formId, string timeId, string locationId) {
			this.LoadAggregate(programId, formId, timeId, locationId);
		}

		public SubmissionItem(string programId, string formId, string agencyId, int fiscalYear, int fiscalQuarter) {
			this.LoadAggregateAgency(programId, formId, agencyId, fiscalYear, fiscalQuarter);
		}

		public string GetXml() {
			XmlSerializer serializer = new XmlSerializer(typeof(SubmissionItem));
			StringWriter sw = new StringWriter();
			XmlSerializerNamespaces ns = new XmlSerializerNamespaces();
			ns.Add("", "");
			serializer.Serialize(sw, this, ns);
			return sw.ToString();
			/*
			XmlDocument xdoc = new XmlDocument();
			xdoc.LoadXml(sw.ToString());
			return xdoc.DocumentElement;
			*/
		}

         public static bool HasSubmissionDataText(string formId) 
		{
			
            //  New form 425; FormId 778 
            if (formId == "759" || formId == "292" || formId == "13" || formId == "648" || formId == "292A" || formId == "292B" || formId == "425" || formId == "777SAE" || formId == "778" || formId == "778PR" || formId=="778MI" || formId == "388" ||formId=="388MI"|| formId == "834" || formId == "46") 
			{
				return true;
			}
			return false;
		}


		public int GetMaxRevision(string agencyId, string programId, string formId, int forCYMonth, int onCYMonth, string submissionType)
		{
                  
			//EWu: TSubmission706-1CI and TSubmission706-1SC will cause error, so [] is needed
			string sql = @"
                        SELECT ISNULL(MAX(Revision), 0) FROM [$TSUBMISSION$]
                        WHERE ForCYMonth = @forCYMonth AND OnCYMonth = @onCYMonth AND AgencyId = @agencyId AND ProgramId = @programId AND FormId = @formId AND SubmissionTypeId = @submissionTypeId
                  ";
			SqlParameter[] parms = new SqlParameter[] {
														  new SqlParameter("@programId", SqlDbType.VarChar, 12), 
														  new SqlParameter("@formId", SqlDbType.VarChar, 10), 
														  new SqlParameter("@agencyId", SqlDbType.VarChar, 10), 
														  new SqlParameter("@forCYMonth", SqlDbType.Int), 
														  new SqlParameter("@onCYMonth", SqlDbType.Int),
														  new SqlParameter("@submissionTypeId", SqlDbType.VarChar, 10), 
			};
			parms[0].Value = programId;
			parms[1].Value = formId;
			parms[2].Value = agencyId;
			parms[3].Value = forCYMonth;
			parms[4].Value = onCYMonth;
			parms[5].Value = submissionType;
                  
			sql = sql.Replace("$TSUBMISSION$", "TSubmission"+formId);

			return (int)SqlAccess.ExecuteScalar(con, CommandType.Text, sql, parms);
		}

		public void Load(long submissionId, string formId) 
		{

			StringBuilder sqlSubmission = new StringBuilder(SubmissionSql.SqlSubmission);
			/*
			 * Table names such as TSubmission706-1CI and TSubmission706-1SC need to be enclosed
			 * in brackets [] for correct SQL syntax.
			 */
			sqlSubmission.Replace("$TSUBMISSION$", (submissionId > 1000000000) ? "[TSubmission" + formId + "]" : "TSubmissionEstimate");

			SqlParameter[] parmSubmissionId = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt)};
			parmSubmissionId[0].Value = submissionId;

			this.SubmissionId = submissionId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmission.ToString(), parmSubmissionId)) {
				while (reader.Read()) {
					this.Program = new Program(reader["ProgramId"].ToString(), reader["ProgramDescription"].ToString(), reader["MainProgramId"].ToString(), reader["BenefitId"].ToString());
					this.Form = new Form(reader["FormId"].ToString().Trim(), (int)reader["Version"], reader["FormDescription"].ToString());
					
					this.Geographic = new Geographic(NdbConstant.LocationAgency);
                    this.Geographic.Agency = new Agency(reader["AgencyId"].ToString().Trim(), reader["StateId"].ToString().Trim(), reader["StateCode"].ToString().Trim(), reader["StateName"].ToString().Trim(), reader["AgencyName"].ToString(), reader["AgencyShortName"].ToString(), 
						reader["Address1"].ToString(), reader["Address2"].ToString(), reader["Address3"].ToString(), reader["Address2"].ToString(), 
						reader["City"].ToString(), reader["State"].ToString(), reader["Zip"].ToString(), reader["PhoneNumber"].ToString(), reader["FaxNumber"].ToString(),
						reader["AgencyParent"].ToString().Trim(), reader["DUNSNumber"].ToString()
						);

					this.Time = new Time(NdbConstant.TimeMonth);
					this.Time.ForCYMonth = new CYMonth((int)reader["ForCYMonth"], reader["ForCYMonthDescription"].ToString(), 
						(short)reader["ForCYMonthFiscalYear"], (short)reader["ForCYMonthCalendarYear"],
						(byte)reader["ForCYMonthFiscalQuarter"], (byte)reader["ForCYMonthCalendarQuarter"], 
						(byte)reader["ForCYMonthFiscalMonth"], (byte)reader["ForCYMonthCalendarMonth"]
						);
					this.Time.OnCYMonth = new CYMonth((int)reader["OnCYMonth"], reader["OnCYMonthDescription"].ToString(), 
						(short)reader["OnCYMonthFiscalYear"], (short)reader["OnCYMonthCalendarYear"], 
						(byte)reader["OnCYMonthFiscalQuarter"], (byte)reader["OnCYMonthCalendarQuarter"], 
						(byte)reader["OnCYMonthFiscalMonth"], (byte)reader["OnCYMonthCalendarMonth"] 
						);

					//For compat with previous version
                    this.Agency = new Agency(reader["AgencyId"].ToString().Trim(), reader["StateId"].ToString().Trim(), reader["StateCode"].ToString().Trim(), reader["StateName"].ToString().Trim(), reader["AgencyName"].ToString(), reader["AgencyShortName"].ToString(), 
						reader["Address1"].ToString(), reader["Address2"].ToString(), reader["Address3"].ToString(), reader["Address2"].ToString(), 
						reader["City"].ToString(), reader["State"].ToString(), reader["Zip"].ToString(), reader["PhoneNumber"].ToString(), reader["FaxNumber"].ToString(),
						reader["AgencyParent"].ToString().Trim(),reader["DUNSNumber"].ToString()
						);
					this.DistributionAgency = new DistributionAgency(reader["AgencyId"].ToString(), 0, 0); //CR 2468

                    /*
                     * CR1891 for future release
                    if (this.Time.ForCYMonth.TimeId < 201107)
                    {
                        this.DistributionAgency = new DistributionAgency(reader["DistributionAgencyId"].ToString());
                    }
                    else
                    {
                        this.DistributionAgency = new DistributionAgency(reader["AgencyId"].ToString().Trim(), 0, 0);
                    }
                     */
					this.ForCYMonth = new CYMonth((int)reader["ForCYMonth"], reader["ForCYMonthDescription"].ToString(), 
						(short)reader["ForCYMonthFiscalYear"], (short)reader["ForCYMonthCalendarYear"],
						(byte)reader["ForCYMonthFiscalQuarter"], (byte)reader["ForCYMonthCalendarQuarter"], 
						(byte)reader["ForCYMonthFiscalMonth"], (byte)reader["ForCYMonthCalendarMonth"]
						);
					this.OnCYMonth = new CYMonth((int)reader["OnCYMonth"], reader["OnCYMonthDescription"].ToString(), 
						(short)reader["OnCYMonthFiscalYear"], (short)reader["OnCYMonthCalendarYear"], 
						(byte)reader["OnCYMonthFiscalQuarter"], (byte)reader["OnCYMonthCalendarQuarter"], 
						(byte)reader["OnCYMonthFiscalMonth"], (byte)reader["OnCYMonthCalendarMonth"] 
						);


					this.SubmissionStatus = new SubmissionStatus(reader["StatusId"].ToString(), reader["StatusDescription"].ToString());
					//this.SubmissionType = new SubmissionType(reader["SubmissionTypeId"].ToString(), reader["SubmissionTypeDescription"].ToString());
					this.SubmissionType = new SubmissionType(reader["SubmissionTypeId"].ToString(), reader["SubmissionTypeDescription"].ToString(), reader["SubmissionTypeName"].ToString());
					if (reader["LetterOfCreditNumber"].ToString().Trim().Length > 0)
						this.LetterOfCredit = new LetterOfCredit(reader["LetterOfCreditNumber"].ToString().Trim(), (int)reader["LOCCYMonthStart"], (int)reader["LOCCYMonthEnd"]);

					this.Revision = (int)reader["Revision"];
					this.TotalRevision=GetMaxRevision(this.Agency.AgencyId, this.Program.ProgramId, this.Form.FormId, (int) reader["ForCYMonth"], (int) reader["OnCYMonth"], reader["SubmissionTypeId"].ToString());

					///CER#2110-02; Changed By: EWu; Purpose: form292B excel report; List of other components affected: SubmissionItem.cs, SubmissionSql.cs, SubmissionService.cs
					if (this.Form.FormId=="292A" || this.Form.FormId=="292B")
					{
						this.MaxPage=GetSubmissionMaxPage292A_B(this.SubmissionId,this.Form.FormId);
					}
					else
					{
						this.MaxPage=0;
					}

					this.Note = reader["Note"].ToString().Trim();
					this.SignDate = reader["SignDate"].ToString().Length>0?((System.DateTime)reader["SignDate"]).ToShortDateString():"";
					this.StampDate = reader["StampDate"].ToString().Length>0?((System.DateTime)reader["StampDate"]).ToShortDateString():"";
					this.ProcessDate = reader["ProcessDate"].ToString().Length>0?((System.DateTime)reader["ProcessDate"]).ToShortDateString():"";
					this.LastUpdateUser = new User(reader["LastUpdateUserId"].ToString(), reader["UserName"].ToString(), reader["Email"].ToString(), reader["UserAgencyId"].ToString());
					this.UpdateDateTime = reader["UpdateDateTime"].ToString().Length>0?((System.DateTime)reader["UpdateDateTime"]).ToString(NdbConfiguration.DateTimeFormat):"";

                    if (formId == "13" || formId == "269CN" || formId == "269FS" || formId == "269L" || formId == "269S" || formId == "269WIC" || formId == "665" || formId == "667" || formId == "425" || formId == "777" || formId == "778" || formId == "777SAE")
                    {
						//this.IsFinal = IsFinal(submissionId, formId);
						//this.IsFinal = ((int)SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionIsFinal, parmSubmissionIdFormId) > 0);
						SqlParameter[] parmIsFinal = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt), new SqlParameter("@formId", SqlDbType.VarChar, 10)};
						parmIsFinal[0].Value = submissionId;
						parmIsFinal[1].Value = formId;
						this.IsFinal = (((int)SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionIsFinal, parmIsFinal) > 0) ? 1 : 0);
					}

					if (formId == "498" || formId == "798") {
						SqlParameter[] parmLatest = new SqlParameter[] {new SqlParameter("@formId", SqlDbType.VarChar, 10), 
																		   new SqlParameter("@agencyId", SqlDbType.VarChar, 10), 
																		   new SqlParameter("@programId", SqlDbType.VarChar, 12), 
																		   new SqlParameter("@fiscalYear", SqlDbType.Int)
																	   };
						parmLatest[0].Value = formId;
						parmLatest[1].Value = reader["AgencyId"].ToString();
						parmLatest[2].Value = reader["ProgramId"].ToString();
						parmLatest[3].Value = Convert.ToInt32(reader["ForCYMonthFiscalYear"]);
						//this.LatestReport = (int)SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionLatest, parmLatest);						
                         object oCYmonthRevision= SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionLatest, parmLatest);
                         int latestCYMonthRevision;
                         if (oCYmonthRevision == DBNull.Value)
                         {
                             latestCYMonthRevision = 0;
                         }
                         else
                         {
                             latestCYMonthRevision = (int)oCYmonthRevision;
                         }
						this.LatestReport = new LatestReport(latestCYMonthRevision);
					}

					this.Estimated = (submissionId < 1000000000);
					this.Aggregated = false;

                    //FPRS Release 6.6 NDB CR1958
                    //CER 22414 Rel 6.6; Pai L; Purpose: add certifier information
                    //string certifierUserId = SubmissionService.GetSubmissionStatusUpdatedBy(submissionId, "C");
                    string certifierUserId = (string)SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionStatusUpdatedBy, new SqlParameter[] { new SqlParameter("@submissionId", submissionId), new SqlParameter("@statusId", "C") });

                    if (!String.IsNullOrEmpty(certifierUserId))
                    {
                        using (SqlDataReader reader2 = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlUser, new SqlParameter[] { new SqlParameter("@userId", certifierUserId) }))
                        {
                            if (reader2.Read())
                            {
                                this.Certifier = new User(certifierUserId, reader2["UserName"].ToString(), reader2["Email"].ToString());
                                this.Certifier.WorkPhone = reader2["WorkPhone"].ToString();

                            }
                        }
                    }
                }
            }

            
			
			//SubmissionData
			SqlParameter[] parmSubmissionData = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt), new SqlParameter("@formId", SqlDbType.VarChar, 10)};
			parmSubmissionData[0].Value = submissionId;
			parmSubmissionData[1].Value = formId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionDataTemplate, parmSubmissionData)) {
				while (reader.Read()) {
					SubmissionData submissionData = new SubmissionData((int)reader["RowOrder"], reader["RowNumber"].ToString());
					for (int i = 1; i <= 80; i++) {
						if (!reader.IsDBNull(1+i))
							submissionData.Column.Add(new SubmissionDataColumn(i, (decimal)reader.GetSqlDecimal(i+1)));
					}
					this.SubmissionData.Add(submissionData);
				}
			}

            if (HasSubmissionDataText(formId))
            {
                SqlParameter[] parmSubmissionDataTextNew = new SqlParameter[] { new SqlParameter("@submissionId", SqlDbType.BigInt), new SqlParameter("@formId", SqlDbType.VarChar, 10) };
                parmSubmissionDataTextNew[0].Value = submissionId;
                parmSubmissionDataTextNew[1].Value = formId;
                using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionDataTextfor425and778Template, parmSubmissionDataTextNew))
                {
                    while (reader.Read())
                    {
                        SubmissionData submissionDataText = new SubmissionData((int)reader["RowOrder"], reader["RowNumber"].ToString());
                        for (int i = 1; i <= 40; i++)
                        {
                            if (!reader.IsDBNull(1 + i))
                                submissionDataText.Column.Add(new SubmissionDataColumn(i, (string)reader.GetString(i + 1)));
                        }
                        this.SubmissionData.Add(submissionDataText);
                    }
                }
            }

			SqlParameter[] parmSubmissionDataText = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt), new SqlParameter("@formId", SqlDbType.VarChar, 10)};
			parmSubmissionDataText[0].Value = submissionId;
			parmSubmissionDataText[1].Value = formId;
			
				using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionDataTextTemplate, parmSubmissionDataText)) 
				{
					while (reader.Read()) 
					{
						SubmissionData submissionDataText = new SubmissionData((int) reader["RowOrder"], reader["RowNumber"].ToString());
						for (int i = 1; i <= 40; i++) 
						{
							if (!reader.IsDBNull(1 + i))
								submissionDataText.Column.Add(new SubmissionDataColumn(i, (string)reader.GetString(i+1)));							
						}
					
					this.SubmissionData.Add(submissionDataText);
				}
			}
			
			//}
			

			//SubmissionDataRow
			/*SqlParameter[] parmSubmissionDataRow = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt), new SqlParameter("@formId", SqlDbType.VarChar, 10)};
			parmSubmissionDataRow[0].Value = submissionId;
			parmSubmissionDataRow[1].Value = formId;*/

			SqlParameter[] parmSubmissionDataRow = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt), new SqlParameter("@formId", SqlDbType.VarChar, 10)};//, new SqlParameter("@forCYMonth", SqlDbType.Int)};
			parmSubmissionDataRow[0].Value = submissionId;
			parmSubmissionDataRow[1].Value = formId;
			//parmSubmissionDataRow[2].Value = this.Time.ForCYMonth.TimeId;

			//if (HasSubmissionDataRow(formId) == true) {
            if (formId == "46" || formId == "152" || formId == "153" || formId == "250" || formId == "583" || formId == "388A" || formId == "101" || formId == "292" || formId.ToUpper() == "FBCI" || formId.ToUpper() == "BFDLA" || formId.ToUpper() == "46PR" || formId.ToUpper() == "388APR" || formId.ToUpper() == "388AMI")
            {
				string sqlSubmissionDataRowTemplate;				
				if (formId == "152" || formId == "153") {
					string TempSQL = SubmissionSql.SqlSubmissionDataRowTemplateCommodity;

					string X = TempSQL.Replace("$PROGRAMID$", "'" + this.Program.ProgramId + "'");
					string Y = X.Replace("$TIMEID$", "'" + this.Time.ForCYMonth.TimeId.ToString() + "'");
					sqlSubmissionDataRowTemplate = Y;
				} 
				else if (formId == "583") {
                    sqlSubmissionDataRowTemplate = SubmissionSql.SqlSubmissionDataRowTemplateET.Replace("@forCYMonth",this.ForCYMonth.TimeId.ToString());
                    
				} 

				else if (formId == "388A" || formId == "BFDLA"||formId=="388APR"|| formId == "388AMI") 
				{
					sqlSubmissionDataRowTemplate = SubmissionSql.SqlSubmissionDataRowTemplateAgency;
				} 
				else if (formId == "101") 
				{
					sqlSubmissionDataRowTemplate = SubmissionSql.SqlSubmissionDataRowTemplateAgency101;
				}
				else if (formId == "BFDLA") 
				{
					sqlSubmissionDataRowTemplate = SubmissionSql.SqlSubmissionDataRowTemplateAgency;
				} 
				///CER#1532; Changed By: MAbuAmara; Purpose: form292B excel report; List of other components affected: SubmissionItem.cs, SubmissionSql.cs
	           
				else if (formId == "292") 
				{
					sqlSubmissionDataRowTemplate = SubmissionSql.SqlSubmissionDataRowTemplate292;
				} 

				else 
				{
					sqlSubmissionDataRowTemplate = SubmissionSql.SqlSubmissionDataRowTemplate;
				}

				int sortOrder=0;

				// FPRS Release 5.18 Added Shanyu Zheng on 07/01/2011
				// FormId 'BFDLA' added
				if (formId == "BFDLA")
				{
					using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionDataRowTemplate, parmSubmissionDataRow))
					{
						while (reader.Read())
						{
							sortOrder += 1;
							string address = reader["Address1"].ToString();
							//+ "," + reader["Address2"].ToString() + "," + reader["Address3"].ToString() + "," + reader["Address4"].ToString();
							//if (reader["Address2"].ToString() != "" ) {address = address + "," + reader["Address2"].ToString();}
							//if (reader["Address3"].ToString() != "") { address = address + "," + reader["Address3"].ToString(); }
							//if (reader["Address4"].ToString() != "") { address = address + "," + reader["Address4"].ToString(); }
							string zipCode = reader["zip"].ToString().Substring(0,5);
							string zipPlus = "";
							if (reader["zip"].ToString().Length == 9) {zipPlus = reader["zip"].ToString().Substring(5, 4); }
							SubmissionData submissionData = new SubmissionData(sortOrder, (int)reader["RowOrder"], 0, reader["RowNumber"].ToString(), reader.GetSqlString(2).ToString(), reader.GetSqlString(3).ToString(), reader["Description1"].ToString(), reader["Description2"].ToString(), address, reader["City"].ToString(), zipCode, zipPlus);

							for (int i = 1; i <= 40; i++)
							{
								if (!reader.IsDBNull(3 + i))
									submissionData.Column.Add(new SubmissionDataColumn(i, (decimal)reader.GetSqlDecimal(i + 3)));
							}
							this.SubmissionData.Add(submissionData);
						}
					}
				}
				else
				{
					using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionDataRowTemplate, parmSubmissionDataRow))
					{
						while (reader.Read())
						{
							sortOrder += 1;
							///CER#2109-02; Changed By: EWu; Purpose: form292A excel report; List of other components affected: SubmissionItem.cs, SubmissionSql.cs, SubmissionService.cs
							///CER#2110-02; Changed By: EWu; Purpose: form292B excel report; List of other components affected: SubmissionItem.cs, SubmissionSql.cs, SubmissionService.cs
							SubmissionData submissionData = new SubmissionData(sortOrder, (int)reader["RowOrder"], 0, reader["RowNumber"].ToString(), reader.GetSqlString(2).ToString(), reader.GetSqlString(3).ToString(), reader["Description1"].ToString(), reader["Description2"].ToString());

							for (int i = 1; i <= 40; i++)
							{
								if (!reader.IsDBNull(3 + i))
									submissionData.Column.Add(new SubmissionDataColumn(i, (decimal)reader.GetSqlDecimal(i + 3)));
							}
							this.SubmissionData.Add(submissionData);
						}
					}
				}
							
				
			}
			//Columns46
			SqlParameter[] parmColumns46 = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt)};
			parmColumns46[0].Value = submissionId;
			if (formId == "46") {
				using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionDataRow46Column, parmColumns46)) {
					while (reader.Read()) {
						Column46 col = new Column46(reader.GetString(0), reader.GetString(1), DisplayService.getProgramDisplay(reader.GetString(1)), reader.GetString(2));
						this.Columns46.Add(col);
					}
				}
			}

            #region FNS-46 (PR)
            //CR 1994 Release 6.5 - Shanyu Zheng
            SqlParameter[] parmColumns46PR = new SqlParameter[] { new SqlParameter("@submissionId", SqlDbType.BigInt) };
            parmColumns46PR[0].Value = submissionId;
            if (formId == "46PR")
            {
                using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionDataRow46PRColumn, parmColumns46PR))
                {
                    while (reader.Read())
                    {
                        Column46PR col = new Column46PR(reader.GetString(0), reader.GetString(1), DisplayService.getProgramDisplay(reader.GetString(1)), reader.GetString(2));
                        this.Columns46PR.Add(col);
                    }
                }
            }
            #endregion

			//form FBCI DataTextRow
			if (formId == "FBCI") 
			{
				SqlParameter[] parmSubmissionDataTextRow = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt), new SqlParameter("@formId", SqlDbType.VarChar, 10)};//, new SqlParameter("@forCYMonth", SqlDbType.Int)};
				parmSubmissionDataTextRow[0].Value = submissionId;
				parmSubmissionDataTextRow[1].Value = formId;

				string sqlSubmissionDataTextRowTemplate = SubmissionSql.SqlSubmissionDataTextRowTemplate;
				
				using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionDataTextRowTemplate, parmSubmissionDataTextRow)) 
				{
					while (reader.Read()) 
					{
						string lookupId = reader["LookupId"].ToString();
						int index=-1; 
						SubmissionData submissionData;
						for(int i = 0; i<this.SubmissionData.Count;i++)
							if (((SubmissionData)this.SubmissionData[i]).LookupId == lookupId)
							{
								index=i;
								break;
							}

						if (index <0) 
							submissionData = new SubmissionData((int)reader["RowOrder"], reader["RowNumber"].ToString(), reader.GetSqlString(2).ToString(), reader.GetSqlString(3).ToString(), reader["Description1"].ToString(), reader["Description2"].ToString());
						else 
							submissionData = (SubmissionData)this.SubmissionData[index];
						for (int i = 1; i <= 40; i++) 
						{
							if (!reader.IsDBNull(3+i))
								submissionData.Column.Add(new SubmissionDataColumn(i, reader.GetString(i+3)));
						}
						if (index <0 ) this.SubmissionData.Add(submissionData);
					}
				}				
			}
			
			//Submission DataRow and DataTextRow
			SqlParameter[] parmSubmissionRow = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt), new SqlParameter("@formId", SqlDbType.VarChar, 10), new SqlParameter("@forCYMonth", SqlDbType.Int)};
			parmSubmissionRow[0].Value = submissionId;
			parmSubmissionRow[1].Value = formId;
            if (this.Time != null) 
            {
                if (this.Time.ForCYMonth != null)
                parmSubmissionRow[2].Value = this.Time.ForCYMonth.TimeId;
            }

			///<Summary>
			///<CER#>1834</CER#>
			///<ChangedBy>EWu</ChangedBy>
			///<Purpose>for form 759 excel report</Purpose>
			///<List of other components affected>SubmissionSql.cs;SubmissionItem.cs;form759_v200708.xsl</List of other components affected>
			///</Summary>
			string sqlSubmissionRowTemplate;
            string sqlSubmissionRowTemplate640; //CR2160 for form 640

			if (formId == "759") 
			{
				sqlSubmissionRowTemplate = SubmissionSql.SqlSubmissionRowTemplate759;
				
				int sortOrder=0;
				using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionRowTemplate, parmSubmissionRow)) 
				{
					while (reader.Read()) 
					{
						sortOrder+=1;
						//EWu: 0 for PageNumber
						SubmissionData submissionData = new SubmissionData(sortOrder,(int) reader["RowOrder"], 0, reader["RowNumber"].ToString(), reader.GetSqlString(2).ToString(), reader.GetSqlString(3).ToString(), reader["Description1"].ToString(), reader["Description2"].ToString());
						
						for (int i = 1; i <= 40; i++) 
						{
							if (!reader.IsDBNull(3 + i))
								submissionData.Column.Add(new SubmissionDataColumn(i, reader.GetString(i+3).ToString()));
										
							//GetSqlDecimal(i + 3)));
						}
						this.SubmissionData.Add(submissionData);
					}
				}
			}

				///CER#2109-02; Changed By: EWu; Purpose: form292A excel report; List of other components affected: SubmissionItem.cs, SubmissionSql.cs, SubmissionService.cs
                //CR2144
            else if (formId == "292A" || formId == "SFA" || formId == "742" || formId == "828" || formId == "874")
			{
				sqlSubmissionRowTemplate = SubmissionSql.SqlSubmissionRowTemplateNew;
				
				
				using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionRowTemplate, parmSubmissionDataRow)) 
				{

				{
					while (reader.Read()) 
					{
						newRowOrder=(int) reader["RowOrder"];
						if (newRowOrder != oldRowOrder) 
						{
							sortOrder=0;
							oldRowOrder=newRowOrder;
						}
						sortOrder+=1;

						//EWu: PageNumber added
						SubmissionData submissionData = new SubmissionData(sortOrder,(int) reader["RowOrder"], Convert.ToInt32( reader["PageNumber"]), reader["RowNumber"].ToString(), reader.GetSqlString(3).ToString(), reader.GetSqlString(4).ToString(), reader["Description1"].ToString(), reader["Description2"].ToString());

                        if (formId == "742" || formId == "874")
                        {
                            for (int i = 1; i <= 80; i++)
                            {
                                if (!reader.IsDBNull(3 + i))
                                    submissionData.Column.Add(new SubmissionDataColumn(i, reader.GetString(i + 3).ToString()));
                            }
                        }
                        else
                        {
                            for (int i = 1; i <= 40; i++)
                            {
                                if (!reader.IsDBNull(3 + i))
                                    submissionData.Column.Add(new SubmissionDataColumn(i, reader.GetString(i + 3).ToString()));

                                //GetSqlDecimal(i + 3)));
                            }
                        }
						this.SubmissionData.Add(submissionData);
					}
				}
				}
			}
            //CR2160 for form 640
            else if (formId == "640") 
            {
                if (this._tab640 == "A") //Tab A
                {
                    sqlSubmissionRowTemplate640 = SubmissionSql.SqlSubmissionRowTemplate640TabA;
                    using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionRowTemplate640, parmSubmissionRow))
                    {
                        while (reader.Read())
                        {
                            SubmissionData submissionData = new SubmissionData((int)reader["RowId"]);
                            for (int i = 1; i <= 37; i++)
                            {
                                if (!reader.IsDBNull(i))
                                {
                                    submissionData.Column.Add(new SubmissionDataColumn(i, reader.GetString(i).ToString()));
                                }
                            }
                            this.SubmissionData.Add(submissionData);
                        }
                    }
                }
                else if (this._tab640 == "B")  //Tab B
                {
                    sqlSubmissionRowTemplate640 = SubmissionSql.SqlSubmissionRowTemplate640TabB;
                    using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionRowTemplate640, parmSubmissionRow))
                    {
                        while (reader.Read())
                        {
                            SubmissionData submissionData = new SubmissionData((int)reader["RowId"]);
                            for (int i = 1; i <= 128; i++)
                            {
                                if (!reader.IsDBNull(i))
                                {
                                    submissionData.Column.Add(new SubmissionDataColumn(i, reader.GetString(i).ToString()));
                                }
                            }
                            this.SubmissionData.Add(submissionData);
                        }
                    }
                }
            }
				///CER#1532; Changed By: MAbuAmara; Purpose: form292B excel report; List of other components affected: SubmissionItem.cs, SubmissionSql.cs, SubmissionService.cs
			else if (formId == "292B")
			{
				sqlSubmissionRowTemplate = SubmissionSql.SqlSubmissionRowTemplateNew;
				
				int sortOrder=0;
				using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionRowTemplate, parmSubmissionDataRow)) 
				{
					while (reader.Read()) 
					{
						sortOrder+=1;
						//EWu: PageNumber added
						SubmissionData submissionData = new SubmissionData(sortOrder,(int) reader["RowOrder"], Convert.ToInt32( reader["PageNumber"]), reader["RowNumber"].ToString(), reader.GetSqlString(3).ToString(), reader.GetSqlString(4).ToString(), reader["Description1"].ToString(), reader["Description2"].ToString());
						
						for (int i = 1; i <= 40; i++) 
						{
							if (!reader.IsDBNull(3 + i))
								submissionData.Column.Add(new SubmissionDataColumn(i, reader.GetString(i+3).ToString()));
										
							//GetSqlDecimal(i + 3)));
						}
						this.SubmissionData.Add(submissionData);
					}
				}
			}


		}

		public void LoadFormView(long submissionId, string formId) {

			StringBuilder sqlSubmission = new StringBuilder(SubmissionSql.SqlSubmission);
			sqlSubmission.Replace("$TSUBMISSION$", (submissionId > 1000000000) ? SqlAccess.SqlDB_FormView + ".dbo.[TSubmission" + formId + "]": SqlAccess.SqlDB_FormView + ".dbo.TSubmissionEstimate");

			SqlParameter[] parmSubmissionId = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt)};
			parmSubmissionId[0].Value = submissionId;

			this.SubmissionId = submissionId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmission.ToString(), parmSubmissionId)) {
				while (reader.Read()) {
					this.Program = new Program(reader["ProgramId"].ToString(), reader["ProgramDescription"].ToString(), reader["MainProgramId"].ToString(), reader["BenefitId"].ToString());
					this.Form = new Form(reader["FormId"].ToString().Trim(), (int)reader["Version"], reader["FormDescription"].ToString());
					
					this.Geographic = new Geographic(NdbConstant.LocationAgency);
                    this.Geographic.Agency = new Agency(reader["AgencyId"].ToString().Trim(), reader["StateId"].ToString().Trim(), reader["StateCode"].ToString().Trim(), reader["StateName"].ToString().Trim(), reader["AgencyName"].ToString(), reader["AgencyShortName"].ToString(), 
						reader["Address1"].ToString(), reader["Address2"].ToString(), reader["Address3"].ToString(), reader["Address2"].ToString(), 
						reader["City"].ToString(), reader["State"].ToString(), reader["Zip"].ToString(), reader["PhoneNumber"].ToString(), reader["FaxNumber"].ToString(),
						reader["AgencyParent"].ToString().Trim(),reader["DUNSNumber"].ToString()
						);

					this.Time = new Time(NdbConstant.TimeMonth);
					this.Time.ForCYMonth = new CYMonth((int)reader["ForCYMonth"], reader["ForCYMonthDescription"].ToString(), 
						(short)reader["ForCYMonthFiscalYear"], (short)reader["ForCYMonthCalendarYear"],
						(byte)reader["ForCYMonthFiscalQuarter"], (byte)reader["ForCYMonthCalendarQuarter"], 
						(byte)reader["ForCYMonthFiscalMonth"], (byte)reader["ForCYMonthCalendarMonth"]
						);
					this.Time.OnCYMonth = new CYMonth((int)reader["OnCYMonth"], reader["OnCYMonthDescription"].ToString(), 
						(short)reader["OnCYMonthFiscalYear"], (short)reader["OnCYMonthCalendarYear"], 
						(byte)reader["OnCYMonthFiscalQuarter"], (byte)reader["OnCYMonthCalendarQuarter"], 
						(byte)reader["OnCYMonthFiscalMonth"], (byte)reader["OnCYMonthCalendarMonth"] 
						);

					//For compat with previous version
                    this.Agency = new Agency(reader["AgencyId"].ToString().Trim(), reader["StateId"].ToString().Trim(), reader["StateCode"].ToString().Trim(), reader["StateName"].ToString().Trim(), reader["AgencyName"].ToString(), reader["AgencyShortName"].ToString(), 
						reader["Address1"].ToString(), reader["Address2"].ToString(), reader["Address3"].ToString(), reader["Address2"].ToString(), 
						reader["City"].ToString(), reader["State"].ToString(), reader["Zip"].ToString(), reader["PhoneNumber"].ToString(), reader["FaxNumber"].ToString(),
						reader["AgencyParent"].ToString().ToUpper(),reader["DUNSNumber"].ToString()
						);
					this.DistributionAgency = new DistributionAgency(reader["AgencyId"].ToString(), 0, 0);  //CR 2468
                    /*
                    * CR1891 for future release
                   if (this.Time.ForCYMonth.TimeId < 201107)
                   {
                       this.DistributionAgency = new DistributionAgency(reader["DistributionAgencyId"].ToString());
                   }
                   else
                   {
                       this.DistributionAgency = new DistributionAgency(reader["AgencyId"].ToString().Trim(), 0, 0);
                   }
                    */
					this.ForCYMonth = new CYMonth((int)reader["ForCYMonth"], reader["ForCYMonthDescription"].ToString(), 
						(short)reader["ForCYMonthFiscalYear"], (short)reader["ForCYMonthCalendarYear"],
						(byte)reader["ForCYMonthFiscalQuarter"], (byte)reader["ForCYMonthCalendarQuarter"], 
						(byte)reader["ForCYMonthFiscalMonth"], (byte)reader["ForCYMonthCalendarMonth"]
						);
					this.OnCYMonth = new CYMonth((int)reader["OnCYMonth"], reader["OnCYMonthDescription"].ToString(), 
						(short)reader["OnCYMonthFiscalYear"], (short)reader["OnCYMonthCalendarYear"], 
						(byte)reader["OnCYMonthFiscalQuarter"], (byte)reader["OnCYMonthCalendarQuarter"], 
						(byte)reader["OnCYMonthFiscalMonth"], (byte)reader["OnCYMonthCalendarMonth"] 
						);


					this.SubmissionStatus = new SubmissionStatus(reader["StatusId"].ToString(), reader["StatusDescription"].ToString());
					//this.SubmissionType = new SubmissionType(reader["SubmissionTypeId"].ToString(), reader["SubmissionTypeDescription"].ToString());
					this.SubmissionType = new SubmissionType(reader["SubmissionTypeId"].ToString(), reader["SubmissionTypeDescription"].ToString(), reader["SubmissionTypeName"].ToString());
					if (reader["LetterOfCreditNumber"].ToString().Trim().Length > 0)
						this.LetterOfCredit = new LetterOfCredit(reader["LetterOfCreditNumber"].ToString().Trim(), (int)reader["LOCCYMonthStart"], (int)reader["LOCCYMonthEnd"]);

					this.Revision = (int)reader["Revision"];
					this.Note = reader["Note"].ToString().Trim();
					this.SignDate = reader["SignDate"].ToString().Length>0?((System.DateTime)reader["SignDate"]).ToShortDateString():"";
					this.StampDate = reader["StampDate"].ToString().Length>0?((System.DateTime)reader["StampDate"]).ToShortDateString():"";
					this.ProcessDate = reader["ProcessDate"].ToString().Length>0?((System.DateTime)reader["ProcessDate"]).ToShortDateString():"";
					this.LastUpdateUser = new User(reader["LastUpdateUserId"].ToString(), reader["UserName"].ToString(), reader["Email"].ToString(), reader["UserAgencyId"].ToString());
					this.UpdateDateTime = reader["UpdateDateTime"].ToString().Length>0?((System.DateTime)reader["UpdateDateTime"]).ToString(NdbConfiguration.DateTimeFormat):"";
					
					this.TotalRevision=GetMaxRevision(this.Agency.AgencyId, this.Program.ProgramId, this.Form.FormId, (int) reader["ForCYMonth"], (int) reader["OnCYMonth"], reader["SubmissionTypeId"].ToString());

					///CER#2110-02; Changed By: EWu; Purpose: form292B excel report; List of other components affected: SubmissionItem.cs, SubmissionSql.cs, SubmissionService.cs
					if (this.Form.FormId=="292A" || this.Form.FormId=="292B")
					{
						this.MaxPage=GetSubmissionMaxPage292A_B(this.SubmissionId,this.Form.FormId);
					}
					else
					{
						this.MaxPage=0;
					}


                    if (formId == "13" || formId == "269CN" || formId == "269FS" || formId == "269L" || formId == "269S" || formId == "269WIC" || formId == "665" || formId == "667" || formId == "425" || formId == "777" || formId == "777SAE" || formId == "778")
                    {
						//this.IsFinal = IsFinal(submissionId, formId);
						//this.IsFinal = ((int)SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionIsFinal, parmSubmissionIdFormId) > 0);
						SqlParameter[] parmIsFinal = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt), new SqlParameter("@formId", SqlDbType.VarChar, 10)};
						parmIsFinal[0].Value = submissionId;
						parmIsFinal[1].Value = formId;
						this.IsFinal = (((int)SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionIsFinalFormView(), parmIsFinal) > 0) ? 1 : 0);
					}

					if (formId == "498" || formId == "798") {
						SqlParameter[] parmLatest = new SqlParameter[] {new SqlParameter("@formId", SqlDbType.VarChar, 10), 
																		   new SqlParameter("@agencyId", SqlDbType.VarChar, 10), 
																		   new SqlParameter("@programId", SqlDbType.VarChar, 12), 
																		   new SqlParameter("@fiscalYear", SqlDbType.Int)
																	   };
						parmLatest[0].Value = formId;
						parmLatest[1].Value = reader["AgencyId"].ToString();
						parmLatest[2].Value = reader["ProgramId"].ToString();
						parmLatest[3].Value = Convert.ToInt32(reader["ForCYMonthFiscalYear"]);
						//this.LatestReport = (int)SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionLatest, parmLatest);
						int latestCYMonthRevision = (int)SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionLatestFormView(), parmLatest);
						this.LatestReport = new LatestReport(latestCYMonthRevision);
					}

					this.Estimated = (submissionId < 1000000000);
					this.Aggregated = false;

                    //FPRS Release 6.6 NDB CR1958
                    //CER 22414 Rel 6.6; Pai L; Purpose: add certifier information
                    //string certifierUserId = SubmissionService.GetSubmissionStatusUpdatedBy(submissionId, "C");
                    string certifierUserId = (string)SqlAccess.ExecuteScalar(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionStatusUpdatedBy, new SqlParameter[] { new SqlParameter("@submissionId", submissionId), new SqlParameter("@statusId", "C") });

                    if (!String.IsNullOrEmpty(certifierUserId))
                    {
                        using (SqlDataReader reader2 = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlUser, new SqlParameter[] { new SqlParameter("@userId", certifierUserId) }))
                        {
                            if (reader2.Read())
                            {
                                this.Certifier = new User(certifierUserId, reader2["UserName"].ToString(), reader2["Email"].ToString());
                                this.Certifier.WorkPhone = reader2["WorkPhone"].ToString();

                            }
                        }
                    }
                }
            }

			//SubmissionData
			SqlParameter[] parmSubmissionData = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt), new SqlParameter("@formId", SqlDbType.VarChar, 10)};
			parmSubmissionData[0].Value = submissionId;
			parmSubmissionData[1].Value = formId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionDataTemplateFormView(), parmSubmissionData)) {
				while (reader.Read()) {
					SubmissionData submissionData = new SubmissionData((int)reader["RowOrder"], reader["RowNumber"].ToString());
					for (int i = 1; i <= 80; i++) {
						if (!reader.IsDBNull(1+i))
							submissionData.Column.Add(new SubmissionDataColumn(i, (decimal)reader.GetSqlDecimal(i+1)));
					}
					this.SubmissionData.Add(submissionData);
				}
			}

            if (HasSubmissionDataText(formId))
            {
                SqlParameter[] parmSubmissionDataTextNew = new SqlParameter[] { new SqlParameter("@submissionId", SqlDbType.BigInt), new SqlParameter("@formId", SqlDbType.VarChar, 10) };
                parmSubmissionDataTextNew[0].Value = submissionId;
                parmSubmissionDataTextNew[1].Value = formId;
                using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionDataTextfor425and778Template, parmSubmissionDataTextNew))
                {
                    while (reader.Read())
                    {
                        SubmissionData submissionDataText = new SubmissionData((int)reader["RowOrder"], reader["RowNumber"].ToString());
                        for (int i = 1; i <= 40; i++)
                        {
                            if (!reader.IsDBNull(1 + i))
                                submissionDataText.Column.Add(new SubmissionDataColumn(i, (string)reader.GetString(i + 1)));
                        }
                        this.SubmissionData.Add(submissionDataText);
                    }
                }
            }
			SqlParameter[] parmSubmissionDataText = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt), new SqlParameter("@formId", SqlDbType.VarChar, 10)};
			parmSubmissionDataText[0].Value = submissionId;
			parmSubmissionDataText[1].Value = formId;
			using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionDataTextTemplateFormView(), parmSubmissionDataText)) {
				while (reader.Read()) {
					SubmissionData submissionDataText = new SubmissionData((int) reader["RowOrder"], reader["RowNumber"].ToString());
					for (int i = 1; i <= 40; i++) {
						if (!reader.IsDBNull(1 + i))
							submissionDataText.Column.Add(new SubmissionDataColumn(i, (string)reader.GetString(i+1)));							
					}
					this.SubmissionData.Add(submissionDataText);
				}
			}

			//SubmissionDataRow
			SqlParameter[] parmSubmissionDataRow = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt), new SqlParameter("@formId", SqlDbType.VarChar, 10)};
			parmSubmissionDataRow[0].Value = submissionId;
			parmSubmissionDataRow[1].Value = formId;
			//if (HasSubmissionDataRow(formId) == true) {
            if (formId == "46" || formId == "152" || formId == "153" || formId == "250" || formId == "583" || formId == "388A" || formId == "101" || formId == "292" || formId.ToUpper() == "46PR" || formId.ToUpper() == "388APR" || formId.ToUpper() == "388AMI")
            {
				string sqlSubmissionDataRowTemplate;
				if (formId == "388A" || formId == "101"||formId=="388APR" || formId == "388AMI") 
				{
					sqlSubmissionDataRowTemplate = SubmissionSql.SqlSubmissionDataRowTemplateAgencyFormView();
				} 
				else if (formId == "152" || formId == "153") 
				{
					//sqlSubmissionDataRowTemplate = SubmissionSql.SqlSubmissionDataRowTemplateCommodityFormView();
					string TempSQL = SubmissionSql.SqlSubmissionDataRowTemplateCommodityFormView();

					string X = TempSQL.Replace("$PROGRAMID$", "'" + this.Program.ProgramId + "'");
					string Y = X.Replace("$TIMEID$", "'" + this.Time.ForCYMonth.TimeId.ToString() + "'");
					sqlSubmissionDataRowTemplate = Y;
				} 
				else if (formId == "583") 
				{
                    
                    sqlSubmissionDataRowTemplate = SubmissionSql.SqlSubmissionDataRowTemplateETFormView().Replace("@forCYMonth", this.ForCYMonth.TimeId.ToString());
                     
                    //sqlSubmissionDataRowTemplate = SubmissionSql.SqlSubmissionDataRowTemplateETFormView();
				} 
				
				else if (formId == "292") 
				{
					sqlSubmissionDataRowTemplate = SubmissionSql.SqlSubmissionDataRowTemplate292;
				} 
				
				else 
				{
					sqlSubmissionDataRowTemplate = SubmissionSql.SqlSubmissionDataRowTemplateFormView();
				}
				int sortOrder=0;
					using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionDataRowTemplate, parmSubmissionDataRow)) 
					{
						while (reader.Read()) 
						{
							sortOrder+=1;
							//SubmissionData submissionData = new SubmissionData((int)reader["RowOrder"], reader["RowNumber"].ToString(), reader.GetSqlString(2).ToString(), reader.GetSqlString(3).ToString(), reader["Description1"].ToString(), reader["Description2"].ToString());
							SubmissionData submissionData = new SubmissionData(sortOrder, (int) reader["RowOrder"], 0, reader["RowNumber"].ToString(), reader.GetSqlString(2).ToString(), reader.GetSqlString(3).ToString(), reader["Description1"].ToString(), reader["Description2"].ToString());
							for (int i = 1; i <= 40; i++) 
							{
								if (!reader.IsDBNull(3+i))
									submissionData.Column.Add(new SubmissionDataColumn(i, (decimal)reader.GetSqlDecimal(i+3)));
							}
							this.SubmissionData.Add(submissionData);
						}
					}
				
				}

			//Columns46
			SqlParameter[] parmColumns46 = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt)};
			parmColumns46[0].Value = submissionId;
			if (formId == "46") {
				using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionDataRow46ColumnFormView(), parmColumns46)) {
					while (reader.Read()) {
						Column46 col = new Column46(reader.GetString(0), reader.GetString(1), DisplayService.getProgramDisplay(reader.GetString(1)), reader.GetString(2));
						this.Columns46.Add(col);
					}
				}
			}

            #region FNS-46 (PR)
            //CR 1994 Release 6.5 - Shanyu Zheng
            SqlParameter[] parmColumns46PR = new SqlParameter[] { new SqlParameter("@submissionId", SqlDbType.BigInt) };
            parmColumns46PR[0].Value = submissionId;
            if (formId == "46PR")
            {
                using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionDataRow46PRColumn, parmColumns46PR))
                {
                    while (reader.Read())
                    {
                        Column46PR col = new Column46PR(reader.GetString(0), reader.GetString(1), DisplayService.getProgramDisplay(reader.GetString(1)), reader.GetString(2));
                        this.Columns46PR.Add(col);
                    }
                }
            }
            #endregion

			if (formId == "FBCI") {
				SqlParameter[] parmSubmissionDataTextRow = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt), new SqlParameter("@formId", SqlDbType.VarChar, 10)};//, new SqlParameter("@forCYMonth", SqlDbType.Int)};
				parmSubmissionDataTextRow[0].Value = submissionId;
				parmSubmissionDataTextRow[1].Value = formId;

				string sqlSubmissionDataTextRowTemplate = SubmissionSql.SqlSubmissionDataTextRowTemplate;
				using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionDataTextRowTemplate, parmSubmissionDataTextRow)) {
					while (reader.Read()) {
						string lookupId = reader["LookupId"].ToString();
						int index=-1; 
						SubmissionData submissionData;
						for(int i = 0; i<this.SubmissionData.Count;i++)
							if (((SubmissionData)this.SubmissionData[i]).LookupId == lookupId){
								index=i;
								break;
							}

						if (index <0) 
							submissionData = new SubmissionData((int)reader["RowOrder"], reader["RowNumber"].ToString(), reader.GetSqlString(2).ToString(), reader.GetSqlString(3).ToString(), reader["Description1"].ToString(), reader["Description2"].ToString());
						else 
							submissionData = (SubmissionData)this.SubmissionData[index];
						for (int i = 1; i <= 40; i++) {
							if (!reader.IsDBNull(3+i))
								submissionData.Column.Add(new SubmissionDataColumn(i, reader.GetString(i+3)));
						}
						if (index <0 ) this.SubmissionData.Add(submissionData);
					}
				}				
			}	
			
			//Submission DataRow and DataTextRow
			SqlParameter[] parmSubmissionRow = new SqlParameter[] {new SqlParameter("@submissionId", SqlDbType.BigInt), new SqlParameter("@formId", SqlDbType.VarChar, 10), new SqlParameter("@forCYMonth", SqlDbType.Int)};
			parmSubmissionRow[0].Value = submissionId;
			parmSubmissionRow[1].Value = formId;
            if (this.Time != null)
            {
                if (this.Time.ForCYMonth != null)
                    parmSubmissionRow[2].Value = this.Time.ForCYMonth.TimeId;
            }
            
			///<Summary>
			///<CER#>1834</CER#>
			///<ChangedBy>EWu</ChangedBy>
			///<Purpose>for form 759 excel report</Purpose>
			///<List of other components affected>SubmissionSql.cs;SubmissionItem.cs;form759_v200708.xsl</List of other components affected>
			///</Summary>
			string sqlSubmissionRowTemplate;
            string sqlSubmissionRowTemplate640;
			if (formId == "759") 
			{
				sqlSubmissionRowTemplate = SubmissionSql.SqlSubmissionRowTemplate759;
				
				int sortOrder=0;
				using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionRowTemplate, parmSubmissionRow)) 
				{
					while (reader.Read()) 
					{
						sortOrder+=1;
						//EWu: 0 for PageNumber
						SubmissionData submissionData = new SubmissionData(sortOrder,(int) reader["RowOrder"], 0, reader["RowNumber"].ToString(), reader.GetSqlString(2).ToString(), reader.GetSqlString(3).ToString(), reader["Description1"].ToString(), reader["Description2"].ToString());
						
						for (int i = 1; i <= 40; i++) 
						{
							if (!reader.IsDBNull(3 + i))
								submissionData.Column.Add(new SubmissionDataColumn(i, reader.GetString(i+3).ToString()));
										
							//GetSqlDecimal(i + 3)));
						}
						this.SubmissionData.Add(submissionData);
					}
				}
			}

				//CER#2109-02; Changed By: EWu; Purpose: form292A excel report; List of other components affected: SubmissionItem.cs, SubmissionSql.cs, SubmissionService.cs

            else if (formId == "292A" || formId == "SFA" || formId == "742" || formId == "828" || formId == "874")
			{
				sqlSubmissionRowTemplate = SubmissionSql.SqlSubmissionRowTemplateNew;
				
				
				using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionRowTemplate, parmSubmissionDataRow)) 
				{

				{
					while (reader.Read())
                    {
                        newRowOrder = (int)reader["RowOrder"];
                        if (newRowOrder != oldRowOrder)
                        {
                            sortOrder = 0;
                            oldRowOrder = newRowOrder;
                        }
                        sortOrder += 1;

                        //EWu: PageNumber added
                        SubmissionData submissionData = new SubmissionData(sortOrder, (int)reader["RowOrder"], Convert.ToInt32(reader["PageNumber"]), reader["RowNumber"].ToString(), reader.GetSqlString(3).ToString(), reader.GetSqlString(4).ToString(), reader["Description1"].ToString(), reader["Description2"].ToString());
                        if (formId == "742" || formId == "874")
                        {
                            for (int i = 1; i <= 80; i++)
                            {
                                if (!reader.IsDBNull(3 + i))
                                    submissionData.Column.Add(new SubmissionDataColumn(i, reader.GetString(i + 3).ToString()));
                            }
                        }
                        {
                            for (int i = 1; i <= 40; i++)
                            {
                                if (!reader.IsDBNull(3 + i))
                                    submissionData.Column.Add(new SubmissionDataColumn(i, reader.GetString(i + 3).ToString()));

                                //GetSqlDecimal(i + 3)));
                            }
                        }
                        this.SubmissionData.Add(submissionData);
                    }
				}
				}
			}

            else if (formId == "640") //CR2160 for form 640
            {
                if (this._tab640 == "A") //Tab A
                {
                    sqlSubmissionRowTemplate640 = SubmissionSql.SqlSubmissionRowTemplate640TabA;
                    using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionRowTemplate640, parmSubmissionRow))
                    {
                        while (reader.Read())
                        {
                            SubmissionData submissionData = new SubmissionData((int)reader["RowId"]);
                            for (int i = 1; i <= 37; i++)
                            {
                                if (!reader.IsDBNull(i))
                                {
                                    submissionData.Column.Add(new SubmissionDataColumn(i, reader.GetString(i).ToString()));
                                }
                            }
                            this.SubmissionData.Add(submissionData);
                        }
                    }
                }
                else if (this._tab640 == "B")  //Tab B
                {
                    sqlSubmissionRowTemplate640 = SubmissionSql.SqlSubmissionRowTemplate640TabB;
                    using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionRowTemplate640, parmSubmissionRow))
                    {
                        while (reader.Read())
                        {
                            SubmissionData submissionData = new SubmissionData((int)reader["RowId"]);
                            for (int i = 1; i <= 128; i++)
                            {
                                if (!reader.IsDBNull(i))
                                {
                                    submissionData.Column.Add(new SubmissionDataColumn(i, reader.GetString(i).ToString()));
                                }
                            }
                            this.SubmissionData.Add(submissionData);
                        }
                    }
                }
            }
				//CER#1532; Changed By: MAbuAmara; Purpose: form292B excel report; List of other components affected: SubmissionItem.cs, SubmissionSql.cs, SubmissionService.cs
			else if (formId == "292B")
			{  
				sqlSubmissionRowTemplate = SubmissionSql.SqlSubmissionRowTemplateNew;
				
				int sortOrder=0;
				using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionRowTemplate, parmSubmissionDataRow)) 
				{
					while (reader.Read()) 
					{
						sortOrder+=1;
						//EWu: PageNumber added
						SubmissionData submissionData = new SubmissionData(sortOrder,(int) reader["RowOrder"], Convert.ToInt32( reader["PageNumber"]), reader["RowNumber"].ToString(), reader.GetSqlString(3).ToString(), reader.GetSqlString(4).ToString(), reader["Description1"].ToString(), reader["Description2"].ToString());
						
						for (int i = 1; i <= 40; i++) 
						{
							if (!reader.IsDBNull(3 + i))
								submissionData.Column.Add(new SubmissionDataColumn(i, reader.GetString(i+3).ToString()));
										
							//GetSqlDecimal(i + 3)));
						}
						this.SubmissionData.Add(submissionData);
					}
				}
			}

		}

		public void LoadAggregate(string programId, string formId, string timeId, string locationId) {

			this.Aggregated = true;
			this.Program = new Program(programId);
			this.Form = new Form(formId, GetCYMonth(timeId));

			string locationLevel = GetLocationLevel(locationId);
			this.Geographic = new Geographic(locationLevel);
			if (locationLevel == NdbConstant.LocationAgency) {
				this.Geographic.Agency = new Agency(locationId);
			} 
			else if (locationLevel == NdbConstant.LocationState) {
				this.Geographic.State = new State(locationId);
			} 
			else if (locationLevel == NdbConstant.LocationRegion) {
				this.Geographic.Region = new Region(locationId);
			} 
			else {
				this.Geographic.US = new US();
			}

			this.Time = new Time(GetTimeLevel(timeId));
			this.Time.ForCYMonth = new CYMonth(GetCYMonth(timeId));

			//SubmissionData
			SqlParameter[] parmData = new SqlParameter[] {new SqlParameter("@programId", SqlDbType.VarChar, 12), 
															 new SqlParameter("@formId", SqlDbType.VarChar, 10), 
															 new SqlParameter("@timeId", SqlDbType.VarChar, 6), 
															 new SqlParameter("@locationId", SqlDbType.VarChar, 10)
														 };
			parmData[0].Value = programId;
			parmData[1].Value = formId;
			parmData[2].Value = timeId;
			parmData[3].Value = locationId;

			//if (formId == "46" || formId == "152" || formId == "153" || formId == "250" || formId == "583") {
			string sqlSubmissionDataAggregateTemplate;
			if (formId == "152" || formId == "153") {
				sqlSubmissionDataAggregateTemplate = SubmissionSql.SqlSubmissionDataAggregateTemplateCommodity;
			} 
			else if (formId == "583") {
				sqlSubmissionDataAggregateTemplate = SubmissionSql.SqlSubmissionDataAggregateTemplateET;
			} 
			else {
				sqlSubmissionDataAggregateTemplate = SubmissionSql.SqlSubmissionDataAggregateTemplate;
			}
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sqlSubmissionDataAggregateTemplate, parmData)) {
				while (reader.Read()) {
					SubmissionData submissionData = new SubmissionData((int)reader["RowOrder"], reader["RowNumber"].ToString(), reader.GetSqlString(2).ToString(), reader.GetSqlString(3).ToString(), reader["Description1"].ToString(), reader["Description2"].ToString());
					for (int i = 1; i <= 40; i++) {
						if (!reader.IsDBNull(3+i))
							submissionData.Column.Add(new SubmissionDataColumn(i, (decimal)reader.GetSqlDecimal(i+3)));
					}
					this.SubmissionData.Add(submissionData);
				}
			}

			//}

			//Columns46
			SqlParameter[] parmColumns46 = new SqlParameter[] {new SqlParameter("@programId", SqlDbType.VarChar, 12), 
																  new SqlParameter("@formId", SqlDbType.VarChar, 10), 
																  new SqlParameter("@timeId", SqlDbType.VarChar, 6), 
																  new SqlParameter("@locationId", SqlDbType.VarChar, 10)
															  };
			parmColumns46[0].Value = programId;
			parmColumns46[1].Value = formId;
			parmColumns46[2].Value = timeId;
			parmColumns46[3].Value = locationId;
			if (formId == "46") {
				using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlSubmissionDataAggregate46Column, parmColumns46)) {
					while (reader.Read()) {
						Column46 col = new Column46(reader.GetString(0), reader.GetString(1), DisplayService.getProgramDisplay(reader.GetString(1)), reader.GetString(2));
						this.Columns46.Add(col);
					}
				}
			}
		}

		//For compat with PdbAggregate old version
		public void LoadAggregateAgency(string programId, string formId, string agencyId, int fiscalYear, int fiscalQuarter) {
			this.Aggregated = true;
			this.Program = new Program(programId);
			this.Form = new Form(formId, GetCYMonth(fiscalYear, fiscalQuarter));

			this.Geographic = new Geographic(NdbConstant.LocationAgency);
			this.Geographic.Agency = new Agency(agencyId);

			this.Time = new Time((fiscalQuarter == 0) ? NdbConstant.TimeYear : NdbConstant.TimeQuarter);
			this.Time.ForCYMonth = new CYMonth(GetCYMonth(fiscalYear, fiscalQuarter));
			//this.Time.ForTime = new ForTime(fiscalYear, fiscalQuarter);

			//For compat with previous version
			this.Agency = this.Geographic.Agency;
			this.ForCYMonth = this.Time.ForCYMonth;

			string sql;
			SqlParameter[] parms;
			if (fiscalQuarter == 0) {
				sql = SubmissionSql.SqlAggregateFormAgencyYearTemplate;
				parms = new SqlParameter[] {new SqlParameter("@programId", SqlDbType.VarChar, 12), 
											   new SqlParameter("@formId", SqlDbType.VarChar, 10), 
											   new SqlParameter("@agencyId", SqlDbType.VarChar, 10), 
											   new SqlParameter("@fiscalYear", SqlDbType.Int)
										   };
				parms[0].Value = programId;
				parms[1].Value = formId;
				parms[2].Value = agencyId;
				parms[3].Value = fiscalYear;
			} 
			else {
				sql = SubmissionSql.SqlAggregateFormAgencyQuarterTemplate;
				parms = new SqlParameter[] {new SqlParameter("@programId", SqlDbType.VarChar, 12), 
											   new SqlParameter("@formId", SqlDbType.VarChar, 10), 
											   new SqlParameter("@agencyId", SqlDbType.VarChar, 10), 
											   new SqlParameter("@fiscalYear", SqlDbType.Int), 
											   new SqlParameter("@fiscalQuarter", SqlDbType.Int)
										   };
				parms[0].Value = programId;
				parms[1].Value = formId;
				parms[2].Value = agencyId;
				parms[3].Value = fiscalYear;
				parms[4].Value = fiscalQuarter;
			}

			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms)) {
				while (reader.Read()) {
					SubmissionData submissionData = new SubmissionData((int)reader["RowOrder"], reader["RowNumber"].ToString());
					for (int i = 1; i <= 40; i++) {
						if (!reader.IsDBNull(1+i))
							submissionData.Column.Add(new SubmissionDataColumn(i, (decimal)reader.GetSqlDecimal(i+1)));
					}
					this.SubmissionData.Add(submissionData);
				}
			}

		}

		//CER#1532; Changed By: MAbuAmara; Purpose: form292B excel report; List of other components affected: SubmissionItem.cs, SubmissionSql.cs, SubmissionService.cs
		public static int GetSubmissionMaxPage292A_B(long submissionId, string formId) 
		{
			string sql = @"SELECT max(PageNumber) TotalPageNumber
					FROM FSubmissionRowTemplateNew(@submissionId, @formId)";
			
			SqlParameter[] parms = new SqlParameter[] {
			new SqlParameter("@submissionId", SqlDbType.Decimal), 
			new SqlParameter("@formId",SqlDbType.VarChar,10)										 
													  };
			parms[0].Value = submissionId;
			parms[1].Value = formId;
			
			Object s = SqlAccess.ExecuteScalar(con, CommandType.Text, sql, parms);
			if( s != DBNull.Value)
		    {
				return Convert.ToInt32(s);
			}
			else
			{
				return 0;
			}


			
		}


		private int GetCYMonth(string timeId) {
			//TODO: validate with regex
			if (timeId.Trim().Length == 4) {
				return (Convert.ToInt32(timeId) * 100 + 9);
			} 
			else if (timeId.Substring(4, 1).ToUpper() == "Q") {
				if (Convert.ToInt16(timeId.Substring(5,1)) == 1)
					return ((Convert.ToInt32(timeId.Substring(0, 4)) - 1) * 100 + 12);
				else
					return ((Convert.ToInt32(timeId.Substring(0, 4)) * 100) + ((Convert.ToInt16(timeId.Substring(5,1)) - 1) * 3));
			} 
			else {
				return Convert.ToInt32(timeId);
			}
		}

		//For compat with PdbAggregate old version
		private int GetCYMonth(int fiscalYear, int fiscalQuarter) {
			switch (fiscalQuarter) {
				case 0:
					return (fiscalYear * 100) + 9;
				case 1:
					return ((fiscalYear - 1) * 100) + 12;
				default:
					return (fiscalYear * 100) + ((fiscalQuarter - 1) * 3);
			}
		}

		private string GetTimeLevel(string timeId) {
			//TODO: validate with regex
			if (timeId.Trim().Length == 4) {
				return NdbConstant.TimeYear;
			} 
			else if (timeId.Substring(4, 1).ToUpper() == "Q") {
				return NdbConstant.TimeQuarter;
			} 
			else {
				return NdbConstant.TimeMonth;
			}
		}

		private string GetLocationLevel(string locationId) {
			//TODO: validate locationId
			long loc = Convert.ToInt64(locationId);
			if (loc == 0) {
				return NdbConstant.LocationUS;
			} 
			else if (loc < 0) {
				return NdbConstant.LocationRegion;
			} 
			else if (loc < 100) {
				return NdbConstant.LocationState;
			} 
			else {
				return NdbConstant.LocationAgency;
			}
		}

	}

	[XmlType(TypeName = "Program")]
	public class Program {
		[XmlAttribute] public string ProgramId;
		[XmlAttribute] public string Description;
		[XmlAttribute] public string MainProgram;
		[XmlAttribute] public string BenefitId;

		public Program() {}
		public Program(string programId, string description, string mainProgram, string benefitId) {
			this.ProgramId = programId;
			this.Description = description;
			this.MainProgram = mainProgram;
			this.BenefitId = benefitId;
		}

		public Program(string programId) {
			if (programId.ToUpper().Equals("FSP"))
			{
				this.ProgramId = "";
				this.Description ="";
				this.MainProgram =programId;
				this.BenefitId = "";
			}
			else if (programId.ToUpper().Equals("CA") ||programId.ToUpper().Equals("EB")||programId.ToUpper().Equals("FS")||programId.ToUpper().Equals("FP")||programId.ToUpper().Equals("GH")||programId.ToUpper().Equals("OP"))
			{
				this.ProgramId = "";
				this.Description = "";
				this.MainProgram = "SNAP";
				this.BenefitId = programId; 
			}
				else 
			{
				this.Load(programId);
			}
		}

		public void Load(string programId) {
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@programId", SqlDbType.VarChar, 12)};
			parms[0].Value = programId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlProgram, parms)) {
				while (reader.Read()) {
					this.ProgramId = programId;
					this.Description = reader["ProgramDescription"].ToString();
					this.MainProgram = reader["MainProgramId"].ToString();
					this.BenefitId = reader["BenefitId"].ToString();
				}
			}
		}
	}

	public class Form {
		[XmlAttribute] public string FormId;
		[XmlAttribute] public int Version;
		[XmlAttribute] public string Description;

		public Form() {}
		public Form(string formId) {
			this.Load(formId);
		}
		public Form(string formId, int cyMonth) {
			this.Load(formId, cyMonth);
		}
		public Form(string formId, int version, string description) {
			this.FormId = formId;
			this.Version = version;
			this.Description = description;
		}

		public void Load(string formId) {
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@formId", SqlDbType.VarChar, 10)};
			parms[0].Value = formId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlForm, parms)) {
				while (reader.Read()) {
					this.FormId = formId;
					this.Description = reader["FormDescription"].ToString();
				}
			}
		}

		public void Load(string formId, int cyMonth) {
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@formId", SqlDbType.VarChar, 10), new SqlParameter("@cyMonth", SqlDbType.Int)};
			parms[0].Value = formId;
			parms[1].Value = cyMonth;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlFormVersion, parms)) {
				while (reader.Read()) {
					this.FormId = formId;
					this.Version = (int)reader["Version"];
					this.Description = reader["FormDescription"].ToString();
				}
			}
		}
	}

	public class Geographic {
		[XmlAttribute] public string Level;
		public Agency Agency;
		public State State;
		public Region Region;
		public US US;
		
		public Geographic() {}
		public Geographic(string level) {
			this.Level = level;
		}
	}

	public class Agency {
		//[XmlAttribute("LocationId")] public string AgencyId;
		[XmlAttribute] public string LocationId;
		[XmlAttribute] public string AgencyId;
        [XmlIgnore]
        public string StateId;
        [XmlAttribute]
        public string StateCode;
        [XmlAttribute]
        public string StateName; //Rel 6.7 CR 19527 Pai, clients want full name of state
		[XmlAttribute] public string Name;
		[XmlAttribute] public string ShortName;
		[XmlAttribute] public string Address1;
		[XmlAttribute] public string Address2;
		[XmlAttribute] public string Address3;
		[XmlAttribute] public string Address4;
		[XmlAttribute] public string City;
		[XmlAttribute] public string State;
		[XmlAttribute] public string Zip;
		[XmlAttribute] public string PhoneNumber;
		[XmlAttribute] public string FaxNumber;
		[XmlAttribute] public string AgencyParent;
		[XmlAttribute] public string DUNSNumber;
		//[XmlAttribute] public string DistributionAgencyId;

		public Agency() {}
        //public Agency(string agencyId, string stateId, string stateCode, string stateName, string name, string shortName, string address1, string address2, string address3, string address4, string city, string state, string zip, string phoneNumber, string faxNumber, string distributionAgencyId) {
        public Agency(string agencyId, string stateId, string stateCode, string stateName, string name, string shortName, string address1, string address2, string address3, string address4, string city, string state, string zip, string phoneNumber, string faxNumber, string agencyParent, string DUNSNumber)
        {
			this.LocationId = agencyId;
			this.AgencyId = agencyId;
            this.StateId = stateId;
            this.StateCode = stateCode;
            this.StateName = stateName;
			this.Name = name;
			this.ShortName = shortName;
			this.Address1 = address1;
			this.Address2 = address2;
			this.Address3 = address3;
			this.Address4 = address4;
			this.City = city;
			this.State = state;
			this.Zip = zip;
			this.PhoneNumber = phoneNumber;
			this.FaxNumber = faxNumber;
			this.AgencyParent = agencyParent;
			this.DUNSNumber = DUNSNumber;
			//this.DistributionAgencyId = distributionAgencyId;
		}

		public Agency(string agencyId) {
			this.Load(agencyId);
		}

		public void Load(string agencyId) {
			this.LoadAgency(agencyId, SubmissionSql.SqlAgency);
		}

		public void LoadParent(string agencyId) {
			this.LoadAgency(agencyId, SubmissionSql.SqlAgencyParent);
		}

		private void LoadAgency(string agencyId, string sql) {
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@agencyId", SqlDbType.VarChar, 10)};
			parms[0].Value = agencyId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms)) {
				while (reader.Read()) {
					this.LocationId = agencyId;
					this.AgencyId = agencyId;
                    this.StateId = reader["StateId"].ToString();
                    this.StateCode = reader["StateCode"].ToString();
                    this.StateName = reader["StateName"].ToString();
					this.Name = reader["AgencyName"].ToString();
					this.ShortName = reader["AgencyShortName"].ToString();
					this.Address1 = reader["Address1"].ToString();
					this.Address2 = reader["Address2"].ToString();
					this.Address3 = reader["Address3"].ToString();
					this.Address4 = reader["Address2"].ToString();
					this.City = reader["City"].ToString();
					this.State = reader["State"].ToString();
					this.Zip = reader["Zip"].ToString();
					this.PhoneNumber = reader["PhoneNumber"].ToString();
					this.FaxNumber = reader["FaxNumber"].ToString();
				}
			}
		}
	}

	public class DistributionAgency {
		[XmlAttribute("AgencyId")] public string DistributionAgencyId;

		public DistributionAgency() {}
		public DistributionAgency(string distributionAgencyId) {
			this.DistributionAgencyId = distributionAgencyId;
		}

		public DistributionAgency(string agencyId, string programId) {
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@agencyId", SqlDbType.VarChar, 10), new SqlParameter("@programId", SqlDbType.VarChar, 12)};
			parms[0].Value = agencyId;
			parms[1].Value = programId;
			string sql = "SELECT DistributionAgencyId FROM TDistributionAgency WHERE AgencyId = @agencyId AND ProgramId = @programId";
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms)) {
				while (reader.Read()) {
					this.DistributionAgencyId = reader["DistributionAgencyId"].ToString();
				}
			}
		}
        //CR1891 for future release

        public DistributionAgency(string agencyId, int forCYMonth = 0, int onCyMonth = 0)
        {
            SqlParameter[] parms = new SqlParameter[] { new SqlParameter("@agencyId", SqlDbType.VarChar, 10) };
            parms[0].Value = agencyId;
            string sql = "SELECT SoldToCode FROM TAgency WHERE AgencyId = @agencyId";
            using (SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms))
            {
                while (reader.Read())
                {
                    this.DistributionAgencyId = reader["SoldToCode"].ToString();
                }
            }
        }
	}


	public class State {
		[XmlAttribute("LocationId")] public string StateId;
		[XmlAttribute] public string Name;
		[XmlAttribute] public string ShortName;
		//[XmlAttribute] public string RegionId;
		//[XmlAttribute] public string RegionName;
		//[XmlAttribute] public string RegionShortName;

		public State() {}
		public State(string stateId, string name, string shortName) {
			this.StateId = stateId;
			this.Name = name;
			this.ShortName = shortName;
		}

		public State(string stateId) {
			this.Load(stateId);
		}

		public void Load(string stateId) {
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@stateId", SqlDbType.VarChar, 10)};
			parms[0].Value = stateId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlState, parms)) {
				while (reader.Read()) {
					this.StateId = stateId;
					this.Name = reader["StateName"].ToString();
					this.ShortName = reader["StateShortName"].ToString();
				}
			}
		}
	}

	public class Region {
		[XmlAttribute("LocationId")] public string RegionId;
		[XmlAttribute] public string Name;
		[XmlAttribute] public string ShortName;

		public Region() {}
		public Region(string regionId, string name, string shortName) {
			this.RegionId = regionId;
			this.Name = name;
			this.ShortName = shortName;
		}

		public Region(string regionId) {
			this.Load(regionId);
		}

		public void Load(string regionId) {
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@regionId", SqlDbType.VarChar, 10)};
			parms[0].Value = regionId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, SubmissionSql.SqlRegion, parms)) {
				while (reader.Read()) {
					this.RegionId = regionId;
					this.Name = reader["RegionName"].ToString();
					this.ShortName = reader["RegionShortName"].ToString();
				}
			}
		}
	}

	public class US {
		[XmlAttribute("LocationId")] public string LocationId = "0";
		[XmlAttribute] public string Name = "United States";
		[XmlAttribute] public string ShortName = "US";
	}

	public class Time {
		[XmlAttribute] public string Level;
		public CYMonth OnCYMonth;
		public CYMonth ForCYMonth;
		//public ForTime ForTime;

		public Time() {}
		public Time(string level) {
			this.Level = level;
		}
	}

	public class CYMonth {
		[XmlAttribute("CYMonth")] public int TimeId;
		[XmlAttribute] public string Description;
		[XmlAttribute] public int FiscalYear;
		[XmlAttribute] public int CalendarYear;
		[XmlAttribute] public int FiscalQuarter;
		[XmlAttribute] public int CalendarQuarter;
		[XmlAttribute] public int FiscalMonth;
		[XmlAttribute] public int CalendarMonth;

		public CYMonth() {}
		public CYMonth(int timeId, string description, int fiscalYear, int calendarYear, int fiscalQuarter, int calendarQuarter, int fiscalMonth, int calendarMonth) {
			this.TimeId = timeId;
			this.Description = description;
			this.FiscalYear = fiscalYear;
			this.CalendarYear = calendarYear;
			this.FiscalQuarter = fiscalQuarter;
			this.CalendarQuarter = calendarQuarter;
			this.FiscalMonth = fiscalMonth;
			this.CalendarMonth = calendarMonth;
		}

		public CYMonth(int timeId) {
			this.Load(timeId);
		}

		public void Load(int timeId) {
			this.LoadCYMonth(timeId, SubmissionSql.SqlCYMonth);
		}

		public void LoadQuarter(int timeId) {
			this.LoadCYMonth(timeId, SubmissionSql.SqlCYMonthQuarter);
		}

		private void LoadCYMonth(int timeId, string sql) {
			SqlParameter[] parms = new SqlParameter[] {new SqlParameter("@cyMonth", SqlDbType.Int)};
			parms[0].Value = timeId;
			using( SqlDataReader reader = SqlAccess.ExecuteReader(NdbConfiguration.ConnectionString, CommandType.Text, sql, parms)) {
				while (reader.Read()) {
					this.TimeId = timeId;
					this.Description = reader["Description"].ToString();
					this.FiscalYear = (short)reader["FiscalYear"];
					this.CalendarYear = (short)reader["CalendarYear"];
					this.FiscalQuarter = (byte)reader["FiscalQuarter"];
					this.CalendarQuarter = (byte)reader["CalendarQuarter"];
					this.FiscalMonth = (byte)reader["FiscalMonth"];
					this.CalendarMonth = (byte)reader["CalendarMonth"];
				}
			}
		}
	}

	public class LatestReport {
		[XmlAttribute] public int CYMonth;
		[XmlAttribute] public int Revision;

		public LatestReport() {}
		public LatestReport(int latestCYMonthRevision) {
			this.CYMonth = (latestCYMonthRevision / 100);
			this.Revision = (latestCYMonthRevision % 100);
		}
	}

	[XmlType(TypeName = "Status")]
	public class SubmissionStatus {
		[XmlAttribute] public string StatusId;
		[XmlAttribute] public string Description;

		public SubmissionStatus() {}
		public SubmissionStatus(string statusId, string description) {
			this.StatusId = statusId;
			this.Description = description;
		}
	}

	public class SubmissionType {
		[XmlAttribute] public string SubmissionTypeId;
		[XmlAttribute] public string Description;
		[XmlAttribute] public string SubmissionTypeName;

		public SubmissionType() {}
		public SubmissionType(string submissionTypeId, string description) {
			this.SubmissionTypeId = submissionTypeId;
			this.Description = description;
		}
		public SubmissionType(string submissionTypeId, string description, string submissionTypeName) 
		{
			this.SubmissionTypeId = submissionTypeId;
			this.Description = description;
			this.SubmissionTypeName = submissionTypeName;
		}

	}

	public class LetterOfCredit {
		//<LetterOfCredit LetterOfCreditNumber="0136" CYMonthStart="199510" CYMonthEnd="999999" /> 
		[XmlAttribute] public string LetterOfCreditNumber;
		[XmlAttribute] public int CYMonthStart;
		[XmlAttribute] public int CYMonthEnd;

		public LetterOfCredit() {}
		public LetterOfCredit(string letterOfCreditNumber, int cyMonthStart, int cyMonthEnd) {
			this.LetterOfCreditNumber = letterOfCreditNumber;
			this.CYMonthStart = cyMonthStart;
			this.CYMonthEnd = cyMonthEnd;
		}

	}

	/*
	public class User {
		[XmlAttribute] public string UserId;
		[XmlAttribute] public string Name;
		[XmlAttribute] public string Email;
		[XmlAttribute] public string AgencyId;

		public User() {}
		public User(string userId, string name, string email, string agencyId) {
			this.UserId = userId;
			this.Name = name;
			this.Email = email;
			this.AgencyId = agencyId;
		}
	}
	*/

	[XmlType(TypeName = "Column")]
	public class Column46 {
		[XmlAttribute] public string Description;
		[XmlAttribute] public string ProgramId;
		///CER#2140; Changed By: EWu;  Purpose:  FSP to SNAP name change; List of other components affected: form46_v199712.xsl, form46_v198908.xsl.
		[XmlAttribute] public string ProgramIdDisplay;
		[XmlAttribute] public string ColumnOrder;

		public Column46() {}

		
		///<Summary>
		///<CER#>2140</CER#>
		///<ChangedBy>EWu</ChangedBy>
		///<Purpose>FSP to SNAP name change</Purpose>
		///<List of other components affected>form46_v199712.xsl, form46_v198908.xsl</List of other components affected>
		///</Summary>
		public Column46(string description, string programId, string programIdDisplay, string columnOrder) 
		{
			this.Description = description;
			this.ProgramId = programId;
            this.ProgramIdDisplay = programIdDisplay;
			this.ColumnOrder = columnOrder;
		}
	}


    #region FNS-46(PR)
    // CR 1994 Release 6.5
    [Serializable]
    [XmlType(TypeName = "Column46PR")]
    public class Column46PR
    {
        [XmlAttribute]
        public string Description;
        [XmlAttribute]
        public string ProgramId;
        ///CER#2140; Changed By: EWu;  Purpose:  FSP to SNAP name change; List of other components affected: form46_v199712.xsl, form46_v198908.xsl.
        [XmlAttribute]
        public string ProgramIdDisplay;
        [XmlAttribute]
        public string ColumnOrder;

        public Column46PR() { }
        ///<Summary>
        ///<CER#>2140</CER#>
        ///<ChangedBy>EWu</ChangedBy>
        ///<Purpose>FSP to SNAP name change</Purpose>
        ///<List of other components affected>form46_v199712.xsl, form46_v198908.xsl</List of other components affected>
        ///</Summary>
        public Column46PR(string description, string programId, string programIdDisplay, string columnOrder)
        {
            this.Description = description;
            this.ProgramId = programId;
            this.ProgramIdDisplay = programIdDisplay;
            this.ColumnOrder = columnOrder;
        }
    }
    // CR 1994 Ends Here
    #endregion

	public class SubmissionData {
		[XmlAttribute] public int RowOrder;
		//CER#1532; Changed By: MAbuAmara; Purpose: form292B excel report; List of other components affected: SubmissionItem.cs, SubmissionSql.cs, SubmissionService.cs
		[XmlAttribute] public int PageNumber;
		[XmlAttribute] public int SortOrder;

		[XmlAttribute] public string RowNumber;
		[XmlAttribute] public string ProgramId;
		[XmlAttribute] public string LookupId;
		[XmlAttribute] public string RowIdentifier;
		[XmlAttribute] public string Description1;
		[XmlAttribute] public string Description2;
		//FPRS Release 5.18 , Address ,City ,Zipcode added - Sasikumar J 07/06/2011
		[XmlAttribute] public string Address;
		[XmlAttribute] public string City;
		[XmlAttribute] public string ZipCode;
		[XmlAttribute] public string ZipCodePlus;
		//FPRS Relase 5.18 Ended

		[XmlElement("Column", typeof(SubmissionDataColumn))]
		public ArrayList Column = new ArrayList();

		public SubmissionDataColumn[] col;

		public SubmissionData() {}
        //CR2160 for form 640 
        public SubmissionData(int rowOrder)
        {
            this.RowOrder = rowOrder;
            this.RowNumber = "1";
        }
		public SubmissionData(int rowOrder, string rowNumber) {
			this.RowOrder = rowOrder;
			this.RowNumber = rowNumber;
		}
		public SubmissionData(int rowOrder, string rowNumber, string programId) {
			this.RowOrder = rowOrder;
			this.RowNumber = rowNumber;
			this.ProgramId = programId;
		}
		public SubmissionData(int rowOrder, string rowNumber, string lookupId, string rowIdentifier, string description1, string description2) {
			this.RowOrder = rowOrder;
			this.RowNumber = rowNumber;
			this.LookupId = lookupId;
			this.RowIdentifier = rowIdentifier;
			this.Description1 = description1;
			this.Description2 = description2;
		}

		public SubmissionData(int sortOrder, int rowOrder, int pageNumber, string rowNumber, string lookupId, string rowIdentifier, string description1, string description2) 
		{
			this.SortOrder=sortOrder;
			this.RowOrder = rowOrder;
			//CER#2109-02; Changed By: EWu; Purpose: form292A excel report; List of other components affected: SubmissionItem.cs, SubmissionSql.cs, SubmissionService.cs
			//CER#2110-02; Changed By: EWu; Purpose: form292B excel report; List of other components affected: SubmissionItem.cs, SubmissionSql.cs, SubmissionService.cs
			this.PageNumber = pageNumber;
			this.RowNumber = rowNumber;
			this.LookupId = lookupId;
			this.RowIdentifier = rowIdentifier;
			this.Description1 = description1;
			this.Description2 = description2;
		}

		public SubmissionData(int sortOrder, int rowOrder, int pageNumber, string rowNumber, string lookupId, string rowIdentifier, string description1, string description2, string address, string city ,string zipCode , string zipCodePlus)
		{
			this.SortOrder = sortOrder;
			this.RowOrder = rowOrder;           
			this.PageNumber = pageNumber;
			this.RowNumber = rowNumber;
			this.LookupId = lookupId;
			this.RowIdentifier = rowIdentifier;
			this.Description1 = description1;
			this.Description2 = description2;
			this.Address = address;
			this.City = city;
			this.ZipCode = zipCode;
			this.ZipCodePlus = zipCodePlus;
		}
	

	}

	public class SubmissionDataColumn {
		[XmlAttribute] public int ColumnOrder;
		[XmlAttribute] public decimal Value;
		[XmlAttribute] public string TextValue;

		public SubmissionDataColumn() {}
		public SubmissionDataColumn(int columnOrder, decimal columnValue) {
			this.ColumnOrder = columnOrder;
			this.Value = columnValue;
		}

		public SubmissionDataColumn(int columnOrder, string textValue) {
			this.ColumnOrder = columnOrder;
			this.TextValue = textValue;
		}
	}

}
