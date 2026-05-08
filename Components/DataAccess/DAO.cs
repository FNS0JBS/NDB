/*
 * DAO abstract
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Components/DataAccess/DAO.cs 1     6/03/13 2:02p Jshi $
 */
using System;
using System.Data;
using System.Data.SqlClient;
using System.Xml.Serialization;

namespace Ndb8.DataAccess {
	/// <summary>
	/// Summary description for DAO.
	/// </summary>
	public abstract class DAO {

		protected static string con = Ndb8.Common.NdbConfiguration.ConnectionString;

		public DAO() {
		}

		[XmlIgnoreAttribute]
		public string ConnectionString {
			get { return con; }
			set { con = value; }
		}

	}
}
