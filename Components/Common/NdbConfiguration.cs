/*
 * NdbConfiguration
 *
 * Copyright (C) 2003, AcuSys Inc.
 * All rights reserved.
 * 
 * $Header: /Ndb8OfficeWriter8.5/Ndb8/Components/Common/NdbConfiguration.cs 1     6/03/13 2:02p Jshi $
 */

using System;
using System.Configuration;

namespace Ndb8.Common {
	/// <summary>
	/// Summary description for NdbConfiguration.
	/// </summary>
	public sealed class NdbConfiguration {

		public static string ConnectionString;
		public static string DisplayFormFormat;

		public static string DateTimeFormat, DateFormat, TimeFormat;

		public NdbConfiguration() {
		}

		public static void OnApplicationStart(String myAppPath) {
			ConnectionString = System.Configuration.ConfigurationManager.AppSettings["Ndb8.DataAccess.ConnectionString"];
			DisplayFormFormat = System.Configuration.ConfigurationManager.AppSettings["Ndb8.Display.FormFormat"];

			DateTimeFormat = "MM/dd/yyyy hh:mm:ss tt";
			DateFormat = "MM/dd/yyyy";
			TimeFormat = "hh:mm:ss tt";
		}
	}
}
