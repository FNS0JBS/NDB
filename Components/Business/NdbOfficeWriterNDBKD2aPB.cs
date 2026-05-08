using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using Ndb8.Business;
using Ndb8.Business.Query;
using Ndb8.DataAccess;
using Ndb8.Common;

namespace Ndb8.Business
{
    public class NdbOfficeWriterNDBKD2aPB : NdbOfficeWriterNDBKD2aPR
    {
        public NdbOfficeWriterNDBKD2aPB()
        {
            this.ReportName = "NDBKD2aPB";
            this.database_name = "PUBLIC";
        }
    }
}