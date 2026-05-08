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
    public class NdbOfficeWriterNDBKD2aPRP : NdbOfficeWriterNDBKD2aPR
    {
        public NdbOfficeWriterNDBKD2aPRP()
        {
            this.ReportName = "NDBKD2aPRP";
            this.database_name = "PRELOAD";
        }
    }
}