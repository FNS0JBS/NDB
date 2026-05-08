/*
* DateTime Conversion
*
* Copyright (C) 2020, Harmonia.
* All rights reserved.
* 
 * $Header: /Fprs2010/FprsWeb/_src/Common/DateTimeConversion.cs 3/2/2020 - Vinoth K $
*/

using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;

namespace DateTimeConversion
{
    public static class UTCConversion
    {
        /// <summary>
        /// This method will help to convert DateTimeConversion.UTCConversion.ConvertUTCToEST() to EST/EDT timezone
        /// </summary>
        /// <returns></returns>
        public static DateTime ConvertUTCToEST()
        {
            var easternZone = TimeZoneInfo.FindSystemTimeZoneById("Eastern Standard Time");
            return TimeZoneInfo.ConvertTimeFromUtc(DateTime.UtcNow, easternZone);
        }
    }
}

