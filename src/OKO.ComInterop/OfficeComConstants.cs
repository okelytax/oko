namespace OKO.ComInterop
{
    /// <summary>
    /// Centralized named Office COM enum constants, MAPI property tags, and HRESULT codes
    /// shared across zero-PIA late-bound add-in hosts (Excel, Word, PowerPoint, Outlook).
    /// </summary>
    public static class OfficeComConstants
    {
        public static class ExcelHResults
        {
            public const int EditMode = unchecked((int)0x800AC472);
            public const int RpcCallRejected = unchecked((int)0x80010001);
        }

        public static class ExcelStyleBorderSide
        {
            // Style.Borders uses xlLeft / xlTop / xlBottom / xlRight (different from Range.Borders xlEdge* 7..10!)
            public const int Left = -4131;
            public const int Top = -4160;
            public const int Bottom = -4107;
            public const int Right = -4152;
        }

        public static class ExcelRangeBorderEdge
        {
            public const int Left = 7;
            public const int Top = 8;
            public const int Bottom = 9;
            public const int Right = 10;
            public const int InsideVertical = 11;
            public const int InsideHorizontal = 12;
        }

        public static class ExcelCalculationMode
        {
            public const int Automatic = -4105;
            public const int Manual = -4135;
        }

        public static class WordBorder
        {
            public const int Top = -1;
            public const int Left = -2;
            public const int Bottom = -3;
            public const int Right = -4;
            public const int Horizontal = -5;
            public const int Vertical = -6;
        }

        public static class WordAlign
        {
            public const int Left = 0;
            public const int Center = 1;
            public const int Right = 2;
            public const int Justify = 3;
        }

        public static class MsoVerticalAnchor
        {
            public const int Top = 1;
            public const int Middle = 3;
            public const int Bottom = 4;
        }

        public static class OutlookClassId
        {
            public const int Mail = 43;
            public const int Appointment = 26;
            public const int MeetingRequest = 53;
            public const int Task = 48;
            public const int Explorer = 34;
            public const int Inspector = 35;
        }

        public static class OutlookMapiPropTags
        {
            public const string PrSmtpAddress = "http://schemas.microsoft.com/mapi/proptag/0x39FE001E";
            public const string PrSenderSmtpAddress = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F";
            public const string PrSentRepresentingSmtpAddress = "http://schemas.microsoft.com/mapi/proptag/0x5D02001F";
            public const string PrInternetMessageId = "http://schemas.microsoft.com/mapi/proptag/0x1035001F";
        }
    }
}
