Option Explicit On
Imports Jayrock
Imports Jayrock.Json
Imports Jayrock.Json.Conversion
Imports CISDLL2
Public Class Form1

    Private operation As String
    Private Shared logfile As TextWriterTraceListener
    Private SAPDBName, SAPUser, SAPPassword, B1ServiceLayer As String
    Private oCISDLL2 As clsCISDLL2

    Private Sub Form1_Load(sender As System.Object, e As System.EventArgs) Handles MyBase.Load
        Dim slogfilepath As String

        ComboBox1.Items.Add("PLACEORDER")
        ComboBox1.Items.Add("UPDATEORDER")
        ComboBox1.Items.Add("SUBMITQUOTE")
        ComboBox1.Items.Add("UPDATESUBMITTED")
        ComboBox1.Items.Add("GETITEMINFO")
        ComboBox1.Items.Add("SHIPTOINFO")
        ComboBox1.Items.Add("SPECIALPRICING")

        ComboBox1.Items.Add("GETCUSTOMERINFO")
        ComboBox1.Items.Add("VALIDATEADDRESS")
        ComboBox1.Items.Add("GETMARKETINFO")
        ComboBox1.Items.Add("GETELEMENTSTATUS")

        ComboBox1.Items.Add("PLACEORDERTEST")
        ComboBox1.Items.Add("UPDATECUSTOMER")
        ComboBox1.Items.Add("UPDATEORDERTEST")
        ComboBox1.Items.Add("COMPLETEORDER")
        ComboBox1.Items.Add("COMPLETEORDERTEST")
        ComboBox1.Items.Add("TEST")
        ComboBox1.Items.Add("TESTCISAPI")
        ComboBox1.Items.Add("USGEOCoder")

        ComboBox1.SelectedIndex = 0


        slogfilepath = System.Configuration.ConfigurationManager.AppSettings("logfilepath")

        Try
            logfile = New TextWriterTraceListener(slogfilepath)
        Catch ex As Exception
            logfile = New TextWriterTraceListener()
        End Try


        Trace.Listeners.Add(logfile)
        Trace.AutoFlush = True
        Trace.WriteLine("Starting to Connect to B1 " & Now.ToString("yyyyMMdd-hh:mm:ss"))


    End Sub

    Private Sub ComboBox1_BackColorChanged(sender As Object, e As System.EventArgs) Handles ComboBox1.BackColorChanged

    End Sub
    Private Sub ComboBox1_SelectedIndexChanged(sender As System.Object, e As System.EventArgs) Handles ComboBox1.SelectedIndexChanged
        Dim selection, s As String

        Dim comboBoxa As ComboBox = CType(sender, ComboBox)

        selection = CType(comboBoxa.SelectedItem, String)


        Select Case selection

            'Handshake = CIS@B1~DDC

            Case "USGEOCoder"
                TextBox1.Text = "{""addresstype"":""SHIPTO"",""adress1"":""11170 Crofton Overlook Ct"",""address2"":"""",""address3"":"""",""city"":"""",""state"":"""",""postalcode"":""30097"",""country"":""USA"",""jurisdiction"":"""", ""serviced"":""""}"
            Case "GETCUSTOMERINFO"
                TextBox1.Text = "{""customerid"":""1""}"
            Case "VALIDATEADDRESS"
                'TextBox1.Text = "{""addresstype"":""SHIPTO"",""adress1"":""999 E Street"",""address2"":"""",""address3"":"""",""city"":""Brentwood"",""state"":""CA"",""postalcode"":""30097"",""country"":""USA"",""jurisdiction"":"""", ""serviced"":""""}"
                'TextBox1.Text = "{""addresstype"":""SHIPTO"",""address1"":""11170 Crofton Overlook Ct"",""address2"":"""",""address3"":"""",""city"":"""",""state"":"""",""postalcode"":""30097"",""country"":""USA"",""jurisdiction"":"""", ""serviced"":""""}"
                'TextBox1.Text = "{""addresstype"":""SHIPTO"",""address1"":""3780 Old Norcross Rd"",""address2"":"""",""address3"":"""",""city"":"""",""state"":"""",""postalcode"":""30096"",""country"":""USA"",""jurisdiction"":"""", ""serviced"":""""}"
                TextBox1.Text = "{""addresstype"":""SHIPTO"",""address1"":""3799 South Las Vegas Boulevard"",""address2"":"""",""address3"":"""",""city"":"""",""state"":"""",""postalcode"":""89109"",""country"":""USA"",""jurisdiction"":"""", ""serviced"":""""}"
            Case "GETMARKETINFO"
                TextBox1.Text = "{""jobsubclass"":""WH-HD"",""jurisdiction"":""NVBFAQ-00000085"",""postalcode"":""89109""}"

            Case "GETITEMINFO"
                'dealer
                's = "{""parameters"":{""quoteid"":150860,""customerid"":48,""customernumber"":""C00292"",""dealerid"":15,""dealeraccount"":""C00007"",""pricelist"":"""",""msrppricelist"":""1"",""date"":""2019-03-11"",""preferred shipping method"":"""",""default shipping notes"":"""",""hide prices in reports"":""N"",""customdata"":""raz_sandbox2,1"",""ordertype"":""C"",""currencycode"":""USD""},""items"":[{""clientid"":""1"",""itemid"":""Z300"",""quantity"":1},{""clientid"":""2"",""itemid"":""Z405"",""quantity"":1}]}"

                'no dealer - regular pricing
                's = "{""parameters"":{""quoteid"":150860,""customerid"":48,""customernumber"":""C00292"",""dealerid"":1,""dealeraccount"":"""",""pricelist"":"""",""msrppricelist"":""1"",""date"":""2019-03-11"",""preferred shipping method"":"""",""default shipping notes"":"""",""hide prices in reports"":""N"",""customdata"":""raz_sandbox2,1"",""ordertype"":""C"",""currencycode"":""USD""},""items"":[{""clientid"":""1"",""itemid"":""Z300"",""quantity"":1},{""clientid"":""2"",""itemid"":""Z405"",""quantity"":1}]}"

                'price list override
                's = "{""parameters"":{""quoteid"":150860,""customerid"":48,""customernumber"":""C00292"",""dealerid"":1,""dealeraccount"":"""",""pricelist"":"""",""msrppricelist"":""1"",""costlist"":""5"",""date"":""2019-03-11"",""preferred shipping method"":"""",""default shipping notes"":"""",""hide prices in reports"":""N"",""customdata"":""raz_sandbox2,1"",""ordertype"":""C"",""currencycode"":""USD""},""items"":[{""clientid"":""1"",""itemid"":""Z300"",""quantity"":1},{""clientid"":""2"",""itemid"":""Z405"",""quantity"":1}]}"

                s = "{""parameters"":{""quoteid"":150860,""customerid"":48,""customernumber"":""C00292"",""dealerid"":1,""dealeraccount"":""C00007"",""pricelist"":"""",""date"":""2019-03-11"",""preferred shipping method"":"""",""default shipping notes"":"""",""hide prices in reports"":""N"",""customdata"":""raz_sandbox2,1"",""ordertype"":""C"",""currencycode"":""USD"",""msrppricelist"":""1""},""items"":[{""clientid"":""1"",""itemid"":""Z300"",""quantity"":1},{""clientid"":""2"",""itemid"":""Z405"",""quantity"":1}]}"


                'BOGEN
                s = "{""parameters"":{""quoteid"":150860,""customerid"":48,""customernumber"":""C0000001"",""dealerid"":1,""dealeraccount"":"""",""pricelist"":"""",""date"":""2019-03-11"",""preferred shipping method"":"""",""default shipping notes"":"""",""hide prices in reports"":""N"",""customdata"":""BOGEN_DEV1,1"",""ordertype"":""C"",""currencycode"":""USD"",""msrppricelist"":""1""},""items"":[{""clientid"":""1"",""itemid"":""02-0047"",""quantity"":1},{""clientid"":""2"",""itemid"":""02-8000-01"",""quantity"":1}]}"


                s = "{""parameters"":{""quoteid"":150860,""customerid"":48,""customernumber"":""C0000505"",""dealerid"":1,""dealeraccount"":"""",""pricelist"":"""",""date"":""2019-03-11"",""preferred shipping method"":"""",""default shipping notes"":"""",""hide prices in reports"":""N"",""customdata"":""BOGEN_DEV1,1"",""ordertype"":""C"",""currencycode"":""USD"",""msrppricelist"":""1""},""items"":[{""clientid"":""1"",""itemid"":""NQ-SYSCTRL"",""quantity"":1},{""clientid"":""2"",""itemid"":""02-8000-01"",""quantity"":1}]}"

                's = "{""parameters"":""r1uXMLvn80ha5Uup2kqdvYSkdWUUn2ypYBWdBi08K3mXxyAAzqUdsyde7jovqWyusQgQYPrgHEV15sDo5/5LXTlraniblJV4XSCktHVwP8eF6UUo4mg0QC7QKvI1AqwtbLZtrKfWJZxZXDJ18xG6CRUI/rzPRS2qx4URAhncS8Mxu4oONfn8eDrtpxxO3wO+324v1UYO2uFsBGLUVIPR9f/y3Ndl9Y3ypIiV6YNQRMPLt84hnLASLSF1wS8lph/7bCTJO2c70rctVtfHRnmwJ3VAXPMXkbtnAoYNjxJE91pctD6GBlj+5dgH6odQVfWCpG8XXmk7zz1Z8Dg2o2loKiNoIIyobiiVUG/LdJB6Y99ukLWPnc4YnLS2FMzGMIo6CU1t0bAkN4NCm5EltyZHZFbe23MygiUZZYOYHCBci3Cz3oE0Dv7X0vGQUfCftvI+cYiKhnFWGLd1SNYDax0P9lRtA2XaZrKb5C4ztbHaVrMMdEPW+FgirybqzZdVBFzRKy0Ac072K/k="",""items"":[{""clientid"":""1"",""itemid"":""Z7MFX12"",""quantity"":1}]}"

                s = "{""parameters"":""r1uXMLvn80ha5Uup2kqdvbPxrLBrWDfNs7Vhgc3ndTuFioje15qQnaFIroMIZsuXth5l11kyiu9FdV6LHabyIla8Qcm8lMIrHrCQuKCayxW9xtzB+51XpMpmAQl+T4G3IWunGrZ0IuTR2msL2SoqKyWpNjvpjD5+jS0U4lfo2jpDjJKUcZXvqQEj0HpiGjeNTVRi284kFoxwYxUnDTs/AzLez2UnEtNQvQ2FLorqIyf8ZM63DTVknVjdqCohJkw4/8zKDHr83DDkFlnDbRVljilQOC0MNojXEBmdfx+MJtpAlAdFPxKiZ4Ka98dqV6bYt9cS2Oe8z1vWfs7QJzvQGJhov0RfFX7Ol7PPuM7QsY7ELSojpR+Kc01rKgGGaVLGZUpbeiRXfV4CXnqGvCEnFCkFIgCmbD09HFK4zMXYQqMXj3QhW9UKAA=="",""items"":[{""clientid"":""1"",""itemid"":""NQ-SYSCTRL"",""quantity"":1}]}"


                'SBOTESTUS
                's = "{""parameters"":{""quoteid"":150860,""customerid"":48,""customernumber"":""C20000"",""dealerid"":1,""dealeraccount"":"""",""pricelist"":"""",""date"":""2019-03-11"",""preferred shipping method"":"""",""default shipping notes"":"""",""hide prices in reports"":""N"",""customdata"":""SBOTESTUS,1"",""ordertype"":""C"",""currencycode"":""USD"",""msrppricelist"":""1""},""items"":[{""clientid"":""1"",""itemid"":""A00001"",""quantity"":1},{""clientid"":""2"",""itemid"":""Z00002"",""quantity"":1}]}"
                s = "{""parameters"":""%7b%22quoteid%22%3a10005%2c%22customerid%22%3a2%2c%22customernumber%22%3a%22C20000%22%2c%22pricelist%22%3a%22%22%2c%22date%22%3a%222019-07-24%22%2c%22customdata%22%3a%22SBOTESTUS%2c1%22%2c%22currencycode%22%3a%22USD%22%7d"",""items"":[{""clientid"":""0"",""itemid"":""A00002"",""quantity"":1}]}"

                'MONARCH

                s = "{""parameters"":""%7b%22quoteid%22%3a10003%2c%22customerid%22%3a2%2c%22customernumber%22%3a%22C1301%22%2c%22pricelist%22%3a%22%22%2c%22date%22%3a%222019-07-24%22%2c%22customdata%22%3a%22MONARCH_LIVE%2c1%22%2c%22currencycode%22%3a%22USD%22%7d"",""items"":[{""clientid"":""0"",""itemid"":""A00002"",""quantity"":1}]}"


                TextBox1.Text = s

                '    Private Const OP_SHIPTOINFO As String = "SHIPTOINFO"
            Case "SHIPTOINFO"



                's = "{""parameters"":""%7b%22quoteid%22%3a100001%2c%22customerid%22%3a46%2c%22customernumber%22%3a%221003747%22%2c%22date%22%3a%222013-10-17%22%2c%22customdata%22%3a%22raz_sandbox2%2c26%22%7d"", ""customerid"":270,""customernumber"":""C00292"",""shiptoid"":100,""shiptoname"":""Harrington Surgical""}"

                'C5252580_MEETING_61
                s = "{""parameters"":""%7b%22quoteid%22%3a100001%2c%22customerid%22%3a46%2c%22customernumber%22%3a%22C20000%22%2c%22date%22%3a%222013-10-17%22%2c%22customdata%22%3a%22C5252580_MEETING_61%2c26%22%7d"", ""customerid"":270,""customernumber"":""C20000"",""shiptoid"":100,""shiptoname"":""Ship to""}"


                'BOGEN
                s = "{""parameters"":""%7b%22quoteid%22%3a100001%2c%22customerid%22%3a46%2c%22customernumber%22%3a%221003747%22%2c%22date%22%3a%222013-10-17%22%2c%22customdata%22%3a%22BOGEN_DEV1%2c26%22%7d"", ""customerid"":270,""customernumber"":""C0009101"",""shiptoid"":100,""shiptoname"":""TELCOM OF SC""}"

                'SBOTESTUS
                s = "{""parameters"":""%7b%22quoteid%22%3a100001%2c%22customerid%22%3a46%2c%22customernumber%22%3a%22C20000%22%2c%22date%22%3a%222013-10-17%22%2c%22customdata%22%3a%22SBOTESTUS%2c26%22%7d"", ""customerid"":270,""customernumber"":""C20000"",""shiptoid"":100,""shiptoname"":""Ship to""}"


                TextBox1.Text = s


            Case "GETELEMENTSTATUS"
                'TextBox1.Text = "{""parameters"":{""quoteid"":10059,""date"":""2013-02-19"",""pricelevel"":""GA-C-00001"",""jurisdiction"":""GAANDX00"",""jobtype"":""WH-HD-TK""},""elements"":[{""type"":""answer"",""identifier"":""WH-HD-TK-I-0056"",""clientid"":""121""},{""type"":""question"",""identifier"":""Exp_Device"",""clientid"":""122""},{""type"":""question"",""identifier"":""WH_Stand_Gas"",""clientid"":""123""},{""type"":""question"",""identifier"":""WH_Stand_Elec"",""clientid"":""124""},{""type"":""question"",""identifier"":""Drip_Pan1"",""clientid"":""125""}]}"
                'GETELEMENTSTATUS:{"parameters":{"quoteid":13071,"date":"2013-06-19","jobtype":"WH-HD-TK","pricelevel":"CO-C-00031","jurisdiction":"COAKFN00-00010669"},"elements":[{"type":"answer","identifier":"WH-HD-TK-I-0078","clientid":"9_42"},{"type":"answer","identifier":"WH-HD-TK-I-0071","clientid":"9_43"},{"type":"answer","identifier":"WH-HD-TK-I-0075","clientid":"9_44"},{"type":"answer","identifier":"WH-HD-TK-I-0077","clientid":"9_45"},{"type":"answer","identifier":"WH-HD-TK-I-0069","clientid":"9_46"},{"type":"answer","identifier":"WH-HD-TK-I-0070","clientid":"9_47"},{"type":"answer","identifier":"WH-HD-TK-I-0074","clientid":"9_48"},{"type":"answer","identifier":"WH-HD-TK-I-0063","clientid":"9_49"},{"type":"answer","identifier":"WH-HD-TK-I-0064","clientid":"9_50"},{"type":"answer","identifier":"WH-HD-TK-I-0046","clientid":"9_51"},{"type":"answer","identifier":"WH-HD-TK-I-0066","clientid":"9_52"},{"type":"answer","identifier":"WH-HD-TK-I-0067","clientid":"9_53"},{"type":"answer","identifier":"WH-HD-TK-I-0047","clientid":"9_54"},{"type":"answer","identifier":"WH-HD-TK-I-0079","clientid":"9_55"},{"type":"answer","identifier":"WH-HD-TK-I-0072","clientid":"9_56"},{"type":"answer","identifier":"WH-HD-TK-I-0048","clientid":"9_57"},{"type":"answer","identifier":"WH-HD-TK-I-0076","clientid":"9_58"},{"type":"answer","identifier":"WH-HD-TK-I-0068","clientid":"9_59"},{"type":"answer","identifier":"WH-HD-TK-I-0073","clientid":"9_60"},{"type":"answer","identifier":"WH-HD-TK-I-0058","clientid":"9_61"},{"type":"answer","identifier":"WH-HD-TK-I-0057","clientid":"9_62"},{"type":"answer","identifier":"WH-HD-TK-I-0084","clientid":"9_63"},{"type":"answer","identifier":"WH-HD-TK-I-0054","clientid":"9_64"},{"type":"answer","identifier":"WH-HD-TK-I-0085","clientid":"9_65"},{"type":"answer","identifier":"WH-HD-TK-I-0055","clientid":"9_66"},{"type":"answer","identifier":"WH-HD-TK-I-0098","clientid":"9_67"},{"type":"answer","identifier":"WH-HD-TK-I-0102","clientid":"9_68"},{"type":"answer","identifier":"WH-HD-TK-I-0103","clientid":"9_69"},{"type":"answer","identifier":"WH-HD-TK-I-0096","clientid":"9_70"},{"type":"answer","identifier":"WH-HD-TK-I-0097","clientid":"9_71"},{"type":"answer","identifier":"WH-HD-TK-I-0101","clientid":"9_72"},{"type":"answer","identifier":"WH-HD-TK-I-0092","clientid":"9_73"},{"type":"answer","identifier":"WH-HD-TK-I-0094","clientid":"9_79"},{"type":"answer","identifier":"WH-HD-TK-I-0093","clientid":"9_74"},{"type":"answer","identifier":"WH-HD-TK-I-0099","clientid":"9_76"},{"type":"answer","identifier":"WH-HD-TK-I-0095","clientid":"9_77"},{"type":"answer","identifier":"WH-HD-TK-I-0100","clientid":"9_78"},{"type":"answer","identifier":"WH-HD-TK-I-0105","clientid":"9_80"},{"type":"answer","identifier":"WH-HD-TK-I-0083","clientid":"9_81"},{"type":"answer","identifier":"WH-HD-TK-I-0060","clientid":"9_82"},{"type":"answer","identifier":"WH-HD-TK-I-0065","clientid":"9_84"},{"type":"answer","identifier":"WH-HD-TK-I-0012","clientid":"9_87"},{"type":"answer","identifier":"WH-HD-TK-I-0001","clientid":"9_88"},{"type":"answer","identifier":"WH-HD-TK-I-0017","clientid":"9_89"},{"type":"answer","identifier":"WH-HD-TK-I-0002","clientid":"9_90"},{"type":"answer","identifier":"WH-HD-TK-I-0018","clientid":"9_91"},{"type":"answer","identifier":"WH-HD-TK-I-0003","clientid":"9_92"},{"type":"answer","identifier":"WH-HD-TK-I-0025","clientid":"9_93"},{"type":"answer","identifier":"WH-HD-TK-I-0029","clientid":"9_94"},{"type":"answer","identifier":"WH-HD-TK-I-0007","clientid":"9_95"},{"type":"answer","identifier":"WH-HD-TK-I-0031","clientid":"9_96"},{"type":"answer","identifier":"WH-HD-TK-I-0011","clientid":"9_97"},{"type":"answer","identifier":"WH-HD-TK-I-0015","clientid":"9_98"},{"type":"answer","identifier":"WH-HD-TK-I-0016","clientid":"9_100"},{"type":"answer","identifier":"WH-HD-TK-I-0039","clientid":"9_101"},{"type":"answer","identifier":"WH-HD-TK-I-0004","clientid":"9_102"},{"type":"answer","identifier":"WH-HD-TK-I-0005","clientid":"9_103"},{"type":"answer","identifier":"WH-HD-TK-I-0006","clientid":"9_104"},{"type":"answer","identifier":"WH-HD-TK-I-0008","clientid":"9_105"},{"type":"answer","identifier":"WH-HD-TK-I-0009","clientid":"9_106"},{"type":"answer","identifier":"WH-HD-TK-I-0010","clientid":"9_107"},{"type":"answer","identifier":"WH-HD-TK-I-0035","clientid":"9_108"},{"type":"answer","identifier":"WH-HD-TK-I-0013","clientid":"9_109"},{"type":"answer","identifier":"WH-HD-TK-I-0014","clientid":"9_110"},{"type":"answer","identifier":"WH-HD-TK-I-0037","clientid":"9_111"},{"type":"answer","identifier":"WH-HD-TK-I-0019","clientid":"9_112"},{"type":"answer","identifier":"WH-HD-TK-I-0027","clientid":"9_113"},{"type":"answer","identifier":"WH-HD-TK-I-0108","clientid":"9_114"},{"type":"answer","identifier":"WH-HD-TK-I-0036","clientid":"9_115"},{"type":"answer","identifier":"WH-HD-TK-I-0061","clientid":"9_116"},{"type":"answer","identifier":"WH-HD-TK-I-0062","clientid":"9_117"},{"type":"answer","identifier":"WH-HD-TK-I-0043","clientid":"9_118"},{"type":"answer","identifier":"WH-HD-TK-I-0026","clientid":"9_119"},{"type":"answer","identifier":"WH-HD-TK-I-0026","clientid":"9_120"},{"type":"question","identifier":"Exp_Device","clientid":"11"},{"type":"question","identifier":"WH_Stand_Gas","clientid":"12"},{"type":"question","identifier":"WH_Stand_Elec","clientid":"18"},{"type":"question","identifier":"Drip_Pan","clientid":"20"},{"type":"question","identifier":"WH_Straps","clientid":"21"},{"type":"question","identifier":"Sediment_Trap","clientid":"22"},{"type":"question","identifier":"Full_Open_Valve","clientid":"23"},{"type":"question","identifier":"Gas_Valve","clientid":"24"},{"type":"question","identifier":"Carb_Monox_Detect","clientid":"25"},{"type":"question","identifier":"Elec_Disconn","clientid":"26"},{"type":"question","identifier":"Gas_4in_Vent","clientid":"27"},{"type":"question","identifier":"Circuit_Breaker","clientid":"28"},{"type":"question","identifier":"Chimney_Liner","clientid":"29"},{"type":"question","identifier":"Emergency_Inst","clientid":"30"},{"type":"question","identifier":"PMT-WH-TK-EL-0001","clientid":"10"},{"type":"question","identifier":"PMT-WH-TK-GAS-0001","clientid":"44"},{"type":"answer","identifier":"WH-HD-TK-I-0078","clientid":"53_287"},{"type":"answer","identifier":"WH-HD-TK-I-0071","clientid":"53_288"},{"type":"answer","identifier":"WH-HD-TK-I-0075","clientid":"53_289"},{"type":"answer","identifier":"WH-HD-TK-I-0077","clientid":"53_290"},{"type":"answer","identifier":"WH-HD-TK-I-0069","clientid":"53_291"},{"type":"answer","identifier":"WH-HD-TK-I-0070","clientid":"53_292"},{"type":"answer","identifier":"WH-HD-TK-I-0074","clientid":"53_293"},{"type":"answer","identifier":"WH-HD-TK-I-0063","clientid":"53_294"},{"type":"answer","identifier":"WH-HD-TK-I-0064","clientid":"53_295"},{"type":"answer","identifier":"WH-HD-TK-I-0046","clientid":"53_296"},{"type":"answer","identifier":"WH-HD-TK-I-0066","clientid":"53_297"}]}"

                TextBox1.Text = "{""parameters"":{""quoteid"":10162,""date"":""2013-06-13"",""jobtype"":""WH-HD-T1"",""pricelevel"":""NV-C-00011"",""jurisdiction"":""NVBFAI00-00000127""},""elements"":[{""type"":""answer"",""identifier"":""WH-HD-TK-I-0056"",""clientid"":""9_24""},{""type"":""question"",""identifier"":""Drip_Pan"",""clientid"":""11""},{""type"":""question"",""identifier"":""Exp_Device"",""clientid"":""12""}]}"


            Case "PLACEORDER"
                '{""parameters"":""%7b%22quoteid%22%3a10006%2c%22customerid%22%3a7%2c%22date%22%3a%222014-02-21%22%2c%22customdata%22%3a%22CIS_API%2c1%22%7d"",""quoteid"":""100016"",""prodmode"":true,""debug"":false}
                s = "{""quoteid"":""10011"",""prodmode"":True}"


                  'Bogen
                s = "{""parameters"":""%7b%22quoteid%22%3a10011%2c%22customerid%22%3a7%2c%22date%22%3a%222019-06-26%22%2c%22customdata%22%3a%22BOGEN_DEV1%2c1%22%7d"",""quoteid"":""20066"",""prodmode"":true,""debug"":false}"

                s = "{""parameters"":""r1uXMLvn80ha5Uup2kqdvZUk9hLo/I/Bv6mS75vObxFKtKTguVvgnOM36CnMWc8AWibV1Fy54w+MsnY1mNLAzqzCCW/T9LaRlginLSh3MzX6RJymkmh8jANmmRKGZY4Y/XjKgr+GkIKUatoS+wWygLON4AJpy3RY29PpnNuAK7y70DDX+fmUvtZYruUbvf4dzXWMBAItBRrtblwkwjaZTwX8/L/iB0Uf+BQ5StDZU2VgL1HQ32tzvt13kMvTQut8G6Nmbuojx8XmHbtiXBCXTz3UURSdiuQMhp1a+67+BdKAtvSzoG+8VeuFIkYCGlqH5KOv3jCsC/ZQycTrVz4I9ittMX+oZVjZHY+8vaVTkvTjWBOE+5FDsdxJIN0j30Mu1uSKYB39tSR6bhHKJXhrnuZ4ZctK2GbIs2PnQzQQPRwPZvBqXfLE1g=="",""quoteid"":""10023"",""prodmode"":true,""debug"":false}"


 

                'LECO UAT
                s = "{""parameters"":""%7b%22quoteid%22%3a10002%2c%22customerid%22%3a7%2c%22date%22%3a%222014-02-21%22%2c%22customdata%22%3a%22LECO_UAT%2c1%22%7d"",""quoteid"":""10002"",""prodmode"":true,""debug"":false}"


                'FRANKE_UAT_OFFICIAL

                s = "{""parameters"":""%7b%22quoteid%22%3a10061%2c%22customerid%22%3a7%2c%22date%22%3a%222014-02-21%22%2c%22customdata%22%3a%22FRANKE_UAT_OFFICIAL%2c1%22%7d"",""quoteid"":""10061"",""prodmode"":true,""debug"":false}"




                'MONARCH

                s = "{""parameters"":""%7b%22quoteid%22%3a10003%2c%22customerid%22%3a7%2c%22date%22%3a%222014-02-21%22%2c%22customdata%22%3a%22MONARCH_LIVE%2c1%22%7d"",""quoteid"":""10003"",""prodmode"":true,""debug"":false}"


                'B1UAT

                s = "{""parameters"":""%7b%22quoteid%22%3a10094%2c%22customerid%22%3a7%2c%22date%22%3a%222014-02-21%22%2c%22customdata%22%3a%22SBOTESTUS%2c1%22%7d"",""quoteid"":""10094"",""prodmode"":true,""debug"":false}"


                'onrite

                s = "{""parameters"":""%7b%22quoteid%22%3a4706502%2c%22customerid%22%3a7%2c%22date%22%3a%222014-02-21%22%2c%22customdata%22%3a%22SBOTESTUS%2c1%22%7d"",""quoteid"":""470650"",""prodmode"":true,""debug"":false}"



                TextBox1.Text = s
            Case "SUBMITQUOTE"

                s = "{""parameters"":""%7b%22quoteid%22%3a1002%2c%22customerid%22%3a5%2c%22customernumber%22%3a%22C40000%22%2c%22pricelist%22%3a%22%22%2c%22date%22%3a%222019-10-22%22%2c%22customdata%22%3a  %22JCS_SBOTESTUS%2c1%22%2c%22currencycode%22%3a%22USD%22%7d"",""quoteid"":""100"",""prodmode"":true,""debug"":false}"



                'LECO UAT
                s = "{""parameters"":""%7b%22quoteid%22%3a10016%2c%22customerid%22%3a7%2c%22date%22%3a%222014-02-21%22%2c%22customdata%22%3a%22LECO_UAT%2c1%22%7d"",""quoteid"":""10016"",""prodmode"":true,""debug"":false}"



                TextBox1.Text = s


            Case "UPDATESUBMITTED"

                s = "{""parameters"":""%7b%22quoteid%22%3a10043%2c%22customerid%22%3a5%2c%22customernumber%22%3a%22C40000%22%2c%22pricelist%22%3a%22%22%2c%22date%22%3a%222019-10-22%22%2c%22customdata%22%3a  %22JCS_SBOTESTUS%2c1%22%2c%22currencycode%22%3a%22USD%22%7d"",""quoteid"":""10043"",""prodmode"":true,""debug"":false}"

                TextBox1.Text = s
            Case "PLACEORDERTEST"
                TextBox1.Text = "{""quoteid"":""100004"",""prodmode"":False}"
                'TextBox1.Text = "{""quoteid"":""10055"",""prodmode"":False}"
            Case "UPDATEORDER"

                'TextBox1.Text = "{""quoteid"":""10065"",""prodmode"":False}"
                'TextBox1.Text = "{""parameters"":""%7b%22quoteid%22%3a100030%2c%22customerid%22%3a7%2c%22date%22%3a%222014-02-21%22%2c%22customdata%22%3a%22CIS_API%2c1%22%7d"",""quoteid"":""100030"",""prodmode"":true,""debug"":false}"
                'TextBox1.Text = "{""quoteid"":""100527"",""prodmode"":True}"
                TextBox1.Text = "{""parameters"":""%7b%22quoteid%22%3a10063%2c%22customerid%22%3a7%2c%22date%22%3a%222014-02-21%22%2c%22customdata%22%3a%22SBOTESTUS%2c1%22%7d"",""quoteid"":""10063"",""prodmode"":true,""debug"":false}"
            Case "UPDATECUSTOMER"
                TextBox1.Text = "{""cardcode"":""1130641"",""prodmode"":True}"
            Case "UPDATEORDERTEST"
                TextBox1.Text = "{""quoteid"":""10030"",""prodmode"":False}"
            Case "COMPLETEORDER"
                TextBox1.Text = "{""quoteid"":""100037"",""prodmode"":False}"
            Case "COMPLETEORDERTEST"
                TextBox1.Text = "{""quoteid"":""10073"",""prodmode"":False}"
            Case "TEST"
                TextBox1.Text = "{""database"":""DMJPROP"",""prodmode"":False}"
            Case "TESTCISAPI"
                TextBox1.Text = "{""database"":""ONRITE_TEST"",""prodmode"":False}"
        End Select

        operation = selection

    End Sub
    Private Sub Button1_Click(sender As System.Object, e As System.EventArgs) Handles Button1.Click
        Dim source, data As String, bConnected As Boolean
        Dim oCompany As SAPbobsCOM.Company, s, sSkipCompany As String
        Dim oValidateGEO As ClsValidateGEO, obj As Object
        Dim w As New Jayrock.Json.JsonTextWriter, bOK As Boolean
        Dim sYN, sMsg As String




        Try
            sSkipCompany = System.Configuration.ConfigurationManager.AppSettings("SkipCompany")
        Catch ex As Exception
            sSkipCompany = "False"
        End Try

        Try

            TextBox2.Text = ""
            sMsg = ""
            source = "B1ToCIS_WCF_Test"
            data = TextBox1.Text


            If operation = "USGEOCoder" Then


                Try
                    obj = CType(JsonConvert.Import(data), JsonObject)
                Catch ex As Exception
                    EmitErrorBlock(w, "Invalid JSON Data")
                    'Return w.ToString
                End Try

                If (IsNothing(obj)) Then
                    EmitErrorBlock(w, "Invalid JSON Data")
                    'Return w.ToString
                End If

                oValidateGEO = New ClsValidateGEO
                bOK = oValidateGEO.HandleUSGeoCoder(source, w, obj)
                TextBox2.Text = w.ToString
                Exit Sub
            End If



            B1ServiceLayer = System.Configuration.ConfigurationManager.AppSettings("B1ServiceLayer")
            If IsNothing(B1ServiceLayer) Then
                B1ServiceLayer = ""
            End If


            oCISDLL2 = New clsCISDLL2(B1ServiceLayer)


            oCISDLL2.sExtKey = System.Configuration.ConfigurationManager.AppSettings("ExternalWebServiceKey")
            If IsNothing(oCISDLL2.sExtKey) Then
                oCISDLL2.sExtKey = String.Empty
            End If

            'SERVICE LAYER NO LONGER SUPPORTED BY WCF WINDOWS SERVICE. HANDLED IN WEB SERVICE B1T0CIS_WS!!!!!

            'If B1ServiceLayer.Trim <> "" Then
            '    'Connect to service Layer

            '    bConnected = clsCISDLL2.ConnectToB1ServiceLayer(oCISDLL2, True, sMsg)
            '    If bConnected = False Then
            '        TextBox2.Text = sMsg
            '        Exit Sub
            '    End If


            'Else
            'Connect to DIAPI
            oCompany = New SAPbobsCOM.Company
            bConnected = oCISDLL2.ConnectToB1(oCompany)
            oCISDLL2.oCompany = oCompany
            oCISDLL2.InitConstants()
            oCISDLL2.strCompanyDB = System.Configuration.ConfigurationManager.AppSettings("SAPDBName")

            'End If


            If bConnected = True Then

                s = oCISDLL2.HandleOneCall(operation, data, source)
                TextBox2.Text = s
            Else

                TextBox2.Text = "Company Not Connected: " & sMsg

            End If



        Catch ex As Exception
            TextBox2.Text = ex.Message
            Exit Sub
            'Dim ex1 As New Exception(ex.Message)
            'Throw ex1
        End Try


    End Sub
    Public Sub EmitErrorBlock(ByRef w As Jayrock.Json.JsonTextWriter, ByVal msgText As String)
        w = New Jayrock.Json.JsonTextWriter
        w.WriteStartObject()
        w.WriteMember("success")
        w.WriteBoolean(False)
        w.WriteMember("messages")
        w.WriteStartArray()
        w.WriteString(msgText)
        w.WriteEndArray()
        w.WriteEndObject()

    End Sub

    Private Sub Button2_Click(sender As System.Object, e As System.EventArgs)





    End Sub

End Class
