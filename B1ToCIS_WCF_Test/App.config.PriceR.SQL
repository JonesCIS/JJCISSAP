<?xml version="1.0"?>
<configuration>
  
  
  <configSections>
    <sectionGroup name="applicationSettings" type="System.Configuration.ApplicationSettingsGroup, System, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089" >
      <section name="B1ToCIS_WCF_Test.My.MySettings" type="System.Configuration.ClientSettingsSection, System, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b77a5c561934e089" requirePermission="false" />
    </sectionGroup>
  </configSections>
  <system.serviceModel>
    <client />
    <behaviors>
      <serviceBehaviors>
        <behavior name="">
          <serviceMetadata httpGetEnabled="false" />
          <serviceDebug includeExceptionDetailInFaults="false" />
        </behavior>
      </serviceBehaviors>
    </behaviors>
    <bindings>
      <netNamedPipeBinding>
        <binding name="netNamedPipeBindingConfig" closeTimeout="00:01:00"
          openTimeout="00:01:00" receiveTimeout="00:10:00" sendTimeout="00:01:00"
          transactionFlow="false" transferMode="Buffered" transactionProtocol="OleTransactions"
          hostNameComparisonMode="StrongWildcard" maxBufferPoolSize="524288"
          maxBufferSize="65536" maxConnections="10" maxReceivedMessageSize="65536">
          <readerQuotas maxDepth="2147483647" maxStringContentLength="2147483646"
            maxArrayLength="2147483647" maxBytesPerRead="2147483647" maxNameTableCharCount="2147483647" />
          <security mode="Transport">
            <transport protectionLevel="EncryptAndSign" />
          </security>
        </binding>
      </netNamedPipeBinding>
    </bindings>


    <services>
      <service name="WCFWinService.WCFService">
        <endpoint address="" binding="netNamedPipeBinding" bindingConfiguration="netNamedPipeBindingConfig" contract="WCFWinService.IWCFService">
          <identity>
            <dns value="localhost" />
          </identity>
        </endpoint>
        <endpoint address="mex" binding="mexNamedPipeBinding" bindingConfiguration="" contract="IMetadataExchange" />
        <host>
          <baseAddresses>
            <add baseAddress="net.pipe://Mel-PC-2011/WCF_CISAPI_Addresses/WCFWinService/WCFService/" />
          </baseAddresses>
        </host>
      </service>
    </services>
  </system.serviceModel>
  <appSettings>
    <add key="EventLogTrace" value="false" />
    <add key="DetailTrace" value="false" />
    <!--options for PriceList are LastEval or nothing-->
    <!--<add key="PriceList" value="LastEval" />-->
    <!--PriceWH only needed for LastEval
    <add key="PriceWH" value="01" />-->
    <add key="ServiceName" value="B1ToCIS_WCF" />
    
    
    <add key="SQLVersion" value="2016" />
    <!--<add key="B1ServiceLayer" value="https://hanab1vm2:50000/b1s/v1/" />-->
    <add key="ServerName" value="WIN7ULT1" />
    <add key="LicenseServer" value="" />
    <!--<add key="SAPDBName" value="JHINC"  hanab1vm2:50000 />-->
    <add key="SAPDBName" value="pricer_sandbox" />
    <!--<add key="SAPDBName" value="JHINC"     />-->
    <!--<add key="SAPDBName" value="OnriteTest" />-->
    <add key="DBUser" value="sa" />
    <add key="DBPassword" value="Duffy000" />
    <!--<add key="UseTrusted" value="TRUE" />-->
    <add key="SAPUser" value="manager" />
    <add key="SAPPassword" value="Duffy01!" />

    <!--
    <add key="SQLVersion" value="HANADB" />
    <add key="ServerName" value="hanab1vm2:30015" />
    <add key="SAPDBName" value="SEDUAT" />
    <add key="SAPUser" value="manager" />
    <add key="SAPPassword" value="duffy" />
    <add key="DBUser" value="SYSTEM" />
    <add key="DBPassword" value="Duffy000" />
    <add key="LicenseServer" value="hanab1vm2:40000"/>
    
     -->

    <add key="logfilepath" value="C:\Logfiles\CIS_UAT\" />
    <add key="USGUrl" value=""/>
    <add key="USGauthkey" value=""/>
    <add key="SkipCompany" value="False" />
  </appSettings>
  <startup>
    <supportedRuntime version="v4.0" sku=".NETFramework,Version=v4.0" />
  </startup>
  <system.web>
    <membership defaultProvider="ClientAuthenticationMembershipProvider">
      <providers>
        <add name="ClientAuthenticationMembershipProvider" type="System.Web.ClientServices.Providers.ClientFormsAuthenticationMembershipProvider, System.Web.Extensions, Version=4.0.0.0, Culture=neutral, PublicKeyToken=31bf3856ad364e35" serviceUri="" />
      </providers>
    </membership>
    <roleManager defaultProvider="ClientRoleProvider" enabled="true">
      <providers>
        <add name="ClientRoleProvider" type="System.Web.ClientServices.Providers.ClientRoleProvider, System.Web.Extensions, Version=4.0.0.0, Culture=neutral, PublicKeyToken=31bf3856ad364e35" serviceUri="" cacheTimeout="86400" />
      </providers>
    </roleManager>
  </system.web>
  <applicationSettings>
    <B1ToCIS_WCF_Test.My.MySettings>
      <setting name="B1ToCIS_WCF_Test_CIS_DbServ_Db_Webserv" serializeAs="String">
        <value>http://cisb1uat-dbserv.decisiondesign.com/db_webserv.asmx</value>
      </setting>
    </B1ToCIS_WCF_Test.My.MySettings>
  </applicationSettings>
</configuration>