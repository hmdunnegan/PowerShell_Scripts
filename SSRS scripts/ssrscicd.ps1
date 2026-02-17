#POWERSHELL HELP SECTION
<#
.SYNOPSIS
    Short Description

.DESCRIPTION
    This script will publish Microsoft SQL Server Reporting Service (SSRS) files to a distination server through a Azure DevOps pipeline.


.EXAMPLE
    Example of how to use this cmdlet

    Deploying a SSRS project without subfolder per database instance:
    .\SSRSCICD1.ps1 -LocalReportsPath 'C:\azagent\A1\_work\6\SSRSWebsite\SSRS_WEB_REPORTS\bin\Release' -ReportServerUri 'http://VMRS1/ReportServer/ReportService2010.asmx?wsdl' `
    -DataSourceFolderName 'ADO_DataSources' -DataSetFolderName 'ADO_Datasets' -ReportsFolderName 'ADO_WMSFGWebReports' -SubReportsFolderName "" -DataServerName 'VMSQLFG2' -DefaultDatabaseName 'WMSFG_ECSC_DB_Feature1' `
    -DataSourceUserName 'WMSFG_RS' -DataSourcePassword '***' -OverwriteDataSource 'Y' -OverwriteDataSet 'Y' -SetReportConnectionParameter 'Y' -SetDbNameConnectionToSubfolderInstance 'N' -verbose

.EXAMPLE
    Deploying a SSRS project with subfolder per database instance and change the database source to match subfolder instance:
    .\SSRSCICD1.ps1 -LocalReportsPath 'C:\azagent\A1\_work\6\SSRSWebsite\SSRS_WEB_REPORTS\bin\Release' -ReportServerUri 'http://VMRS1/ReportServer/ReportService2010.asmx?wsdl' `
    -DataSourceFolderName 'ADO_DataSources' -DataSetFolderName 'ADO_Datasets' -ReportsFolderName 'ADO_WMSFGWebReports' -SubReportsFolderName 'BGIN' -DataServerName 'VMSQLFG1' -DefaultDatabaseName 'WMSFG_ACS0_DB_Feature1' `
    -DataSourceUserName 'WMSFG_RS' -DataSourcePassword '***' -OverwriteDataSource 'Y' -OverwriteDataSet 'Y' -SetReportConnectionParameter 'Y' -SetDbNameConnectionToSubfolderInstance 'Y' -verbose

.EXAMPLE
    Deploying a SSRS project with subfolder per database instance and change the database source to match each subfolder instance for multiple subfolder instances:
    .\SSRSCICD1.ps1 -LocalReportsPath 'C:\azagent\A1\_work\6\SSRSWebsite\SSRS_WEB_REPORTS\bin\Release' -ReportServerUri 'http://VMRS1/ReportServer/ReportService2010.asmx?wsdl'  `
    -DataSourceFolderName 'ADO_DataSources' -DataSetFolderName 'ADO_Datasets' -ReportsFolderName 'ADO_WMSFGWebReports' -SubReportsFolderName ECSC,DCSC -DataServerName 'VMSQLFG1' -DefaultDatabaseName 'WMSFG_ACS0_DB_Feature1' `
    -DataSourceUserName 'WMSFG_RS' -DataSourcePassword '***' -OverwriteDataSource 'Y' -OverwriteDataSet 'Y' -SetReportConnectionParameter 'Y' -SetDbNameConnectionToSubfolderInstance 'Y' -verbose

.EXAMPLE
    Deploying a SSRS project with subfolder per database instance and without changing the database source
    .\SSRSCICD1.ps1 -LocalReportsPath 'C:\azagent\A1\_work\4\SSRS\ASNL_SSRS\bin\Release' -ReportServerUri 'http://VMRS4/ReportServer/ReportService2010.asmx?wsdl' `
    -DataSourceFolderName 'ADO_ASNLogistics_DataSources_Feature1' -DataSetFolderName 'ADO_ASNLogistics_Datasets_Feature1' -ReportsFolderName 'ADO_ASNLogistics_Reports_Feature1' -SubReportsFolderName 'BGIN' `
    -DataServerName 'VMSQLFGCENTRAL' -DefaultDatabaseName 'ASNLogistics_DB_Feature1' -DataSourceUserName 'WMSFG_RS' -DataSourcePassword '***' -OverwriteDataSource 'Y' -OverwriteDataSet 'Y' `
    -SetReportConnectionParameter 'N' -SetDbNameConnectionToSubfolderInstance 'N' -verbose

#>
<#
(C) 2020 Sumitomo Electric Wiring Systems, All rights reserved
__________________________________________________________________________________________________________
Script Name            :   SSRSCICD.ps1
Function outline       :   Deploy SSRS CICD pipeline script (HDT00500249)
Created By             :   Michael Dunnegan
Created on             :   08/11/2020
Report Type			   :   Powershell script
Calling Details		   :   Azure DevOps release pipeline
References             :   
Revision History       :   1.5.0
C:\azagent\A1\_work\6\SSRSScripts\SSRSCICD1.ps1 -LocalReportsPath 'C:\azagent\A1\_work\6\SSRSWebsite\SSRS_WEB_REPORTS\bin\Release' -ReportServerUri 'http://VMRS1/ReportServer/ReportService2010.asmx?wsdl' -DataSourceFolderName 'ADO_DataSources' -DataSetFolderName 'ADO_Datasets' -ReportsFolderName 'ADO_WMSFGWebReports' -SubReportsFolderName 'BGIN' -DataServerName 'VMSQLFG1' -DefaultDatabaseName 'WMSFG_ACS0_DB_Feature1' -DataSourceUserName 'WMSFG_RS' -DataSourcePassword '***' -OverwriteDataSource 'Y' -OverwriteDataSet 'Y' -SetReportConnectionParameter 'Y' -SetDbNameConnectionToSubfolderInstance 'N' -verbose
C:\azagent\A1\_work\4\SSRSScripts\SSRSCICD1.ps1 -LocalReportsPath 'C:\azagent\A1\_work\4\SSRS\ASNL_SSRS\bin\Release' -ReportServerUri 'http://VMRS4/ReportServer/ReportService2010.asmx?wsdl' -DataSourceFolderName 'ADO_ASNLogistics_DataSources_Feature1' -DataSetFolderName 'ADO_ASNLogistics_Datasets_Feature1' -ReportsFolderName 'ADO_ASNLogistics_Reports_Feature1' -SubReportsFolderName 'BGIN' -DataServerName 'VMSQLFGCENTRAL' -DefaultDatabaseName 'ASNLogistics_DB_Feature1' -DataSourceUserName 'WMSFG_RS' -DataSourcePassword '***' -OverwriteDataSource 'Y' -OverwriteDataSet 'Y' -SetReportConnectionParameter 'N' -SetDbNameConnectionToSubfolderInstance 'N' -verbose

__________________________________________________________________________________________________________
#>
#PARAMETERS
Param(
    [Parameter(Mandatory=$True,Position=1)]
    [string]$LocalReportsPath,
     
    [Parameter(Mandatory=$True,Position=2)]
    [string]$ReportServerUri,
     
    [Parameter(Mandatory=$True,Position=3)]
    [string]$DataSourceFolderName,
     
    [Parameter(Mandatory=$True,Position=4)]
    [string]$DataSetFolderName,

    [Parameter(Mandatory=$True,Position=5)]
    [string]$ReportsFolderName,
    
    [Parameter(Mandatory=$False,Position=6)]
    [string[]]$SubReportsFolderName,

    [Parameter(Mandatory=$False,Position=7)]
    [string]$DataServerName,

    [Parameter(Mandatory=$False,Position=8)]
    [string]$DefaultDatabaseName,

    [Parameter(Mandatory=$False,Position=9)]
    [string]$DataSourceUserName,

    [Parameter(Mandatory=$false,ValueFromPipeline=$true,Position=10)]
    [string]$DataSourcePassword,

    [Parameter(Mandatory=$False,Position=11)]
    [string]$GroupUserName,

    [Parameter(Mandatory=$False,Position=12)]
    [string]$GroupSecurityRole,

    [Parameter(Mandatory=$False,Position=13)]
    [string]$GroupSecurityAction,

    [Parameter(Mandatory=$False,Position=14)]
    [string]$GroupSecurityRecurse,

    [Parameter(Mandatory=$False,Position=15)]
    [string]$OverwriteDataSource,
    
    [Parameter(Mandatory=$False,Position=16)]
    [string]$OverwriteDataSet,
      
    [Parameter(Mandatory=$False,Position=17)]
    [string]$SetReportConnectionParameter,

    [Parameter(Mandatory=$False,Position=18)]
    [string]$SetDbNameConnectionToSubfolderInstance

)
#Check script execution policy so it runs correctly
$LocalMachineExecutionPolicy = Get-ExecutionPolicy -Scope LocalMachine 
if ($LocalMachineExecutionPolicy -ne "Bypass") 
    { Set-ExecutionPolicy Bypass -Scope LocalMachine -force;
     Write-Verbose "Excecution Policy Updated for LocalMachine Scope";
    }
else {Write-Verbose "Excecution Policy Correct for LocalMachine Scope";
    }

#Verify SSRS tools are installed:
#write-output "Verify SSRS ReportingServicesTools are installed:";
#if ((Get-Command -Module ReportingServicesTools) -eq $false)
#{
#    #installs SSRS ReportingServicesTools 
#    Write-Output '';
#    Write-Output 'Installing ReportingServicesTools';
#    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls, [Net.SecurityProtocolType]::Tls11, [Net.SecurityProtocolType]::Tls12, [Net.SecurityProtocolType]::Ssl3;
#    [Net.ServicePointManager]::SecurityProtocol = "Tls, Tls11, Tls12, Ssl3";       
#    Invoke-Expression (Invoke-WebRequest https://aka.ms/rstools -Proxy 'http://172.30.4.9:8080');
#}
#else
#{Write-Output '';
# Write-Output 'ReportingServicesTools already installed';}

#Now process SSRS pipeline details

#VARIABLES
$ReportsParentFolder = "/";
$DataSourceFolder = $ReportsParentFolder + $DataSourceFolderName ;
$DataSetFolder =  $ReportsParentFolder + $DataSetFolderName ;
$ReportsFolder =  $ReportsParentFolder + $ReportsFolderName ;


#Overwrite DataSource properties
$blnOverwriteDataSource = if ($OverwriteDataSource -eq 'Y')
{1}
else
{0}

#Overwrite Dataset properties
$blnOverwriteDataDataSet = if ($OverwriteDataSet -eq 'Y')
{1}
else
{0}

#GroupSecurityRecurse properties
$blnGroupSecurityRecurse = if ($GroupSecurityRecurse -eq 'Y')
{1}
else
{0}

#SetReportConnectionParameter properties
$blnSetReportConnectionParameter = if ($SetReportConnectionParameter -eq 'Y')
{1}
else
{0}

#$SetDbNameConnectionToSubfolderInstance properties
$blnDbNameConnectionSubfolderInstance = if ($SetDbNameConnectionToSubfolderInstance -eq 'Y')
{1}
else
{0}

Write-Output "";
Write-Output "Refreshing reports";
Write-Verbose "LocalReportsPath: $LocalReportsPath";
Write-Verbose "ReportServerUri: $ReportServerUri";
Write-Verbose "DataSource Folder: $DataSourceFolder";
Write-Verbose "DataSet Folder: $DataSetFolder";
Write-Verbose "Reports Folder: $ReportsFolder";
Write-Verbose "SubReports Folder: $SubReportsFolderName";
Write-Verbose "DataSource UserName: $DataSourceUserName";
Write-Output ""

#CONNECT TO SSRS SERVER
try{
#create proxy
Write-Verbose "Reportserver: $ReportServerUri";
Write-Host "Creating Proxy, connection to: $ReportServerUri";
Write-Output "";
$Global:proxy = New-RsWebServiceProxy -ReportServerUri $ReportServerUri;
$valReportServerUri = ($Global:proxy -ne $null);
Write-Verbose "Valid URL Found: $ReportServerUri";
Write-Verbose "";
}
catch{
$valProxyError = $_.Exception.Message;
Write-Error $valProxyError;
Write-Output "";
}

#region Set the PsNullString namespace to a real null value - this is necessary because of a bug documented here: https://social.msdn.microsoft.com/Forums/en-US/95988820-29b5-4655-80db-ff4ca9a48974/powershell-query-to-ssrs-reportingservice2010-getitemparamters-method?forum=sqlreportingservices
$b = @"
using System;
namespace PsNullString
{
public class NullString
{
    public override string ToString() { return null;}
}
}
"@
add-type $b
#endregion

if ($null -eq $SubReportsFolderName)
  {$SubReportsFolderName = ""}

function Deploy-DataSources()
    { Write-Output "Refreshing Datasources.";
      try { $allitems = $proxy.ListChildren("/",$true); }
      catch { throw $_.Exception; }
      foreach ($o in $input)
      {
        Write-Verbose "Checking DataSource $DataSourceFolder/$($o.BaseName) exists on server.";
        try
        {$dataSourceInfo = $proxy.GetItemType("$DataSourceFolder/$($o.BaseName)");  
        if ($dataSourceInfo -eq "DataSource")
          {Write-Verbose "Datasource Exists on Server"
           if ($blnOverwriteDataSource -eq 1)
            {Write-Verbose "Refreshing DataSource $DataSourceFolder/$($o.BaseName)";
             [xml]$XmlDataSourceDefinition = Get-Content $o.FullName;
             $xmlDataSourceName = $XmlDataSourceDefinition.RptDataSource | Where-Object {$_ | get-member ConnectionProperties}; 
             try { $type = $proxy.GetType().Namespace; }
             catch { throw $_.Exception; }
             Write-Output "Validate datasource name on rdl file: "$xmlDataSourceName.Name;
             $srcXMLDataSourceName = $xmlDataSourceName.Name;
             #validate that the datasource file name matches the internal shared datasource name so it can be updated correctly  
             $srcXMLDataSourceName = $xmlDataSourceName.Name;
             if ( $srcXMLDataSourceName -ne $($o.BaseName))
              {
               Write-Output "Internal DataSource Reference Name $srcXMLDataSourceName does not match the file name of datasource: $($o.BaseName)";
               Write-Output "Cannot update the datasource correctly for the filename.  Please correct this.";
               exit;
              }
             $dataSourceDefinitionType = ($type + '.DataSourceDefinition');                         
             $dataSourceDefinition = new-object ($dataSourceDefinitionType);
             $dataSourceDefinition.Extension = $xmlDataSourceName.ConnectionProperties.Extension;           
             $dataSourceDefinition.ConnectString = "Data Source=$DataServerName;Initial Catalog=$DefaultDatabaseName";          
             $credentialRetrievalDataType = ($type + '.CredentialRetrievalEnum');
             $credentialRetrieval = new-object ($credentialRetrievalDataType);
             $credentialRetrieval.value__ = 1;# Stored
             $dataSourceDefinition.Enabled = $true
             $dataSourceDefinition.CredentialRetrieval = "Store";
             $dataSourceDefinition.WindowsCredentials = $false;
             $dataSourceDefinition.UserName = $DataSourceUserName;
             $dataSourceDefinition.Password = $DataSourcePassword;
             try { $newDataSource = $proxy.CreateDataSource($xmlDataSourceName.Name,$DataSourceFolder,$true,$dataSourceDefinition,$null); }
             catch { throw $_.Exception; }
            }
           else
            {Write-Output "Cannot overwrite DataSource! OverwriteDataSource flag disabled.";}
         }
        else
         {  Write-Verbose "Creating DataSource $DataSourceFolder/$($o.BaseName)";
           [xml]$XmlDataSourceDefinition = Get-Content $o.FullName;
           $xmlDataSourceName = $XmlDataSourceDefinition.RptDataSource | Where-Object {$_ | get-member ConnectionProperties};            
           try { $type = $proxy.GetType().Namespace; }
           catch { throw $_.Exception; }
           #validate that the datasource file name matches the internal shared datasource name so it can be updated correctly  
           $srcXMLDataSourceName = $xmlDataSourceName.Name;
           if ( $srcXMLDataSourceName -ne $($o.BaseName))
            {
             Write-Output "Internal DataSource Reference Name $srcXMLDataSourceName does not match the file name of datasource: $($o.BaseName)";
             Write-Output "Cannot update the datasource correctly for the filename.  Please correct this.";
             exit;
            }
           $dataSourceDefinitionType = ($type + '.DataSourceDefinition');           
           $dataSourceDefinition = new-object ($dataSourceDefinitionType);
           $dataSourceDefinition.Extension = $xmlDataSourceName.ConnectionProperties.Extension;           
           $dataSourceDefinition.ConnectString = "Data Source=$DataServerName;Initial Catalog=$DefaultDatabaseName";          
           $credentialRetrievalDataType = ($type + '.CredentialRetrievalEnum');
           $credentialRetrieval = new-object ($credentialRetrievalDataType);
           $credentialRetrieval.value__ = 1;# Stored
           $dataSourceDefinition.Enabled = $true
           $dataSourceDefinition.CredentialRetrieval = "Store";
           $dataSourceDefinition.WindowsCredentials = $false;
           $dataSourceDefinition.UserName = $DataSourceUserName;
           $dataSourceDefinition.Password = $DataSourcePassword;
           try { $newDataSource = $proxy.CreateDataSource($xmlDataSourceName.Name,$DataSourceFolder,$true,$dataSourceDefinition,$null); }
           catch { throw $_.Exception; }
        }
      }
      catch
      {throw $_.Exception;}      
    }
 Write-Output "Finished refreshing DataSource.";
}

##########################################
#Checking for SSRS RDS file exists to deploy
if ((Test-Path -Path $LocalReportsPath\*.rds) -eq "True")
{   
    ##########################################
    #Create DataSource Folder
    try
     {
      Write-Output "Create/Updating Report Data Source";
      Write-Output "Checking for Report Data Source Folder";
      if ($proxy.GetItemType($DataSourceFolder) -eq "Folder")
       {
         Write-Output "Folder: $DataSourceFolderName already exists.";
       }
      else
       {
         Write-Output "";
         $proxy.CreateFolder($DataSourceFolderName,$ReportsParentFolder,$null);
         Write-Output "Created new Data Source Folder:$DataSourceFolder";
       }

      #Create DataSource SubFolders
      try
       {
         
         if ($SubReportsFolderName.Contains(""))
          {
            Write-Output "";
            Write-Output "No Subfolders to create.";
            ### ******* Write Data Source to folder if exist ****
            get-childitem $LocalReportsPath *.rds | Deploy-DataSources; 
          }
         else
          {
            
             foreach ($subfolder in $SubReportsFolderName)
              {
                #build subfolder path for datasource to validate if exists
                $sub_dbsrc_folderpath = $DataSourceFolder + $ReportsParentFolder + $subfolder; 
                if ($blnDbNameConnectionSubfolderInstance -eq 1)   
                 { #set the defaultdbname to the matching subfolder warehouse code
                   $defaultDBName = $DefaultDatabaseName;
                   $extract_whcode = $defaultDBName.Substring(6,4);
                   Write-Output "$extract_whcode";
                   Write-Output "Replace old db value $extract_whcode with $subfolder";
                   $DefaultDatabaseName = $DefaultDatabaseName.Replace($extract_whcode,$subfolder);
                 }

                Write-Verbose "DataSource Subfolder path is $sub_dbsrc_folderpath"; 
                #Check subfolder path for datasource to validate if exists                                          
                if ($proxy.GetItemType($sub_dbsrc_folderpath) -eq "Folder")
                 {
                    Write-Output "";
                    Write-Output "Subfolder: $sub_dbsrc_folderpath already exists.";
                 }
                else
                 {
                     #Create subfolder path for datasource 
                    Write-Output "";
                    Write-Verbose "DataSource Subfolder being created: $subfolder";
                    Write-Verbose "DataSource folder that subfolder is under: $DataSourceFolder";
                    try{$newfolder = $proxy.CreateFolder($subfolder,$DataSourceFolder,$properties);}
                    catch{throw $_.Exception;}
                    Write-Output "Created new Subfolder: $sub_dbsrc_folderpath";
                 }                 
                 ## ******* Set Data Source folder to subfolder that needs rds files **** 
                 $DataSourceFolder = $sub_dbsrc_folderpath;
                 ### ******* Write Data Source to folder if exist ****
                 get-childitem $LocalReportsPath *.rds | Deploy-DataSources;
                 ## ******* Reset Data Source folder back on level to root folder to prepare for next subfolder in array ****
                 $DataSourceFolder = $ReportsParentFolder + $DataSourceFolderName;
                 if ($blnDbNameConnectionSubfolderInstance -eq 1)   
                  {$DefaultDatabaseName = $defaultDBName;}
              }
          }
        }
      catch [System.Web.Services.Protocols.SoapException]
       {$msg = "Error creating folder: $subfolder. Msg: '{0}'" -f $_.Exception.Detail.InnerText
        Write-Error $msg ;
       }          
     }
    catch [System.Web.Services.Protocols.SoapException]
     {$msg = "Error creating folder: $DataSourceFolderName. Msg: '{0}'" -f $_.Exception.Detail.InnerText
      Write-Error $msg ;
     }  

    
}
else
{ Write-Verbose "";
  Write-Output "No Data Source found - Skippping Report Data Source deployment";}

function Deploy-DataSet()
    { Write-Output "Refreshing DataSets.";
      try { $allitems = $proxy.ListChildren("/",$true); }
      catch { throw $_.Exception; }

      foreach ($o in $input)
      { Write-Verbose "Checking DataSet $DataSetFolder/$($o.BaseName) exists on server.";      
        try { $dataSetInfo = $proxy.GetItemType("$DataSetFolder/$($o.BaseName)");
              if ($dataSetInfo -eq "DataSet")
                  { Write-Verbose "DataSet Exists on Server";
                    if ($blnOverwriteDataSet -eq 1)
                      {Write-Verbose "Refreshing DataSet $DataSetFolder/$($o.BaseName)";
                       $DataSetFile = Get-Content -Path $o.FullName;                    
                       $DataSetName = $($o.BaseName);
                       $stream = [System.IO.File]::ReadAllBytes( $($o.FullName));
                       $warnings =@();
                       #Create dataset item in the server
                       try { $newDataSet = $proxy.CreateCatalogItem("DataSet","$($o.BaseName)","$DataSetFolder",$true,$stream,$null,[ref]$warnings);
                             write-host "Dataset created successfully";
                           }
                       catch { throw $_.Exception; }
                       #relink dataset to datasource
                       Write-Verbose "Updating Datasource reference"; 
                       [xml]$XmlDataSetDefinition = Get-Content $o.FullName;
                       $xmlDataSourceReference = $XmlDataSetDefinition.SharedDataSet.DataSet | Where-Object {$_ | get-member Query};
                       try{ $dataSetDataSources = $proxy.GetItemDataSources("$($newDataSet.Path)"); }
                       catch{ throw $_.Exception; }
                       foreach ($dataSetDataSource in $dataSetDataSources)
                        { #Should only be one!
                           $proxyNamespace = $dataSetDataSource.GetType().Namespace;
                           $newDataSourceReference = New-Object ("$proxyNamespace.DataSource");
                           $newDataSourceReference.Name = $dataSetDataSource.Name;
                           $newDataSourceReference.Item = New-Object ("$proxyNamespace.DataSourceReference");
                           $newDataSourceReference.Item.Reference = "$DataSourceFolder/$($xmlDataSourceReference.Query.DataSourceReference)";
                           $dataSetDataSource.item = $newDataSourceReference.Item;
                           try { $proxy.SetItemDataSources("$DataSetFolder/$DataSetName", $newDataSourceReference);
                               }
                           catch{ throw $_.Exception; }                      
                        }
					   Write-Verbose "DataSet has been relinked to DataSource reference.";
                      }
                    else
                      {Write-Output "Cannot overwrite DataSet! OverwriteDataSet flag disabled.";}
                  }
              else
                  {
                    Write-Verbose "Creating DataSet $DataSetFolder/$($o.BaseName)";
                    $DataSetFile = Get-Content -Path $o.FullName;                    
                    $DataSetName = $($o.BaseName);
                    $stream = [System.IO.File]::ReadAllBytes( $($o.FullName));
                    $warnings =@();
                    #Create dataset item in the server
                    try { $newDataSet = $proxy.CreateCatalogItem("DataSet","$($o.BaseName)","$DataSetFolder",$true,$stream,$null,[ref]$warnings);
                          write-host "Dataset created successfully";
                        }
                    catch { throw $_.Exception; }
                    #relink dataset to datasource
                    Write-Verbose "Updating Datasource reference"; 
                    [xml]$XmlDataSetDefinition = Get-Content $o.FullName;
                    $xmlDataSourceReference = $XmlDataSetDefinition.SharedDataSet.DataSet | Where-Object {$_ | get-member Query};
                    try{ $dataSetDataSources = $proxy.GetItemDataSources("$($newDataSet.Path)"); }
                    catch{ throw $_.Exception; }
                    foreach ($dataSetDataSource in $dataSetDataSources)
                        { #Should only be one!
                        $proxyNamespace = $dataSetDataSource.GetType().Namespace;
                        $newDataSourceReference = New-Object ("$proxyNamespace.DataSource");
                        $newDataSourceReference.Name = $dataSetDataSource.Name;
                        $newDataSourceReference.Item = New-Object ("$proxyNamespace.DataSourceReference");
                        $newDataSourceReference.Item.Reference = "$DataSourceFolder/$($xmlDataSourceReference.Query.DataSourceReference)";
                        $dataSetDataSource.item = $newDataSourceReference.Item;
                        try { $proxy.SetItemDataSources("$DataSetFolder/$DataSetName", $newDataSourceReference);
                        }
                        catch{ throw $_.Exception; } 
                        }
					Write-Verbose "DataSet has been relinked to DataSource reference.";
                  }
            }
        catch { throw $_.Exception; }
        }      
    Write-Output "Finished refreshing DataSets.";
    }


##########################################
#Checking for SSRS RSD files exists to deploy
if ((Test-Path -Path $LocalReportsPath\*.rsd) -eq "True")
{
    ##########################################
    #Create DataSet Folder
    try
    {
     Write-Output "";
     Write-Output "Create/Updating Report DataSets";
     Write-Output "Checking for Report DataSet Folder";
     if ($proxy.GetItemType($DataSetFolder) -eq "Folder")
         {
          Write-Output "";
          Write-Output "Folder: $DataSetFolderName already exists.";
         }
     else
         {
          Write-Output "";
          $proxy.CreateFolder($DataSetFolderName,$ReportsParentFolder,$null)
          Write-Output "Created new DataSet Folder:$DataSetFolder";
         }
      # Create any needed SubFolders
     try
      {
         if ($SubReportsFolderName.contains(""))
          {
            Write-Output "";
            Write-Output "No SubFolders to create.";
            ### ******* Write Data Source to folder if exist ****
            get-childitem $LocalReportsPath *.rsd | Deploy-DataSet; 
          }
         else
          { 
             foreach ($subfolder in $SubReportsFolderName)
              {
                #build subfolder path for datasource to validate if exists
                $sub_dbsrc_folderpath = $DataSourceFolder + $ReportsParentFolder + $subfolder; 
                #build subfolder path for datasets to validate if exists
                $sub_dataset_folderpath = $DataSetFolder + $ReportsParentFolder + $subfolder; 

                if ($blnDbNameConnectionSubfolderInstance -eq 1)   
                {   #set the defaultdbname to the matching subfolder warehouse code
                    $defaultDBName = $DefaultDatabaseName;
                    $extract_whcode = $defaultDBName.Substring(6,4);
                    Write-Output "$extract_whcode";
                    Write-Output "Replace old db value $extract_whcode with $subfolder";
                    $DefaultDatabaseName = $DefaultDatabaseName.Replace($extract_whcode,$subfolder);
                }

                Write-Verbose "DataSource Subfolder path is $sub_dbsrc_folderpath"; 
                Write-Verbose "DataSet Subfolder path is $sub_dataset_folderpath"; 
                #Check subfolder path for datasets to validate if exists                                          
                if ($proxy.GetItemType($sub_dataset_folderpath) -eq "Folder")
                 {
                    Write-Output "";
                    Write-Output "Subfolder: $sub_dataset_folderpath already exists.";
                 }
                else
                 {
                     #Create subfolder path for datasets 
                    Write-Output "";
                    Write-Verbose "DataSet Subfolder being created: $subfolder";
                    Write-Verbose "DataSet folder that subfolder is under: $DataSetFolder";
                    try{$newfolder = $proxy.CreateFolder($subfolder,$DataSetFolder,$properties);}
                    catch{throw $_.Exception;}
                    Write-Output "Created new Subfolder: $sub_dataset_folderpath";
                 }                 
                 ## ******* Set Data Source folder to subfolder that needs rds files **** 
                 $DataSourceFolder = $sub_dbsrc_folderpath;
                 ## ******* Set Datasets folder to subfolder that needs rsd files **** 
                 $DataSetFolder = $sub_dataset_folderpath;
                 ### ******* Write Data Source to folder if exist ****
                 get-childitem $LocalReportsPath *.rsd | Deploy-DataSet; 


                 ## ******* Reset Data Source folder back on level to root folder to prepare for next subfolder in array ****
                 $DataSourceFolder = $ReportsParentFolder + $DataSourceFolderName;
                 $DataSetFolder = $ReportsParentFolder + $DataSetFolderName;
                 if ($blnDbNameConnectionSubfolderInstance -eq 1)   
                  { $DefaultDatabaseName = $defaultDBName;}
              }
          }
        }
      catch [System.Web.Services.Protocols.SoapException]
       {$msg = "Error creating folder: $subfolder. Msg: '{0}'" -f $_.Exception.Detail.InnerText
        Write-Error $msg ;
       }          


   }
    catch [System.Web.Services.Protocols.SoapException]
    {$msg = "Error creating folder: $DataSetFolder. Msg: '{0}'" -f $_.Exception.Detail.InnerText
     Write-Error $msg ;
    }


     
}
else
{ Write-Verbose "";
  Write-Output "No DataSets found - Skippping Report DataSet deployment";}

##########################################
#Declare function to Create SSRS Report Folders
function Deploy-Reports()
{
    Write-Verbose "";
    Write-Output "Refreshing Reports.";    
    try { $allitems = $proxy.ListChildren("/",$true); }

    catch { throw $_.Exception; }
    $folderInfo = $proxy.GetItemType("$ReportsFolder");

    # Iterate each report file
    foreach ($o in $input)
    {Write-Output "Checking report $ReportsFolder/$($o.BaseName) exists on server.";
     try 
     {$reportInfo = $proxy.GetItemType("$ReportsFolder/$($o.BaseName)"); 
      if ($reportInfo -eq "Report")
       {Write-Output "Report Exists on Server";
       #Check if deployed report is newer than existing reports last update stamp          
       $DeployedReport_LastUpdateStamp = [datetime](Get-ChildItem $($o) | Sort-Object -Property LastWriteTime | Select-Object -First 1).LastWriteTime;
       $ReportonServer_LastUpdateStamp = [datetime]($proxy.ListChildren("/",$true) | Where-Object Name -eq "$($o.BaseName)" | SELECT-Object -Property ModifiedDate | Select-Object -First 1).ModifiedDate;
       if ($DeployedReport_LastUpdateStamp -gt $ReportonServer_LastUpdateStamp)
       {Write-Verbose "Refreshing report $ReportsFolder/$($o.BaseName)";
        $stream = [System.IO.File]::ReadAllBytes( $($o.FullName));
        $warnings =@();
        try { $newReport = $proxy.CreateCatalogItem("Report","$($o.BaseName)","$ReportsFolder",$true,$stream,$null,[ref]$warnings);            }
        catch {throw $_.Exception; } 

        #Relink Report to datasource
        Write-Verbose "Relink Datasource to report references"; 
        if ((Test-Path -Path $LocalReportsPath\*.rds) -eq "True")
        {#Relink report to datasource
         Write-Verbose "";
         Write-Verbose "Updating Datasource reference";
         try { $allitems = $proxy.ListChildren("$DataSourceFolder",$true); }
         catch { throw $_.Exception; }
         $folderInfo = $proxy.GetItemType("$ReportsFolder");

         # Iterate each report file
         try { $reportDataSources = $proxy.GetItemDataSources("$ReportsFolder/$($o.BaseName)"); }
         catch { throw $_.Exception; }
         foreach ($reportDataSource in $reportDataSources)
         {$serverDataSourceItem = $allitems | Where-Object {($_.TypeName -eq "DataSource") -and ($_.Path -eq 
          "$DataSourceFolder/$($reportDataSource.Name)")};
         $proxyNamespace = $reportDataSource.GetType().Namespace;
         $newDataSourceReference = New-Object "$($proxyNamespace).Datasource";
         $newDataSourceReference.Name = $reportDatasource.Name;
         $newDataSourceReference.Item = New-Object "$($proxyNamespace).DataSourceReference";
         $newDataSourceReference.Item.Reference = $serverDataSourceItem.Path;
         $reportDataSource.item = $newDataSourceReference.Item;
         try { $proxy.SetItemDataSources("$ReportsFolder/$($o.BaseName)", @($newDataSourceReference)); }
         catch { throw $_.Exception; }          
         }
        }
        else
        {#If its an Embedded Data Source Set Reports Username/Password values               
               Write-Verbose "";
               Write-Verbose "Setting Custom Data Source Settings on $ReportsFolder/$($o.BaseName)";
               [xml]$XmlDataSourceDefinition = Get-Content $o.FullName;
               $xmlDataSourceName = $proxy.GetItemDataSources("$ReportsFolder/$($o.BaseName)");                
               $xmlDataSourceName[0].Item.CredentialRetrieval = "Store"
               $xmlDataSourceName[0].Item.UserName = $DataSourceUserName;
               $xmlDataSourceName[0].Item.Password = $DataSourcePassword;               
               try{$proxy.SetItemDataSources("$ReportsFolder/$($o.BaseName)", $xmlDataSourceName);}
               catch{ throw $_.Exception; }
        }
            
        #Relink Report to datasets
        Write-Verbose "Relink Datasets to report references"; 
        if ((Test-Path -Path $LocalReportsPath\*.rsd) -eq "True")
        {#Relink report to datasource
         Write-Verbose "";
        Write-Verbose "Updating Datasets reference";
         try { $allitems = $proxy.ListChildren("$DataSetFolder",$true); }
         catch { throw $_.Exception; }
         $folderInfo = $proxy.GetItemType("$ReportsFolder"); 
         [xml]$XmlReportDefinition = Get-Content $o.FullName;
         if (($XmlReportDefinition.Report.DataSets.DataSet.Name).Count -gt 0)
         {$SharedDataSets = $XmlReportDefinition.Report.DataSets.Dataset | Where-Object {$_ | get-member SharedDataSet};
          $DataSetReferences = @();                  
          try{ $reportDataSetReferences = $proxy.GetItemReferences("$ReportsFolder/$($o.BaseName)", "DataSet") | Where-Object {$null -eq $_.Reference}; }
          catch{ throw $_.Exception; }
          $newDataSetReferences = @();
          foreach ($reportDataSetReference in $reportDataSetReferences)
          {
           $serverDataSetReference = $allitems | Where-Object {($_.TypeName -eq "DataSet") -and 
              ($_.Path -eq "$DataSetFolder/$($reportDataSetReference.Name)")};
           $proxynamespace =$reportDataSetReference.Gettype().NameSpace;
           $newDataSetReference = New-Object "$($proxyNamespace).ItemReference";
           $newDataSetReference.Name = $serverDataSetReference.Name;
           $newDataSetReference.Reference = $serverDataSetReference.Path;
           $newDataSetReferences += $newDataSetReference;
          }
          try{$proxy.SetItemReferences("$ReportsFolder/$($o.BaseName)", @($newDataSetReferences));}
          catch{ throw $_.Exception; }
         }
        }
        else
        {Write-Output "";
         Write-Output "No Datasets to relink reports to.";}

            #Update Reports Connection Parameter string
            Write-Verbose "Checking if Report Connnection Parameter needs to be updated";
            if ($blnSetReportConnectionParameter -eq 1)              
            {Write-Verbose "";
            [xml]$XmlReportDefinition = Get-Content $o.FullName;
            if (($XmlReportDefinition.Report.ReportParameters.ReportParameter.name | Where-Object {$_ -match "P_ConnectionString"}).Count -gt 0)
            {
            Write-Verbose "Updating Reports Connnection Parameter";               
            $historyID = New-Object PsNullString.NullString;
            [bool]$forRendering = $false;
            $ParameterValue = @();
            $credentials = @();
            $reportParameterReferences = @();
            $value="Data Source=$DataServerName;Initial Catalog=$DefaultDatabaseName"   #############
            $reportParameterReferences = $proxy.GetItemParameters("$ReportsFolder/$($o.BaseName)",$historyID,$forRendering, $ParameterValue, $credentials) | Where-Object {$_.Name -match "P_ConnectionString"};                                  
            $newreportParameterReference = $reportParameterReferences;
            $newreportParameterReference.DefaultValues = $value;               
            try{$proxy.SetItemParameters("$ReportsFolder/$($o.BaseName)", $newreportParameterReference);}
                catch{ throw $_.Exception; }
            }
            }
            else
            {Write-Verbose "";
            Write-Output "Report Connnection Parameter does not exit - No Report Connnection Parameter to update.";}
              
            #Set Reports Username/Password values
        }
        else
        {Write-Output "No update is needed";}          
       }
      else
      {Write-Verbose "Creating report $ReportsFolder/$($o.BaseName)";
       $stream = [System.IO.File]::ReadAllBytes( $($o.FullName));
       $warnings =@();
       try { $newReport = $proxy.CreateCatalogItem("Report","$($o.BaseName)","$ReportsFolder",$true,$stream,$null,[ref]$warnings);            }
       catch {throw $_.Exception; }
       #Relink Report to datasource
       Write-Verbose "Relink Datasource to report references"; 
       if ((Test-Path -Path $LocalReportsPath\*.rds) -eq "True")
       {#Relink report to datasource
        Write-Verbose "";
        Write-Verbose "Updating Datasource reference";
        try { $allitems = $proxy.ListChildren("$DataSourceFolder",$true); }
        catch { throw $_.Exception; }
        $folderInfo = $proxy.GetItemType("$ReportsFolder");

        # Iterate each report file        
        try { $reportDataSources = $proxy.GetItemDataSources("$ReportsFolder/$($o.BaseName)"); }
        catch { throw $_.Exception; }
        foreach ($reportDataSource in $reportDataSources)
        {
         $serverDataSourceItem = $allitems | Where-Object {($_.TypeName -eq "DataSource") -and ($_.Path -eq 
           "$DataSourceFolder/$($reportDataSource.Name)")};
         $proxyNamespace = $reportDataSource.GetType().Namespace;
         $newDataSourceReference = New-Object "$($proxyNamespace).DataSource";
         $newDataSourceReference.Name = $reportDatasource.Name;
         $newDataSourceReference.Item = New-Object "$($proxyNamespace).DataSourceReference";
         $newDataSourceReference.Item.Reference = $serverDataSourceItem.Path;
         $reportDataSource.item = $newDataSourceReference.Item;
         try { $proxy.SetItemDataSources("$ReportsFolder/$($o.BaseName)", @($newDataSourceReference)); }
         catch { throw $_.Exception; }
        }
       }
       else
       {#If its an Embedded Data Source Set Reports Username/Password values               
               Write-Verbose "";
               Write-Verbose "Setting Custom Data Source Settings on $ReportsFolder/$($o.BaseName)";
               [xml]$XmlDataSourceDefinition = Get-Content $o.FullName;
               $xmlDataSourceName = $proxy.GetItemDataSources("$ReportsFolder/$($o.BaseName)");                
               $xmlDataSourceName[0].Item.CredentialRetrieval = "Store"
               $xmlDataSourceName[0].Item.UserName = $DataSourceUserName;
               $xmlDataSourceName[0].Item.Password = $DataSourcePassword;               
               try{$proxy.SetItemDataSources("$ReportsFolder/$($o.BaseName)", $xmlDataSourceName);}
               catch{ throw $_.Exception; }
        }

       #Relink Report to datasets
       Write-Verbose "Relink Datasets to report references"; 
       if ((Test-Path -Path $LocalReportsPath\*.rsd) -eq "True")
       {#Relink report to datasource
         Write-Verbose "";
         Write-Verbose "Updating Datasets reference";
         try { $allitems = $proxy.ListChildren("$DataSetFolder",$true); }
         catch { throw $_.Exception; }
         $folderInfo = $proxy.GetItemType("$ReportsFolder"); 
         [xml]$XmlReportDefinition = Get-Content $o.FullName;
         if (($XmlReportDefinition.Report.DataSets.DataSet.Name).Count -gt 0)
         {
          $SharedDataSets = $XmlReportDefinition.Report.DataSets.Dataset | Where-Object {$_ | get-member SharedDataSet};
          $DataSetReferences = @();                  
          try{ $reportDataSetReferences = $proxy.GetItemReferences("$ReportsFolder/$($o.BaseName)", "DataSet") | Where-Object {$_.Reference -eq $null}; }
          catch{ throw $_.Exception; }
          $newDataSetReferences = @();
          foreach ($reportDataSetReference in $reportDataSetReferences)
          {
           $serverDataSetReference = $allitems | Where-Object {($_.TypeName -eq "DataSet") -and 
             ($_.Path -eq "$DataSetFolder/$($reportDataSetReference.Name)")};
           $proxynamespace =$reportDataSetReference.Gettype().NameSpace;
           $newDataSetReference = New-Object "$($proxyNamespace).ItemReference";
           $newDataSetReference.Name = $serverDataSetReference.Name;
           $newDataSetReference.Reference = $serverDataSetReference.Path;
           $newDataSetReferences += $newDataSetReference;
          }
          try{$proxy.SetItemReferences("$ReportsFolder/$($o.BaseName)", @($newDataSetReferences));}
          catch{ throw $_.Exception; }
         }
       }
       else
       {Write-Verbose "";
         Write-Output "No Datasets to relink reports to.";}              

       #Set Reports Connection Parameter string
       Write-Verbose "Checking if Report Connnection Parameter needs to be updated";
       if ($blnSetReportConnectionParameter -eq $true)
       {Write-Verbose "";
         [xml]$XmlReportDefinition = Get-Content $o.FullName;
         if (($XmlReportDefinition.Report.ReportParameters.ReportParameter.name | Where-Object {$_ -match "P_ConnectionString"}).Count -gt 0)
         {Write-Verbose "Updating Reports Connnection Parameter";               
          $historyID = New-Object PsNullString.NullString;
          [bool]$forRendering = $false;
          $ParameterValue = @();
          $credentials = @();
          $reportParameterReferences = @();
          $value="Data Source=$DataServerName;Initial Catalog=$DefaultDatabaseName"            ########################
          $reportParameterReferences = $proxy.GetItemParameters("$ReportsFolder/$($o.BaseName)",$historyID,$forRendering, $ParameterValue, $credentials) | Where-Object {$_.Name -match "P_ConnectionString"};                                  
          $newreportParameterReference = $reportParameterReferences;
          $newreportParameterReference.DefaultValues = $value;               
          try{$proxy.SetItemParameters("$ReportsFolder/$($o.BaseName)", $newreportParameterReference);}
          catch{ throw $_.Exception; }
         }
       }
       else
       {Write-Verbose "";
         Write-Output "Report Connnection Parameter does not exit - No Report Connnection Parameter to update.";}       
      }                         
	 }   
     catch { throw $_.Exception; } 
    }
}
 
##########################################
#Checking for SSRS RDL files exists to deploy
if ((Test-Path -Path $LocalReportsPath\*.rdl) -eq "True")
{
    ##########################################
    #Create Report Folder
    try
    {
     Write-Output "";
     Write-Output "Create/Updating Report Folder";
     Write-Output "Checking for Report Folder";

     if ($proxy.GetItemType($ReportsFolder) -eq "Folder")
         {
          Write-Output "";
          Write-Output "Folder: $ReportsFolderName already exists.";
         }
     else
         {
          Write-Output "";
          try{$newfolder = $proxy.CreateFolder($ReportsFolderName,$ReportsParentFolder,$null);}
          catch{throw $_.Exception;}
          Write-Output "Created new DataSet Folder:$ReportsFolder";
         }
     # Create any needed SubFolders
     try
      {
         if ($SubReportsFolderName.contains(""))
          {
            Write-Output "";
            Write-Output "No SubFolders to create.";
            ## ******* Publish Report files for folders with now subfolders****      
            get-childitem "$LocalReportsPath\*.rdl" | Deploy-Reports;
          }
         else
          {
           foreach ($subfolder in $SubReportsFolderName)
            {
             
             Write-Output "$DataSourceFolder"; 
             #build subfolder path for datasource to validate if exists
             $sub_dbsrc_folderpath = $DataSourceFolder + $ReportsParentFolder + $subfolder;
             #build subfolder path for datasets to validate if exists
             $sub_dataset_folderpath = $DataSetFolder + $ReportsParentFolder + $subfolder; 
             #build subfolder path to validate if exists
             $subfolderpath = $ReportsFolder + $ReportsParentFolder + $subfolder;

              if ($blnDbNameConnectionSubfolderInstance -eq 1)   
                 { #set the defaultdbname to the matching subfolder warehouse code
                   $defaultDBName = $DefaultDatabaseName;
                   $extract_whcode = $defaultDBName.Substring(6,4);
                   Write-Output "$extract_whcode";
                   Write-Output "Replace old db value $extract_whcode with $subfolder";
                   $DefaultDatabaseName = $DefaultDatabaseName.Replace($extract_whcode,$subfolder);
                 }
             if ($proxy.GetItemType($subfolderpath) -eq "Folder")
              {
               Write-Output "";
               Write-Output "SubFolder: $subfolder already exists.";
              }
             else
              {
               Write-Output "";
               Write-Verbose "SubFolder being created: $subfolder ";
               Write-Verbose "ReportsFolder that subfolder is under: $ReportsFolder";
               try{$newfolder = $proxy.CreateFolder($subfolder, $ReportsFolder,$properties);}
               catch{throw $_.Exception;}
               Write-Output "Created new SubFolder:$subfolder";
              }
              ## ******* Set Data Source folder to subfolder that needs rds files ****              
              $DataSourceFolder = $sub_dbsrc_folderpath;
              ## ******* Set Datasets folder to subfolder that needs rsd files **** 
              $DataSetFolder = $sub_dataset_folderpath;
              ## ******* Set folders to subfolder level that needs rdl files and config updates**** 
              $ReportsFolder = $subfolderpath;
              
              ## ******* Publish Report files ****  
              get-childitem "$LocalReportsPath\*.rdl" | Deploy-Reports;
              
              ## ******* Reset Data Source folder back on level to root folder to prepare for next subfolder in array ****
              $DataSourceFolder = $ReportsParentFolder + $DataSourceFolderName;
              $DataSetFolder = $ReportsParentFolder + $DataSetFolderName;                 
              $ReportsFolder = $ReportsParentFolder + $ReportsFolderName;
              if ($blnDbNameConnectionSubfolderInstance -eq 1)   
                  {$DefaultDatabaseName = $defaultDBName;}
            }
          }
      }
      catch [System.Web.Services.Protocols.SoapException]
       {$msg = "Error creating folder: $subfolder. Msg: '{0}'" -f $_.Exception.Detail.InnerText
         Write-Error $msg ;
       }     
     }
    catch [System.Web.Services.Protocols.SoapException]
     {$msg = "Error creating folder: $ReportsFolder. Msg: '{0}'" -f $_.Exception.Detail.InnerText
      Write-Error $msg ;
     }  
}
else
{Write-Output "No Reports found - Skippping Report deployment" ;}

Write-Output "";
Write-Output "Finished DeployAllItems";
Write-Output "Done.";