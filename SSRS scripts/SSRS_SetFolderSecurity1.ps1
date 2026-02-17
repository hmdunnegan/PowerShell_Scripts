#POWERSHELL HELP SECTION
<#
.SYNOPSIS
    This script allows you to set security level settings on Microsoft SQL Server Reporting Service (SSRS) files

.DESCRIPTION
    This script will set security level settings Microsoft SQL Server Reporting Service (SSRS) files to a distination server through a Azure DevOps pipeline.


.EXAMPLE
    Folder level security parameters:
    SSRS_SetFolderSecurity.ps1 -ReportServerUr "http://vmwmsfgrs/ReportServer" -FolderPath "ADO_WMSFGWebReports" 
    -ReportNames @() -GroupUserNames "SEWSNA\WebreportsUsers","SEWSNA\L-WebreportsUsers" -GroupSecurityRoles "Browser" -GroupSecurityAction "Add" -GroupSecurityRecurse "Y" 


.EXAMPLE
    File level security parameters:
    SSRS_SetFolderSecurity.ps1 -ReportServerUr "http://vmwmsfgrs/ReportServer" -FolderPath "ADO_WMSFGWebReports" -ReportNames "ActiveOrdersReport","AsnManufacture" 
    -GroupUserNames "SEWSNA\WebreportsUsers","SEWSNA\L-WebreportsUsers" -GroupSecurityRoles "Browser" -GroupSecurityAction "Add" -GroupSecurityRecurse "Y" 


#>
<#
(C) 2020 Sumitomo Electric Wiring Systems, All rights reserved
__________________________________________________________________________________________________________
Script Name            :   SSRS_SetFolderSecurity.ps1
Function outline       :   SSRS SetFolderSecurity script (HDT00500249)
Created By             :   Michael Dunnegan
Created on             :   09/29/2021
Report Type			   :   Powershell script
Calling Details		   :   Azure DevOps release pipeline
References             :   "ActiveOrdersReport","AsnManufacture"
Revision History       :   1.2.0
__________________________________________________________________________________________________________
#>
<#
$ReportServerUri = "http://vmwmsfgrs/ReportServer"
$FolderPath = "ADO_WMSFGWebReports"
[array]$ReportNames = $null
[array]$GroupUserNames = "SEWSNA\WebreportsUsers","SEWSNA\L-WebreportsUsers"
[array]$GroupSecurityRoles = "Browser"
$GroupSecurityAction = "Add"
$GroupSecurityRecurse  = "Y"
#>


#PARAMETERS
Param(
     [Parameter(Mandatory=$True,Position=1)]
     [string]$ReportServerUri,
  
     [Parameter(Mandatory=$True,Position=2)]
     [string]$FolderPath,

     [Parameter(Mandatory=$False,Position=3)]
     [AllowNull()][AllowEmptyCollection()]    
     [array]$ReportNames = $null,

     [Parameter(Mandatory=$False,Position=4)]
     [array]$GroupUserNames,

     [Parameter(Mandatory=$False,Position=5)]
     [array]$GroupSecurityRoles,

     [Parameter(Mandatory=$False,Position=6)]
     [string]$GroupSecurityAction,

     [Parameter(Mandatory=$False,Position=7)]
     [string]$GroupSecurityRecurse    
)

#VARIABLES
$ReportsParentFolder = "/";
$FolderPath =  $ReportsParentFolder + $FolderPath ;

#GroupSecurityRecurse properties
$blnGroupSecurityRecurse = if ($GroupSecurityRecurse -eq 'Y')
{1}
else
{0}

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

Write-Output "";
Write-Output "Refreshing reports";
Write-Output "ReportServerUri: $ReportServerUri";
Write-Output "Folder Path: $FolderPath";
Write-Output "SecurityAction: $GroupSecurityAction";
Write-Output "";

function Set-RSFolderSecurity
{
   [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
   param (
            [Alias('ItemPath', 'Path')]
            [Parameter(Mandatory = $True,Position=1)]
            [string]
            $FolderPath,

            [Alias('GroupUserName')]
            [Parameter(Mandatory = $True,Position=2)]
            [string]
            $Identity,

            [Alias('RoleName')]
            [string]
            $Role,

            [ValidateSet('Add','Remove','Inherit')]
            [Parameter(Mandatory = $True,Position=3)]
            [string]
            $Action,

            [boolean]
            [Parameter(Mandatory = $false,Position=4)]
            $Recurse
         )
   begin {If($null -eq $Identity -and (($Action -eq 'Add' -and $null -eq $role) -or ($Action -eq 'Remove')))
           {throw (New-Object System.Exception("Missing Parameters!"));}
         }    
   process { 
               $folders = @()
                try{
                        Write-Output "";
                        if($Recurse -eq 1)
                                        {
                        Write-Output "List out all sub-folders under the $($FolderPath) directory";
                        $RSFolders = Get-RsFolderContent -Proxy $proxy -Path $FolderPath -Recurse | Where-Object{$_.TypeName -eq 'Folder'}
                        $folders = $RSFolders.Path
                    }
                                    
                        Write-Output "Adding Folder Parameter to Array";                
                        $folders += $FolderPath;

                 try
                    {
                        Write-Output "Retrieving policies for $FolderPath..."
                        $inheritsParentPolicy = $false
                        $policies = $proxy.GetPolicies($FolderPath, [ref]$inheritsParentPolicy)
                    }
                 catch
                    {
                        throw (New-Object System.Exception("Error retrieving existing policies for $Path! $($_.Exception.Message)", $_.Exception))
                    }
                    Write-Verbose "Policies retrieved: $($Policies.Length)!";               
                    
                # checking if the specified role already exists on the specified user/group name for specified catalog item
                if (($policies | Where-Object { $_.GroupUserName -eq $Identity }).Roles.Name -contains $Role -and $Action -eq 'Add')
                {
                    if ($Strict)
                    {
                        throw "$($Identity) already has $($Role) privileges on $FolderPath"
                    }
                    else
                    {
                        Write-Warning "$($Identity) already has $($Role) privileges on $FolderPath"
                        return
                    }
                }            
                # checking if the specified role already been removed on the specified user/group name for specified catalog item
                if (($policies | Where-Object { $_.GroupUserName -eq $Identity }).GroupUserName -ne $Identity -and $Action -eq 'Remove')          
                {
                    if ($Strict)
                    {
                        throw "$($Identity) has already been removed from $FolderPath"
                    }
                    else
                    {
                        Write-Warning "$($Identity) has already been removed from $FolderPath"
                        return
                    }
                }
                if ($Action -eq 'Inherit')
                {
                    $inherited = $true;
                    $itempolicies = $proxy.GetPolicies($FolderPath,[ref]$inherited);
                    if (-not $inherited)
                    {
                           $proxy.InheritParentSecurity($FolderPath);
                    }
                    else
                    {
                        if ($Strict)
                        {
                            throw "$FolderPath has already been set to Inherit security from parent folder";
                           
                        }
                        else
                        {
                            Write-Warning "$FolderPath has already been set to Inherit security from parent folder";
                            return
                        }
                    }
                 }
                # update specified catalog item per requested role and security user/group name
                foreach($folder in $folders) 
                {
                    if($Action -eq 'Add')
                        { Write-Output "Granting $($Identity) $($Role) permissions on $($folder)";
                        if ($pscmdlet.ShouldProcess($folder, "Granting $($Identity) $($Role) permissions on $($folder)"))
                            {Grant-RsCatalogItemRole -Proxy $proxy -Identity $Identity -RoleName $Role -Path $folder   }
                        }
                    elseif($Action -eq 'Remove')
                        { Write-Output "Removing $($Identity) $($Role) permissions on $($folder)";
                        if ($pscmdlet.ShouldProcess($folder, "Removeing $($Identity) $($Role) permissions on $($folder)"))
                            { Revoke-RsCatalogItemAccess -Proxy $proxy -Identity $Identity -Path $folder }
                        }
                    elseif($Action -eq 'Inherit')
                        { $InheritParent = $true
                        Write-Output "Setting $($folder) to Inherit Parent Security";                            
                        if (-not $InheritParent  -and $folder -ne '/') #cant revert perms on Root folder
                            {
                                $pscmdlet.ShouldProcess($folder, "Set $($folder) to Inherit from Parent");
                                $proxy.InheritParentSecurity($folder);                                 
                            }
                        }
                    else{throw (New-Object System.Exception("No Valid Action provided! Use Add | Remove | Inherit"));}                                                          
                }            
            }        
            catch{ throw (New-Object System.Exception("Error Updating Permissions! $($_.Exception.Message)", $_.Exception)) ;}
            }
}

function Set-RSReportSecurity
{
   [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
   param (
            [Alias('ItemPath', 'Path')]
            [Parameter(Mandatory = $True,Position=1)]
            [string]
            $ReportPath,

            [Alias('GroupUserName')]
            [Parameter(Mandatory = $True,Position=2)]
            [string]
            $Identity,

            [Alias('RoleName')]
            [string]
            $Role,

            [ValidateSet('Add','Remove','Inherit')]
            [Parameter(Mandatory = $True,Position=3)]
            [string]
            $Action,

            [boolean]
            [Parameter(Mandatory = $false,Position=4)]
            $Recurse
         )
   begin {If($Identity -eq $null -and (($Action -eq 'Add' -and $role -eq $null) -or ($Action -eq 'Remove')))
           {throw (New-Object System.Exception("Missing Parameters!"));}
         }    
   process { 
           $folders = @()
            try{
                    Write-Output "";                  

                 try
                    {
                        $ReportPath = $FolderPath + "/" + $ReportName  
                        Write-Output "Retrieving policies for $ReportPath..."
                        $inheritsParentPolicy = $false
                        $policies = $proxy.GetPolicies($ReportPath, [ref]$inheritsParentPolicy)
                    }
                 catch
                    {
                        throw (New-Object System.Exception("Error retrieving existing policies for $Path! $($_.Exception.Message)", $_.Exception))
                    }
                    Write-Verbose "Policies retrieved: $($Policies.Length)!";

                    # checking if the specified role already exists on the specified user/group name for specified catalog item
                    if (($policies | Where-Object { $_.GroupUserName -eq $Identity }).Roles.Name -contains $Role -and $Action -eq 'Add')
                    {
                        if ($Strict)
                        {
                            throw "$($Identity) already has $($Role) privileges on $ReportPath"
                        }
                        else
                        {
                            Write-Warning "$($Identity) already has $($Role) privileges on $ReportPath"
                            return
                        }
                    }            
                    # checking if the specified role already been removed on the specified user/group name for specified catalog item
                    if (($policies | Where-Object { $_.GroupUserName -eq $Identity }).GroupUserName -ne $Identity -and $Action -eq 'Remove')          
                    {
                        if ($Strict)
                        {
                            throw "$($Identity) has already been removed from $ReportPath"
                        }
                        else
                        {
                            Write-Warning "$($Identity) has already been removed from $ReportPath"
                            return
                        }
                    }
                    if ($Action -eq 'Inherit')
                    {
                       $inherited = $true
                        $itempolicies = $proxy.GetPolicies($ReportPath,[ref]$inherited)
                        if (-not $inherited){
                        $proxy.InheritParentSecurity($ReportPath)
                        }
                        else
                        {
                            if ($Strict)
                            {
                                throw "$ReportPath has already been set to Inherit security from parent folder"
                            }
                            else
                            {
                                Write-Warning "$ReportPath has already been set to Inherit security from parent folder"
                                return
                            }
                        }
                    }
                          
                    if($Action -eq 'Add')
                            { Write-Output "Granting $($Identity) $($Role) permissions on $($ReportPath)";
                            if ($pscmdlet.ShouldProcess($folder, "Granting $($Identity) $($Role) permissions on $($ReportPath)"))
                                {Grant-RsCatalogItemRole -Proxy $proxy -Identity $Identity -RoleName $Role -Path $ReportPath   }
                            }
                        elseif($Action -eq 'Remove')
                            { Write-Output "Removing $($Identity) $($Role) permissions on $($ReportPath)";
                            if ($pscmdlet.ShouldProcess($folder, "Removing $($Identity) $($Role) permissions on $($ReportPath)"))
                                { Revoke-RsCatalogItemAccess -Proxy $proxy -Identity $Identity -Path $ReportPath }
                            }
                        elseif($Action -eq 'Inherit')
                            { $InheritParent = $true
                            Write-Output "Setting $($ReportPath) to Inherit Parent Security";                            
                            if (-not $InheritParent  -and $ReportPath -ne '/') #cant revert perms on Root folder
                                {
                                 $pscmdlet.ShouldProcess($ReportPath, "Set $($ReportPath) to Inherit from Parent");
                                    $proxy.InheritParentSecurity($ReportPath);                              
                                }
                            }
                        else
                        {throw (New-Object System.Exception("No Valid Action provided! Use Add | Remove | Inherit"));
                        } 
                }
            catch{ throw (New-Object System.Exception("Error Updating Permissions! $($_.Exception.Message)", $_.Exception)) ;}            
           }
}


	 ##Set Security permissions on new Folder/reports
If (@($ReportNames | ?{$_.PSobject}).Count -gt 0)
{
    foreach ($ReportName in $ReportNames)
    {
        foreach ($group in $GroupUserNames)
        {
            foreach ($role in $GroupSecurityRoles)
            {
            Set-RSReportSecurity -ReportPath $ReportName -Identity $group -Role $role -Action $GroupSecurityAction -Recurse $blnGroupSecurityRecurse;    
            }
        }
    }
}
else
{    
    foreach ($group in $GroupUserNames)
    {
        foreach ($role in $GroupSecurityRoles)
        {
        Set-RSFolderSecurity -FolderPath $FolderPath -Identity $group -Role $role -Action $GroupSecurityAction -Recurse $blnGroupSecurityRecurse;    
        }
    }    
}
Write-Output "";
Write-Output "Finished Setting Security Permissions";
Write-Output "Done.";