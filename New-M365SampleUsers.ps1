<#
.SYNOPSIS
    Creates random M365 user accounts with realistic names.

.DESCRIPTION
    This script generates a specified number of M365 user accounts with randomly generated
    but realistic names. It uses predefined lists of first and last names to create
    believable user identities. Includes built-in prerequisite checks and validation.

.PARAMETER NumberOfUsers
    The number of user accounts to create (1-50).

.PARAMETER Domain
    The domain suffix for user accounts (e.g., "contoso.com").

.PARAMETER Department
    Optional department to assign to all created users.

.PARAMETER Location
    Optional location/office to assign to all created users.

.PARAMETER DryRun
    If specified, shows what users would be created without actually creating them.

.PARAMETER SkipPrerequisiteCheck
    Skip the prerequisite checks and proceed directly to user creation.

.EXAMPLE
    .\New-M365SampleUsers.ps1 -NumberOfUsers 10 -Domain "contoso.com"

.EXAMPLE
    .\New-M365SampleUsers.ps1 -NumberOfUsers 5 -Domain "fabrikam.com" -Department "Sales" -Location "New York" -DryRun

.NOTES
    Author: John Cummings
    Email: john@jcummings.net
    Version: 1.1
    Requires: Microsoft Graph PowerShell SDK
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateRange(1, 50)]
    [int]$NumberOfUsers,
    
    [Parameter(Mandatory = $true)]
    [string]$Domain,
    
    [Parameter(Mandatory = $false)]
    [string]$Department,
    
    [Parameter(Mandatory = $false)]
    [string]$Location,
    
    [Parameter(Mandatory = $false)]
    [switch]$DryRun,
    
    [Parameter(Mandatory = $false)]
    [switch]$SkipPrerequisiteCheck
)

# Arrays of realistic first names
$FirstNames = @(
    "Alexander", "Alexandra", "Amanda", "Andrew", "Angela", "Anna", "Anthony", "Ashley",
    "Benjamin", "Brandon", "Brian", "Brittany", "Carlos", "Catherine", "Charles", "Charlotte",
    "Christopher", "Daniel", "David", "Deborah", "Donald", "Dorothy", "Edward", "Elizabeth",
    "Emily", "Emma", "Eric", "Ethan", "Frank", "Gabriel", "Grace", "Hannah", "Henry",
    "Isabella", "Jacob", "James", "Jason", "Jennifer", "Jessica", "John", "Jonathan",
    "Jordan", "Joseph", "Joshua", "Julia", "Justin", "Katherine", "Kevin", "Laura",
    "Lauren", "Linda", "Lisa", "Madison", "Margaret", "Maria", "Mark", "Mary", "Matthew",
    "Megan", "Michael", "Michelle", "Nancy", "Nathan", "Nicholas", "Nicole", "Olivia",
    "Patricia", "Paul", "Peter", "Rachel", "Rebecca", "Richard", "Robert", "Ryan",
    "Samuel", "Sarah", "Scott", "Sophia", "Stephen", "Steven", "Susan", "Taylor",
    "Thomas", "Timothy", "Victoria", "William", "Zachary"
)

# Arrays of realistic last names
$LastNames = @(
    "Adams", "Allen", "Anderson", "Baker", "Brown", "Campbell", "Carter", "Clark",
    "Collins", "Cook", "Cooper", "Davis", "Edwards", "Evans", "Garcia", "Green",
    "Hall", "Harris", "Henderson", "Hill", "Jackson", "Johnson", "Jones", "King",
    "Lee", "Lewis", "Lopez", "Martin", "Martinez", "Miller", "Mitchell", "Moore",
    "Morgan", "Murphy", "Nelson", "Parker", "Perez", "Phillips", "Robinson", "Rodriguez",
    "Smith", "Taylor", "Thomas", "Thompson", "Turner", "Walker", "White", "Williams",
    "Wilson", "Wright", "Young", "Bennett", "Bryant", "Butler", "Coleman", "Foster",
    "Gray", "Hayes", "Howard", "Hughes", "Kelly", "Long", "Patterson", "Powell",
    "Reed", "Richardson", "Roberts", "Rogers", "Ross", "Sanders", "Stewart", "Ward",
    "Washington", "Watson", "Wells", "West", "Wood", "Barnes", "Bell", "Brooks"
)

# Job titles for variety
$JobTitles = @(
    "Software Engineer", "Marketing Manager", "Sales Representative", "HR Specialist",
    "Project Manager", "Business Analyst", "Data Scientist", "UX Designer",
    "Operations Manager", "Financial Analyst", "Customer Success Manager",
    "Product Manager", "Quality Assurance Engineer", "Technical Writer",
    "Administrative Assistant", "IT Support Specialist", "Training Coordinator",
    "Consultant", "Research Analyst", "Communications Specialist"
)

function Write-Log {
    param(
        [string]$Message,
        [string]$Level = "Info"
    )
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logMessage = "[$timestamp] [$Level] $Message"
    Write-Host $logMessage
    
    # Also log to file
    $logFile = Join-Path $PSScriptRoot "M365UserCreation.log"
    Add-Content -Path $logFile -Value $logMessage
}

function Test-Prerequisites {
    param(
        [switch]$Detailed
    )
    
    Write-Log "Performing prerequisite checks..." -Level "Info"
    $allChecksPassed = $true
    $issues = @()
    
    # Check PowerShell version
    $psVersion = $PSVersionTable.PSVersion
    if ($psVersion.Major -lt 5) {
        $issues += "PowerShell version $($psVersion.ToString()) is too old. Requires 5.0 or higher."
        $allChecksPassed = $false
    } elseif ($Detailed) {
        Write-Log "✅ PowerShell version: $($psVersion.ToString())" -Level "Info"
    }
    
    # Check execution policy
    $executionPolicy = Get-ExecutionPolicy
    if ($executionPolicy -eq "Restricted") {
        $issues += "PowerShell execution policy is Restricted. Run: Set-ExecutionPolicy RemoteSigned -Scope CurrentUser"
        $allChecksPassed = $false
    } elseif ($Detailed) {
        Write-Log "✅ Execution policy: $executionPolicy" -Level "Info"
    }
    
    # Check required modules
    $requiredModules = @("Microsoft.Graph.Authentication", "Microsoft.Graph.Users")
    foreach ($module in $requiredModules) {
        try {
            $moduleExists = Get-Module -ListAvailable -Name $module -ErrorAction SilentlyContinue
            if (-not $moduleExists) {
                $issues += "Module '$module' not found. Run: Install-Module $module -Scope CurrentUser"
                $allChecksPassed = $false
            } elseif ($Detailed) {
                $version = $moduleExists | Select-Object -First 1 -ExpandProperty Version
                Write-Log "✅ Module '$module': $version" -Level "Info"
            }
        }
        catch {
            $issues += "Error checking module '$module': $($_.Exception.Message)"
            $allChecksPassed = $false
        }
    }
    
    # Display issues if any
    if ($issues.Count -gt 0) {
        Write-Log "Prerequisites check failed:" -Level "Error"
        foreach ($issue in $issues) {
            Write-Log "  ❌ $issue" -Level "Error"
        }
        Write-Log "" -Level "Error"
        Write-Log "Please resolve these issues before running the script." -Level "Error"
        Write-Log "For automatic module installation, run: Install-Module Microsoft.Graph -Scope CurrentUser" -Level "Info"
    } elseif ($Detailed) {
        Write-Log "✅ All prerequisite checks passed!" -Level "Info"
    }
    
    return $allChecksPassed
}

function Get-RandomName {
    param(
        [string[]]$UsedCombinations = @()
    )
    
    do {
        $firstName = $FirstNames | Get-Random
        $lastName = $LastNames | Get-Random
        $fullName = "$firstName $lastName"
    } while ($UsedCombinations -contains $fullName)
    
    return @{
        FirstName = $firstName
        LastName = $lastName
        FullName = $fullName
    }
}

function New-UserPrincipalName {
    param(
        [string]$FirstName,
        [string]$LastName,
        [string]$Domain,
        [string[]]$ExistingUPNs = @()
    )
    
    # Create base UPN
    $baseUPN = "$($FirstName.ToLower()).$($LastName.ToLower())@$Domain"
    
    # If UPN already exists, add a number
    $counter = 1
    $upn = $baseUPN
    
    while ($ExistingUPNs -contains $upn) {
        $upn = "$($FirstName.ToLower()).$($LastName.ToLower())$counter@$Domain"
        $counter++
    }
    
    return $upn
}

function New-TemporaryPassword {
    # Generate a temporary password that meets M365 requirements (8-16 characters max)
    $upperChars = "ABCDEFGHJKLMNPQRSTUVWXYZ"
    $lowerChars = "abcdefghijkmnopqrstuvwxyz"
    $numberChars = "23456789"
    $specialChars = "!@#$%"
    
    $password = ""
    
    # Ensure we have at least one of each required character type
    $password += $upperChars | Get-Random
    $password += $lowerChars | Get-Random
    $password += $numberChars | Get-Random
    $password += $specialChars | Get-Random
    
    # Fill the rest randomly to make it 8-12 characters total (well under 256 limit)
    $allChars = $upperChars + $lowerChars + $numberChars + $specialChars
    $targetLength = Get-Random -Minimum 8 -Maximum 13
    
    for ($i = 4; $i -lt $targetLength; $i++) {
        $password += $allChars[(Get-Random -Maximum $allChars.Length)]
    }
    
    # Shuffle the password to randomize character positions
    $passwordArray = $password.ToCharArray()
    $shuffledPassword = ($passwordArray | Sort-Object {Get-Random}) -join ""
    
    # Ensure password is not longer than 16 characters (well under M365's 256 limit)
    if ($shuffledPassword.Length -gt 16) {
        $shuffledPassword = $shuffledPassword.Substring(0, 16)
    }
    
    return $shuffledPassword
}

function Test-GraphConnection {
    try {
        $context = Get-MgContext
        if ($null -eq $context) {
            return $false
        }
        return $true
    }
    catch {
        return $false
    }
}

function Connect-ToGraph {
    Write-Log "Checking Microsoft Graph connection..."
    
    if (Test-GraphConnection) {
        Write-Log "Already connected to Microsoft Graph." -Level "Info"
        return $true
    }
    
    try {
        Write-Log "Connecting to Microsoft Graph..."
        Connect-MgGraph -Scopes "User.ReadWrite.All", "Directory.ReadWrite.All" -NoWelcome
        
        if (Test-GraphConnection) {
            $context = Get-MgContext
            Write-Log "Successfully connected to Microsoft Graph. Tenant: $($context.TenantId)" -Level "Info"
            return $true
        }
        else {
            Write-Log "Failed to establish Graph connection." -Level "Error"
            return $false
        }
    }
    catch {
        Write-Log "Error connecting to Microsoft Graph: $($_.Exception.Message)" -Level "Error"
        return $false
    }
}

# Main script execution
try {
    Write-Log "Starting M365 Sample User Creation Script v1.1" -Level "Info"
    Write-Log "Parameters: Users=$NumberOfUsers, Domain=$Domain, Department=$Department, Location=$Location, DryRun=$DryRun" -Level "Info"
    
    # Run prerequisite checks unless skipped
    if (-not $SkipPrerequisiteCheck) {
        if (-not (Test-Prerequisites -Detailed)) {
            throw "Prerequisite checks failed. Use -SkipPrerequisiteCheck to bypass (not recommended)."
        }
    } else {
        Write-Log "Skipping prerequisite checks as requested." -Level "Warning"
    }
    
    # Connect to Microsoft Graph
    if (-not (Connect-ToGraph)) {
        throw "Failed to connect to Microsoft Graph. Please ensure you have the required permissions."
    }
    
    # Arrays to track used names and UPNs
    $usedNames = @()
    $usedUPNs = @()
    $createdUsers = @()
    
    Write-Log "Generating $NumberOfUsers user accounts..." -Level "Info"
    
    for ($i = 1; $i -le $NumberOfUsers; $i++) {
        try {
            # Generate unique name
            $nameInfo = Get-RandomName -UsedCombinations $usedNames
            $usedNames += $nameInfo.FullName
            
            # Generate unique UPN
            $upn = New-UserPrincipalName -FirstName $nameInfo.FirstName -LastName $nameInfo.LastName -Domain $Domain -ExistingUPNs $usedUPNs
            $usedUPNs += $upn
            
            # Generate temporary password
            $tempPassword = New-TemporaryPassword
            
            # Create user object with proper password handling
            $passwordProfile = @{
                ForceChangePasswordNextSignIn = $true
                Password = $tempPassword
            }
            
            $userParams = @{
                AccountEnabled = $true
                DisplayName = $nameInfo.FullName
                MailNickname = "$($nameInfo.FirstName.ToLower()).$($nameInfo.LastName.ToLower())"
                UserPrincipalName = $upn
                GivenName = $nameInfo.FirstName
                Surname = $nameInfo.LastName
                PasswordProfile = $passwordProfile
                UsageLocation = "US"
            }
            
            # Validate password length before proceeding
            if ($tempPassword.Length -gt 256) {
                Write-Log "Generated password too long ($($tempPassword.Length) chars), regenerating..." -Level "Warning"
                $tempPassword = New-TemporaryPassword
                $userParams.PasswordProfile.Password = $tempPassword
            }
            
            # Add optional properties
            if ($Department) {
                $userParams.Department = $Department
            }
            
            if ($Location) {
                $userParams.OfficeLocation = $Location
            }
            
            # Add random job title
            $userParams.JobTitle = $JobTitles | Get-Random
            
            if ($DryRun) {
                Write-Log "DRY RUN - Would create user: $($nameInfo.FullName) ($upn)" -Level "Info"
                $createdUsers += [PSCustomObject]@{
                    DisplayName = $nameInfo.FullName
                    UserPrincipalName = $upn
                    Department = $Department
                    JobTitle = $userParams.JobTitle
                    Location = $Location
                    TemporaryPassword = $tempPassword
                    Status = "Dry Run"
                }
            }
            else {
                Write-Log "Creating user $i of $NumberOfUsers : $($nameInfo.FullName) ($upn)" -Level "Info"
                Write-Log "Password length: $($tempPassword.Length) characters" -Level "Info"
                
                try {
                    $newUser = New-MgUser @userParams
                    Write-Log "Successfully created user: $($newUser.DisplayName) (ID: $($newUser.Id))" -Level "Info"
                }
                catch {
                    # If password is still causing issues, try with a shorter one
                    if ($_.Exception.Message -like "*password*" -or $_.Exception.Message -like "*256*") {
                        Write-Log "Password issue detected, generating shorter password..." -Level "Warning"
                        $tempPassword = New-TemporaryPassword
                        $userParams.PasswordProfile.Password = $tempPassword
                        Write-Log "Retry with password length: $($tempPassword.Length) characters" -Level "Info"
                        $newUser = New-MgUser @userParams
                        Write-Log "Successfully created user on retry: $($newUser.DisplayName) (ID: $($newUser.Id))" -Level "Info"
                    }
                    else {
                        throw
                    }
                }
                
                $createdUsers += [PSCustomObject]@{
                    DisplayName = $newUser.DisplayName
                    UserPrincipalName = $newUser.UserPrincipalName
                    Id = $newUser.Id
                    Department = $Department
                    JobTitle = $userParams.JobTitle
                    Location = $Location
                    TemporaryPassword = $tempPassword
                    Status = "Created"
                }
            }
        }
        catch {
            Write-Log "Error creating user $i : $($_.Exception.Message)" -Level "Error"
            $createdUsers += [PSCustomObject]@{
                DisplayName = $nameInfo.FullName
                UserPrincipalName = $upn
                Department = $Department
                Location = $Location
                TemporaryPassword = "N/A"
                Status = "Failed: $($_.Exception.Message)"
            }
        }
    }
    
    # Display summary
    Write-Log "User creation completed!" -Level "Info"
    Write-Log "Summary:" -Level "Info"
    
    $successCount = ($createdUsers | Where-Object { $_.Status -eq "Created" -or $_.Status -eq "Dry Run" }).Count
    $failCount = ($createdUsers | Where-Object { $_.Status -like "Failed*" }).Count
    
    Write-Log "  Successful: $successCount" -Level "Info"
    Write-Log "  Failed: $failCount" -Level "Info"
    
    # Export results to CSV
    $csvPath = Join-Path $PSScriptRoot "M365Users_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
    $createdUsers | Export-Csv -Path $csvPath -NoTypeInformation
    Write-Log "Results exported to: $csvPath" -Level "Info"
    
    # Display the created users
    Write-Host "`nCreated Users:" -ForegroundColor Green
    $createdUsers | Format-Table -AutoSize
    
    if (-not $DryRun -and $successCount -gt 0) {
        Write-Host "`nIMPORTANT: Save the temporary passwords from the CSV file. Users will need to change their passwords on first sign-in." -ForegroundColor Yellow
    }
}
catch {
    Write-Log "Script execution failed: $($_.Exception.Message)" -Level "Error"
    throw
}
finally {
    Write-Log "Script execution completed." -Level "Info"
}
