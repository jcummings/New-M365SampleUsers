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
    "Aaron", "Abigail", "Adam", "Adrian", "Adriana", "Alan", "Albert", "Alex", "Alexander", "Alexandra", 
    "Alexis", "Alice", "Alicia", "Allen", "Amanda", "Amber", "Amy", "Andrea", "Andrew", "Angela", 
    "Angelica", "Ann", "Anna", "Anne", "Annie", "Anthony", "Antonio", "April", "Arnold", "Arthur", 
    "Ashley", "Austin", "Barbara", "Barry", "Benjamin", "Bernard", "Beth", "Betty", "Beverly", "Billy", 
    "Blake", "Bobby", "Bonnie", "Bradley", "Brandon", "Brenda", "Brian", "Brittany", "Bruce", "Bryan", 
    "Carl", "Carlos", "Carmen", "Carol", "Caroline", "Carolyn", "Catherine", "Charles", "Charlotte", "Cheryl", 
    "Christian", "Christina", "Christine", "Christopher", "Claire", "Clarence", "Crystal", "Cynthia", "Dale", "Daniel", 
    "Danielle", "Danny", "David", "Dawn", "Dean", "Deborah", "Debra", "Dennis", "Derek", "Diana", 
    "Diane", "Donald", "Donna", "Doris", "Dorothy", "Douglas", "Dylan", "Earl", "Edward", "Edwin", 
    "Eleanor", "Elizabeth", "Ellen", "Emily", "Emma", "Eric", "Erica", "Ernest", "Eugene", "Ethan", 
    "Eva", "Evelyn", "Felix", "Frances", "Francis", "Frank", "Franklin", "Fred", "Frederick", "Gabriel", 
    "Gary", "George", "Gerald", "Gloria", "Grace", "Gregory", "Hannah", "Harold", "Harry", "Heather", 
    "Helen", "Henry", "Howard", "Ian", "Isabella", "Jack", "Jacob", "Jacqueline", "James", "Jane", 
    "Janet", "Janice", "Jason", "Jean", "Jeffrey", "Jennifer", "Jeremy", "Jerry", "Jesse", "Jessica", 
    "Joan", "Joe", "John", "Johnny", "Jonathan", "Jordan", "Jose", "Joseph", "Joshua", "Joyce", 
    "Juan", "Judith", "Judy", "Julia", "Julie", "Justin", "Karen", "Katherine", "Kathleen", "Kathryn", 
    "Katie", "Keith", "Kelly", "Kenneth", "Kevin", "Kimberly", "Kyle", "Larry", "Laura", "Lauren", 
    "Lawrence", "Leon", "Leonard", "Leslie", "Linda", "Lisa", "Logan", "Lori", "Louis", "Louise", 
    "Madison", "Margaret", "Maria", "Marie", "Marilyn", "Mark", "Martha", "Martin", "Mary", "Matthew", 
    "Megan", "Melissa", "Michael", "Michelle", "Nancy", "Nathan", "Nicholas", "Nicole", "Noah", "Norman", 
    "Olivia", "Oscar", "Patricia", "Patrick", "Paul", "Paula", "Peter", "Philip", "Rachel", "Ralph", 
    "Raymond", "Rebecca", "Richard", "Rita", "Robert", "Robin", "Roger", "Ronald", "Rose", "Roy", 
    "Russell", "Ruth", "Ryan", "Samuel", "Sandra", "Sara", "Sarah", "Scott", "Sean", "Sharon", 
    "Shirley", "Sophia", "Stephen", "Steve", "Steven", "Susan", "Taylor", "Teresa", "Terry", "Theresa", 
    "Thomas", "Timothy", "Todd", "Tyler", "Victoria", "Virginia", "Walter", "Wayne", "William", "Willie", 
    "Zachary", "Zoe", "Adam", "Adrian", "Albert", "Alice", "Amanda", "Amy", "Andrea", "Angela"
)

# Arrays of realistic last names
$LastNames = @(
    "Adams", "Alexander", "Allen", "Anderson", "Armstrong", "Bailey", "Baker", "Barnes", "Bell", "Bennett",
    "Bishop", "Black", "Boyd", "Bradley", "Brooks", "Brown", "Bryant", "Butler", "Campbell", "Carter",
    "Chapman", "Clark", "Cole", "Coleman", "Collins", "Cook", "Cooper", "Cox", "Crawford", "Cruz",
    "Cunningham", "Davis", "Day", "Dean", "Dixon", "Duncan", "Edwards", "Elliott", "Ellis", "Evans",
    "Ferguson", "Fisher", "Fletcher", "Flores", "Ford", "Foster", "Fox", "Freeman", "Garcia", "Gibson",
    "Gonzalez", "Gordon", "Graham", "Grant", "Gray", "Green", "Griffin", "Hall", "Hamilton", "Harris",
    "Harrison", "Hart", "Harvey", "Hayes", "Henderson", "Henry", "Hernandez", "Hill", "Holmes", "Howard",
    "Hudson", "Hughes", "Hunt", "Hunter", "Jackson", "James", "Jenkins", "Johnson", "Johnston", "Jones",
    "Jordan", "Kelly", "Kennedy", "King", "Knight", "Lane", "Lawrence", "Lee", "Lewis", "Little",
    "Long", "Lopez", "Lynch", "Marshall", "Martin", "Martinez", "Mason", "Matthews", "May", "Mcdonald",
    "Miller", "Mills", "Mitchell", "Moore", "Morgan", "Morris", "Murphy", "Murray", "Nelson", "Newman",
    "Nichols", "Oliver", "Owens", "Palmer", "Parker", "Patterson", "Pearson", "Perez", "Perry", "Peters",
    "Peterson", "Phillips", "Pierce", "Porter", "Powell", "Price", "Reed", "Reynolds", "Rice", "Richards",
    "Richardson", "Rivera", "Roberts", "Robertson", "Robinson", "Rodriguez", "Rogers", "Rose", "Ross", "Russell",
    "Sanders", "Scott", "Shaw", "Simpson", "Smith", "Spencer", "Stevens", "Stewart", "Stone", "Taylor",
    "Thomas", "Thompson", "Torres", "Tucker", "Turner", "Walker", "Wallace", "Ward", "Warren", "Washington",
    "Watson", "Webb", "Wells", "West", "White", "Williams", "Willis", "Wilson", "Wood", "Woods",
    "Wright", "Young", "Abbott", "Adkins", "Aguilar", "Arnold", "Austin", "Avery", "Barber", "Bates",
    "Beck", "Berry", "Bowman", "Burke", "Burns", "Caldwell", "Carpenter", "Carr", "Castro", "Chambers",
    "Christensen", "Church", "Conway", "Cortez", "Cummings", "Curtis", "Daniels", "Davidson", "Dawson", "Douglas",
    "Dunn", "Estrada", "Farmer", "Fernandez", "Fields", "Fleming", "Francis", "Franklin", "Fuller", "Gardner",
    "Garrett", "George", "Gomez", "Goodwin", "Graves", "Greene", "Gross", "Guerrero", "Gutierrez", "Hawkins",
    "Haynes", "Hicks", "Hoffman", "Holland", "Hopkins", "Howell", "Hubbard", "Jacobs", "Jimenez", "Kelley",
    "Keller", "Kim", "Lambert", "Larson", "Lawson", "Lucas", "Maldonado", "Mann", "March", "Marquez",
    "Mccoy", "Medina", "Mendoza", "Meyer", "Miles", "Montgomery", "Morales", "Moreno", "Moss", "Nguyen",
    "Norman", "Obrien", "Oconnor", "Olson", "Ortiz", "Page", "Park", "Patel", "Payne", "Perkins",
    "Perry", "Pham", "Poole", "Ramirez", "Ramos", "Reeves", "Reyes", "Robbins", "Romero", "Ruiz",
    "Salazar", "Sanchez", "Sims", "Snyder", "Soto", "Stephens", "Sullivan", "Sutton", "Tran", "Valdez",
    "Vargas", "Vasquez", "Vega", "Wade", "Wagner", "Walters", "Watts", "Weaver", "Welch", "Wheeler"
)

# Job titles for variety
$JobTitles = @(
    "Account Executive", "Account Manager", "Accountant", "Administrative Assistant", "AI Engineer", "Android Developer",
    "Application Developer", "Architect", "Art Director", "Associate Director", "Automation Engineer", "Backend Developer",
    "Business Analyst", "Business Development Manager", "Business Intelligence Analyst", "Change Management Specialist", "Chief Executive Officer",
    "Chief Financial Officer", "Chief Technology Officer", "Cloud Architect", "Cloud Engineer", "Communications Manager", "Communications Specialist",
    "Community Manager", "Compensation Analyst", "Compliance Officer", "Consultant", "Content Manager", "Content Strategist", "Content Writer",
    "Controller", "Copywriter", "Creative Director", "Customer Service Representative", "Customer Success Manager", "Customer Support Specialist",
    "Cybersecurity Analyst", "Data Analyst", "Data Engineer", "Data Scientist", "Database Administrator", "Design Engineer", "DevOps Engineer",
    "Digital Marketing Manager", "Digital Marketing Specialist", "Director of Engineering", "Director of Finance", "Director of Marketing", "Director of Operations",
    "Director of Sales", "Director of Technology", "Diversity & Inclusion Manager", "E-commerce Manager", "Executive Assistant", "Executive Director",
    "Field Sales Representative", "Finance Manager", "Financial Advisor", "Financial Analyst", "Financial Controller", "Frontend Developer",
    "Full Stack Developer", "Fundraising Manager", "General Manager", "Graphic Designer", "Growth Manager", "HR Business Partner", "HR Coordinator",
    "HR Director", "HR Generalist", "HR Manager", "HR Specialist", "Information Security Analyst", "Inside Sales Representative", "Instructional Designer",
    "Integration Specialist", "iOS Developer", "IT Administrator", "IT Director", "IT Manager", "IT Security Specialist", "IT Support Specialist",
    "Java Developer", "Junior Developer", "Learning & Development Manager", "Legal Counsel", "Machine Learning Engineer", "Marketing Coordinator",
    "Marketing Director", "Marketing Manager", "Marketing Specialist", "Mobile Developer", "Network Administrator", "Operations Analyst", "Operations Coordinator",
    "Operations Director", "Operations Manager", "Organizational Development Specialist", "Payroll Specialist", "Performance Marketing Manager", "Platform Engineer",
    "Principal Engineer", "Principal Software Engineer", "Product Designer", "Product Manager", "Product Marketing Manager", "Product Owner", "Program Manager",
    "Project Coordinator", "Project Manager", "Public Relations Manager", "Quality Assurance Analyst", "Quality Assurance Engineer", "Recruiter",
    "Recruitment Specialist", "Regional Manager", "Research Analyst", "Research Scientist", "Revenue Operations Manager", "Sales Coordinator", "Sales Development Representative",
    "Sales Director", "Sales Engineer", "Sales Manager", "Sales Operations Analyst", "Sales Representative", "Scrum Master", "Security Engineer", "Senior Accountant",
    "Senior Analyst", "Senior Consultant", "Senior Developer", "Senior Engineer", "Senior Manager", "Senior Software Engineer", "Senior Vice President",
    "SEO Specialist", "Site Reliability Engineer", "Social Media Manager", "Software Architect", "Software Developer", "Software Engineer", "Software Engineering Manager",
    "Solutions Architect", "Solutions Engineer", "Staff Engineer", "Strategic Partnerships Manager", "Supply Chain Manager", "System Administrator", "Systems Analyst",
    "Talent Acquisition Specialist", "Technical Program Manager", "Technical Recruiter", "Technical Writer", "Territory Manager", "Test Automation Engineer", "Training Coordinator",
    "Training Manager", "Training Specialist", "UI/UX Designer", "User Experience Designer", "User Experience Researcher", "Vice President of Engineering",
    "Vice President of Finance", "Vice President of Marketing", "Vice President of Operations", "Vice President of Product", "Vice President of Sales",
    "Web Developer", "Workplace Operations Manager"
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
