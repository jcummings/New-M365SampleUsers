# M365 Sample User Generator

This PowerShell script generates random Microsoft 365 user accounts with realistic names for testing and demonstration purposes.

## Features

- ✅ Generates 1-50 user accounts with realistic names
- ✅ Uses comprehensive lists of **200+ first names and 270+ last names**
- ✅ Creates unique usernames and email addresses
- ✅ Generates secure temporary passwords (8-16 characters)
- ✅ **Built-in prerequisite checks** - no bootstrap files needed
- ✅ Supports dry-run mode to preview without creating
- ✅ Comprehensive logging and error handling
- ✅ Exports results to CSV file
- ✅ Assigns from **140+ diverse job titles** covering all organizational levels
- ✅ **Self-contained** - everything in one script

## Prerequisites

The script includes **built-in prerequisite checks** and will validate everything automatically when you run it.

### Required PowerShell Modules

The script will check for these automatically:

```powershell
Install-Module Microsoft.Graph -Scope CurrentUser
```

Or install specific modules:

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
Install-Module Microsoft.Graph.Users -Scope CurrentUser
```

### Required Permissions

You need the following Microsoft Graph permissions:
- `User.ReadWrite.All`
- `Directory.ReadWrite.All`

### Automatic Validation

The script automatically checks:
- ✅ PowerShell version (5.0+)
- ✅ Execution policy
- ✅ Required modules
- ✅ Module versions

## Usage

### Basic Usage

Create 10 random users in your domain:

```powershell
.\New-M365SampleUsers.ps1 -NumberOfUsers 10 -Domain "contoso.com"
```

### Advanced Usage

Create users with department and location information:

```powershell
.\New-M365SampleUsers.ps1 -NumberOfUsers 5 -Domain "fabrikam.com" -Department "Sales" -Location "New York"
```

### Dry Run Mode

Preview what users would be created without actually creating them:

```powershell
.\New-M365SampleUsers.ps1 -NumberOfUsers 10 -Domain "contoso.com" -DryRun
```

## Parameters

| Parameter | Required | Description | Example |
|-----------|----------|-------------|---------|
| `NumberOfUsers` | Yes | Number of users to create (1-50) | `10` |
| `Domain` | Yes | Domain suffix for user accounts | `"contoso.com"` |
| `Department` | No | Department to assign to all users | `"Marketing"` |
| `Location` | No | Location/office to assign to all users | `"Seattle"` |
| `DryRun` | No | Preview mode - doesn't create actual users | `-DryRun` |
| `SkipPrerequisiteCheck` | No | Skip built-in prerequisite validation | `-SkipPrerequisiteCheck` |

## Output

The script generates:

1. **Console Output**: Real-time progress and results
2. **Log File**: `M365UserCreation.log` - Detailed execution log
3. **CSV Export**: `M365Users_YYYYMMDD_HHMMSS.csv` - Complete results with passwords

### CSV Output Columns

- DisplayName
- UserPrincipalName  
- Id (Microsoft 365 Object ID)
- Department
- JobTitle
- Location
- TemporaryPassword
- Status

## Sample Generated Users

The script creates users with realistic combinations like:

- Sarah Johnson (sarah.johnson@contoso.com)
- Michael Davis (michael.davis@contoso.com)  
- Jessica Martinez (jessica.martinez@contoso.com)
- David Anderson (david.anderson@contoso.com)

## Security Notes

⚠️ **Important Security Information:**

1. **Temporary Passwords**: All users are created with randomly generated temporary passwords (8-16 characters) that meet M365 security requirements
2. **Forced Password Change**: Users must change their password on first sign-in
3. **Password Storage**: Temporary passwords are saved in the CSV file - handle this file securely
4. **Account Status**: All created accounts are enabled by default
5. **Password Validation**: Script automatically validates password length to prevent API errors

## Troubleshooting

### Authentication Issues

If you encounter authentication errors:

1. Ensure you have the required permissions
2. Try disconnecting and reconnecting:
   ```powershell
   Disconnect-MgGraph
   Connect-MgGraph -Scopes "User.ReadWrite.All", "Directory.ReadWrite.All"
   ```

### Module Installation Issues

If modules fail to install:

```powershell
# Install as Administrator
Install-Module Microsoft.Graph -Scope AllUsers -Force

# Or update existing installation
Update-Module Microsoft.Graph -Force
```

### Permission Denied Errors

Ensure your account has one of the following roles:
- Global Administrator
- User Administrator  
- Privileged Authentication Administrator

## Examples

### Create Test Users for Development Team

```powershell
.\New-M365SampleUsers.ps1 -NumberOfUsers 15 -Domain "dev.contoso.com" -Department "Engineering" -Location "Redmond"
```

### Create Sales Demo Users

```powershell  
.\New-M365SampleUsers.ps1 -NumberOfUsers 8 -Domain "sales.fabrikam.com" -Department "Sales" -Location "Chicago"
```

### Preview Marketing Users

```powershell
.\New-M365SampleUsers.ps1 -NumberOfUsers 20 -Domain "marketing.contoso.com" -Department "Marketing" -DryRun
```

## Script Logic

### Name Generation
- Uses comprehensive arrays of **200+ first names and 270+ last names**
- Ensures no duplicate name combinations
- Creates realistic full names with high diversity

### Username Generation  
- Format: `firstname.lastname@domain.com`
- Handles duplicates by appending numbers
- Converts to lowercase for consistency

### Password Generation
- 8-16 character passwords with mixed case, numbers, and special characters
- Meets Microsoft 365 complexity requirements and length limits
- Each password is unique
- Automatic retry with shorter passwords if API errors occur

### Job Title Assignment
- Randomly assigns from **140+ diverse job titles**
- Includes roles from entry-level to C-suite executives
- Covers technical, business, and management positions
- Adds realistic variety to user profiles for comprehensive organizational testing

## License

This script is provided as-is for educational and testing purposes. Use responsibly in accordance with your organization's policies.
