# VBScript to PowerShell Converter

Hi, I'm Slobodan, known as Bob. I am an enthusiast, not a professional developer. This project is my attempt to preserve useful automation knowledge and help the community migrate legacy VBScript scripts to PowerShell.

VBScript and HTA scripts remain in use across many organizations, even as Windows and automation practices move toward PowerShell. This project aims to help administrators and enthusiasts migrate legacy scripts without losing the original intent and experience.

This project is driven by community collaboration rather than professional recognition. Contributions of every size are welcome.

## Goals

- Collect real-world VBScript examples and their PowerShell equivalents.
- Document common command, object, and control-flow mappings.
- Build a PowerShell module that assists with conversion.
- Share migration guidance and testing best practices.
- Preserve useful legacy automation through an accessible, community-maintained resource.

## What This Project Provides

- Side-by-side conversion examples.
- A growing mapping reference.
- An initial prototype converter module.
- Guidance for handling syntax, objects, WMI/CIM, COM, files, and command-line tools.
- Discussion about edge cases and validation.

## Example Mappings

| VBScript | PowerShell |
|---|---|
| `WScript.Echo "Hello"` | `Write-Output "Hello"` |
| `ExecQuery("SELECT * FROM Win32_Process")` | `Get-CimInstance -ClassName Win32_Process` |
| `Set objWMIService = GetObject("winmgmts:\\\\.root\\cimv2")` | `Get-CimInstance -Namespace root/cimv2 -ClassName ...` |
| `For Each obj In collection` | `foreach ($obj in $collection)` |
| `WScript.Arguments` | `$args` or a formal `param()` block |
| `CreateObject("Scripting.FileSystemObject")` | Use .NET classes or cmdlets such as `Get-Content`, `Set-Content`, and `Copy-Item` |

Mappings must account for context. VBScript and PowerShell are different languages, and direct textual replacement is not always correct. A migration should evaluate behavior, not merely replace syntax.

## Example Conversion

**VBScript**

```vb
Set objWMIService = GetObject("winmgmts:\\\\.root\\cimv2")
Set colProcesses = objWMIService.ExecQuery("SELECT * FROM Win32_Process")

For Each objProcess in colProcesses
    WScript.Echo objProcess.Name
Next
```

**PowerShell**

```powershell
Get-CimInstance -ClassName Win32_Process |
    Select-Object -ExpandProperty Name
```

## Project Roadmap

1. **Collect examples**  
   Gather useful VBScript patterns and their PowerShell equivalents.

2. **Define mappings**  
   Document one-to-one mappings where possible and warn about cases that require behavioral analysis.

3. **Create a reference database**  
   Organize mappings, examples, limitations, and migration notes.

4. **Build a prototype**  
   Create an initial PowerShell module that assists with common syntactic and structural conversions.

5. **Test real scripts**  
   Compare behavior, identify unsupported patterns, and improve edge-case handling.

6. **Improve the module**  
   Refine parsing, output quality, reporting, and confidence levels.

7. **Publish a community release**  
   Package the module and provide practical documentation and examples.

The roadmap is flexible and may change based on community feedback and technical findings.

## Scope

Possible conversion areas include:

- Variables and constants
- `If`, `Select Case`, `For`, `For Each`, and `Do` statements
- Built-in VBScript functions
- WMI and CIM operations
- COM objects
- File and registry access
- Environment variables
- Error handling
- Command-line arguments
- `WScript.Shell` operations
- Event logs
- Scheduled tasks
- Active Directory operations

Automatic conversion may not be possible or appropriate for every script. The project will clearly distinguish between:

- Direct mappings
- Best-effort mappings
- Patterns requiring manual review
- Patterns that have no direct PowerShell equivalent

## Contributing

Contributions are welcome in every form. You can help by:

- Adding VBScript and PowerShell example pairs.
- Improving existing mappings.
- Explaining why a conversion works or should be avoided.
- Reporting parser bugs or edge cases.
- Adding tests and documentation.
- Reviewing proposed PowerShell output.
- Sharing common migration patterns.
- Suggesting a clearer module structure.

### Before Submitting

Please include, when possible:

- A minimal VBScript example.
- The intended behavior.
- The proposed PowerShell equivalent.
- PowerShell and Windows versions where relevant.
- Any assumptions or limitations.
- Test results or expected output.

For larger suggestions or architectural changes, open an issue for discussion before starting implementation.

## Contributor Guidelines

- Be constructive, respectful, and concise.
- Welcome beginners and experienced developers.
- Explain migration choices and trade-offs.
- Prefer practical, tested examples.
- Do not submit generated output without understanding or validation.
- Preserve the original script's behavior unless a change is clearly intended.
- Note when equivalent code depends on modules, permissions, or platform features.

## Community Call

If you administer, maintain, or have archived VBScript or HTA scripts, consider sharing:

- A safe, minimal example.
- A recurring conversion pattern.
- An edge case that is difficult to translate.
- A known PowerShell replacement.
- Feedback on proposed mappings.

If the community finds the project useful, the tool can grow through practical examples and focused collaboration.

This project does not require professional experience or a large contribution. Useful work may include a small example, a clearer explanation, a test case, or a review.

## About the Project

The project is started by an enthusiast, not a professional development team. It is an attempt to preserve useful automation knowledge and reduce the burden of migrating legacy scripts.

Recognition is not the goal. The goal is to build a dependable, accessible resource with the community.

## License

Project and contribution licensing will be defined before the first official release.

## Acknowledgements

Thanks to everyone who contributes examples, feedback, documentation, testing, and thoughtful discussion.
