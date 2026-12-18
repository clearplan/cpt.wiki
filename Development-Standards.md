## Contents
1. [Human Readable Code](#human-readable-code)
1. [Naming Conventions](#naming-conventions)
    1. [Variables](#variables)
    1. [SubProcedures](#subprocedures)
    1. [vbComponents](#vbcomponents)
1. [Structure](#structure)
1. [Settings](#settings)
1. [Version Control](#version-control)
1. [Releases](#releases)
1. [Branching](#branching)
1. [Upgrades](#upgrades)

## Human Readable Code
Code should be well commented, such that another person with reasonable VBA coding experience can step in and revise the code if necessary. To that end we should also attempt to employ some common naming conventions and an organized structure.

[ [top](#contents) ]
## Naming Conventions
### Variables
* Individual contributors are free to name their objects and variables according to their preferred conventions, though extra points will be awarded to those who follow some kind of common naming convention. Some suggestions are below:

    Data Type|Prefix|Example
    :---: | :---: | ---
    Array | arr- (a-) | arrFields (aFields)
    Boolean | bln- | blnExists
    Constant | CAPS | BLN_TRAP_ERRORS
    Dates | dt- | dtStatus
    Double | dbl- | dblRemainingWork
    Integer | int- | intFile (use Long wherever possible)
    Long | lng- | lngTask, lngTasks
    Object | obj- (o-) | oTask, oWorkbook
    Single | sng- | sngCount
    String | str- | strFileName, strProjectName
    Variant | var- (v-) | vField

    Item|Convention
    :---: | ---
    Applications| oExcel, oPowerPoint, oMSPROJ
    MS Project Objects| oProject, oTask, oResource, oAssignment
    MS Excel Objects| oWorkbook, oWorksheet, oRange, oCell, oListObject, oPivotTable

### SubProcedures
* All cpt-related SubProcedures and Functions shall be prefixed with `cpt` to distinguish `ours` from `theirs`.

    `examples: cptSetup(); cptRegex(strText As String, strPattern As String)`

### VbComponents
* vbComponents (UserForms, CodeModules, and Classes) shall also be prefixed with `cpt`, shall named for their related feature, and shall be suffixed with the file extension for its type. 

    `examples: cptCriticalPath_bas; cptEvetns_cls; cptCriticalPath_frm`

[ [top](#contents) ]
## Structure
* Each VBA Code Module shall be stored in the repository in a directories named for its parent ribbon group. E.g., the Critical Path feature lives in the **Trace** group on the menu:

![wiki-critical-path.png](https://github.com/AronGahagan/cpt-dev/blob/master/images/wiki-critical-path.PNG)

* So its file path would be [git repo]\[ribbonGroup]\cpt[Feature]_[bas|cls|frm].[bas|cls|frm]:
    ```
    [git repo]\Trace\cptCriticalPath_bas.bas
    [git repo]\Trace\cptCriticalPath_frm.frm
    [git repo]\Trace\cptCriticalPath_frm.frx
    ```

[ [top](#contents) ]
## Settings
Settings are normally stored in `%USERPROFILE%\cpt-backup\settings\cpt-settings.ini` in the format:
```
[Feature]
Key=Value
Key=Value
```
Example:
```
[NetworkBrowser]
cboSortPredecessorsBy=Total Slack
cboSortSuccessorsBy=Total Slack
chkHideInactive=1
chkSortPredDescending=0
chkSortSuccDescending=0
```
### Suggested Usage
- in the case of form options, best to name the key according to its control: e.g., `chkFormat=1`
- store booleans as 1 (true) or 0 (false)
- where custom fields are referred to, best to use a composite value (FieldConstant|CustomFieldName) : e.g., `cboCAM=188744096|_CAM` (where "_CAM" is the custom field name for OutlineCode1). Parse at runtime with `Split([value],"|")(0)` for constant and `Split([value],"|")(1)` for custom field name.

### Helper Functions
- `cptSaveSetting(strFeature As String, strKey As String, strValue As String) As Boolean`
- `cptGetSetting(strFeature As String, strKey As String) As Boolean`
- `cptRenameSetting(strFeature As String, strOldKey As String, strNewKey As String) As Boolean`
- `cptDeleteSetting(strFeature As String, strKey As String) As Boolean`

[ [top](#contents) ]
## Version Control
* All modules of a feature shall have the same version. E.g., the if `cptResourceDemand_bas.bas` gets an upgrade then its associated `cptResourceDemand_frm.frm` should receive a version bump as well.
* Commits in support of Issue closure should in the format `Issue #123 - ` (note spacing)
* We will follow the [Semantic Versioning](https://semver.org) strategy: `[0-9]+.[0-9]+.[0-9]+` = `[major].[minor].[patch]`
* All pushes to `master` trigger a version release based on commit message prefixes: `fix:` will bump the [patch]; `feat:` will bump the [minor]; and `feat!:` will bump the [major]. Prefix only when appropriate. It is acceptable to mix prefixes, e.g.: `Issue #123 - fix: yadda yadda...`

[ [top](#contents) ]
## Releases
* A Major release in spring, minor release in Autumn, hotfixes in between.
* Release goes to GitHub (with binary attached), then through SharePoint Portal with notifications so people can subscribe.

[ [top](#contents) ]
## Branching

`<-- this section wip -->`

After a release (at an offsite) the `master` branch is locked down for `feature` improvements; only `hotfix` branches are merged into `master`; the `develop` branch becomes the next release candidate; new features are developed in their own branch and merged into the next release branch upon review and approval by stakeholders.
1. Branch `master` shall only be modified by pulling from branch `develop`. The `master` and `develop` branches are the only two long-running branches.
1. Create `topic` (a.k.a. `hotfix`) branches from `develop`, and when complete merge the `topic` branch into both `develop` and `master`.
1. Create `feature` branches from `develop`. 
1. Branch `develop` may be modified directly, though it is preferable to open a new `feature`/`hotfix` branch then merge that branch into `develop` when complete. Once fully tested merge `develop` into `master` for 6 month release.
1. A `release` branch shall be created from the `develop` branch for 6-month releases. Merge `hotfixes` into `develop` and `release`. 
1. General coding session steps:
   1. Open MS Project
   1. Open gitVBA dialog
   1. Create a new (`feature`|`hotfix`) branch; prefix with f- or h- accordingly. _Alternatively, name the hotfix for the associated Issue; e.g. `git checkout -b develop issue30`.
   1. Open coding session: run **Checkout** to import modules from `develop` (or `feature`, or `hotfix`) branch into your Global.MPT
   1. Develop and test, run **Save and Add** on all project-related modules from time to time.
   1. If you turned off error trapping (in the CodeModule's `Private Const BLN_TRAP_ERRORS` variable) be sure to reset to to `TRUE`. 
   1. If you early-bound any object variables for design time, be sure to switch them back to late-bound before staging them for the next commit (but please keep the reference commented). e.g.,

        ```visual-basic
        Dim vbComponent As vbComponent          '<-- at design time
        Dim vbComponent As Object 'vbCompnent   '<-- before commit
        ```

   1. When complete, **rev the codemodule(s)**, then run a final **Save and Add** to ensure all modifications are staged.
   1. Manually update `CurrentVersions.xml` **and stage it**. 
   1. Commit your changes to the working directory, adding a descriptive commit comment. example:
 
        `git commit -m 'issue #30 resolved - now it does the dishes too'`
   1. **Close Session** to remove project-related modules from Global.MPT.
   1. Submit a pull request to review before merging 'up' the chain.

[ [top](#contents) ]
## Upgrades
1. 'Upgrade' is any upgrade, update, hotfix, etc. All basically involve a remove/replace of a CodeModule (whether *.bas, *.frm, or *.cls). The rare exception would be `ThisProject_cls.cls` which must be handled very carefully.
1. Upgrades can be applied to everything except `cptUpgrades_frm.frm`. Update `cptUpgrades_frm.frm` using `cptPatch_bas.bas` or by prompting the user to re-run `cptSteup()`.

[ [top](#contents) ]