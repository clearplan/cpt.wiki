## Contents
1. [Releases](#releases)
1. [Branching](#branching)
1. [Upgrades](#upgrades)

## Releases
* A Major release in spring, minor release in Autumn, hotfixes in between.
* Release goes to GitHub (with binary attached), then through SharePoint Portal with notifications so people can subscribe.

[top](#contents)
## Branching
After a release (at an offsite) the `master` is locked down for `feature` improvements; only `hotfix`es are applied to `master`; the `develop` branch becomes the next release candidate; `feature`s a `develop`ed in their own branch and merged in when review and approval is complete by both contributors.
1. Branch `master` shall only be modified by pulling from branch `develop`.
1. Branch `develop` may be modified directly, though it is preferable to open a new `feature`/`hotfix` branch then merge that branch into `develop` when complete. Once fully tested merge `develop` into `master` for 6 month release.
1. General coding session steps:
   1. Open MS Project
   1. Open gitVBA dialog
   1. Create a new (`feature`|`hotfix`) branch; prefix with f- or h- accordingly.
   1. Open coding session: run **Checkout** to import modules from `develop` (or `feature`, or `hotfix`) branch into Global.MPT
   1. Develop and test, run **Save and Add** on all project-related modules from time to time.
   1. If you turned off error trapping (in the CodeModule's `Private Const BLN_TRAP_ERRORS`) be sure to reset to to `TRUE`.
   1. When complete, **rev the codemodule**, then run a final **Save and Add** to ensure all modifications are staged.
   1. (Admin only:) Update `CurrentVersions.xml` if necessary.
   1. Commit your changes to the working directory.
   1. **Close Session** to remove project-related modules from Global.MPT.
   1. Submit a pull request to review before merging 'up' the chain.

[top](#contents)
## Upgrades
1. 'Upgrade' is any upgrade, update, hotfix, etc. All basically involve a remove/replace of a CodeModule (whether *.bas, *.frm, or *.cls). The rare exception would be `ThisProject_cls.cls` which must be handled very carefully.
1. Upgrades can be applied to everything except `cptUpgrades_frm.frm`. Update `cptUpgrades_frm.frm` using `cptPatch_bas.bas`.

[top](#contents)