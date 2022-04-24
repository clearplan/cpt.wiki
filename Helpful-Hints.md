### Table of Contents
1. [Assignment Unique IDs](#assignment-unique-ids)
1. [Assignment Unique IDs in a Master Project](#assignment-unique-ids-in-a-master-project)
1. [Master Project Unique IDs](#master-project-unique-ids)

### Assignment Unique IDs
* The displayed Unique ID in the Task Usage view is off by 2^20 (or 1,048,576)<sup>[1](#credit1)</sup>: [displayed assignment UID] = [assignment UID returned via VBA] - 1048576 or [displayed assignment UID] = [assignment UID returned via VBA] - (2 ^ 20). Note that in 64 bit versions of Office VBA, exponents must be written as `2 ^ 20` (note spacing) and not `2^20`<sup>[2](#credit2)</sup>.

<a name="credit1">1</a>: https://stackoverflow.com/a/42334614/3481213

<a name="credit2">2</a>: https://stackoverflow.com/questions/51264287/vba-power-operator-not-working-as-expected-in-64-bit-vba

### Assignment Unique IDs in a Master Project
* TBD

### Master Project Unique IDs
* The displayed Unique ID in a master project is the result of the formula:
    `[master task UID] = (([inserted project summary UID] + 1) * 4194304) + [source task UID]`
* To get the [inserted project summary UID], where `oLink` is a `TaskDependency` object, `oTask` is a `Task` object and the task whose predecessor you're trying to find, use `oLink.From.Project`. If `oLink.From.ExternalTask = True` then you'll need to clean up the result.

```vba
...
If oLink.To.Guid = oTask.Guid Then 'limit to predecessor(s)
    strProject = oLink.From.Project 'returns server project with "<>\" or a file path
    If oLink.From.ExternalTask = True Then
        strProject = Replace(strProject,".mpp","") 'strips the file extension, if it exists
        strProject = Mid(strProject,InstRev(strProject,"\")-1) 'strips off the path for local or server paths
    End if
    lngInsertedUID = ActiveProject.Subprojects(strProject).InsertedSummaryTask.UniqueID
...
```
* Note that you need to get `lngInsertedUID`--whether `oLink.From.ExternalTask = True` or not--in order to derive the [master task UID].
* To get the [source task UID]: If `oLink.From.ExternalTask = True` then `oLink.From.UniqueID` refers not to the "giver" task UID in the external project, but to the UID of the ghost task in the "receiver" project. Use `oLink.From.GetField(185073906) Mod 4194304`. If `oLink.From.ExternalTask = False` then you can use `oLink.From.UniqueID`.

```vba
    If oLink.From.ExternalTask Then
        lngLinkSourceUID = oLink.From.GetField(185073906) Mod 4194304
    Else
        lngLinkSourceUID = oLink.From.UniqueID
    End If
```

* Finally, to get the [master task UID] of the Predecessor, use:

```vba
    lngLinkMasterUID = ((lngInsertedUID + 1) * 4194304) + lngLinkSourceUID 
```

* Now you can execute a `Find` or refer to the Predecessor by its Unique ID _as it exists in the Master Project_ in your code (`ActiveProject.Tasks.UniqueID(lngLinkMasterUID)`). (`EditGoTo` will not work, though, because it relies on a Task's `ID`...which is useless in a Master/Sub situation.)