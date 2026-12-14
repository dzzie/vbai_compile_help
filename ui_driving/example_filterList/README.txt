Worked example: the real harness used to drive, test and speed up ucFilterList
(a filtering ListView usercontrol). Copied from filterList\test\ - paths inside
(..\ucFilterList.ctl, ..\CRemotelyScriptable.cls, vbmake.ps1 location) refer to that
project, so this folder is a reference, not a standalone build.

  TestHost.vbp / frmHost.frm   host form with the usercontrol, registers CDriver in the ROT
  CDriver.cls                  ~40 driver methods: Load n rows, SetFilter, TypeText (WM_CHAR),
                               ListKey, WaitIdle (pumps until control.Busy=False), Command,
                               LastMessage, Dump/Column readers, Sort, LoadRs (fake ADO rs),
                               Profile (only with /d FL_PROFILE=1)
  modHost.bas                  QPC clock, FindDescendant, SafeTypeName
  fl.ps1                       client (older sibling of ..\rot_client.ps1; helper is "drv")
  probe10k.ps1 <rows>          timing table: load, each filter kind, typing, sort
  ab.ps1                       A/B differential vs the old engine built as TestHost_old.exe
  cmds.ps1                     PASS/FAIL checks for /t /a /c, totals, recordset, no popups
  clone_exp.ps1                builds each #If FL_CLONE variant and times it

The control itself was instrumented with read only Busy / LastFilterMs / FilterRuns and an
Automation flag (MsgBox -> LastMessage). That's the pattern: give the component a way to say
"I'm done" and a way to not block on modal UI, then drive it from outside.
