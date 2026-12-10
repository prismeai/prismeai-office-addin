# Update and remove

> Ship a new version of the task pane, change the configuration, or remove the add-in.

**New version of the task pane** (`taskpane.html`, `taskpane.js`, `tools/`):
with the Prisme.ai CDN, Prisme.ai publishes it. With your own host, replace the
files on the host. No change in the admin center. Users get the new version the
next time they open the pane.

**Change of host, instance, agent or any manifest option**: regenerate the
manifests with a **higher `--version`**, then update each one in **Integrated
apps** (select the add-in, then update it with the new file). A manifest
uploaded with an unchanged version number is not picked up.

**Change of host name**: the host is part of the add-in's configuration, so
plan it as a redeployment and keep the old host serving until the new manifest
has propagated.

**Remove**: in **Integrated apps**, select the add-in and remove it. Do this
for both manifests. See
[Manage deployment of add-ins](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/manage-deployment-of-add-ins).
