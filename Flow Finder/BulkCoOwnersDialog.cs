using Microsoft.Crm.Sdk.Messages;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Messages;
using Microsoft.Xrm.Sdk.Query;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using Label = System.Windows.Forms.Label;

namespace Flow_Finder
{
    /// <summary>
    /// Adds or removes one or more Co-Owners on many flows at once.
    /// Opened from "Manage Co-Owners" when flows are ticked in the Select column.
    /// </summary>
    internal sealed class BulkCoOwnersDialog : Form
    {
        // ExecuteMultiple accepts up to 1000 requests per batch; keep batches smaller so one slow batch doesn't time out.
        private const int BatchSize = 200;

        private readonly IOrganizationService _service;
        private readonly List<KeyValuePair<Guid, string>> _flows;
        private readonly Action<string> _logInfo;
        private readonly Action<string> _logWarn;

        private ListBox lbFlows; private TextBox txtSearch; private CheckedListBox clbUsers; private Label lblUsers;
        private Button btnAdd; private Button btnRemove; private Button btnClose;

        private List<ListItem> _allUsers = new List<ListItem>();
        private readonly HashSet<Guid> _checkedUserIds = new HashSet<Guid>();
        private bool _suppressItemCheck;

        private Task _lastOperation = Task.CompletedTask;
        public Task LastOperation => _lastOperation;
        public bool ChangesMade { get; private set; } = false;

        /// <param name="flows">Flow id and display name for every flow the change applies to.</param>
        public BulkCoOwnersDialog(IOrganizationService service, IEnumerable<KeyValuePair<Guid, string>> flows, Action<string> logInfo = null, Action<string> logWarn = null)
        {
            _service = service;
            _flows = flows.ToList();
            _logInfo = logInfo ?? (_ => { });
            _logWarn = logWarn ?? (_ => { });
            Initialize();
            this.Shown += (s, e) => LoadUsers();
        }

        private void Initialize()
        {
            this.Text = $"Manage Co-Owners for {_flows.Count} flow{(_flows.Count == 1 ? "" : "s")}";
            this.Width = 720; this.Height = 480; this.StartPosition = FormStartPosition.CenterParent;
            this.MinimizeBox = false; this.MaximizeBox = false; this.FormBorderStyle = FormBorderStyle.FixedDialog;

            var lblFlows = new Label() { Left = 10, Top = 10, Width = 330, Text = $"Selected flows ({_flows.Count}):" };
            this.Controls.Add(lblFlows);
            lbFlows = new ListBox() { Left = 10, Top = 32, Width = 330, Height = 360, SelectionMode = SelectionMode.None };
            foreach (var f in _flows.OrderBy(f => f.Value)) lbFlows.Items.Add(f.Value);
            this.Controls.Add(lbFlows);

            lblUsers = new Label() { Left = 355, Top = 10, Width = 340, Text = "Users (tick one or more):" };
            this.Controls.Add(lblUsers);
            txtSearch = new TextBox() { Left = 355, Top = 32, Width = 340 };
            txtSearch.TextChanged += (s, e) => ApplyUserFilter();
            this.Controls.Add(txtSearch);
            clbUsers = new CheckedListBox() { Left = 355, Top = 60, Width = 340, Height = 250, CheckOnClick = true, IntegralHeight = false };
            clbUsers.ItemCheck += ClbUsers_ItemCheck;
            this.Controls.Add(clbUsers);

            btnAdd = new Button() { Left = 355, Top = 320, Width = 340, Text = "Add ticked users as Co-Owners on all selected flows" };
            btnAdd.Click += (s, e) => RunBulk(add: true);
            this.Controls.Add(btnAdd);
            btnRemove = new Button() { Left = 355, Top = 352, Width = 340, Text = "Remove ticked users as Co-Owners from all selected flows" };
            btnRemove.Click += (s, e) => RunBulk(add: false);
            this.Controls.Add(btnRemove);
            btnClose = new Button() { Left = 595, Top = 400, Width = 100, Text = "Close" };
            btnClose.Click += (s, e) => this.Close();
            this.Controls.Add(btnClose);
        }

        private void SetBusy(bool busy)
        {
            btnAdd.Enabled = !busy; btnRemove.Enabled = !busy; btnClose.Enabled = !busy;
            clbUsers.Enabled = !busy; txtSearch.Enabled = !busy;
        }

        private void LoadUsers()
        {
            if (IsDisposed || !IsHandleCreated) return;
            SetBusy(true);
            var busy = new BusyForm("Loading users..."); busy.Show(this);
            Task.Run(() =>
            {
                var users = new List<ListItem>();
                var q = new QueryExpression("systemuser") { ColumnSet = new ColumnSet("systemuserid", "fullname") };
                q.Criteria.AddCondition("isdisabled", ConditionOperator.Equal, false);
                q.PageInfo = new PagingInfo { Count = 5000, PageNumber = 1, ReturnTotalRecordCount = false };
                EntityCollection page;
                do
                {
                    page = _service.RetrieveMultiple(q);
                    foreach (var u in page.Entities)
                        users.Add(new ListItem { Id = u.Id, Name = u.GetAttributeValue<string>("fullname") ?? u.Id.ToString() });
                    q.PageInfo.PageNumber++;
                    q.PageInfo.PagingCookie = page.PagingCookie;
                } while (page.MoreRecords);
                return users.OrderBy(x => x.Name).ToList();
            }).ContinueWith(t =>
            {
                try { busy.Close(); } catch { /* safe cleanup */ }
                if (IsDisposed || !IsHandleCreated) return;
                SetBusy(false);
                if (t.IsFaulted)
                {
                    var msg = t.Exception?.InnerException?.Message ?? t.Exception?.Message;
                    _logWarn("Failed to load users: " + msg);
                    MessageBox.Show(this, "Failed to load users: " + msg, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
                _allUsers = t.Result;
                ApplyUserFilter();
            }, TaskScheduler.FromCurrentSynchronizationContext());
        }

        private void ApplyUserFilter()
        {
            var term = txtSearch.Text?.Trim() ?? string.Empty;
            var visible = string.IsNullOrEmpty(term)
                ? _allUsers
                : _allUsers.Where(u => u.Name.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0).ToList();

            _suppressItemCheck = true;
            clbUsers.BeginUpdate();
            try
            {
                clbUsers.Items.Clear();
                foreach (var u in visible) clbUsers.Items.Add(u, _checkedUserIds.Contains(u.Id));
            }
            finally
            {
                clbUsers.EndUpdate();
                _suppressItemCheck = false;
            }
            UpdateUsersLabel();
        }

        private void ClbUsers_ItemCheck(object sender, ItemCheckEventArgs e)
        {
            if (_suppressItemCheck) return;
            if (!(clbUsers.Items[e.Index] is ListItem item)) return;
            if (e.NewValue == CheckState.Checked) _checkedUserIds.Add(item.Id);
            else _checkedUserIds.Remove(item.Id);
            UpdateUsersLabel();
        }

        private void UpdateUsersLabel()
        {
            lblUsers.Text = _checkedUserIds.Count == 0
                ? "Users (tick one or more):"
                : $"Users ({_checkedUserIds.Count} ticked):";
        }

        private void RunBulk(bool add)
        {
            var users = _allUsers.Where(u => _checkedUserIds.Contains(u.Id)).ToList();
            if (!users.Any()) { MessageBox.Show(this, "Tick at least one user first.", "Manage Co-Owners", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }

            var verb = add ? "add" : "remove";
            SetBusy(true);
            var checking = new BusyForm("Checking flow owners..."); checking.Show(this);

            // Sharing a flow needs its owner, so find out which selected flows the current user doesn't own.
            Task.Run(() => new { Me = FlowOwnership.CurrentUserId(_service), Owners = FlowOwnership.GetOwners(_service, _flows.Select(f => f.Key)) })
            .ContinueWith(t =>
            {
                try { checking.Close(); } catch { /* safe cleanup */ }
                if (IsDisposed || !IsHandleCreated) return;
                SetBusy(false);
                if (t.IsFaulted)
                {
                    var msg = t.Exception?.InnerException?.Message ?? t.Exception?.Message;
                    _logWarn("Failed to read flow owners: " + msg);
                    MessageBox.Show(this, "Failed to read flow owners: " + msg, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                var me = t.Result.Me;
                var owners = t.Result.Owners;
                var notMine = _flows.Count(f => owners.TryGetValue(f.Key, out var o) && !IsUser(o, me));

                var userText = users.Count == 1 ? users[0].Name : $"{users.Count} users";
                var action = $"{verb} {userText} as Co-Owner{(users.Count == 1 ? "" : "s")} {(add ? "on" : "from")} {_flows.Count} flow{(_flows.Count == 1 ? "" : "s")}";

                bool keepOwnership = false;
                if (notMine == 0)
                {
                    if (MessageBox.Show(this, $"Do you want to {action}?", "Confirm", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
                }
                else
                {
                    var answer = MessageBox.Show(this,
                        $"You're about to {action}.\n\n" +
                        $"You don't own {notMine} of {(notMine == 1 && _flows.Count == 1 ? "it" : "them")}. Only a flow's owner can change its Co-Owners, so you'll be made the owner of " +
                        $"{(notMine == 1 ? "that flow" : "those flows")} first. This needs a role that can assign flows, such as System Administrator.\n\n" +
                        "Do you want to stay the owner afterwards?\n\n" +
                        "Yes: you become the owner, and each previous owner is kept as a Co-Owner.\n" +
                        "No: each flow goes back to its original owner once the Co-Owners are changed.\n" +
                        "Cancel: change nothing.",
                        "Flows you don't own", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
                    if (answer == DialogResult.Cancel) return;
                    keepOwnership = answer == DialogResult.Yes;
                }

                StartBulk(add, users, me, owners, keepOwnership);
            }, TaskScheduler.FromCurrentSynchronizationContext());
        }

        private void StartBulk(bool add, List<ListItem> users, Guid me, Dictionary<Guid, EntityReference> owners, bool keepOwnership)
        {
            var verb = add ? "add" : "remove";
            SetBusy(true);
            var busy = new BusyForm(add ? "Adding Co-Owners..." : "Removing Co-Owners..."); busy.Show(this);

            var bgTask = Task.Run(() => Execute(add, users, me, owners, keepOwnership));
            bgTask.ContinueWith(t =>
            {
                try { busy.Close(); } catch { /* safe cleanup */ }
                if (IsDisposed || !IsHandleCreated) return;
                SetBusy(false);

                if (t.IsFaulted)
                {
                    var msg = t.Exception?.InnerException?.Message ?? t.Exception?.Message;
                    _logWarn($"Bulk {verb} Co-Owners failed: " + msg);
                    MessageBox.Show(this, $"Failed to {verb} Co-Owners: " + msg, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                var result = t.Result;
                if (result.Succeeded > 0 || result.OwnershipChanged) ChangesMade = true;
                ShowSummary(add, result);
            }, TaskScheduler.FromCurrentSynchronizationContext());
            _lastOperation = bgTask;
        }

        private static bool IsUser(EntityReference principal, Guid userId)
            => principal != null && principal.LogicalName == "systemuser" && principal.Id == userId;

        private static OrganizationRequest BuildRequest(bool add, Guid flowId, EntityReference principal)
        {
            var target = new EntityReference("workflow", flowId);
            return add
                ? (OrganizationRequest)new GrantAccessRequest
                {
                    Target = target,
                    PrincipalAccess = new PrincipalAccess { Principal = principal, AccessMask = AccessRights.ReadAccess | AccessRights.WriteAccess | AccessRights.AppendAccess | AccessRights.AppendToAccess }
                }
                : new RevokeAccessRequest { Target = target, Revokee = principal };
        }

        private BulkResult Execute(bool add, List<ListItem> users, Guid me, Dictionary<Guid, EntityReference> owners, bool keepOwnership)
        {
            var result = new BulkResult { Total = _flows.Count * users.Count };
            var mine = _flows.Where(f => !owners.TryGetValue(f.Key, out var o) || IsUser(o, me)).ToList();
            var notMine = _flows.Where(f => owners.TryGetValue(f.Key, out var o) && !IsUser(o, me)).ToList();

            // Flows you own: every flow/user pair in batches.
            var work = new List<(KeyValuePair<Guid, string> Flow, ListItem User)>();
            foreach (var flow in mine)
                foreach (var user in users)
                    work.Add((flow, user));

            for (int start = 0; start < work.Count; start += BatchSize)
            {
                var batch = work.Skip(start).Take(BatchSize).ToList();
                var multi = new ExecuteMultipleRequest
                {
                    Settings = new ExecuteMultipleSettings { ContinueOnError = true, ReturnResponses = false },
                    Requests = new OrganizationRequestCollection()
                };
                multi.Requests.AddRange(batch.Select(b => BuildRequest(add, b.Flow.Key, new EntityReference("systemuser", b.User.Id))));

                try
                {
                    var resp = (ExecuteMultipleResponse)_service.Execute(multi);
                    // with ReturnResponses = false only faulted requests come back
                    var faulted = 0;
                    foreach (var r in resp.Responses)
                    {
                        if (r.Fault == null) continue;
                        faulted++;
                        var b = batch[r.RequestIndex];
                        result.Failures.Add($"{b.Flow.Value} / {b.User.Name}: {r.Fault.Message}");
                    }
                    result.Succeeded += batch.Count - faulted;
                }
                catch (Exception ex)
                {
                    // the whole batch failed (e.g. connection dropped); record each item so the summary is accurate
                    foreach (var b in batch) result.Failures.Add($"{b.Flow.Value} / {b.User.Name}: {ex.Message}");
                }
            }

            // Flows someone else owns: become the owner, make the changes, then either keep ownership
            // (sharing the flow with the previous owner) or hand the flow back.
            foreach (var flow in notMine)
            {
                var original = owners[flow.Key];
                Action changeCoOwners = () =>
                {
                    foreach (var user in users)
                    {
                        try { _service.Execute(BuildRequest(add, flow.Key, new EntityReference("systemuser", user.Id))); result.Succeeded++; }
                        catch (Exception ex) { result.Failures.Add($"{flow.Value} / {user.Name}: {ex.Message}"); }
                    }
                };

                try
                {
                    if (keepOwnership)
                    {
                        FlowOwnership.SetOwner(_service, flow.Key, new EntityReference("systemuser", me));
                        result.OwnershipChanged = true;
                        try { _service.Execute(BuildRequest(true, flow.Key, original)); }
                        catch (Exception ex) { result.Failures.Add($"{flow.Value}: you are now the owner, but keeping {FlowOwnership.Describe(original)} as Co-Owner failed: {ex.Message}"); }
                        changeCoOwners();
                    }
                    else
                    {
                        FlowOwnership.WithTemporaryOwnership(_service, flow.Key, original, me, changeCoOwners);
                        _logInfo($"Borrowed ownership of {flow.Value} from {FlowOwnership.Describe(original)} and gave it back");
                    }
                }
                catch (FlowOwnership.OwnershipRestoreException ex)
                {
                    result.OwnershipChanged = true;
                    result.Failures.Add($"{flow.Value}: {ex.Message}");
                }
                catch (Exception ex)
                {
                    // taking ownership failed, so nothing on this flow changed
                    foreach (var user in users) result.Failures.Add($"{flow.Value} / {user.Name}: could not take ownership: {ex.Message}");
                }
            }

            var verb = add ? "Added" : "Removed";
            _logInfo($"{verb} {users.Count} Co-Owner(s) across {_flows.Count} flow(s): {result.Succeeded} of {result.Total} succeeded");
            foreach (var f in result.Failures) _logWarn($"Bulk Co-Owner change failed: {f}");
            return result;
        }

        private void ShowSummary(bool add, BulkResult result)
        {
            var sb = new StringBuilder();
            sb.AppendLine($"{(add ? "Added" : "Removed")} {result.Succeeded} of {result.Total} Co-Owner assignment{(result.Total == 1 ? "" : "s")}.");
            if (result.Failures.Any())
            {
                const int maxShown = 10;
                sb.AppendLine();
                sb.AppendLine($"{result.Failures.Count} failed:");
                foreach (var f in result.Failures.Take(maxShown)) sb.AppendLine("• " + f);
                if (result.Failures.Count > maxShown) sb.AppendLine($"...and {result.Failures.Count - maxShown} more. See the XrmToolBox log for the full list.");
            }
            MessageBox.Show(this, sb.ToString(), "Manage Co-Owners", MessageBoxButtons.OK,
                result.Failures.Any() ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
        }

        private sealed class BulkResult
        {
            public int Total { get; set; }
            public int Succeeded { get; set; }
            public bool OwnershipChanged { get; set; }
            public List<string> Failures { get; } = new List<string>();
        }

        private class ListItem { public Guid Id { get; set; } public string Name { get; set; } public override string ToString() => Name; }
    }
}
