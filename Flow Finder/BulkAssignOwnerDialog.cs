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
    /// Makes one user the primary owner of many flows at once.
    /// Opened from "Assign Owner" with the flows ticked in the Select column (or the highlighted flow).
    /// </summary>
    internal sealed class BulkAssignOwnerDialog : Form
    {
        internal sealed class FlowRef
        {
            public Guid Id { get; set; }
            public string Name { get; set; }
            public Guid OwnerId { get; set; }
        }

        // ExecuteMultiple accepts up to 1000 requests per batch; keep batches smaller so one slow batch doesn't time out.
        private const int BatchSize = 200;

        private readonly IOrganizationService _service;
        private readonly List<FlowRef> _flows;
        private readonly Action<string> _logInfo;
        private readonly Action<string> _logWarn;

        private ListBox lbFlows; private TextBox txtSearch; private ListBox lbUsers;
        private CheckBox chkKeepPrevious; private Button btnAssign; private Button btnClose;

        private List<ListItem> _allUsers = new List<ListItem>();

        private Task _lastOperation = Task.CompletedTask;
        public Task LastOperation => _lastOperation;
        public bool ChangesMade { get; private set; } = false;

        public BulkAssignOwnerDialog(IOrganizationService service, IEnumerable<FlowRef> flows, Action<string> logInfo = null, Action<string> logWarn = null)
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
            this.Text = $"Assign Owner for {_flows.Count} flow{(_flows.Count == 1 ? "" : "s")}";
            this.Width = 720; this.Height = 480; this.StartPosition = FormStartPosition.CenterParent;
            this.MinimizeBox = false; this.MaximizeBox = false; this.FormBorderStyle = FormBorderStyle.FixedDialog;

            this.Controls.Add(new Label() { Left = 10, Top = 10, Width = 330, Text = $"Selected flows ({_flows.Count}):" });
            lbFlows = new ListBox() { Left = 10, Top = 32, Width = 330, Height = 360, SelectionMode = SelectionMode.None };
            foreach (var f in _flows.OrderBy(f => f.Name)) lbFlows.Items.Add(f.Name);
            this.Controls.Add(lbFlows);

            this.Controls.Add(new Label() { Left = 355, Top = 10, Width = 340, Text = "New owner (search, then pick one user):" });
            txtSearch = new TextBox() { Left = 355, Top = 32, Width = 340 };
            txtSearch.TextChanged += (s, e) => ApplyUserFilter();
            this.Controls.Add(txtSearch);
            lbUsers = new ListBox() { Left = 355, Top = 60, Width = 340, Height = 240, IntegralHeight = false };
            lbUsers.DoubleClick += (s, e) => RunAssign();
            this.Controls.Add(lbUsers);

            chkKeepPrevious = new CheckBox() { Left = 355, Top = 306, Width = 340, Text = "Keep each previous owner as a Co-Owner" };
            this.Controls.Add(chkKeepPrevious);

            btnAssign = new Button() { Left = 355, Top = 336, Width = 340, Text = "Assign selected user as owner of all selected flows" };
            btnAssign.Click += (s, e) => RunAssign();
            this.Controls.Add(btnAssign);
            btnClose = new Button() { Left = 595, Top = 400, Width = 100, Text = "Close" };
            btnClose.Click += (s, e) => this.Close();
            this.Controls.Add(btnClose);
        }

        private void SetBusy(bool busy)
        {
            btnAssign.Enabled = !busy; btnClose.Enabled = !busy;
            lbUsers.Enabled = !busy; txtSearch.Enabled = !busy; chkKeepPrevious.Enabled = !busy;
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
            var selected = lbUsers.SelectedItem as ListItem;
            var term = txtSearch.Text?.Trim() ?? string.Empty;
            var visible = string.IsNullOrEmpty(term)
                ? _allUsers
                : _allUsers.Where(u => u.Name.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0).ToList();

            lbUsers.BeginUpdate();
            try
            {
                lbUsers.Items.Clear();
                foreach (var u in visible) lbUsers.Items.Add(u);
                if (selected != null)
                {
                    var keep = visible.FirstOrDefault(u => u.Id == selected.Id);
                    if (keep != null) lbUsers.SelectedItem = keep;
                }
            }
            finally { lbUsers.EndUpdate(); }
        }

        private void RunAssign()
        {
            if (!(lbUsers.SelectedItem is ListItem user)) { MessageBox.Show(this, "Pick the user who should own the flows.", "Assign Owner", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }

            var toChange = _flows.Where(f => f.OwnerId != user.Id).ToList();
            var alreadyOwned = _flows.Count - toChange.Count;
            if (!toChange.Any()) { MessageBox.Show(this, $"{user.Name} already owns all the selected flows.", "Assign Owner", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }

            var keepPrevious = chkKeepPrevious.Checked;
            var confirm = MessageBox.Show(this,
                $"Make {user.Name} the owner of {toChange.Count} flow{(toChange.Count == 1 ? "" : "s")}?" +
                (alreadyOwned > 0 ? $"\n\n{alreadyOwned} already owned by {user.Name} will be skipped." : string.Empty) +
                (keepPrevious ? "\n\nEach previous owner will be kept as a Co-Owner." : "\n\nPrevious owners will lose access unless the flow is shared with them."),
                "Confirm", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (confirm != DialogResult.Yes) return;

            SetBusy(true);
            var busy = new BusyForm("Assigning owner..."); busy.Show(this);

            var bgTask = Task.Run(() => Execute(user, toChange, keepPrevious));
            bgTask.ContinueWith(t =>
            {
                try { busy.Close(); } catch { /* safe cleanup */ }
                if (IsDisposed || !IsHandleCreated) return;
                SetBusy(false);

                if (t.IsFaulted)
                {
                    var msg = t.Exception?.InnerException?.Message ?? t.Exception?.Message;
                    _logWarn("Assign owner failed: " + msg);
                    MessageBox.Show(this, "Failed to assign owner: " + msg, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                var result = t.Result;
                if (result.Succeeded > 0) ChangesMade = true;
                ShowSummary(user, result, alreadyOwned);
                if (!result.Failures.Any()) this.Close();
            }, TaskScheduler.FromCurrentSynchronizationContext());
            _lastOperation = bgTask;
        }

        private BulkResult Execute(ListItem user, List<FlowRef> flows, bool keepPrevious)
        {
            var newOwner = new EntityReference("systemuser", user.Id);
            var result = new BulkResult { Total = flows.Count };

            if (keepPrevious)
            {
                AssignKeepingPreviousOwners(newOwner, user, flows, result);
            }
            else
            {
                for (int start = 0; start < flows.Count; start += BatchSize)
                {
                    var batch = flows.Skip(start).Take(BatchSize).ToList();
                    var multi = new ExecuteMultipleRequest
                    {
                        Settings = new ExecuteMultipleSettings { ContinueOnError = true, ReturnResponses = false },
                        Requests = new OrganizationRequestCollection()
                    };
                    foreach (var f in batch)
                        multi.Requests.Add(new UpdateRequest { Target = new Entity("workflow", f.Id) { ["ownerid"] = newOwner } });

                    try
                    {
                        var resp = (ExecuteMultipleResponse)_service.Execute(multi);
                        // with ReturnResponses = false only faulted requests come back
                        var faulted = 0;
                        foreach (var r in resp.Responses)
                        {
                            if (r.Fault == null) continue;
                            faulted++;
                            result.Failures.Add($"{batch[r.RequestIndex].Name}: {r.Fault.Message}");
                        }
                        result.Succeeded += batch.Count - faulted;
                    }
                    catch (Exception ex)
                    {
                        // the whole batch failed (e.g. connection dropped); record each flow so the summary is accurate
                        foreach (var f in batch) result.Failures.Add($"{f.Name}: {ex.Message}");
                    }
                }
            }

            _logInfo($"Assigned {user.Name} as owner of {result.Succeeded} of {result.Total} flow(s)");
            foreach (var f in result.Failures) _logWarn($"Assign owner failed: {f}");
            return result;
        }

        /// <summary>
        /// Sharing a flow needs its owner, so for each flow: take ownership (if not already yours), share it with the
        /// previous owner as a Co-Owner, then assign it to the new owner.
        /// </summary>
        private void AssignKeepingPreviousOwners(EntityReference newOwner, ListItem user, List<FlowRef> flows, BulkResult result)
        {
            var me = FlowOwnership.CurrentUserId(_service);
            var meRef = new EntityReference("systemuser", me);
            var owners = FlowOwnership.GetOwners(_service, flows.Select(f => f.Id));

            foreach (var f in flows)
            {
                owners.TryGetValue(f.Id, out var previous);
                var step = "take ownership";
                try
                {
                    bool previousIsMe = previous != null && previous.LogicalName == "systemuser" && previous.Id == me;
                    if (previous != null)
                    {
                        if (!previousIsMe) FlowOwnership.SetOwner(_service, f.Id, meRef);
                        step = "share it with the previous owner";
                        _service.Execute(new GrantAccessRequest
                        {
                            Target = new EntityReference("workflow", f.Id),
                            PrincipalAccess = new PrincipalAccess
                            {
                                Principal = previous,
                                AccessMask = AccessRights.ReadAccess | AccessRights.WriteAccess | AccessRights.AppendAccess | AccessRights.AppendToAccess
                            }
                        });
                    }
                    step = $"assign it to {user.Name}";
                    if (user.Id != me) FlowOwnership.SetOwner(_service, f.Id, newOwner);
                    else if (previous == null) FlowOwnership.SetOwner(_service, f.Id, meRef);
                    result.Succeeded++;
                }
                catch (Exception ex)
                {
                    var now = step == "take ownership" ? "nothing was changed" : "you are its owner for now";
                    result.Failures.Add($"{f.Name}: could not {step} ({now}): {ex.Message}");
                }
            }
        }

        private void ShowSummary(ListItem user, BulkResult result, int skipped)
        {
            var sb = new StringBuilder();
            sb.AppendLine($"{user.Name} is now the owner of {result.Succeeded} of {result.Total} flow{(result.Total == 1 ? "" : "s")}.");
            if (skipped > 0) sb.AppendLine($"{skipped} already owned by {user.Name} were skipped.");
            if (result.Failures.Any())
            {
                const int maxShown = 10;
                sb.AppendLine();
                sb.AppendLine($"{result.Failures.Count} problem{(result.Failures.Count == 1 ? "" : "s")}:");
                foreach (var f in result.Failures.Take(maxShown)) sb.AppendLine("\u2022 " + f);
                if (result.Failures.Count > maxShown) sb.AppendLine($"...and {result.Failures.Count - maxShown} more. See the XrmToolBox log for the full list.");
            }
            MessageBox.Show(this, sb.ToString(), "Assign Owner", MessageBoxButtons.OK,
                result.Failures.Any() ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
        }

        private sealed class BulkResult
        {
            public int Total { get; set; }
            public int Succeeded { get; set; }
            public List<string> Failures { get; } = new List<string>();
        }

        private class ListItem { public Guid Id { get; set; } public string Name { get; set; } public override string ToString() => Name; }
    }
}
