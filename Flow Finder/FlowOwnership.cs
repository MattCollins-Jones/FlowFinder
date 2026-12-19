using Microsoft.Crm.Sdk.Messages;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Query;
using System;
using System.Collections.Generic;
using System.Linq;

namespace Flow_Finder
{
    /// <summary>
    /// Helpers for changing who owns a flow. Sharing a flow (adding or removing Co-Owners) needs the caller to own it,
    /// so these let a bulk action take ownership for just long enough to make a change and then hand it back.
    /// </summary>
    internal static class FlowOwnership
    {
        /// <summary>The flow was changed but could not be handed back; the message says who owns it now.</summary>
        internal sealed class OwnershipRestoreException : Exception
        {
            public OwnershipRestoreException(string message, Exception inner) : base(message, inner) { }
        }

        internal static Guid CurrentUserId(IOrganizationService service)
            => ((WhoAmIResponse)service.Execute(new WhoAmIRequest())).UserId;

        /// <summary>Current owner (user or team) of each flow, read fresh from Dataverse.</summary>
        internal static Dictionary<Guid, EntityReference> GetOwners(IOrganizationService service, IEnumerable<Guid> flowIds)
        {
            var owners = new Dictionary<Guid, EntityReference>();
            foreach (var chunk in flowIds.Distinct().Select((id, i) => new { id, i }).GroupBy(x => x.i / 500, x => x.id))
            {
                var q = new QueryExpression("workflow") { ColumnSet = new ColumnSet("workflowid", "ownerid") };
                q.Criteria.AddCondition("workflowid", ConditionOperator.In, chunk.Cast<object>().ToArray());
                foreach (var e in service.RetrieveMultiple(q).Entities)
                {
                    var owner = e.GetAttributeValue<EntityReference>("ownerid");
                    if (owner != null) owners[e.Id] = owner;
                }
            }
            return owners;
        }

        internal static void SetOwner(IOrganizationService service, Guid flowId, EntityReference owner)
            => service.Update(new Entity("workflow", flowId) { ["ownerid"] = owner });

        internal static string Describe(EntityReference owner)
            => owner == null ? "the original owner" : (!string.IsNullOrEmpty(owner.Name) ? owner.Name : $"{owner.LogicalName} {owner.Id}");

        /// <summary>
        /// Makes the current user the owner of the flow, runs <paramref name="work"/>, then gives the flow back to
        /// <paramref name="originalOwner"/>, even if the work failed. Throws if the flow could not be handed back,
        /// with a message that says who owns it now.
        /// </summary>
        internal static void WithTemporaryOwnership(IOrganizationService service, Guid flowId, EntityReference originalOwner, Guid currentUserId, Action work)
        {
            var me = new EntityReference("systemuser", currentUserId);
            SetOwner(service, flowId, me);
            Exception workError = null;
            try { work(); }
            catch (Exception ex) { workError = ex; }

            try { SetOwner(service, flowId, originalOwner); }
            catch (Exception ex)
            {
                throw new OwnershipRestoreException(
                    $"could not give the flow back to {Describe(originalOwner)}, so you are still its owner: {ex.Message}" +
                    (workError != null ? $" (the change itself also failed: {workError.Message})" : string.Empty), ex);
            }

            if (workError != null) throw workError;
        }
    }
}
