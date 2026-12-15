﻿// Copyright by BEMA Software Services
//
// Licensed under the Rock Community License (the "License");
// you may not use this file except in compliance with the License.
// You may obtain a copy of the License at
//
// <http://www.rockrms.com/license>
//
// Unless required by applicable law or agreed to in writing, software
// distributed under the License is distributed on an "AS IS" BASIS,
// WITHOUT WARRANTIES OR CONDITIONS OF ANY KIND, either express or implied.
// See the License for the specific language governing permissions and
// limitations under the License.
//
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.ComponentModel.Composition;
using System.Linq;

using Rock;
using Rock.Attribute;
using Rock.Data;
using Rock.Model;
using Rock.Web.Cache;
using Rock.Workflow;
namespace com.bemaservices.WorkflowExtensions.Workflow.Action
{
    /// <summary>
    /// Cancels a scheduled transaction at its gateway.
    /// </summary>
    [ActionCategory( "BEMA Services > Workflow Extensions" )]
    [Description( "Cancels a Scheduled Transaction" )]
    [Export( typeof( ActionComponent ) )]
    [ExportMetadata( "ComponentName", "Scheduled Transaction Cancel" )]
    [WorkflowTextOrAttribute( "Scheduled Transaction Id or Guid", "Scheduled Transaction Attribute", "The guid or IdKey of the Scheduled Transaction. A plain integer id is only accepted when Require Initiator Ownership is off. <span class='tip tip-lava'></span>", true, "", "", 1, "ScheduledTransactionIdGuid" )]
    [BooleanField( "Require Initiator Ownership", "When on, the transaction must belong to the person who started the workflow, or to a business they own, and plain integer ids are rejected. Turn this off only for workflows that staff run.", true, "", 2, "RequireInitiatorOwnership" )]

    public class CancelScheduledTransaction : ActionComponent
    {
        /// <summary>
        /// Executes the specified workflow.
        /// </summary>
        /// <param name="rockContext">The rock context.</param>
        /// <param name="action">The action.</param>
        /// <param name="entity">The entity.</param>
        /// <param name="errorMessages">The error messages.</param>
        /// <returns></returns>
        public override bool Execute( RockContext rockContext, WorkflowAction action, Object entity, out List<string> errorMessages )
        {
            errorMessages = new List<string>();
            var mergeFields = GetMergeFields( action );

            FinancialScheduledTransactionService financialScheduledTransactionService = new FinancialScheduledTransactionService( rockContext );
            string financialScheduledTransactionIdGuidString = ExtensionMethods.GetActionSettingValue( action, "ScheduledTransactionIdGuid", mergeFields ).Trim();
            var requireInitiatorOwnership = GetAttributeValue( action, "RequireInitiatorOwnership" ).AsBoolean( true );

            // Integer ids can be walked, so they are only accepted when ownership is not enforced (RSA-0109-002).
            FinancialScheduledTransaction financialScheduledTransaction = financialScheduledTransactionService.Get( financialScheduledTransactionIdGuidString, !requireInitiatorOwnership );

            if ( financialScheduledTransaction == null )
            {
                errorMessages.Add( string.Format( "Scheduled Transaction could not be found for selected value ('{0}')!", financialScheduledTransactionIdGuidString ) );
                return false;
            }

            // Only cancel the initiator's own gift, or a gift from a business they own (RSA-0109-002).
            if ( requireInitiatorOwnership && !IsOwnedByInitiator( rockContext, action, financialScheduledTransaction ) )
            {
                errorMessages.Add( "The Scheduled Transaction does not belong to the person who started this workflow." );
                return false;
            }

            if ( financialScheduledTransaction.FinancialGateway != null )
            {
                financialScheduledTransaction.FinancialGateway.LoadAttributes( rockContext );
            }

            string errorMessage = string.Empty;
            if ( financialScheduledTransactionService.Cancel( financialScheduledTransaction, out errorMessage ) )
            {
                financialScheduledTransactionService.GetStatus( financialScheduledTransaction, out errorMessage );
                rockContext.SaveChanges();
            }
            else
            {
                errorMessages.Add( errorMessage );
                return false;
            }

            action.AddLogEntry( $"Canceled Scheduled Transaction" );
            return true;
        }

        /// <summary>
        /// Determines whether the scheduled transaction belongs to the workflow's initiator or to a business they own.
        /// </summary>
        /// <param name="rockContext">The rock context.</param>
        /// <param name="action">The workflow action.</param>
        /// <param name="financialScheduledTransaction">The scheduled transaction to cancel.</param>
        /// <returns><c>true</c> if the transaction's giving id is the initiator's or one of their businesses'; otherwise <c>false</c>.</returns>
        /// <remarks>
        /// Uses the same giving ids Rock's ScheduledTransactionListLiquid block lists for the current person.
        /// </remarks>
        private static bool IsOwnedByInitiator( RockContext rockContext, WorkflowAction action, FinancialScheduledTransaction financialScheduledTransaction )
        {
            // A workflow started by a trigger or job has no initiator, so ownership cannot be confirmed.
            var initiatorPersonAliasId = action.Activity?.Workflow?.InitiatorPersonAliasId;
            if ( !initiatorPersonAliasId.HasValue )
            {
                return false;
            }

            var initiator = new PersonAliasService( rockContext ).GetPerson( initiatorPersonAliasId.Value );
            if ( initiator == null )
            {
                return false;
            }

            // Collect the initiator's giving id and those of the businesses they own.
            var givingIds = new PersonService( rockContext ).GetBusinesses( initiator.Id ).Select( b => b.GivingId ).ToList();
            givingIds.Add( initiator.GivingId );

            return givingIds.Contains( financialScheduledTransaction.AuthorizedPersonAlias?.Person?.GivingId );
        }
    }
}
