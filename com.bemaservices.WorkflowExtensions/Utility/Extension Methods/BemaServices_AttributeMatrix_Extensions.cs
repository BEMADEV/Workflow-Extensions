// Copyright by BEMA Software Services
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
using System.Data.Entity;
using System.Linq;
using Rock.Attribute;
using Rock;
using Rock.Data;
using Rock.Model;
using Rock.Web.Cache;

namespace com.bemaservices.WorkflowExtensions
{
    /// <summary>
    /// BEMA Attribute Matrix Extensions
    /// </summary>
    public static partial class ExtensionMethods
    {
        /// <summary>
        /// Gets the attribute value.
        /// </summary>
        /// <param name="attributeMatrixItem">The attributeMatrixItem.</param>
        /// <param name="key">The key.</param>
        /// <param name="checkWorkflowAttributeValue">if set to <c>true</c> and the returned value is a guid, check to see if the workflow
        /// or activity contains an attribute with that guid. This is useful when using the WorkflowTextOrAttribute field types to get the
        /// actual value or workflow value.</param>
        /// <returns></returns>
        public static string GetMatrixAttributeValue( this AttributeMatrixItem attributeMatrixItem, WorkflowAction action, string key, bool checkWorkflowAttributeValue )
        {
            string value = attributeMatrixItem.GetAttributeValue( key );
            if ( checkWorkflowAttributeValue )
            {
                var attribute = GetReferencedAttribute( value );
                if ( attribute != null )
                {
                    value = GetWorkflowAttributeData( action, attribute );
                }
            }

            return value;
        }

        /// <summary>
        /// Gets a matrix cell's value, rendering Lava only when the cell holds literal admin text.
        /// </summary>
        /// <param name="attributeMatrixItem">The attribute matrix item.</param>
        /// <param name="action">The workflow action.</param>
        /// <param name="key">The matrix column key.</param>
        /// <param name="mergeFields">The merge fields for the admin text.</param>
        /// <returns>The selected workflow attribute's value as plain data, or the cell's text with its Lava resolved.</returns>
        /// <remarks>
        /// A selected workflow attribute can hold form input or page parameters, so its value is never rendered
        /// as a Lava template (RSA-0109-001).
        /// </remarks>
        public static string GetMatrixSettingValue( this AttributeMatrixItem attributeMatrixItem, WorkflowAction action, string key, Dictionary<string, object> mergeFields )
        {
            var setting = attributeMatrixItem.GetAttributeValue( key );

            // Return a selected workflow attribute's value as is.
            var attribute = GetReferencedAttribute( setting );
            if ( attribute != null )
            {
                return GetWorkflowAttributeData( action, attribute );
            }

            // Render Lava in the admin-entered text.
            return setting.ResolveMergeFields( mergeFields );
        }

        /// <summary>
        /// Gets an action setting's value, rendering Lava only when the setting holds literal admin text.
        /// </summary>
        /// <param name="action">The workflow action.</param>
        /// <param name="key">The action attribute key.</param>
        /// <param name="mergeFields">The merge fields for the admin text.</param>
        /// <returns>The selected workflow attribute's value as plain data, or the setting's text with its Lava resolved.</returns>
        /// <remarks>
        /// Replaces <c>GetAttributeValue( action, key, true ).ResolveMergeFields( mergeFields )</c>, which rendered a
        /// selected workflow attribute's value, such as form input, as a Lava template (RSA-0109-001).
        /// </remarks>
        public static string GetActionSettingValue( WorkflowAction action, string key, Dictionary<string, object> mergeFields )
        {
            var setting = Rock.Workflow.ActionComponent.GetActionAttributeValue( action, key );

            // Return a selected workflow attribute's value as is.
            var attribute = GetReferencedAttribute( setting );
            if ( attribute != null )
            {
                return GetWorkflowAttributeData( action, attribute );
            }

            // Render Lava in the admin-entered text.
            return setting.ResolveMergeFields( mergeFields );
        }

        /// <summary>
        /// The replacement named in the retirement notice for actions that change records.
        /// </summary>
        public const string ModifyEntityReplacement = "the modify entity Lava command (for example {% modifyperson %}, which needs the RockEntityModify Lava command enabled), run from a Lava Run action";

        /// <summary>
        /// Logs an exception, and a workflow log entry, saying a Workflow Extensions action will be retired, so admins can
        /// find the workflow types that still use it.
        /// </summary>
        /// <param name="action">The workflow action being run.</param>
        /// <param name="actionName">The action's name as shown in the workflow editor.</param>
        /// <param name="replacement">What to use instead.</param>
        public static void LogRetiringAction( WorkflowAction action, string actionName, string replacement )
        {
            var workflowTypeName = action?.Activity?.Workflow?.WorkflowTypeCache?.Name ?? "an unknown workflow type";
            var message = $"The Workflow Extensions action \"{actionName}\" will be retired soon and is still used by the \"{workflowTypeName}\" workflow type. Replace it with {replacement}.";

            ExceptionLogService.LogException( new Exception( message ) );
            action?.AddLogEntry( message, true );
        }

        /// <summary>
        /// Gets an entity from a Guid or IdKey. Plain integer Ids are refused, so a value a requester can set can't be
        /// used to walk through records by number (RSA-0109-005).
        /// </summary>
        /// <param name="entityTypeService">The entity type service.</param>
        /// <param name="entityTypeId">The entity type identifier.</param>
        /// <param name="entityGuidOrIdKey">The entity's Guid or IdKey.</param>
        /// <returns>The entity, or <c>null</c> if the value isn't a Guid or IdKey, or no entity matches.</returns>
        public static IEntity GetEntityByGuidOrIdKey( EntityTypeService entityTypeService, int entityTypeId, string entityGuidOrIdKey )
        {
            var entityGuid = entityGuidOrIdKey.AsGuidOrNull();
            if ( entityGuid.HasValue )
            {
                return entityTypeService.GetEntity( entityTypeId, entityGuid.Value );
            }

            if ( entityGuidOrIdKey.IsNullOrWhiteSpace() || entityGuidOrIdKey.AsIntegerOrNull().HasValue )
            {
                return null;
            }

            var entityId = Rock.Utility.IdHasher.Instance.GetId( entityGuidOrIdKey );
            return entityId.HasValue ? entityTypeService.GetEntity( entityTypeId, entityId.Value ) : null;
        }

        /// <summary>
        /// Gets the attribute a WorkflowTextOrAttribute setting selects.
        /// </summary>
        /// <param name="setting">The setting's stored value.</param>
        /// <returns>The attribute when the value is an existing attribute's Guid; otherwise <c>null</c>.</returns>
        private static AttributeCache GetReferencedAttribute( string setting )
        {
            var attributeGuid = setting.AsGuidOrNull();
            return attributeGuid.HasValue ? AttributeCache.Get( attributeGuid.Value ) : null;
        }

        /// <summary>
        /// Gets a workflow or activity attribute's value, decrypting encrypted text and SSN values.
        /// </summary>
        /// <param name="action">The workflow action.</param>
        /// <param name="attribute">The selected attribute.</param>
        /// <returns>The attribute's value.</returns>
        /// <remarks>
        /// Matches Rock's ActionComponent.GetAttributeValue( action, key, true ).
        /// </remarks>
        private static string GetWorkflowAttributeData( WorkflowAction action, AttributeCache attribute )
        {
            var value = action.GetWorkflowAttributeValue( attribute.Guid );
            if ( string.IsNullOrWhiteSpace( value ) )
            {
                return value;
            }

            // Decrypt values stored by the encrypted field types.
            if ( attribute.FieldTypeId == FieldTypeCache.Get( Rock.SystemGuid.FieldType.ENCRYPTED_TEXT.AsGuid() ).Id )
            {
                return Rock.Security.Encryption.DecryptString( value );
            }

            if ( attribute.FieldTypeId == FieldTypeCache.Get( Rock.SystemGuid.FieldType.SSN.AsGuid() ).Id )
            {
                return Rock.Field.Types.SSNFieldType.UnencryptAndClean( value );
            }

            return value;
        }
    }
}
