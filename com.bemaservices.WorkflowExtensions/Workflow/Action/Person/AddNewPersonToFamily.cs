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

using Rock.Attribute;
using Rock.Data;
using Rock.Model;
using Rock.Workflow;

namespace com.bemaservices.WorkflowExtensions.Workflow.Action
{
    /// <summary>
    /// Finds or creates a person by running Rock's stock Person Attribute From Fields action.
    /// </summary>
    /// <remarks>
    /// This action no longer adds anyone to a family (RSA-0109-003). It runs the stock action with the same settings
    /// until it is removed, so workflows should switch to the stock Person Attribute From Fields action.
    /// </remarks>
    [ActionCategory( "BEMA Services > Workflow Extensions" )]
    [Description( "Deprecated: runs the stock Person Attribute From Fields action and no longer adds the person to a family. Use the stock action instead." )]
    [Export( typeof( ActionComponent ) )]
    [ExportMetadata( "ComponentName", "Add New Person to Family" )]

    // Person Search Fields
    [WorkflowTextOrAttribute( "First Name", "Attribute Value", "The first name or an attribute that contains the first name of the person. <span class='tip tip-lava'></span>",
        false, "", "", 0, FIRST_NAME_KEY, new string[] { "Rock.Field.Types.TextFieldType" } )]
    [WorkflowTextOrAttribute( "Last Name", "Attribute Value", "The last name or an attribute that contains the last name of the person. <span class='tip tip-lava'></span>",
        false, "", "", 1, LAST_NAME_KEY, new string[] { "Rock.Field.Types.TextFieldType" } )]
    [WorkflowTextOrAttribute( "Email Address", "Attribute Value", "The email address or an attribute that contains the email address of the person. <span class='tip tip-lava'></span>",
        false, "", "", 2, EMAIL_KEY, new string[] { "Rock.Field.Types.TextFieldType", "Rock.Field.Types.EmailFieldType" } )]
    [WorkflowTextOrAttribute( "Mobile Number", "Attribute Value", "The mobile phone number or an attribute that contains the mobile phone number of the person ) <span class='tip tip-lava'></span>",
        false, "", "", 3, MOBILE_NUMBER_KEY, new string[] { "Rock.Field.Types.TextFieldType", "Rock.Field.Types.PhoneNumberFieldType" } )]

    // Person Search Birth Date Fields
    [WorkflowTextOrAttribute( "Birth Day", "Attribute Value", "The number corresponding to the birth day of a person or the attribute that contains the number corresponding to a birth day for a person  <span class='tip tip-lava'></span>",
        false, "", "", 4, BIRTH_DAY_KEY, new string[] { "Rock.Field.Types.TextFieldType" } )]
    [WorkflowTextOrAttribute( "Birth Month", "Attribute Value", "The number corresponding to the birth month of a person or the attribute that contains the number corresponding to a birth month for a person  <span class='tip tip-lava'></span>",
        false, "", "", 5, BIRTH_MONTH_KEY, new string[] { "Rock.Field.Types.TextFieldType" } )]
    [WorkflowTextOrAttribute( "Birth Year", "Attribute Value", "The number corresponding to the birth year of a person or the attribute that contains the number corresponding to a birth year for a person  <span class='tip tip-lava'></span>",
        false, "", "", 6, BIRTH_YEAR_KEY, new string[] { "Rock.Field.Types.TextFieldType" } )]

    // New Person Config (same keys as the stock action, which reads them)
    [WorkflowAttribute( "Person Attribute", "The person attribute to set the value to the person found or created.",
        true, "", "", 7, PERSON_ATTRIBUTE_KEY, new string[] { "Rock.Field.Types.PersonFieldType" } )]
    [DefinedValueField( Rock.SystemGuid.DefinedType.PERSON_RECORD_STATUS, "Default Record Status", "The record status to use when creating a new person", false, false,
        Rock.SystemGuid.DefinedValue.PERSON_RECORD_STATUS_PENDING, "", 8 )]
    [DefinedValueField( Rock.SystemGuid.DefinedType.RECORD_SOURCE_TYPE, "Default Record Source", "The record source to use when creating a new person (default = 'Workflow'). If a 'RecordSource' page parameter is found, it will be used instead.", false, false,
        Rock.SystemGuid.DefinedValue.RECORD_SOURCE_TYPE_WORKFLOW, "", 9 )]
    [DefinedValueField( Rock.SystemGuid.DefinedType.PERSON_CONNECTION_STATUS, "Default Connection Status", "The connection status to use when creating a new person", false, false,
        Rock.SystemGuid.DefinedValue.PERSON_CONNECTION_STATUS_PROSPECT, "", 10 )]
    [WorkflowAttribute( "Default Campus", "The attribute value to use as the default campus when creating a new person.",
        false, "", "", 11, DEFAULT_CAMPUS_KEY, new string[] { "Rock.Field.Types.CampusFieldType" } )]

    // Update settings. Defaults to false, unlike the stock action, so a matched person's email isn't changed from form input (RSA-0109-003).
    [BooleanField(
        name: "Update Email?",
        description: "If a person is found matching the various attributes, but the primary email is different, should the person's primary email be updated?",
        key: UPDATE_PRIMARY_EMAIL_KEY,
        defaultValue: false,
        order: 12 )]

    public class GetPersonFromFields : ActionComponent
    {
        private const string FIRST_NAME_KEY = "FirstName";
        private const string LAST_NAME_KEY = "LastName";
        private const string EMAIL_KEY = "Email";
        private const string PERSON_ATTRIBUTE_KEY = "PersonAttribute";
        private const string DEFAULT_CAMPUS_KEY = "DefaultCampus";
        private const string MOBILE_NUMBER_KEY = "MobileNumber";
        private const string BIRTH_MONTH_KEY = "BirthMonth";
        private const string BIRTH_DAY_KEY = "BirthDay";
        private const string BIRTH_YEAR_KEY = "BirthYear";
        private const string UPDATE_PRIMARY_EMAIL_KEY = "UpdatePrimaryEmail";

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
            ExtensionMethods.LogRetiringAction( action, "Add New Person to Family", "the stock Person Attribute From Fields action" );

            // Run the stock action. It reads this action's settings by the same keys.
            return new Rock.Workflow.Action.GetPersonFromFields().Execute( rockContext, action, entity, out errorMessages );
        }
    }
}
