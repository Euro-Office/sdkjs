/*
 * Copyright (C) Ascensio System SIA, 2009-2026
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation, together with the
 * additional terms provided in the LICENSE file.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. For
 * details, see the GNU AGPL at: https://www.gnu.org/licenses/agpl-3.0.html
 *
 * You can contact Ascensio System SIA by email at info@onlyoffice.com
 * or by postal mail at 20A-6 Ernesta Birznieka-Upisha Street, Riga,
 * LV-1050, Latvia, European Union.
 *
 * The interactive user interfaces in modified versions of the Program
 * are required to display Appropriate Legal Notices in accordance with
 * Section 5 of the GNU AGPL version 3.
 *
 * No trademark rights are granted under this License.
 *
 * All non-code elements of the Product, including illustrations,
 * icon sets, and technical writing content, are licensed under the
 * Creative Commons Attribution-ShareAlike 4.0 International License:
 * https://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 * This license applies only to such non-code elements and does not
 * modify or replace the licensing terms applicable to the Program's
 * source code, which remains licensed under the GNU Affero General
 * Public License v3.
 *
 * SPDX-License-Identifier: AGPL-3.0-only
 */

/*
 * SPDX-FileCopyrightText: Euro-Office contributors
 * Modified by Euro-Office contributors, see MODIFICATIONS.txt
 */

"use strict";

/**
 * Base class for content controls
 * @constructor
 */
function CSdtBase()
{}

/**
 * Get the placeholder text
 * @returns {string}
 */
CSdtBase.prototype.GetPlaceholderText = function()
{
	var oDocPart = this.GetLogicDocument().GetGlossaryDocument().GetDocPartByName(this.GetPlaceholder());
	if (oDocPart)
	{
		var oFirstParagraph = oDocPart.GetFirstParagraph();
		return oFirstParagraph.GetText({ParaSeparator : ""});
	}

	return String.fromCharCode(nbsp_charcode, nbsp_charcode, nbsp_charcode, nbsp_charcode);
};
/**
 * Set a simple placeholder in the form of text
 * @param {string} sText
 */
CSdtBase.prototype.SetPlaceholderText = function(sText)
{
	if (!sText)
		return this.SetPlaceholder(undefined);

	if (sText === this.GetPlaceholderText())
		return;

	var oLogicDocument = this.GetLogicDocument();
	var oGlossary      = oLogicDocument.GetGlossaryDocument();

	var oDocPart = oGlossary.GetDocPartByName(this.GetPlaceholder());
	if (!oDocPart || oGlossary.IsDefaultDocPart(oDocPart))
	{
		var oNewDocPart;
		if (!oDocPart)
			oNewDocPart = oGlossary.CreateDocPart(oGlossary.GetNewName());
		else
			oNewDocPart = oDocPart.Copy(oGlossary.GetNewName());

		this.SetPlaceholder(oNewDocPart.GetDocPartName());
		oDocPart = oNewDocPart;
	}

	oDocPart.RemoveSelection();
	oDocPart.MoveCursorToStartPos();

	var oTextPr = oDocPart.GetDirectTextPr();
	var oParaPr = oDocPart.GetDirectParaPr();

	oDocPart.ClearContent(true);
	if (this.IsForm())
		oDocPart.MakeSingleParagraphContent();

	oDocPart.SelectAll();

	var oParagraph = oDocPart.GetFirstParagraph();
	oParagraph.CorrectContent();

	var oRun = null;
	if (this.IsForm())
		oRun = oParagraph.MakeSingleRunParagraph();

	oParagraph.SetDirectParaPr(oParaPr);
	oParagraph.SetDirectTextPr(oTextPr);

	if (oRun)
		oRun.AddText(sText);
	else
		oDocPart.AddText(sText);

	if (this.Pr && this.Pr.TextPr)
	{
		oDocPart.SelectAll();
		oParagraph = oDocPart.GetFirstParagraph();
		oParagraph.ApplyTextPr(this.Pr.TextPr.Copy());
	}
	
	oDocPart.RemoveSelection();

	var isPlaceHolder = this.IsPlaceHolder();
	if (isPlaceHolder && this.IsPicture())
		this.private_UpdatePictureContent();
	else if (isPlaceHolder)
		this.private_FillPlaceholderContent();

	return oDocPart;
};
/**
 * Set the parameter that this control must be plain text
 * @param {boolean} isText
 */
CSdtBase.prototype.SetContentControlText = function(isText)
{
	if (this.Pr.Text !== isText)
	{
		History.Add(new CChangesSdtPrText(this, this.Pr.Text, isText));
		this.Pr.Text = isText;
	}
};
/**
 * @returns {boolean}
 */
CSdtBase.prototype.IsContentControlText = function()
{
	// Temporarily turn off writing of this flag, since we do not handle it in the editor at all yet
	// and could create an incorrect file for other editors. See bug #51589
	return false;
	return this.Pr.Text;
};
/**
 * Set the parameter that this control is special for inserting formulas
 * @param {boolean} isEquation
 */
CSdtBase.prototype.SetContentControlEquation = function(isEquation)
{
	if (this.Pr.Equation !== isEquation)
	{
		History.Add(new CChangesSdtPrEquation(this, this.Pr.Equation, isEquation));
		this.Pr.Equation = isEquation;
	}
};
/**
 * Apply the setting that this control will be special for formulas
 * @constructor
 */
CSdtBase.prototype.ApplyContentControlEquationPr = function()
{
	let textPr = this.GetDefaultTextPr().Copy();
	textPr.SetItalic(true);
	textPr.SetFontFamily("Cambria Math");

	this.SetDefaultTextPr(textPr);
	this.SetContentControlEquation(true);
	this.SetContentControlTemporary(true);

	if (!this.IsContentControlEquation())
		return;

	this.SetPlaceholder(c_oAscDefaultPlaceholderName.Equation);
	if (this.IsPlaceHolder())
		this.private_FillPlaceholderContent();
};
/**
 * @returns {boolean}
 */
CSdtBase.prototype.IsContentControlEquation = function()
{
	return this.Pr.Equation;
};
/**
 * Set the parameter that this control must be deleted on editing
 * @param {boolean} isTemporary
 */
CSdtBase.prototype.SetContentControlTemporary = function(isTemporary)
{
	if (this.Pr.Temporary !== isTemporary)
	{
		History.Add(new CChangesSdtPrTemporary(this, this.Pr.Temporary, isTemporary));
		this.Pr.Temporary = isTemporary;
	}
};
/**
 * @returns {boolean}
 */
CSdtBase.prototype.IsContentControlTemporary = function()
{
	return this.Pr.Temporary;
};
/**
 * @param {AscWord.CSdtFormPr} oFormPr
 */
CSdtBase.prototype.SetFormPr = function(oFormPr)
{
	this.private_CheckFieldMasterBeforeSet(oFormPr);
	this.private_CheckKeyValueBeforeSet(oFormPr);

	if ((!this.Pr.FormPr && oFormPr) || !this.Pr.FormPr.IsEqual(oFormPr))
	{
		let change = new CChangesSdtPrFormPr(this, this.Pr.FormPr, oFormPr);
		AscCommon.History.Add(change);
		change.Redo();

		this.private_OnAddFormPr();
		this.OnChangePr();
	}
};
CSdtBase.prototype.private_CheckKeyValueBeforeSet = function(formPr)
{
	if (!this.Pr.FormPr || !formPr)
		return;

	let newKey = formPr.GetKey();
	if (!newKey)
		newKey = "";

	newKey = newKey.trim();

	if ("" === newKey)
		formPr.SetKey(this.Pr.FormPr.GetKey());
	else
		formPr.SetKey(newKey);
};
CSdtBase.prototype.private_CheckFieldMasterBeforeSet = function(formPr)
{
	if (!formPr || !formPr.GetRole())
		return;
	
	let roleName = formPr.GetRole();
	if (!roleName)
		return;
	
	// The formPr settings may arrive in the interface with a filled fieldMaster; if the role is changed in the interface, it means
	// it will be set here and has higher priority than the set fieldMaster
	// If this field is not copied together with FieldMaster, then we do not reset its role name, so that
	// it can be saved and set on insertion
	
	formPr.SetFieldMaster(null);
	
	let logicDocument = this.GetLogicDocument();
	let oform;
	
	if (!logicDocument
		|| !AscCommon.IsSupportOFormFeature()
		|| !(oform = logicDocument.GetOFormDocument())
		|| !logicDocument.IsActionStarted())
		return;
	
	formPr.SetRole(null);
	
	let role = oform.getRole(roleName);
	let userMaster;
	if (!role || !(userMaster = role.getUserMaster()))
		return;
	
	let fieldMaster;
	if (this.Pr.FormPr && this.Pr.FormPr.GetFieldMaster())
		fieldMaster = this.Pr.FormPr.GetFieldMaster();
	
	if (!fieldMaster)
		fieldMaster = oform.getFormat().createFieldMaster();
	else
		oform.getFormat().addFieldMaster(fieldMaster);
	
	if (1 !== fieldMaster.getUserCount() || userMaster !== fieldMaster.getUser(0))
	{
		fieldMaster.clearUsers();
		fieldMaster.addUser(userMaster);
	}
	
	fieldMaster.setLogicField(this);
	formPr.SetFieldMaster(fieldMaster);
};
/**
 * Remove the special forms settings
 */
CSdtBase.prototype.RemoveFormPr = function()
{
	if (this.Pr.FormPr)
	{
		History.Add(new CChangesSdtPrFormPr(this, this.Pr.FormPr, undefined));
		this.Pr.FormPr = undefined;

		var oLogicDocument = this.GetLogicDocument();
		if (oLogicDocument)
			oLogicDocument.GetFormsManager().Unregister(this);

		this.private_OnAddFormPr();
	}
};
/**
 * @returns {?AscWord.CSdtFormPr}
 */
CSdtBase.prototype.GetFormPr = function()
{
	return this.Pr.FormPr;
};
/**
 * @returns {boolean}
 */
CSdtBase.prototype.IsForm = function()
{
	return (undefined !== this.Pr.FormPr);
};
CSdtBase.prototype.IsComplexForm = function()
{
	return (undefined !== this.Pr.ComplexFormPr);
};
CSdtBase.prototype.IsSpecialComplexForm = function()
{
	return this.IsComplexForm() && this.Pr.ComplexFormPr.IsLabeledCheckBox();
};
/**
 * @returns {boolean}
 */
CSdtBase.prototype.IsFixedForm = function()
{
	return false;
};
/**
 * returns {boolean}
 */
CSdtBase.prototype.IsFormRequired = function()
{
	if (this.IsSignatureForm())
		return true;
	
	return (this.Pr.FormPr ? this.Pr.FormPr.GetRequired() : false);
};
/**
 * Set the Required flag
 * @param {boolean} isRequired
 */
CSdtBase.prototype.SetFormRequired = function(isRequired)
{
	var oFormPr = this.GetFormPr();
	if (oFormPr && isRequired !== oFormPr.GetRequired())
	{
		var oNewPr = oFormPr.Copy();
		oNewPr.SetRequired(isRequired);
		this.SetFormPr(oNewPr);
	}
};
/**
 * Get the key for a special form, if it is set
 * @returns {?string}
 */
CSdtBase.prototype.GetFormKey = function()
{
	if (!this.IsForm())
		return undefined;

	return (this.Pr.FormPr.Key);
};
/**
 * Set a new key for a special form
 * @param key {string}
 */
CSdtBase.prototype.SetFormKey = function(key)
{
	if (this.GetFormKey() === key)
		return;
	
	let formPr = this.GetFormPr();
	if (!formPr)
		return;
	
	formPr = formPr.Copy();
	formPr.Key = key;
	this.SetFormPr(formPr);
};
/**
 * Check whether this container is a checkbox
 * @returns {boolean}
 */
CSdtBase.prototype.IsCheckBox = function()
{
	return false;
};
/**
 * Checkbox with text
 * @returns {boolean}
 */
CSdtBase.prototype.IsLabeledCheckBox = function()
{
	return this.IsComplexForm() && this.Pr.ComplexFormPr.IsLabeledCheckBox();
};
/**
 * @returns {?CSdtBase}
 */
CSdtBase.prototype.GetInnerCheckBox = function()
{
	if (!this.IsLabeledCheckBox())
		return null;
	
	let subForms = this.GetAllSubForms();
	if (!subForms || !subForms.length || !subForms[0].IsCheckBox())
		return null;
	
	return subForms[0];
};
CSdtBase.prototype.GetCheckBoxLabel = function()
{
	let mainForm = this.GetMainForm();
	if (mainForm !== this)
		return mainForm.GetCheckBoxLabel();
	
	if (!this.IsLabeledCheckBox())
		return "";
	
	let _t = this;
	function Visitor()
	{
		AscWord.DocumentVisitor.call(this);
		this._text = "";
	}
	Visitor.prototype = Object.create(AscWord.DocumentVisitor.prototype);
	Visitor.prototype.superclass = Visitor;
	Visitor.prototype.oform = function(contentControl, isStart)
	{
		return _t !== contentControl;
	};
	Visitor.prototype.run = function(run, isStart)
	{
		if (!isStart)
			return;
		
		this._text += run.GetText();
	};
	
	let visitor = new Visitor();
	this.visit(visitor);
	return visitor._text;
};
/**
 * Check whether the given control is a radio button
 * @returns {boolean}
 */
CSdtBase.prototype.IsRadioButton = function()
{
	return !!(this.IsCheckBox() && this.Pr.CheckBox && this.Pr.CheckBox.GroupKey);
};
/**
 * Check whether this container is special for a combo box
 * @returns {boolean}
 */
CSdtBase.prototype.IsComboBox = function()
{
	return (undefined !== this.Pr.ComboBox);
};
/**
 * Check whether this container is special for a drop-down list
 * @returns {boolean}
 */
CSdtBase.prototype.IsDropDownList = function()
{
	return (undefined !== this.Pr.DropDown);
};
/**
 * Check whether this container is special for a date
 * @returns {boolean}
 */
CSdtBase.prototype.IsDatePicker = function()
{
	return (undefined !== this.Pr.Date);
};
/**
 * Whether this container is a special text form
 * @returns {boolean}
 */
CSdtBase.prototype.IsTextForm = function()
{
	return false;
};
/**
 * Get the key for a group of radio buttons
 * @returns {?string}
 */
CSdtBase.prototype.GetRadioButtonGroupKey = function()
{
	if (!this.IsRadioButton())
		return undefined;

	return (this.Pr.CheckBox.GroupKey);
};
/**
 * Set the group key for a radio button
 * @param {string }groupKey
 */
CSdtBase.prototype.SetRadioButtonGroupKey = function(groupKey)
{
	let checkBoxPr = this.Pr.CheckBox;
	if (!this.IsRadioButton() || !checkBoxPr)
		return;
	
	checkBoxPr = checkBoxPr.Copy();
	checkBoxPr.SetGroupKey(groupKey);
	this.SetCheckBoxPr(checkBoxPr);
};
/**
 * For checkboxes and radio buttons get the state
 * @returns {bool}
 */
CSdtBase.prototype.IsCheckBoxChecked = function()
{
	if (this.IsCheckBox())
		return this.Pr.CheckBox.Checked;

	return false;
};
/**
 * Check whether this class is a special container for a picture
 * @returns {boolean}
 */
CSdtBase.prototype.IsPicture = function()
{
	return (!!this.Pr.Picture);
};
/**
 * Copy the placeholder
 * @return {string}
 */
CSdtBase.prototype.private_CopyPlaceholder = function(oPr)
{
	var oLogicDocument = this.GetLogicDocument();
	if (!oLogicDocument || !this.Pr.Placeholder)
		return;

	var oGlossary = oLogicDocument.GetGlossaryDocument();
	var oDocPart  = oGlossary.GetDocPartByName(this.Pr.Placeholder);
	if (!oDocPart)
		return;

	if (oGlossary.IsDefaultDocPart(oDocPart))
	{
		return this.Pr.Placeholder;
	}
	else
	{
		var sCopyName;
		if(oPr && oPr.Comparison && oPr.Comparison.originalDocument) 
		{
			var oPrGlossary = oPr.Comparison.originalDocument.GetGlossaryDocument();
			sCopyName = oPrGlossary.GetNewName();
			oDocPart.Glossary = oPrGlossary;
			oGlossary.AddDocPart(oDocPart.Copy(sCopyName));
			oDocPart.Glossary = oGlossary;
			return sCopyName;
		}
		else 
		{
			sCopyName = oGlossary.GetNewName();
			oGlossary.AddDocPart(oDocPart.Copy(sCopyName));
			return sCopyName;
		}
	}
};
/**
 * Check whether this control is the current one
 * @return {boolean}
 */
CSdtBase.prototype.IsCurrent = function()
{
	return this.Current;
};
/**
 * Set whether this control is the current one
 * @param {boolean} isCurrent
 */
CSdtBase.prototype.SetCurrent = function(isCurrent)
{
	this.Current = isCurrent;
};
/**
 * A special function that updates the text settings of the placeholder for forms
 */
CSdtBase.prototype.UpdatePlaceHolderTextPrForForm = function()
{
};
/**
 * Check whether it falls into the container
 * @param X
 * @param Y
 * @param nPageAbs
 * @returns {boolean}
 */
CSdtBase.prototype.CheckHitInContentControlByXY = function(X, Y, nPageAbs)
{
	return false;
};
/**
 * Look for the nearest position that would fall into the container
 * @param X
 * @param Y
 * @param nPageAbs
 * @returns {?{X:number,Y:number}}
 */
CSdtBase.prototype.CorrectXYToHitIn = function(X, Y, nPageAbs)
{
	return null;
};
/**
 * Extended clearing of the control, taking the control type into account
 */
CSdtBase.prototype.ClearContentControlExt = function()
{
	if (this.IsComplexForm())
	{
		let arrSubForms = this.GetAllChildForms();
		for (let nIndex = 0, nCount = arrSubForms.length; nIndex < nCount; ++nIndex)
		{
			arrSubForms[nIndex].ClearContentControlExt();
		}
	}
	else if (this.IsCheckBox())
	{
		this.SetCheckBoxChecked(false);
	}
	else if (this.IsPicture())
	{
		if (this.IsPlaceHolder())
			return;

		var arrDrawings = this.GetAllDrawingObjects();
		if (arrDrawings.length > 0 && arrDrawings[0].IsPicture())
		{
			var nW = arrDrawings[0].Extent.W;
			var nH = arrDrawings[0].Extent.H;

			this.ReplaceContentWithPlaceHolder();
			this.ApplyPicturePr(true, nW, nH);
		}
		else
		{
			this.ReplaceContentWithPlaceHolder();
			this.ApplyPicturePr(true);
		}
	}
	else
	{
		this.ReplaceContentWithPlaceHolder();
	}
};
/**
 * Check whether the form is filled in correctly
 * @returns {boolean}
 */
CSdtBase.prototype.IsFormFilled = function()
{
	return true;
}
/**
 * Check whether the form is filled for composite forms
 * @returns {boolean}
 */
CSdtBase.prototype.IsComplexFormFilled = function()
{
	let oMainForm = this.GetMainForm();
	if (!oMainForm)
		return false;

	let arrForms = oMainForm.GetAllSubForms();
	if (!arrForms.length)
		return true;

	for (let nIndex = 0, nCount = arrForms.length; nIndex < nCount; ++nIndex)
	{
		if (!arrForms[nIndex].IsFormFilled())
			return false;
	}

	return true;
};
/**
 * Wrap the form in a graphic container
 * @returns {?ParaDrawing}
 */
CSdtBase.prototype.ConvertFormToFixed = function()
{
	return null;
};
/**
 * Remove the graphic container from the form
 * @returns {?CSdtBase}
 */
CSdtBase.prototype.ConvertFormToInline = function()
{
	return this;
};
/**
 * @returns {boolean}
 */
CSdtBase.prototype.IsMultiLineForm = function()
{
	return true;
};
/**
 * @returns {boolean}
 */
CSdtBase.prototype.IsPictureForm = function()
{
	return false;
};
CSdtBase.prototype.IsSignatureForm = function()
{
	return false;
};
/**
 * Function for updating a picture form
 */
CSdtBase.prototype.UpdatePictureFormLayout = function()
{
};
/**
 * Set the setting that the given control is a composite field
 * @param oPr {AscWord.CSdtComplexFormPr}
 */
CSdtBase.prototype.SetComplexFormPr = function(oPr)
{
	if (!this.Pr.ComplexFormPr || !this.Pr.ComplexFormPr.IsEqual(oPr))
	{
		let _oPr    = oPr ? oPr.Copy() : undefined;
		let oChange = new CChangesSdtPrComplexFormPr(this, this.Pr.ComplexFormPr, _oPr);
		AscCommon.History.Add(oChange);
		oChange.Redo();
	}
};
/**
 * @returns {?AscWord.CSdtComplexFormPr}
 */
CSdtBase.prototype.GetComplexFormPr = function()
{
	return this.Pr.ComplexFormPr;
}
/**
 * Get the main parent complex form
 * @returns {?AscWord.CInlineLevelSdt}
 */
CSdtBase.prototype.GetMainComplexForm = function()
{
	let oMain = null;
	if (this instanceof AscWord.CInlineLevelSdt || this.IsComplexForm())
		oMain = this;

	let oCur  = this;
	while (true)
	{
		oCur = oCur.GetParent();
		if (!oCur || !(oCur instanceof AscWord.CInlineLevelSdt) || !oCur.IsComplexForm())
			break;

		oMain = oCur;
	}

	return oMain;
};
CSdtBase.prototype.GetMainForm = function()
{
	if (!this.IsForm())
		return null;

	let oMain = this.GetMainComplexForm();
	return oMain ? oMain : this;
};
/**
 * This function returns all the child forms relative to this form
 * @returns {CSdtBase[]}
 */
CSdtBase.prototype.GetAllChildForms = function()
{
	let arrForms    = [];
	let arrControls = this.GetAllContentControls();
	for (let nIndex = 0, nCount = arrControls.length; nIndex < nCount; ++nIndex)
	{
		let oControl = arrControls[nIndex];
		if (oControl.IsForm())
			arrForms.push(oControl);
	}

	return arrForms;
};
/**
 * Get all simple subforms (i.e. if a subform is a composite field, then we go through its simple subforms)
 * @param arrForms
 * @returns {CSdtBase[]}
 */
CSdtBase.prototype.GetAllSubForms = function(arrForms)
{
	if (!arrForms)
		arrForms = [];

	let arrControls = this.GetAllContentControls();
	for (let nIndex = 0, nCount = arrControls.length; nIndex < nCount; ++nIndex)
	{
		let oControl = arrControls[nIndex];
		if (!oControl.IsForm())
			continue;

		if (!oControl.IsComplexForm())
			arrForms.push(oControl);
	}

	return arrForms;
};
/**
 * Get the ordinal number of this subfield in the parent complex field
 * If this object is not a field or a subfield in a complex field, then -1 will be returned
 * @returns {number}
 */
CSdtBase.prototype.GetSubFormIndex = function()
{
	if (!this.IsForm())
		return -1;
	
	let mainForm = this.GetMainForm();
	if (this === mainForm)
		return -1;
	
	let subForms = mainForm.GetAllSubForms();
	for (let index = 0, count = subForms.length; index < count; ++index)
	{
		if (subForms[index] === this)
			return index;
	}
	
	return -1;
};
/**
 * Check whether this form is the current one, taking into account that it is either itself a composite form, or
 * lies inside a composite one
 * @returns {boolean}
 */
CSdtBase.prototype.IsCurrentComplexForm = function()
{
	// The current form exists only in fill mode. In editing mode we do not allow filling the form
	let logicDocument = this.GetLogicDocument();
	if (logicDocument && logicDocument.IsDocumentEditor() && !logicDocument.IsFillingFormMode())
		return false;
	
	if (this.IsCurrent())
		return true;

	let oMainComplexForm = this.GetMainComplexForm();
	if (!oMainComplexForm)
		return false;

	if (oMainComplexForm.IsCurrent())
		return true;

	let arrForms = oMainComplexForm.GetAllChildForms();
	for (let nIndex = 0, nCount = arrForms.length; nIndex < nCount; ++nIndex)
	{
		if (arrForms[nIndex].IsCurrent())
			return true;
	}

	return false;
};
/**
 * Whether this form is the main one (and not a subform inside another form)
 * @returns {boolean}
 */
CSdtBase.prototype.IsMainForm = function()
{
	return (this === this.GetMainForm());
};
/**
 * Return the next simple subform within a complex form
 * @returns {?CSdtBase}
 */
CSdtBase.prototype.GetNextSubForm = function()
{
	let oMainForm;
	if (!this.IsForm()
		|| this.IsComplexForm()
		|| !(oMainForm = this.GetMainComplexForm())
		|| oMainForm === this)
		return null;

	let arrForms = oMainForm.GetAllSubForms();
	if (!arrForms.length)
		return null;

	let nIndex = arrForms.indexOf(this);
	if (-1 === nIndex)
		return arrForms[0];

	return (nIndex < arrForms.length - 1 ? arrForms[nIndex + 1] : this);
};
/**
 * Return the previous simple subform within a complex form
 * @returns {?CSdtBase}
 */
CSdtBase.prototype.GetPrevSubForm = function()
{
	let oMainForm;
	if (!this.IsForm()
		|| this.IsComplexForm()
		|| !(oMainForm = this.GetMainComplexForm())
		|| oMainForm === this)
		return null;

	let arrForms = oMainForm.GetAllSubForms();
	if (!arrForms.length)
		return null;

	let nIndex = arrForms.indexOf(this);
	if (-1 === nIndex)
		return arrForms[arrForms.length - 1];

	return (nIndex > 0 ? arrForms[nIndex - 1] : this);
};
CSdtBase.prototype.GetSubFormFromCurrentPosition = function(isForward)
{
	let oMainForm;
	if (!this.IsForm() || !(oMainForm = this.GetMainComplexForm()))
		return null;

	let arrForms = oMainForm.GetAllSubForms();
	if (!arrForms.length)
		return null;

	if (!this.IsComplexForm())
		return this;

	let nCurPos = this.State.ContentPos;
	if (isForward)
	{
		for (let nPos = nCurPos + 1, nCount = this.Content.length; nPos < nCount; ++nPos)
		{
			let oElement = this.GetElement(nPos);
			if (oElement instanceof AscWord.CInlineLevelSdt && oElement.IsForm())
			{
				if (!oElement.IsComplexForm())
					return oElement;

				let arrSubForms = oElement.GetAllSubForms();
				if (arrSubForms.length)
					return arrSubForms[0];
			}
		}
	}
	else
	{
		for (let nPos = nCurPos - 1; nPos >= 0; --nPos)
		{
			let oElement = this.GetElement(nPos);
			if (oElement instanceof AscWord.CInlineLevelSdt && oElement.IsForm())
			{
				if (!oElement.IsComplexForm())
					return oElement;

				let arrSubForms = oElement.GetAllSubForms();
				if (arrSubForms.length)
					return arrSubForms[arrSubForms.length - 1];
			}
		}
	}

	let oParent = this.GetParent();
	if (this === oMainForm
		|| !oParent
		|| !(oParent instanceof AscWord.CInlineLevelSdt)
		|| !oParent.IsForm())
		return null;

	return oParent.GetSubFormFromCurrentPosition(isForward);
};
CSdtBase.prototype.IsBuiltInTableOfContents = function()
{
	return (this.Pr && this.Pr.DocPartObj && this.Pr.DocPartObj.Gallery === "Table of Contents");
};
CSdtBase.prototype.IsBuiltInWatermark = function()
{
	return (this.Pr && this.Pr.DocPartObj && (this.Pr.DocPartObj.Gallery === "Watermarks" || this.Pr.DocPartObj.Gallery === "Watermark"));
};
CSdtBase.prototype.IsBuiltInUnique = function()
{
	return (this.Pr && this.Pr.DocPartObj && true === this.Pr.DocPartObj.Unique);
};
CSdtBase.prototype.GetBuiltInGallery = function()
{
	return (this.Pr && this.Pr.DocPartObj && this.Pr.DocPartObj.Gallery ? this.Pr.DocPartObj.Gallery : undefined)
};
CSdtBase.prototype.GetInnerText = function()
{
	return "";
};
CSdtBase.prototype.GetFormValue = function()
{
	if (!this.IsForm())
		return null;

	if (this.IsPlaceHolder())
		return this.IsCheckBox() ? false : "";

	if (this.IsComplexForm())
	{
		return this.GetInnerText();
	}
	else if (this.IsCheckBox())
	{
		return this.IsCheckBoxChecked();
	}
	else if (this.IsPictureForm())
	{
		let oImg;
		let allDrawings = this.GetAllDrawingObjects();
		for (let nDrawing = 0; nDrawing < allDrawings.length; ++nDrawing)
		{
			if (allDrawings[nDrawing].IsPicture())
			{
				oImg = allDrawings[nDrawing].GraphicObj;
				break;
			}
		}

		return oImg ? oImg.getBase64Img() : "";
	}

	return this.GetInnerText();
};
CSdtBase.prototype.SetInnerText = function(value)
{
	// Must be overridden
};
CSdtBase.prototype.SetFormValue = function(value)
{
	if (!this.IsForm())
		return;
	
	if (this.IsTextForm() || this.IsComboBox())
	{
		this.SetInnerText(AscBuilder.GetStringParameter(value, ""));
	}
	else if (this.IsDropDownList())
	{
		let dropDownPr = this.GetDropDownListPr();
		let listIndex = dropDownPr.FindByText(AscBuilder.GetStringParameter(value, ""));
		if (-1 !== listIndex)
			this.SelectListItem(dropDownPr.GetItemValue(listIndex));
	}
	else if (this.IsCheckBox())
	{
		let isChecked = value === "true" ? true : value === "false" ? false : AscBuilder.GetBoolParameter(value, false);
		this.SetCheckBoxChecked(isChecked);
	}
	else if (this.IsPictureForm())
	{
		let imageId = AscBuilder.GetStringParameter(value, "");
		if (!imageId)
			return;
		
		let image = null;
		let allDrawings = this.GetAllDrawingObjects();
		for (let nDrawing = 0; nDrawing < allDrawings.length; ++nDrawing)
		{
			if (allDrawings[nDrawing].IsPicture())
			{
				image = allDrawings[nDrawing].GraphicObj;
				break;
			}
		}
		
		if (image)
		{
			this.SetShowingPlcHdr(false);
			image.setBlipFill(AscFormat.CreateBlipFillRasterImageId(imageId));
		}
	}
	else if (this.IsDatePicker())
	{
		this.SetInnerText(AscBuilder.GetStringParameter(value, ""));
		
		// TODO: We should try to set FullDate from the given value. Currently we always reset it to the current date
		let datePickerPr = this.GetDatePickerPr().Copy();
		datePickerPr.SetFullDate(null);
		this.SetDatePickerPr(datePickerPr);
	}
};
CSdtBase.prototype.MoveCursorOutsideForm = function(isBefore)
{
};
CSdtBase.prototype.GetFieldMaster = function()
{
	let mainForm = this.GetMainForm();
	if (mainForm && mainForm !== this)
		return mainForm.GetFieldMaster();
	
	let formPr = this.GetFormPr();
	if (!formPr)
		return null;
	
	return formPr.GetFieldMaster();
};
/**
 * Get the role name of this field
 * @returns {string}
 */
CSdtBase.prototype.GetFormRole = function()
{
	let mainForm = this.GetMainForm();
	if (!mainForm)
		mainForm = this;
	
	let fieldMaster = mainForm.GetFieldMaster();
	let userMaster  = fieldMaster ? fieldMaster.getFirstUser() : null;
	return userMaster ? userMaster.getRole() : "";
};
CSdtBase.prototype.SetFormRole = function(roleName)
{
	if (!this.IsForm() || roleName === this.GetFormRole())
		return;
	
	let formPr = this.GetFormPr().Copy();
	formPr.SetRole(roleName);
	this.SetFormPr(formPr);
};
CSdtBase.prototype.GetRoleColor = function()
{
	let logicDocument = this.GetLogicDocument();
	
	if (!logicDocument || !this.IsForm())
		return null;
	
	let formPr = this.GetFormPr();
	if (!this.IsMainForm())
	{
		let mainForm = this.GetMainForm();
		if (!mainForm)
			return null;
		
		formPr = mainForm.GetFormPr();
	}
	
	if (!formPr)
		return null;
	
	let fieldMaster = formPr.GetFieldMaster();
	let userMaster  = fieldMaster ? fieldMaster.getFirstUser() : null;
	let userColor   = userMaster ? userMaster.getColor() : null;
	
	return userColor ? userColor : null;
};
CSdtBase.prototype.SetFieldMaster = function(fieldMaster)
{
	if (!fieldMaster)
		return;
	
	let formPr = this.GetFormPr();
	if (!formPr)
		return;
	
	let newFormPr = formPr.Copy();
	newFormPr.Field = fieldMaster;
	this.SetFormPr(newFormPr);
};
CSdtBase.prototype.GetFormShd = function()
{
	let formPr = this.GetFormPr();
	if (!formPr)
		return null;
	
	return formPr.GetShd();
};
CSdtBase.prototype.GetFormHighlightColor = function(defaultColor)
{
	if (undefined === defaultColor)
	{
		let logicDocument = this.GetLogicDocument();
		defaultColor = logicDocument && logicDocument.GetSpecialFormsHighlight ? logicDocument.GetSpecialFormsHighlight() : null;
	}
	
	let logicDocument = this.GetLogicDocument();
	
	if (!logicDocument || !this.IsForm())
		return defaultColor;
	
	let formPr = this.GetFormPr();
	if (!this.IsMainForm())
	{
		let mainForm = this.GetMainForm();
		if (!mainForm)
			return defaultColor;
		
		formPr = mainForm.GetFormPr();
	}
	else if (this.IsLabeledCheckBox())
	{
		return null;
	}
	
	if (!formPr)
		return defaultColor;
	
	let fieldMaster = formPr.GetFieldMaster();
	let userMaster  = fieldMaster ? fieldMaster.getFirstUser() : null;
	let userColor   = userMaster ? userMaster.getColor() : null;
	
	let oform         = logicDocument ? logicDocument.GetOFormDocument() : null;
	let currentUser   = oform ? oform.getCurrentUserMaster() : null;
	
	if (!currentUser || currentUser === userMaster)
		return userColor ? userColor : defaultColor;
	
	return new AscWord.CDocumentColor(0xF2, 0xF2, 0xF2);
};
CSdtBase.prototype.CheckOFormUserMaster = function()
{
	let logicDocument = this.GetLogicDocument();
	if (!logicDocument)
		return true;
	
	return logicDocument.CheckOFormUserMaster(this);
};
/**
 * Check whether the cursor can be placed inside
 */
CSdtBase.prototype.CanPlaceCursorInside = function()
{
	let logicDocument = this.GetLogicDocument();
	return (!this.IsPicture() && (!this.IsForm() || this.IsComplexForm() || !logicDocument || !logicDocument.IsDocumentEditor() || logicDocument.IsFillingFormMode()))
};
CSdtBase.prototype.SkipFillingFormModeCheck = function(isSkip)
{
};
/**
 * Whether a frame needs to be drawn around the control
 * @returns {boolean}
 */
CSdtBase.prototype.IsHideContentControlTrack = function()
{
	let logicDocument = this.GetLogicDocument();
	if (logicDocument && logicDocument.IsForceHideContentControlTrack())
		return true;
	
	if (this.GetBuiltInGallery()
		&& !this.IsBuiltInTableOfContents())
		return true;
	
	return Asc.c_oAscSdtAppearance.Hidden === this.GetAppearance();
};
CSdtBase.prototype.setDataBinding = function(dataBinding)
{
	AscCommon.History.Add(new CChangesSdtPrDataBinding(this, this.Pr.DataBinding, dataBinding));
	this.Pr.DataBinding = dataBinding;
};
CSdtBase.prototype.getDataBinding = function()
{
	return this.Pr.DataBinding;
};
/**
 * Check whether there is bound data, and if so, fill the control content with it
 */
CSdtBase.prototype.checkDataBinding = function()
{
	let logicDocument = this.GetLogicDocument();
	if (!logicDocument || !this.Pr.DataBinding)
		return false;
	
	let customXmlManager = logicDocument.getCustomXmlManager();
	if (!customXmlManager || !customXmlManager.isSupported())
		return false;
	
	let content = customXmlManager.getContentByDataBinding(this.Pr.DataBinding, this);
	if (!content)
		return false

	if (content.attribute)
		content = content.content.attributes[content.attribute]
	else
		content = content.getText();

	if (content === "")
		return false;

	if (this.IsPicture())
	{
		let allDrawings = this.GetAllDrawingObjects();
		if (!allDrawings.length)
			return false;

		let drawing = allDrawings[0];

		let imageData = !content.startsWith("data:image/png;base64,") ? "data:image/jpeg;base64," + content : content;
		let editor = logicDocument.GetApi();
		editor.ImageLoader.LoadImagesWithCallback([imageData], function(){}, 0, true);
		
		let w = drawing.getXfrmExtX();
		let h = drawing.getXfrmExtY();
		
		let imageShape = logicDocument.DrawingObjects.createImage(imageData, 0, 0, w, h);
		imageShape.setParent(drawing);
		drawing.Set_GraphicObject(imageShape);
	}
	else if (this.IsCheckBox())
	{
		if (content === "true" || content === "1")
		{
			let checkBoxPr = this.Pr.CheckBox.Copy();
			checkBoxPr.SetChecked(true);
			this.SetCheckBoxPr(checkBoxPr)
			this.private_UpdateCheckBoxContent();
		}
		else if (content === "false" || content === "0")
		{
			let checkBoxPr = this.Pr.CheckBox.Copy();
			checkBoxPr.SetChecked(false);
			this.SetCheckBoxPr(checkBoxPr)
			this.private_UpdateCheckBoxContent()
		}
	}
	else if (this.IsDatePicker())
	{
		let date = new Date(content);
		if (isNaN(date))
		{
			if (typeof content === "string")
				this.SetInnerText(content);
		}
		else
		{
			let datePr = this.Pr.Date.Copy();
			datePr.SetFullDate(content);
			this.SetDatePickerPr(datePr);
			this.private_UpdateDatePickerContent();
		}
	}
	else if (this.IsDropDownList() || this.IsComboBox() || ((this instanceof CBlockLevelSdt && this.Pr.Text === true) || (this instanceof CInlineLevelSdt)))
	{
		if (typeof content === "string")
			this.SetInnerText(content);
	}
	else if (this.canFillWithComplexDataBindingContent())
	{
		let customXmlManager	= logicDocument.getCustomXmlManager();
		let arrContent			= customXmlManager.proceedLinearXMl(content);
		let str					= "";

		arrContent.forEach(function(content){str += content.GetText()})
		let strContent			= str.trim();

		if (strContent === "" && content.length > 0)
			this.SetInnerText(content);
		else
			this.fillContentWithDataBinding(arrContent);
	}

	return true;
};
CSdtBase.prototype.canFillWithComplexDataBindingContent = function()
{
	return false;
};
CSdtBase.prototype.fillContentWithDataBinding = function(content)
{

};
CSdtBase.prototype.updateDataBinding = function()
{
	let logicDocument = this.GetLogicDocument();
	let dataBinding = this.Pr.DataBinding;
	if (!dataBinding || !logicDocument || !logicDocument.IsDocumentEditor())
		return;
	
	let customXmlManager = logicDocument.getCustomXmlManager();
	customXmlManager.updateDataBinding(this);
};
/**
 * @returns {?AscWord.CDocumentColorA}
 */
CSdtBase.prototype.getShdColor = function()
{
	return this.Pr.ShdColor;
};
/**
 * @param color {?AscWord.CDocumentColorA}
 */
CSdtBase.prototype.setShdColor = function(color)
{
	if (!color)
		color = undefined;
	
	if ((!color && !this.Pr.ShdColor) || (color && this.Pr.ShdColor && color.isEqual(this.Pr.ShdColor)))
		return;
	
	AscCommon.AddAndExecuteChange(new CChangesSdtPrShdColor(this, this.Pr.ShdColor, color));
};
/**
 * @return {?AscWord.CDocumentColorA}
 */
CSdtBase.prototype.getBorderColor = function()
{
	return this.Pr.BorderColor;
};
/**
 * @param color {?AscWord.CDocumentColorA}
 */
CSdtBase.prototype.setBorderColor = function(color)
{
	if (!color)
		color = undefined;
	
	if ((!color && !this.Pr.BorderColor) || (color && this.Pr.BorderColor && color.isEqual(this.Pr.BorderColor)))
		return;
		
	AscCommon.AddAndExecuteChange(new CChangesSdtPrBorderColor(this, this.Pr.BorderColor, color));
};
/**
 * @param padding {number}
 */
CSdtBase.prototype.drawContentControlsTrackIn = function(padding)
{
	return this.DrawContentControlsTrack(AscCommon.ContentControlTrack.In, undefined, undefined, undefined, undefined, padding);
};
CSdtBase.prototype.OnChangePr = function()
{
	if (this.IsForm())
	{
		let logicDocument = this.GetLogicDocument();
		if (logicDocument && logicDocument.IsDocumentEditor())
			logicDocument.OnChangeFormPr(this);
	}
};
CSdtBase.prototype.SetRepeatingSection = function(isRepeatingSection)
{
};
CSdtBase.prototype.IsRepeatingSection = function()
{
	return false;
};
CSdtBase.prototype.SetRepeatingSectionItem = function(isRepeatingSectionItem)
{
	if (this.Pr.RepeatingSectionItem !== isRepeatingSectionItem)
	{
		History.Add(new CChangesSdtPrRepeatingSectionItem(this, this.Pr.RepeatingSectionItem, isRepeatingSectionItem));
		this.Pr.RepeatingSectionItem = isRepeatingSectionItem;
	}
};
CSdtBase.prototype.IsRepeatingSectionItem = function()
{
	return !!(this.Pr.RepeatingSectionItem);
};
CSdtBase.prototype.CheckFormType = function()
{
	if (!this.IsForm())
		return;

	if (this.IsCheckBox() || this.IsComboBox() || this.IsDropDownList() || this.IsDatePicker() || this.IsTextForm() || this.IsPicture() || this.IsComplexForm())
		return;

	this.Pr.TextForm = new AscWord.CSdtTextFormPr();
};

