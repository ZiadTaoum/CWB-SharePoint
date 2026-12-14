import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
import { PageContext } from '@microsoft/sp-page-context';
import { ISurveyQuestion, SurveyChoiceDisplay, SurveyQuestionType } from '../webparts/dahcStatictics/components/SurveyQuestion';

// Interface for survey list creation parameters
export interface ISurveyListCreationParams {
    listName: string;
    description?: string;
    Points: number;
    Visibility: boolean;
    SurveyShownOnHomepage: boolean;
    IsExternal: boolean;
    SurveyOrder: number;
    ExternalLink: string;
    customSurveyPageLink: string;
    arabicSurveyName:string;
    surveyExpiryDate: string;
    InternalSurveyResponses?: string;
    InternalSurveyQuestions?: string;
    SurveyDisplayLink?: string;
}


// Interface for the response when creating a survey list
export interface ISurveyListResponse {
    success: boolean;
    listId?: string;
    listUrl?: string;
    error?: string;
}

export interface IStarPointConfigResponse {
    success: boolean;
    error?: string;
    itemId?: number;
}


export interface ILatestSurveyItemResponse {
    success: boolean;
    error?: string;
    itemId?: number;
}

export interface ISurveyQuestionCreationResponse {
    success: boolean;
    completedCount: number;
    error?: string;
}

export interface ISurveyEditData {
    surveyName: string;
    surveyDescription: string;
    surveyPoints: number;
    visibility: boolean;
    isExternal: boolean;
    surveyOrder: number;
    externalLink: string;
    arabicSurveyTitle: string;
    surveyExpiryDate: string;
    surveyListId: string;
    surveyQuestions: ISurveyQuestion[];
    surveyDisplayLink: string;
}

interface ISharePointSurveyField {
    Title: string;
    InternalName: string;
    TypeAsString: string;
    Order?: number;
    Required?: boolean;
    EnforceUniqueValues?: boolean;
    Choices?: string[] | { results?: string[] };
    FillInChoice?: boolean;
    EditFormat?: number | string;
    DefaultValue?: string;
    DefaultFormula?: string;
    MaxLength?: number;
    NumberOfLines?: number;
    RichText?: boolean;
    MinimumValue?: number;
    MaximumValue?: number;
    DisplayFormat?: number;
    CurrencyLocaleId?: number;
    ShowAsPercentage?: boolean;
    FriendlyDisplayFormat?: number;
    CustomFormatter?: string;
    ValidationFormula?: string;
    ValidationMessage?: string;
    Hidden?: boolean;
    ReadOnlyField?: boolean;
}

const escapeXml = (value: string): string => value
    .replace(/&/g, '&amp;')
    .replace(/"/g, '&quot;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/'/g, '&apos;');

//Service class to handle SharePoint survey list operations
export class SurveyService {
    private pageContext: PageContext;
    private spHttpClient: SPHttpClient;

    constructor(pageContext: PageContext, spHttpClient: SPHttpClient) {
        this.pageContext = pageContext;
        this.spHttpClient = spHttpClient;
    }

    public async getSurveyForEdit(itemId: string, itemSource: string): Promise<ISurveyEditData> {
        if (!/^\d+$/.test(itemId)) {
            throw new Error(`Invalid Latest Survey item ID: ${itemId}`);
        }

        const webUrl = this.getWebUrl(itemSource);
        const latestSurveyUrl = `${webUrl}/_api/web/lists/getbytitle('Latest Survey')/items(${itemId})` +
            '?$select=Id,Title,ArabicTitle,Points,Show,IsExternal,Order0,ExpiryDate,Link';
        const latestSurveyResponse = await this.spHttpClient.get(
            latestSurveyUrl,
            SPHttpClient.configurations.v1,
            { headers: { 'Accept': 'application/json;odata=nometadata' } }
        );
        if (!latestSurveyResponse.ok) {
            throw new Error(`Could not load the Latest Survey item (HTTP ${latestSurveyResponse.status}): ${await latestSurveyResponse.text()}`);
        }

        const latestSurveyItem = await latestSurveyResponse.json() as {
            Title?: string;
            ArabicTitle?: string;
            Points?: number;
            Show?: boolean;
            IsExternal?: boolean;
            Order0?: number;
            ExpiryDate?: string;
            Link?: { Url?: string };
        };
        const surveyName = latestSurveyItem.Title || '';
        const isExternal = Boolean(latestSurveyItem.IsExternal);
        let surveyListId = '';
        let surveyDescription = '';
        let surveyQuestions: ISurveyQuestion[] = [];

        if (!isExternal) {
            if (!surveyName) {
                throw new Error(`Latest Survey item ${itemId} does not have a survey title.`);
            }

            const encodedTitle = encodeURIComponent(surveyName.replace(/'/g, "''"));
            const surveyListUrl = `${webUrl}/_api/web/lists/getbytitle('${encodedTitle}')?$select=Id,Description`;
            const surveyListResponse = await this.spHttpClient.get(
                surveyListUrl,
                SPHttpClient.configurations.v1,
                { headers: { 'Accept': 'application/json;odata=nometadata' } }
            );
            if (!surveyListResponse.ok) {
                throw new Error(`Could not load the survey list "${surveyName}" (HTTP ${surveyListResponse.status}): ${await surveyListResponse.text()}`);
            }

            const surveyList = await surveyListResponse.json() as { Id: string; Description?: string };
            surveyListId = surveyList.Id;
            surveyDescription = surveyList.Description || '';
            surveyQuestions = await this.getSurveyQuestions(surveyListId, itemSource);
        }

        return {
            surveyName,
            surveyDescription,
            surveyPoints: Number(latestSurveyItem.Points) || 1,
            visibility: Boolean(latestSurveyItem.Show),
            isExternal,
            surveyOrder: Number(latestSurveyItem.Order0) || 0,
            externalLink: latestSurveyItem.Link?.Url || '',
            arabicSurveyTitle: latestSurveyItem.ArabicTitle || '',
            surveyExpiryDate: latestSurveyItem.ExpiryDate ? latestSurveyItem.ExpiryDate.split('T')[0] : '',
            surveyListId,
            surveyQuestions,
            surveyDisplayLink: latestSurveyItem.Link?.Url || ''
        };
    }

    public async updateLatestSurveyItem(itemId: string, params: ISurveyListCreationParams, itemSource: string): Promise<void> {
        const webUrl = this.getWebUrl(itemSource);
        const linkUrl = params.IsExternal
            ? params.ExternalLink
            : this.getSurveyDisplayLink(params);
        const itemData = {
            Title: params.listName,
            ArabicTitle: params.arabicSurveyName,
            Points: params.Points,
            ...(linkUrl ? { Link: { Url: linkUrl, Description: `${params.listName} survey display link` } } : {}),
            Show: params.Visibility,
            IsExternal: params.IsExternal,
            Order0: params.SurveyOrder,
            ExpiryDate: `${params.surveyExpiryDate}T23:59:00Z`,
            ProcessStatus: "Pending",
            ProcessApprovedBy: "",
            ProcessApprovedOn: null
        };
        const response = await this.spHttpClient.post(
            `${webUrl}/_api/web/lists/getbytitle('Latest Survey')/items(${itemId})`,
            SPHttpClient.configurations.v1,
            {
                headers: {
                    'Accept': 'application/json;odata=nometadata',
                    'Content-Type': 'application/json;odata=nometadata',
                    'IF-MATCH': '*',
                    'X-HTTP-Method': 'MERGE'
                },
                body: JSON.stringify(itemData)
            }
        );
        if (!response.ok) {
            throw new Error(`Could not update the Latest Survey item (HTTP ${response.status}): ${await response.text()}`);
        }
    }

    public async updateSurveyList(listId: string, title: string, description: string, itemSource: string): Promise<void> {
        const response = await this.spHttpClient.post(
            `${this.getWebUrl(itemSource)}/_api/web/lists(guid'${listId}')`,
            SPHttpClient.configurations.v1,
            {
                headers: {
                    'Accept': 'application/json;odata=nometadata',
                    'Content-Type': 'application/json;odata=nometadata',
                    'IF-MATCH': '*',
                    'X-HTTP-Method': 'MERGE'
                },
                body: JSON.stringify({ Title: title, Description: description })
            }
        );
        if (!response.ok) {
            throw new Error(`Could not update the survey list (HTTP ${response.status}): ${await response.text()}`);
        }
    }

    public async hasSurveyResponses(listId: string, itemSource: string): Promise<boolean> {
        const response = await this.spHttpClient.get(
            `${this.getWebUrl(itemSource)}/_api/web/lists(guid'${listId}')/items`,
            SPHttpClient.configurations.v1,
            { headers: { 'Accept': 'application/json;odata=nometadata' } }
        );
        if (!response.ok) {
            throw new Error(`Could not check for survey responses (HTTP ${response.status}): ${await response.text()}`);
        }

        const payload = await response.json();
        // if (payload.value.length === 0) {
        //     throw new Error('SharePoint returned an unexpected response while checking for survey responses.');
        // }
        return payload.value.length > 0;
    }

    public async updateSurveyQuestions(listId: string, questions: ISurveyQuestion[], itemSource: string): Promise<void> {
        const hasResponses = await this.hasSurveyResponses(listId, itemSource);

        const listUrl = `${this.getWebUrl(itemSource)}/_api/web/lists(guid'${listId}')`;
        const fieldsResponse = await this.spHttpClient.get(
            `${listUrl}/fields`,
            SPHttpClient.configurations.v1,
            { headers: { 'Accept': 'application/json;odata=nometadata' } }
        );
        if (!fieldsResponse.ok) {
            throw new Error(`Could not load existing survey question fields (HTTP ${fieldsResponse.status}): ${await fieldsResponse.text()}`);
        }

        const fieldsData = await this.parseFieldsResponse(fieldsResponse);
        const questionFields = (fieldsData.value || [])
            .filter((field) => this.isSurveyQuestionField(field, true))
            .sort((left, right) => this.compareQuestionFields(left, right));
        const fieldsByName = new Map(questionFields.map((field) => [field.InternalName, field]));
        const retainedQuestionNames = new Set(
            questions.map((question) => question.internalName).filter((name): name is string => Boolean(name))
        );
        if (hasResponses && questionFields.some((field) =>
            !field.Hidden && !retainedQuestionNames.has(field.InternalName)
        )) {
            throw new Error('Existing survey questions cannot be removed because this survey already has responses.');
        }

        let nextQuestionNumber = questionFields.reduce((max, field) =>
            /^SurveyQuestion\d+$/.test(field.InternalName)
                ? Math.max(max, Number(field.InternalName.replace('SurveyQuestion', '')))
                : max, 0) + 1;

        for (const question of questions) {
            if (question.internalName) {
                const existingField = fieldsByName.get(question.internalName);
                if (!existingField) {
                    throw new Error(`The survey question field "${question.internalName}" no longer exists. Reload the survey before saving.`);
                }
            }
        }

        const questionFieldNames: string[] = [];
        for (const question of questions) {
            questionFieldNames.push(question.internalName || `SurveyQuestion${nextQuestionNumber++}`);
        }

        let questionIndex = 0;
        for (const question of questions) {
            const existingField = question.internalName ? fieldsByName.get(question.internalName) : undefined;
            if (existingField) {
                questionIndex++;
                if (hasResponses) {
                    continue;
                }

                const typeChanged = this.getQuestionType(existingField.TypeAsString) !== question.type;
                const choiceFormatChanged = question.type === 'choice' &&
                    (existingField.TypeAsString === 'MultiChoice') !== (question.choiceDisplay === 'checkboxes');
                if (typeChanged || choiceFormatChanged) {
                    const deleteResponse = await this.spHttpClient.post(
                        `${listUrl}/fields/getbyinternalnameortitle('${existingField.InternalName}')`,
                        SPHttpClient.configurations.v1,
                        {
                            headers: {
                                'IF-MATCH': '*',
                                'X-HTTP-Method': 'DELETE'
                            }
                        }
                    );
                    if (!deleteResponse.ok) {
                        throw new Error(`Could not replace the type of survey question "${question.title}" (HTTP ${deleteResponse.status}): ${await deleteResponse.text()}`);
                    }

                    const fieldXml = await this.createQuestionFieldXml(
                        question,
                        Number(existingField.InternalName.match(/(\d+)$/)?.[1] || 1) - 1,
                        existingField.InternalName
                    );
                    if (!fieldXml) {
                        throw new Error(`Question type "${question.type}" is not supported for "${question.title}".`);
                    }
                    const createResponse = await this.spHttpClient.post(
                        `${listUrl}/fields/CreateFieldAsXml`,
                        SPHttpClient.configurations.v1,
                        {
                            headers: {
                                'Accept': 'application/json;odata=nometadata',
                                'Content-Type': 'application/json;odata=nometadata'
                            },
                            body: JSON.stringify({ parameters: { SchemaXml: fieldXml, Options: 0 } })
                        }
                    );
                    if (!createResponse.ok) {
                        throw new Error(`The old field for "${question.title}" was removed, but the replacement could not be created (HTTP ${createResponse.status}): ${await createResponse.text()}`);
                    }
                    if (question.columnFormatting.trim()) {
                        const formattingResponse = await this.spHttpClient.post(
                            `${listUrl}/fields/getbyinternalnameortitle('${existingField.InternalName}')`,
                            SPHttpClient.configurations.v1,
                            {
                                headers: {
                                    'Accept': 'application/json;odata=nometadata',
                                    'Content-Type': 'application/json;odata=nometadata',
                                    'IF-MATCH': '*',
                                    'X-HTTP-Method': 'MERGE'
                                },
                                body: JSON.stringify({ CustomFormatter: question.columnFormatting })
                            }
                        );
                        if (!formattingResponse.ok) {
                            throw new Error(`The type of "${question.title}" was changed, but its formatting could not be restored (HTTP ${formattingResponse.status}): ${await formattingResponse.text()}`);
                        }
                    }
                    continue;
                }

                const response = await this.spHttpClient.post(
                    `${listUrl}/fields/getbyinternalnameortitle('${existingField.InternalName}')`,
                    SPHttpClient.configurations.v1,
                    {
                        headers: {
                            'Accept': 'application/json;odata=nometadata',
                            'Content-Type': 'application/json;odata=nometadata',
                            'IF-MATCH': '*',
                            'X-HTTP-Method': 'MERGE'
                        },
                        body: JSON.stringify(this.getQuestionFieldUpdate(question))
                    }
                );
                if (!response.ok) {
                    throw new Error(`Could not update survey question "${question.title}" (HTTP ${response.status}): ${await response.text()}`);
                }
                continue;
            }

            const questionNumber = Number(questionFieldNames[questionIndex].replace('SurveyQuestion', ''));
            const fieldXml = await this.createQuestionFieldXml(question, questionNumber - 1);
            if (!fieldXml) {
                throw new Error(`Question type "${question.type}" is not supported for "${question.title}".`);
            }
            const response = await this.spHttpClient.post(
                `${listUrl}/fields/CreateFieldAsXml`,
                SPHttpClient.configurations.v1,
                {
                    headers: {
                        'Accept': 'application/json;odata=nometadata',
                        'Content-Type': 'application/json;odata=nometadata'
                    },
                    body: JSON.stringify({ parameters: { SchemaXml: fieldXml, Options: 0 } })
                }
            );
            if (!response.ok) {
                throw new Error(`Could not add survey question "${question.title}" (HTTP ${response.status}): ${await response.text()}`);
            }
            if (question.columnFormatting.trim()) {
                const formattingResponse = await this.spHttpClient.post(
                    `${listUrl}/fields/getbyinternalnameortitle('${questionFieldNames[questionIndex]}')`,
                    SPHttpClient.configurations.v1,
                    {
                        headers: {
                            'Accept': 'application/json;odata=nometadata',
                            'Content-Type': 'application/json;odata=nometadata',
                            'IF-MATCH': '*',
                            'X-HTTP-Method': 'MERGE'
                        },
                        body: JSON.stringify({ CustomFormatter: question.columnFormatting })
                    }
                );
                if (!formattingResponse.ok) {
                    throw new Error(`Question "${question.title}" was added, but its formatting could not be saved (HTTP ${formattingResponse.status}): ${await formattingResponse.text()}`);
                }
            }
            questionIndex++;
        }

        for (const field of questionFields) {
            if (hasResponses || field.Hidden || retainedQuestionNames.has(field.InternalName)) {
                continue;
            }
            const response = await this.spHttpClient.post(
                `${listUrl}/fields/getbyinternalnameortitle('${field.InternalName}')`,
                SPHttpClient.configurations.v1,
                {
                    headers: {
                        'Accept': 'application/json;odata=nometadata',
                        'Content-Type': 'application/json;odata=nometadata',
                        'IF-MATCH': '*',
                        'X-HTTP-Method': 'MERGE'
                    },
                    body: JSON.stringify({ Hidden: true })
                }
            );
            if (!response.ok) {
                throw new Error(`Could not remove survey question "${field.Title}" from the form (HTTP ${response.status}): ${await response.text()}`);
            }
        }

        const schema = await this.getSurveyListSchema(listUrl);
        const questionNames = new Set(questionFieldNames);
        if (questionNames.size !== questionFieldNames.length ||
            questionFieldNames.some((name) => schema.internalNames.indexOf(name) < 0)) {
            throw new Error('Could not match all survey questions to the list fields. Reload the survey and try again.');
        }
        const desiredFieldOrder = [
            ...questionFieldNames,
            ...schema.internalNames.filter((name) => !questionNames.has(name))
        ];
        const webUrl = this.getWebUrl(itemSource);
        const digestResponse = await fetch(`${webUrl}/_api/contextinfo`, {
            method: 'POST',
            credentials: 'same-origin',
            headers: { 'Accept': 'application/json;odata=nometadata' }
        });
        if (!digestResponse.ok) {
            throw new Error(`Could not authorize saving survey question order (HTTP ${digestResponse.status}).`);
        }
        const digestPayload = await digestResponse.json() as {
            FormDigestValue?: string;
            d?: { GetContextWebInformation?: { FormDigestValue?: string } };
        };
        const digest = digestPayload.FormDigestValue || digestPayload.d?.GetContextWebInformation?.FormDigestValue;
        if (!digest) {
            throw new Error('SharePoint did not return a request digest to save survey question order.');
        }

        const formData = new URLSearchParams();
        formData.set('Cmd', 'REORDERFIELDS');
        formData.set('List', `{${listId.replace(/[{}]/g, '')}}`);
        formData.set('ReorderedFields', `<Fields>${desiredFieldOrder.map((name) => `<Field Name="${escapeXml(name)}"/>`).join('')}</Fields>`);
        formData.set('owshiddenversion', schema.version);
        formData.set('__REQUESTDIGEST', digest);
        formData.set('NextUsing', `${webUrl}/_layouts/15/SurvEdit.aspx?List=${encodeURIComponent(listId)}`);

        const reorderResponse = await fetch(`${webUrl}/_vti_bin/owssvr.dll?CS=65001`, {
            method: 'POST',
            credentials: 'same-origin',
            headers: { 'Content-Type': 'application/x-www-form-urlencoded;charset=UTF-8' },
            body: formData.toString()
        });
        if (!reorderResponse.ok) {
            throw new Error(`Could not save survey question order (HTTP ${reorderResponse.status}).`);
        }
        const savedSchema = await this.getSurveyListSchema(listUrl);
        const savedQuestionOrder = savedSchema.internalNames.filter((name) => questionNames.has(name));
        if (savedQuestionOrder.length !== questionFieldNames.length ||
            savedQuestionOrder.some((name, index) => name !== questionFieldNames[index])) {
            throw new Error('SharePoint did not persist the requested question order. Reload the survey before retrying.');
        }
    }

    private async getSurveyListSchema(listUrl: string): Promise<{ version: string; internalNames: string[] }> {
        const response = await this.spHttpClient.get(
            `${listUrl}?$select=SchemaXml`,
            SPHttpClient.configurations.v1,
            { headers: { 'Accept': 'application/json;odata=nometadata', 'Cache-Control': 'no-cache' } }
        );
        if (!response.ok) {
            throw new Error(`Could not load survey field ordering (HTTP ${response.status}): ${await response.text()}`);
        }
        const payload = await response.json() as {
            SchemaXml?: string;
            d?: { SchemaXml?: string };
        };
        const schemaXml = payload.SchemaXml || payload.d?.SchemaXml;
        if (!schemaXml) {
            throw new Error('SharePoint did not return the survey list schema.');
        }
        const document = new DOMParser().parseFromString(schemaXml, 'application/xml');
        const list = document.documentElement;
        const fields = Array.from(list.children).filter((element) => element.localName === 'Fields')[0];
        const version = list.getAttribute('Version');
        if (document.getElementsByTagName('parsererror').length || list.localName !== 'List' || !fields || !version) {
            throw new Error('SharePoint returned an invalid survey schema or no list version. Reload the survey and try again.');
        }
        const internalNames = Array.from(fields.children)
            .filter((element) => element.localName === 'Field')
            .map((field) => field.getAttribute('Name') || '')
            .filter(Boolean);
        if (!internalNames.length || new Set(internalNames).size !== internalNames.length) {
            throw new Error('SharePoint returned an invalid survey field order.');
        }
        return { version, internalNames };
    }

    private async getSurveyQuestions(listId: string, itemSource: string): Promise<ISurveyQuestion[]> {
        const fieldsUrl = `${this.getWebUrl(itemSource)}/_api/web/lists(guid'${listId}')/fields`;
        const response = await this.spHttpClient.get(
            fieldsUrl,
            SPHttpClient.configurations.v1,
            { headers: { 'Accept': 'application/json;odata=nometadata' } }
        );
        if (!response.ok) {
            throw new Error(`Could not load survey questions (HTTP ${response.status}): ${await response.text()}`);
        }

        const data = await this.parseFieldsResponse(response);
        const questionFields = (data.value || []).filter((field) => this.isSurveyQuestionField(field, false));
        const schema = await this.getSurveyListSchema(
            `${this.getWebUrl(itemSource)}/_api/web/lists(guid'${listId}')`
        );
        const fieldLinkOrder = new Map(
            schema.internalNames.map((name, index) => [name, index])
        );

        return questionFields
            .sort((left, right) => {
                const leftOrder = fieldLinkOrder.get(left.InternalName);
                const rightOrder = fieldLinkOrder.get(right.InternalName);
                if (leftOrder !== undefined && rightOrder !== undefined && leftOrder !== rightOrder) {
                    return leftOrder - rightOrder;
                }
                if (left.Order !== undefined && right.Order !== undefined && left.Order !== right.Order) {
                    return left.Order - right.Order;
                }
                return this.compareQuestionFields(left, right);
            })
            .map((field) => {
                const type = this.getQuestionType(field.TypeAsString);
                if (!type) {
                    throw new Error(`Survey question "${field.Title}" uses unsupported field type "${field.TypeAsString}".`);
                }

                const choices = Array.isArray(field.Choices)
                    ? field.Choices
                    : field.Choices?.results || [];
                const displayFormat = String(field.EditFormat).toLowerCase();
                let choiceDisplay: SurveyChoiceDisplay = 'radio';
                if (field.TypeAsString === 'MultiChoice') {
                    choiceDisplay = 'checkboxes';
                } else if (displayFormat === '0' || displayFormat === 'dropdown') {
                    choiceDisplay = 'dropdown';
                }

                const defaultValue = field.DefaultValue || '';
                const defaultFormula = field.DefaultFormula || '';
                let dateDefaultType: ISurveyQuestion['dateDefaultType'] = 'none';
                if (type === 'date') {
                    if (defaultValue.toLowerCase() === '[today]' || /^=?today\(\)$/i.test(defaultFormula.replace(/\s/g, ''))) {
                        dateDefaultType = 'today';
                    } else if (defaultFormula) {
                        dateDefaultType = 'calculated';
                    } else if (defaultValue) {
                        dateDefaultType = 'specific';
                    }
                }

                return {
                    internalName: field.InternalName,
                    title: field.Title,
                    type,
                    required: Boolean(field.Required),
                    enforceUnique: Boolean(field.EnforceUniqueValues),
                    choices,
                    choiceDisplay,
                    allowFillIn: Boolean(field.FillInChoice),
                    defaultValue: type === 'date' ? (dateDefaultType === 'specific' ? defaultValue.slice(0, 16) : '') : defaultValue,
                    maxLength: field.MaxLength ?? 255,
                    numberOfLines: field.NumberOfLines ?? 6,
                    richText: Boolean(field.RichText),
                    minimumValue: field.MinimumValue !== undefined && field.MinimumValue !== null && field.MinimumValue !== -Number.MAX_VALUE
                        ? String(field.MinimumValue) : '',
                    maximumValue: field.MaximumValue !== undefined && field.MaximumValue !== null && field.MaximumValue !== Number.MAX_VALUE
                        ? String(field.MaximumValue) : '',
                    decimalPlaces: field.DisplayFormat ?? -1,
                    currencyLocaleId: field.CurrencyLocaleId ?? 1033,
                    showAsPercentage: Boolean(field.ShowAsPercentage),
                    dateFormat: field.DisplayFormat === 0 ? 'dateOnly' : 'dateTime',
                    dateDisplayFormat: field.FriendlyDisplayFormat === 2 ? 'friendly' : 'standard',
                    dateDefaultType,
                    defaultFormula,
                    columnFormatting: field.CustomFormatter || '',
                    validationFormula: field.ValidationFormula || '',
                    validationMessage: field.ValidationMessage || ''
                };
            });
    }

    private async parseFieldsResponse(response: SPHttpClientResponse): Promise<{ value: ISharePointSurveyField[] }> {
        const payload = await response.json() as {
            value?: ISharePointSurveyField[];
            d?: { results?: ISharePointSurveyField[] };
        };
        const fields = payload.value || payload.d?.results;
        if (!fields) {
            throw new Error('SharePoint returned an unexpected response while loading survey fields.');
        }
        return { value: fields };
    }

    private isSurveyQuestionField(field: ISharePointSurveyField, includeHidden: boolean): boolean {
        if (!includeHidden && field.Hidden) {
            return false;
        }
        if (field.ReadOnlyField || field.InternalName.startsWith('_') ||
            field.InternalName === 'Title' || field.InternalName === 'ContentType') {
            return false;
        }
        return this.getQuestionType(field.TypeAsString) !== undefined;
    }

    private compareQuestionFields(left: ISharePointSurveyField, right: ISharePointSurveyField): number {
        if (left.Order !== undefined && right.Order !== undefined && left.Order !== right.Order) {
            return left.Order - right.Order;
        }
        const leftNumber = left.InternalName.match(/(\d+)$/)?.[1];
        const rightNumber = right.InternalName.match(/(\d+)$/)?.[1];
        if (leftNumber && rightNumber &&
            left.InternalName.replace(/\d+$/, '') === right.InternalName.replace(/\d+$/, '')) {
            return Number(leftNumber) - Number(rightNumber);
        }
        return left.InternalName.localeCompare(right.InternalName);
    }

    private getQuestionType(typeAsString: string): SurveyQuestionType | undefined {
        const typeMap: Record<string, SurveyQuestionType> = {
            Text: 'text',
            Note: 'multiline',
            Choice: 'choice',
            MultiChoice: 'choice',
            Number: 'number',
            Currency: 'currency',
            DateTime: 'date',
            Boolean: 'yesNo'
        };
        return typeMap[typeAsString];
    }

    private supportsQuestionValidation(question: ISurveyQuestion): boolean {
        return ['text', 'number', 'currency', 'date'].indexOf(question.type) >= 0 ||
            (question.type === 'choice' && question.choiceDisplay !== 'checkboxes');
    }

    private getQuestionDefault(question: ISurveyQuestion): { value: string; formula: string } {
        if (question.type !== 'date') {
            return { value: question.defaultValue, formula: '' };
        }
        switch (question.dateDefaultType) {
            case 'today':
                return { value: '[today]', formula: '' };
            case 'calculated': {
                const formula = question.defaultFormula.trim();
                return { value: '', formula: formula.startsWith('=') ? formula : `=${formula}` };
            }
            case 'specific': {
                const value = question.dateFormat === 'dateOnly' || question.defaultValue.length === 10
                    ? `${question.defaultValue.slice(0, 10)}T00:00:00`
                    : question.defaultValue;
                return { value, formula: '' };
            }
            default:
                return { value: '', formula: '' };
        }
    }

    private getQuestionFieldUpdate(question: ISurveyQuestion): Record<string, unknown> {
        const questionDefault = this.getQuestionDefault(question);
        const update: Record<string, unknown> = {
            Title: question.title,
            Required: question.required,
            EnforceUniqueValues: question.enforceUnique,
            DefaultValue: questionDefault.value,
            CustomFormatter: question.columnFormatting
        };
        if (question.type === 'text') {
            update.MaxLength = question.maxLength;
        }
        if (question.type === 'date') {
            update.DisplayFormat = question.dateFormat === 'dateOnly' ? 0 : 1;
            update.FriendlyDisplayFormat = question.dateDisplayFormat === 'friendly' ? 2 : 1;
            update.DefaultFormula = questionDefault.formula;
        }
        if (question.type === 'number' || question.type === 'currency') {
            update.MinimumValue = question.minimumValue.trim() === '' ? -Number.MAX_VALUE : Number(question.minimumValue);
            update.MaximumValue = question.maximumValue.trim() === '' ? Number.MAX_VALUE : Number(question.maximumValue);
            update.DisplayFormat = question.decimalPlaces;
        }
        if (question.type === 'currency') {
            update.CurrencyLocaleId = question.currencyLocaleId;
        }
        if (question.type === 'number') {
            update.ShowAsPercentage = question.showAsPercentage;
        }
        if (question.type === 'multiline') {
            update.NumberOfLines = question.numberOfLines;
            update.RichText = question.richText;
            update.RestrictedMode = false;
        }
        if (this.supportsQuestionValidation(question)) {
            update.ValidationFormula = question.validationFormula;
            update.ValidationMessage = question.validationMessage;
        }
        if (question.type === 'choice') {
            update.Choices = question.choices;
            update.FillInChoice = question.allowFillIn;
            if (question.choiceDisplay !== 'checkboxes') {
                update.EditFormat = question.choiceDisplay === 'dropdown' ? 0 : 1;
            }
        }
        return update;
    }

    private getWebUrl(itemSource: string): string {
        const source = itemSource && itemSource !== '/'
            ? `/${itemSource.replace(/^\/+|\/+$/g, '')}`
            : '';
        return `${this.pageContext.web.absoluteUrl.replace(/\/$/, '')}${source}`;
    }

    private getSurveyDisplayLink(params: ISurveyListCreationParams): string {
        const existingLink = params.SurveyDisplayLink || params.customSurveyPageLink;
        if (!existingLink) {
            return '';
        }
        const listQueryPattern = /([?&])\$List=[^&]*/;
        if (listQueryPattern.test(existingLink)) {
            return existingLink.replace(listQueryPattern, `$1$List=${params.listName}`);
        }
        return `${existingLink}${existingLink.includes('?') ? '&' : '?'}$List=${params.listName}`;
    }

    public async createSurveyQuestions(listId: string, questions: ISurveyQuestion[], startIndex: number = 0): Promise<ISurveyQuestionCreationResponse> {
        const siteUrl = this.pageContext.web.absoluteUrl;
        const listUrl = `${siteUrl}/_api/web/lists(guid'${listId}')`;

        for (let index = startIndex; index < questions.length; index++) {
            const question = questions[index];
            try {
                const fieldXml = await this.createQuestionFieldXml(question, index);
                if (!fieldXml) {
                    return {
                        success: false,
                        completedCount: index,
                        error: `Question type "${question.type}" is not supported for "${question.title}".`
                    };
                }

                const internalName = `SurveyQuestion${index + 1}`;
                const fieldUrl = `${listUrl}/fields/getbyinternalnameortitle('${internalName}')`;
                const existingFieldResponse = await this.spHttpClient.get(
                    `${listUrl}/fields?$select=InternalName&$filter=InternalName%20eq%20'${internalName}'`,
                    SPHttpClient.configurations.v1,
                    { headers: { 'Accept': 'application/json;odata=nometadata' } }
                );
                if (!existingFieldResponse.ok) {
                    return {
                        success: false,
                        completedCount: index,
                        error: `Could not check whether question "${question.title}" already exists (HTTP ${existingFieldResponse.status}): ${await existingFieldResponse.text()}`
                    };
                }
                const existingFieldData = await existingFieldResponse.json() as { value?: Array<{ InternalName: string }> };
                const fieldExists = (existingFieldData.value || []).some((field) => field.InternalName === internalName);
                if (!fieldExists) {
                    const response = await this.spHttpClient.post(
                        `${listUrl}/fields/CreateFieldAsXml`,
                        SPHttpClient.configurations.v1,
                        {
                            headers: {
                                'Accept': 'application/json;odata=nometadata',
                                'Content-Type': 'application/json;odata=nometadata'
                            },
                            body: JSON.stringify({
                                parameters: {
                                    SchemaXml: fieldXml,
                                    Options: 0
                                }
                            })
                        }
                    );

                    if (!response.ok) {
                        const errorText = await response.text();
                        return {
                            success: false,
                            completedCount: index,
                            error: `Could not add question "${question.title}" (HTTP ${response.status}): ${errorText}`
                        };
                    }
                }
                if (question.columnFormatting.trim()) {
                    const formattingResponse = await this.spHttpClient.post(
                        fieldUrl,
                        SPHttpClient.configurations.v1,
                        {
                            headers: {
                                'Accept': 'application/json;odata=nometadata',
                                'Content-Type': 'application/json;odata=nometadata',
                                'IF-MATCH': '*',
                                'X-HTTP-Method': 'MERGE'
                            },
                            body: JSON.stringify({ CustomFormatter: question.columnFormatting })
                        }
                    );
                    if (!formattingResponse.ok) {
                        const errorText = await formattingResponse.text();
                        return {
                            success: false,
                            completedCount: index,
                            error: `Question "${question.title}" was added, but its column formatting could not be saved (HTTP ${formattingResponse.status}): ${errorText}`
                        };
                    }
                }
            } catch (error) {
                return {
                    success: false,
                    completedCount: index,
                    error: `Could not add question "${question.title}": ${error instanceof Error ? error.message : String(error)}`
                };
            }
        }

        return { success: true, completedCount: questions.length };
    }

    private async createQuestionFieldXml(question: ISurveyQuestion, index: number, internalName?: string): Promise<string | null> {
        const name = internalName || `SurveyQuestion${index + 1}`;
        const attrs: string[] = [
            `Name="${name}"`,
            `DisplayName="${escapeXml(question.title)}"`,
            `Required="${question.required ? 'TRUE' : 'FALSE'}"`,
            `EnforceUniqueValues="${question.enforceUnique ? 'TRUE' : 'FALSE'}"`,
            `Indexed="${question.enforceUnique ? 'TRUE' : 'FALSE'}"`
        ];
        let fieldType: string;

        switch (question.type) {
            case 'text':
                fieldType = 'Text';
                attrs.push(`MaxLength="${question.maxLength}"`);
                break;
            case 'multiline':
                fieldType = 'Note';
                attrs.push(`NumLines="${question.numberOfLines}"`, `RichText="${question.richText ? 'TRUE' : 'FALSE'}"`);
                if (question.richText) {
                    attrs.push('RichTextMode="FullHtml"', 'RestrictedMode="FALSE"', 'IsolateStyles="TRUE"');
                }
                break;
            case 'choice':
                fieldType = question.choiceDisplay === 'checkboxes' ? 'MultiChoice' : 'Choice';
                if (fieldType === 'Choice') {
                    attrs.push(`Format="${question.choiceDisplay === 'dropdown' ? 'Dropdown' : 'RadioButtons'}"`);
                }
                attrs.push(`FillInChoice="${question.allowFillIn ? 'TRUE' : 'FALSE'}"`);
                break;
            case 'number':
            case 'currency':
                fieldType = question.type === 'currency' ? 'Currency' : 'Number';
                if (question.minimumValue.trim() !== '') {
                    attrs.push(`Min="${Number(question.minimumValue)}"`);
                }
                if (question.maximumValue.trim() !== '') {
                    attrs.push(`Max="${Number(question.maximumValue)}"`);
                }
                attrs.push(`Decimals="${question.decimalPlaces === -1 ? 'Auto' : question.decimalPlaces}"`);
                if (question.type === 'currency') {
                    attrs.push(`LCID="${question.currencyLocaleId}"`);
                } else {
                    attrs.push(`Percentage="${question.showAsPercentage ? 'TRUE' : 'FALSE'}"`);
                }
                break;
            case 'date':
                fieldType = 'DateTime';
                attrs.push(`Format="${question.dateFormat === 'dateOnly' ? 'DateOnly' : 'DateTime'}"`);
                attrs.push(`FriendlyDisplayFormat="${question.dateDisplayFormat === 'friendly' ? 'Relative' : 'Disabled'}"`);
                break;
            case 'yesNo':
                fieldType = 'Boolean';
                break;
            default:
                return null;
        }

        attrs.unshift(`Type="${fieldType}"`);
        const questionDefault = this.getQuestionDefault(question);
        const defaultXml = questionDefault.formula
            ? `<DefaultFormula>${escapeXml(questionDefault.formula)}</DefaultFormula>`
            : questionDefault.value !== '' ? `<Default>${escapeXml(questionDefault.value)}</Default>` : '';
        if (this.supportsQuestionValidation(question) && question.validationFormula) {
            attrs.push(`ValidationFormula="${escapeXml(question.validationFormula)}"`);
            attrs.push(`ValidationMessage="${escapeXml(question.validationMessage)}"`);
        }
        if (fieldType === 'Choice' || fieldType === 'MultiChoice') {
            const choices = question.choices.map((choice) => `<CHOICE>${escapeXml(choice)}</CHOICE>`).join('');
            return `<Field ${attrs.join(' ')}><CHOICES>${choices}</CHOICES>${defaultXml}</Field>`;
        }
        return `<Field ${attrs.join(' ')}>${defaultXml}</Field>`;
    }

    //Creates a new SharePoint survey list
    public createSurveyList(params: ISurveyListCreationParams): Promise<ISurveyListResponse> {
        const siteUrl = this.pageContext.web.absoluteUrl;
        const listCreationUrl = `${siteUrl}/_api/web/lists`;


        const listData = {
            Title: params.listName,
            Description: params.description || '',
            BaseTemplate: 102,
        };

        const requestOptions = {
            headers: {
                'Accept': 'application/json',
                'Content-Type': 'application/json'
            },
            body: JSON.stringify(listData)
        };

        return this.spHttpClient.post(
            listCreationUrl,
            SPHttpClient.configurations.v1,
            requestOptions
        )
            .then((response: SPHttpClientResponse) => {
                if (response.ok) {
                    return response.json().then((data) => {
                        const result: ISurveyListResponse = {
                            success: true,
                            listId: String(data.Id),
                            listUrl: `${siteUrl}/Lists/${data.Title}`,
                            error: undefined
                        };
                        console.log(data);
                        return result;
                    });


                } else {
                    return response.text().then((errorText: string) => {
                        const result: ISurveyListResponse = {
                            success: false,
                            listId: undefined,
                            listUrl: undefined,
                            error: `Failed to create survey list. Please Enter a unique survey name.`
                        };
                        return result;
                    });
                }
            })
            .catch((error: Error) => {
                const result: ISurveyListResponse = {
                    success: false,
                    error: `Error creating survey list: ${error.message}`
                };
                return result;
            });
    }


    // Create a new record in StarPointConfig list with Survey List name
    public async createStarPointConfigRecord(params: ISurveyListCreationParams): Promise<IStarPointConfigResponse> {
        try {

            const siteUrl = this.pageContext.web.absoluteUrl;
            const listCreationUrl = `${siteUrl}/_api/web/lists/getbytitle('Star Points Configuration')/items`;

            const itemData = {
                Title: params.listName,
                Value: params.Points
            };

            const requestOptions = {
                headers: {
                    'Accept': 'application/json',
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify(itemData)
            };

            const response = await this.spHttpClient.post(
                listCreationUrl,
                SPHttpClient.configurations.v1,
                requestOptions
            );

            if (response.ok) {
                const data = await response.json();
                const result: IStarPointConfigResponse = {
                    success: true,
                    itemId: data.Id,
                    error: undefined
                };
                return result;
            } else {
                const errorText = await response.text();
                const result: IStarPointConfigResponse = {
                    success: false,
                    error: `Failed to create record in StarPointConfig list. Status: ${response.status} - ${errorText}`
                };
                return result;
            }
        } catch (error) {
            console.error('Error adding points to config list:', error);
            const result: IStarPointConfigResponse = {
                success: false,
                error: `Error creating record: ${error instanceof Error ? error.message : String(error)}`
            };
            return result;
        }
    }


//, starPointConfigResponse: IStarPointConfigResponse
    public async CreateLatestSurveyItem(params: ISurveyListCreationParams): Promise<ILatestSurveyItemResponse> {
        try {
            const siteUrl = this.pageContext.web.absoluteUrl;
            const listCreationUrl = `${siteUrl}/_api/web/lists/getbytitle('Latest Survey')/items`;

            console.log(params.surveyExpiryDate);
            const itemData = {
                Title: params.listName,
                ArabicTitle: params.arabicSurveyName,
                Points: params.Points,
                Link: { Url: `${params.customSurveyPageLink}?$List=${params.listName}`, Description: params.listName + " survey display link" },
                Show: params.Visibility,
                IsExternal: params.IsExternal,
                Order0: params.SurveyOrder,
                ExpiryDate: `${params.surveyExpiryDate}T23:59:00Z`,
                InternalSurveyResponses: { Url: `${params.InternalSurveyResponses}`, Description: params.listName + " survey responses link" },
                InternalSurveyQuestions: { Url: `${params.InternalSurveyQuestions}`, Description: params.listName + " survey questions link" }
            };

            const requestOptions = {
                headers: {
                    'Accept': 'application/json',
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify(itemData)
            };

            const response = await this.spHttpClient.post(
                listCreationUrl,
                SPHttpClient.configurations.v1,
                requestOptions
            );

            if (response.ok) {
                const data = await response.json();
                const result: ILatestSurveyItemResponse = {
                    success: true,
                    itemId: data.Id,
                    error: undefined
                };

                //alert(`Latest Survey item created successfully with ID: ${data.Id}`);
                return result;
            } else {
                const errorText = await response.text();
                const result: ILatestSurveyItemResponse = {
                    success: false,
                    error: `Failed to create item in survey list. Status: ${response.status} - ${errorText}`
                };
                return result;
            }
        } catch (error) {
            console.error('Error creating survey item:', error);
            const result: ILatestSurveyItemResponse = {
                success: false,
                error: `Error creating survey item: ${error instanceof Error ? error.message : String(error)}`
            };
            return result;
        }
    }


    public async CreateExternalLatestSurveyItem(params: ISurveyListCreationParams): Promise<ILatestSurveyItemResponse> {
        try {
            const siteUrl = this.pageContext.web.absoluteUrl;
            const listCreationUrl = `${siteUrl}/_api/web/lists/getbytitle('Latest Survey')/items`;

            const itemData = {
                Title: params.listName,
                ArabicTitle: params.arabicSurveyName,
                Link: { Url: params.ExternalLink, Description: params.listName + " survey display link"},
                Show: params.Visibility,
                IsExternal: params.IsExternal,
                Order0: params.SurveyOrder,
                ExpiryDate: `${params.surveyExpiryDate}T23:59:00Z`

            };

            const requestOptions = {
                headers: {
                    'Accept': 'application/json',
                    'Content-Type': 'application/json'
                },
                body: JSON.stringify(itemData)
            };

            const response = await this.spHttpClient.post(
                listCreationUrl,
                SPHttpClient.configurations.v1,
                requestOptions
            );

            if (response.ok) {
                const data = await response.json();
                const result: ILatestSurveyItemResponse = {
                    success: true,
                    itemId: data.Id,
                    error: undefined
                };
                //alert(`Latest Survey item created successfully with ID: ${data.Id}`);
                return result;
            } else {
                const errorText = await response.text();
                const result: ILatestSurveyItemResponse = {
                    success: false,
                    error: `Failed to create item in survey list. Status: ${response.status} - ${errorText}`
                };
                return result;
            }
        } catch (error) {
            console.error('Error creating survey item:', error);
            const result: ILatestSurveyItemResponse = {
                success: false,
                error: `Error creating survey item: ${error instanceof Error ? error.message : String(error)}`
            };
            return result;
        }
    }



    

}
