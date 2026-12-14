import { SPFI } from '@pnp/sp';

type SharePointField = {
  InternalName?: string;
  Title?: string;
  EntityPropertyName?: string;
  TypeAsString?: string;
  LookupList?: string;
};

const normalize = (value: string): string => String(value || '').toLowerCase().replace(/[^a-z0-9]/g, '');

const getNameId = (value: any, depth: number = 0): string => {
  if (!value || typeof value !== 'object' || depth > 3) return '';

  const nameId = value.NameID ?? value.NameId ?? value.nameID ?? value.nameId;
  if (nameId !== null && nameId !== undefined && String(nameId).trim()) {
    return String(nameId).trim();
  }

  for (const key of Object.keys(value)) {
    const normalizedKey = normalize(key);
    if (normalizedKey === 'user' || normalizedKey === 'userid' || normalizedKey === 'employeeid') {
      const nestedNameId = getNameId(value[key], depth + 1);
      if (nestedNameId) return nestedNameId;
    }
  }

  return '';
};

const getField = (fields: SharePointField[], candidates: string[]): SharePointField | undefined => {
  const candidateNames = new Set(candidates.map(normalize));
  return fields.find((field) =>
    [field.InternalName, field.Title, field.EntityPropertyName]
      .some((name) => !!name && candidateNames.has(normalize(name)))
  );
};

const getFieldValue = (item: any, field: SharePointField): any => {
  const internalName = String(field.InternalName || '');
  return item?.[internalName]
    ?? item?.[`${internalName}Id`]
    ?? item?.[field.EntityPropertyName || ''];
};

const getLookupId = (item: any, field: SharePointField): number => {
  const internalName = String(field.InternalName || '');
  const value = item?.[`${internalName}Id`]
    ?? item?.[internalName]?.Id
    ?? item?.[internalName]?.ID;
  const id = Number(value);
  return Number.isFinite(id) && id > 0 ? id : 0;
};

const getListFields = async (list: any): Promise<SharePointField[]> =>
  await list.fields.select('InternalName', 'Title', 'EntityPropertyName', 'TypeAsString', 'LookupList')();

export async function resolveApplicantNameId(
  sp: SPFI,
  employeeJobListName: string,
  employeeJobItem: any
): Promise<string | null> {
  const itemNameId = getNameId(employeeJobItem);
  if (itemNameId) return itemNameId;

  const employeeJobList = sp.web.lists.getByTitle(employeeJobListName);
  const employeeJobFields = await getListFields(employeeJobList);
  const employeeField = getField(employeeJobFields, ['EmployeeID', 'EmployeeId', 'Employee', 'Applicant', 'ApplicantID', 'ApplicantId']);
  if (!employeeField) return null;

  const employeeFieldValue = getFieldValue(employeeJobItem, employeeField);
  const directNameId = getNameId(employeeFieldValue);
  if (directNameId) return directNameId;

  const employeeLookupId = getLookupId(employeeJobItem, employeeField);
  const employeeFieldIsLookup = String(employeeField.TypeAsString || '').toLowerCase().includes('lookup');
  if (!employeeLookupId || !employeeField.LookupList) {
    if (employeeFieldIsLookup) return null;
    const textValue = typeof employeeFieldValue === 'string' || typeof employeeFieldValue === 'number'
      ? String(employeeFieldValue).trim()
      : '';
    return textValue || null;
  }

  const employeeListId = String(employeeField.LookupList).replace(/[{}]/g, '');
  let relatedList: any = sp.web.lists.getById(employeeListId);
  let relatedItem: any = await relatedList.items.getById(employeeLookupId).select('*')();

  for (let depth = 0; depth < 3; depth += 1) {
    const nestedNameId = getNameId(relatedItem);
    if (nestedNameId) return nestedNameId;

    const relatedFields = await getListFields(relatedList);
    const userField = getField(relatedFields, ['user', 'userID', 'userId']);
    if (!userField) return null;

    const userFieldValue = getFieldValue(relatedItem, userField);
    const userNameId = getNameId(userFieldValue);
    if (userNameId) return userNameId;

    const userLookupId = getLookupId(relatedItem, userField);
    if (!userLookupId || !userField.LookupList) {
      if (String(userField.TypeAsString || '').toLowerCase().includes('lookup')) return null;
      const textValue = typeof userFieldValue === 'string' || typeof userFieldValue === 'number'
        ? String(userFieldValue).trim()
        : '';
      return textValue || null;
    }

    const userListId = String(userField.LookupList).replace(/[{}]/g, '');
    relatedList = sp.web.lists.getById(userListId);
    relatedItem = await relatedList.items.getById(userLookupId).select('*')();
  }

  return null;
}
