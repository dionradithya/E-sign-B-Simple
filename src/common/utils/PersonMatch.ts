/**
 * A SharePoint person field as expanded with Title, EMail and Name (claims login, e.g.
 * "i:0#.f|membership|user@domain"). SharePoint sends null for an empty value; the helpers here accept it.
 */
export interface IPersonRef {
    Title?: string;
    EMail?: string;
    Name?: string;
}

const clean = (v?: string): string => (v || '').trim().toLowerCase();
const loginOf = (v?: string): string => clean(clean(v).split('|').pop());

/**
 * True when `person` is the user identified by any of `userKeys` (email, UPN or claims login).
 * The person's EMail can be empty in the site's user list (e.g. account without a mailbox), so the
 * login name of the person field is compared too.
 */
export const isSamePerson = (person: IPersonRef | undefined, ...userKeys: (string | undefined)[]): boolean => {
    if (!person) return false;
    const mine = userKeys.map(loginOf).filter(Boolean);
    const theirs = [clean(person.EMail), loginOf(person.Name)].filter(Boolean);
    return theirs.some(t => mine.indexOf(t) !== -1);
};
