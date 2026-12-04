export enum Language {
    English = 'en-US',
    French = 'fr-FR'
}

export enum Events {
  LanguageChange = 'gcx-pnp-lang-change',
}

export class Globals {
    public static jobOpportunityPageUrl: string;
    public static userDisplayName: string;
    public static userEmail: string;
    public static searchQuery: string;
    public static tenant: string;
    private static _language: Language;
    private static _jobTypes: string[];
    private static _newsSearchLayout: boolean;

    public static getLanguage(): Language {
        return this._language;
    }

    public static setLanguage(lang: string, dispatchEvent: boolean = true): void {
        if (lang) {
            lang = lang.trim().toLowerCase();
            if (lang === Language.English.toLowerCase() || lang === 'en') {
                this._language = Language.English;
            }
            else if (lang === Language.French.toLowerCase() || lang === 'fr') {
                this._language = Language.French;
            }
            else {
                this._language = Language.English;
            }
        }

        if (dispatchEvent) 
            window.dispatchEvent(new Event(Events.LanguageChange));
    }

    public static getJobTypes(): string[] {
        return this._jobTypes;
    }

    public static setJobTypes(jobTypes: string[]): void {
        if (jobTypes)
            this._jobTypes = jobTypes;
    }

    public static getNewsSearchLayout(): boolean {
        return this._newsSearchLayout;
    }

    public static setNewsSearchLayout(state: boolean): void {
        this._newsSearchLayout = state;
    }
}