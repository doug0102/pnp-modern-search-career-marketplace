import * as React from 'react';
import * as ReactDOM from 'react-dom';
import { BaseWebComponent } from '@pnp/modern-search-extensibility';
import { Spinner, SpinnerSize } from '@fluentui/react';
import { Globals, Language } from './Globals';

interface ILoadingSpinnerProps {
    label?: string;
}

const LoadingSpinner: React.FC<ILoadingSpinnerProps> = ({ label }) => {
    const defaultLabel = Globals.getLanguage() === Language.French ? 'Chargement des résultats…' : 'Loading results…';

    return (
        <div style={{
            display: 'flex',
            justifyContent: 'center',
            alignItems: 'center',
            minHeight: '240px',
            width: '100%'
        }}>
            <Spinner
                size={SpinnerSize.large}
                label={label || defaultLabel}
                labelPosition='bottom'
            />
        </div>
    );
};

export class LoadingSpinnerWebComponent extends BaseWebComponent {

    public async connectedCallback() {
        this.style.display = 'block';
        this.style.gridColumn = '1 / -1';

        ReactDOM.render(<LoadingSpinner label={this.getAttribute('label') ?? undefined} />, this);
    }

    protected onDispose(): void {
        ReactDOM.unmountComponentAtNode(this);
    }
}