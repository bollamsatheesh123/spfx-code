import * as React from 'react';
import styles from './Casualleaves.module.scss';
import type { ICasualleavesProps } from './ICasualleavesProps';
import { sp } from '@pnp/sp/presets/all';
import GaugeChart from 'react-gauge-chart';

export interface ICasualleavesState {
  loading: boolean;
  casualLeaves: number | null;
  userName: string | null;
  error: string | null;
}

interface MinimalSPFXContext {
  pageContext: any;
  msGraphClientFactory: {
    getClient: () => Promise<any>;
  };
  aadHttpClientFactory?: any;
}

export default class Casualleaves extends React.Component<ICasualleavesProps, ICasualleavesState> {
  constructor(props: ICasualleavesProps) {
    super(props);

    const minimalContext: MinimalSPFXContext = {
      pageContext: props.context.pageContext,
      msGraphClientFactory: {
        getClient: () => props.context.msGraphClientFactory.getClient("3"),
      },
      aadHttpClientFactory: props.context.aadHttpClientFactory,
    };

    sp.setup({ spfxContext: minimalContext });

    this.state = {
      loading: true,
      casualLeaves: null,
      userName: null,
      error: null,
    };
  }

  public async componentDidMount(): Promise<void> {
    try {
      const currentUser = await sp.web.currentUser.get();
      const userEmail = currentUser.Email;
      const userTitle = currentUser.Title;

      this.setState({ userName: userTitle });

      const list = sp.web.lists.getByTitle('MainLeaves');
      let items: any[] = [];

      try {
        items = await list.items
          .select('Id', 'CasualLeaves', 'EmployeName/Title', 'EmployeName/EMail')
          .expand('EmployeName')
          .filter(`EmployeName/EMail eq '${userEmail}'`)
          .get();
      } catch (err) {
        console.warn('Query by EmployeName failed. Trying fallback.', err);
        items = [];
      }

      if (items.length === 0) {
        items = await list.items
          .select('Id', 'Title', 'CasualLeaves')
          .filter(`Title eq '${userTitle}'`)
          .get();
      }

      if (items.length > 0) {
        const val = items[0].CasualLeaves;
        const num = typeof val === 'number' ? val : parseFloat(val) || 0;
        this.setState({ casualLeaves: num, loading: false });
      } else {
        this.setState({ casualLeaves: null, loading: false });
      }
    } catch (err) {
      console.error(err);
      this.setState({ error: 'Failed to fetch casual leave data.', loading: false });
    }
  }

  public render(): React.ReactElement<ICasualleavesProps> {
    const { loading, casualLeaves, userName, error } = this.state;
    const maxLeaves = 12;
    const value = casualLeaves !== null ? Math.min(casualLeaves, maxLeaves) : 0;
    const percent = value / maxLeaves;

    return (
      <section className={styles.casualleaves}>
        <div className={styles.contentWrapper}>
          <h3>{userName ? `${userName}'s Casual Leaves` : 'Casual Leaves'}</h3>

          {loading && <div className={styles.loadingText}>Loading...</div>}
          {error && <div className={styles.errorMessage}>{error}</div>}
          {!loading && !error && casualLeaves === null && <div>No record found.</div>}

          {!loading && !error && casualLeaves !== null && (
            <div className={styles.gaugeContainer}>
              <GaugeChart
                id="casual-leaves-gauge"
                nrOfLevels={100}
                percent={percent}
                arcsLength={[percent, 1 - percent]}
                colors={['#ff0000', '#81c784']}
                arcPadding={0.02}
                arcWidth={0.3}
                cornerRadius={3}
                animate={true}
                needleColor="#333"
                needleBaseColor="#666"
                style={{ width: '100%', height: 180 }}
                hideText={true}
              />

              <div className={styles.valueText}>
                {value} / {maxLeaves} Casual Leaves
              </div>
            </div>
          )}
        </div>
      </section>
    );
  }
}
