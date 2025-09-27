import * as React from 'react';
import styles from './Hrmsavailabe.module.scss';
import type { IHrmsavailabeProps } from './IHrmsavailabeProps';
import { sp } from '@pnp/sp/presets/all';
import GaugeChart from 'react-gauge-chart';

export interface IHrmsavailabeState {
  loading: boolean;
  consumedLeaves: number | null;
  userName: string | null;
  error: string | null;
}

export default class Hrmsavailabe extends React.Component<IHrmsavailabeProps, IHrmsavailabeState> {

  constructor(props: IHrmsavailabeProps) {
    super(props);
    this.state = {
      loading: true,
      consumedLeaves: null,
      userName: null,
      error: null
    };
  }

  public async componentDidMount(): Promise<void> {
    try {
      const currentUser = await sp.web.currentUser.get();
      const userEmail = currentUser.Email;
      const userTitle = currentUser.Title;

      this.setState({ userName: userTitle });

      const list = sp.web.lists.getByTitle('leavespiechart');
      let items: any[] = [];

      try {
        // Try to fetch via Person/Group field
        items = await list.items
          .select('Id', 'Consumedleaves', 'Employename/Title', 'Employename/EMail')
          .expand('Employename')
          .filter(`Employename/EMail eq '${userEmail}'`)
          .get();
      } catch {
        items = [];
      }

      if (items.length === 0) {
        // Fallback for plain text Title match
        items = await list.items
          .select('Id', 'Title', 'Consumedleaves')
          .filter(`Title eq '${userTitle}'`)
          .get();
      }

      if (items.length > 0) {
        const val = items[0].Consumedleaves;
        const num = typeof val === 'number' ? val : parseFloat(val) || 0;
        this.setState({ consumedLeaves: num, loading: false });
      } else {
        this.setState({ consumedLeaves: null, loading: false });
      }
    } catch (err) {
      console.error(err);
      this.setState({ error: 'Failed to fetch leave data.', loading: false });
    }
  }

  public render(): React.ReactElement<IHrmsavailabeProps> {
    const { loading, consumedLeaves, userName, error } = this.state;
    const maxLeaves = 12;
    const value = consumedLeaves !== null ? Math.min(consumedLeaves, maxLeaves) : 0;
    const percent = value / maxLeaves;

    return (
      <section className={styles.hrmsavailabe}>
        <h3>{userName ? `${userName}'s Consumed Leaves` : 'Consumed Leaves'}</h3>

        {loading && <div className={styles.loadingText}>Loading...</div>}
        {error && <div className={styles.errorMessage}>{error}</div>}
        {!loading && !error && consumedLeaves === null && <div>No record found.</div>}

        {!loading && !error && consumedLeaves !== null && (
          <div className={styles.gaugeContainer}>
            <GaugeChart
              id="consumed-leaves-gauge"
              nrOfLevels={100}
              percent={percent}
              arcsLength={[percent, 1 - percent]}
              colors={['#FF0000', '#4caf50']}
              arcPadding={0.02}
              arcWidth={0.3}
              cornerRadius={3}
              animate={true}
                hideText={true}
              needleColor="#333"
              needleBaseColor="#666"
              style={{ width: '100%', height: 180 }}
            />
            <div className={styles.valueText}>
              {value} / {maxLeaves} Consumed Leaves
            </div>
          </div>
        )}
      </section>
    );
  }
}
