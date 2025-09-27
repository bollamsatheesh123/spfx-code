

// import * as React from 'react';
// import styles from './Hrmsavailable.module.scss';
// import { sp } from '@pnp/sp/presets/all';
// import GaugeChart from 'react-gauge-chart';

// export interface IHrmsavailableProps {
//   context: any; // pass SPFx context
//   description?: string;
// }

// export interface IHrmsavailableState {
//   loading: boolean;
//   availableLeaves: number | null;
//   userName: string | null;
//   error: string | null;
// }

// export default class Hrmsavailable extends React.Component<IHrmsavailableProps, IHrmsavailableState> {
//   constructor(props: IHrmsavailableProps) {
//     super(props);
//     this.state = {
//       loading: true,
//       availableLeaves: null,
//       userName: null,
//       error: null,
//     };
//   }

//   public async componentDidMount(): Promise<void> {
//     try {
//       sp.setup({ spfxContext: this.props.context });

//       const currentUser = await sp.web.currentUser.get();
//       const userEmail = currentUser.Email;
//       const userTitle = currentUser.Title;

//       this.setState({ userName: userTitle });

//       const list = sp.web.lists.getByTitle('leavespiechart');
//       let items: any[] = [];

//       try {
//         items = await list.items
//           .select('Id', 'Availableleaves', 'Employename/Title', 'Employename/EMail')
//           .expand('Employename')
//           .filter(`Employename/EMail eq '${userEmail}'`)
//           .get();
//       } catch (innerErr) {
//         console.warn('Failed to get items via Employename lookup field:', innerErr);
//         items = [];
//       }

//       if (items.length === 0) {
//         // fallback if Employename is plain text (Title)
//         items = await list.items
//           .select('Id', 'Title', 'Availableleaves')
//           .filter(`Title eq '${userTitle}'`)
//           .get();
//       }

//       if (items.length > 0) {
//         const val = items[0].Availableleaves;
//         const num = typeof val === 'number' ? val : parseFloat(val) || 0;
//         this.setState({ availableLeaves: num, loading: false });
//       } else {
//         this.setState({ availableLeaves: null, loading: false });
//       }
//     } catch (err) {
//       console.error('Error fetching leave data:', err);
//       this.setState({ error: 'Failed to fetch leave data.', loading: false });
//     }
//   }

//   public render(): React.ReactElement<IHrmsavailableProps> {
//     const { loading, availableLeaves, userName, error } = this.state;
//     const maxLeaves = 12;
//     const value = availableLeaves !== null ? Math.min(availableLeaves, maxLeaves) : 0;
//     const percent = value / maxLeaves;

//     return (
//       <section className={styles.hrmsavailable}>
//         <h3>{userName ? `${userName}'s Available Leaves` : 'Available Leaves'}</h3>

//         {loading && <div className={styles.loadingText}>Loading...</div>}
//         {error && <div className={styles.errorMessage}>{error}</div>}
//         {!loading && !error && availableLeaves === null && <div>No record found.</div>}

//         {!loading && !error && availableLeaves !== null && (
//           <div className={styles.gaugeContainer}>
//             <GaugeChart
//   id="available-leaves-gauge"
//   nrOfLevels={100}
//    percent={percent}  
//   arcsLength={[percent, 1 - percent]}  // Portion filled vs unfilled
//   colors={['#4caf50', '#e0e0e0']}      // Green and light gray
//   arcPadding={0.02}
//   arcWidth={0.3}
//   cornerRadius={3}
//   animate={true}
//   needleColor="#333"
//   needleBaseColor="#666"
//   style={{ width: '100%', height: 180 }}
//   hideText={true} // hides the default center percentage number
// />

//             <div className={styles.valueText}>
//               {value} / {maxLeaves} Available Leaves
//             </div>
//           </div>
//         )}
//       </section>
//     );
//   }
// }

import * as React from 'react';
import styles from './Hrmsavailable.module.scss';
import { sp } from '@pnp/sp/presets/all';
import GaugeChart from 'react-gauge-chart';
import { IHrmsavailableProps } from './IHrmsavailableProps';

export interface IHrmsavailableState {
  loading: boolean;
  availableLeaves: number | null;
  userName: string | null;
  error: string | null;
}

export default class Hrmsavailable extends React.Component<IHrmsavailableProps, IHrmsavailableState> {
  constructor(props: IHrmsavailableProps) {
    super(props);
    this.state = {
      loading: true,
      availableLeaves: null,
      userName: null,
      error: null,
    };

    // Setup sp context once in constructor
    sp.setup({ spfxContext: this.props.context });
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
        items = await list.items
          .select('Id', 'Availableleaves', 'Employename/Title', 'Employename/EMail')
          .expand('Employename')
          .filter(`Employename/EMail eq '${userEmail}'`)
          .get();
      } catch {
        items = [];
      }

      if (items.length === 0) {
        items = await list.items
          .select('Id', 'Title', 'Availableleaves')
          .filter(`Title eq '${userTitle}'`)
          .get();
      }

      if (items.length > 0) {
        const val = items[0].Availableleaves;
        const num = typeof val === 'number' ? val : parseFloat(val) || 0;
        this.setState({ availableLeaves: num, loading: false });
      } else {
        this.setState({ availableLeaves: null, loading: false });
      }
    } catch (err) {
      console.error(err);
      this.setState({ error: 'Failed to fetch leave data.', loading: false });
    }
  }

  public render(): React.ReactElement<IHrmsavailableProps> {
    const { loading, availableLeaves, userName, error } = this.state;
    const maxLeaves = 12;
    const value = availableLeaves !== null ? Math.min(availableLeaves, maxLeaves) : 0;
    const percent = value / maxLeaves;

    return (
      <section className={styles.hrmsavailable}>
        <div className={styles.contentWrapper}>
          <h3>{userName ? `${userName}'s Available Leaves` : 'Available Leaves'}</h3>

          {loading && <div className={styles.loadingText}>Loading...</div>}
          {error && <div className={styles.errorMessage}>{error}</div>}
          {!loading && !error && availableLeaves === null && <div>No record found.</div>}

          {!loading && !error && availableLeaves !== null && (
            <div className={styles.gaugeContainer}>

          <GaugeChart
  id="available-leaves-gauge"
  nrOfLevels={100}
   percent={percent}  
  arcsLength={[percent, 1 - percent]}  // Portion filled vs unfilled
  colors={['#f44336', '#4caf50']}      // Green and light gray
  arcPadding={0.02}
  arcWidth={0.3}
  cornerRadius={3}
  animate={true}
  needleColor="#333"
  needleBaseColor="#666"
  style={{ width: '100%', height: 180 }}
  hideText={true} // hides the default center percentage number
/>

              <div className={styles.valueText}>
                {value} / {maxLeaves} Available Leaves
              </div>
            </div>
          )}
        </div>
      </section>
    );
  }
}




//           <GaugeChart
//   id="available-leaves-gauge"
//   nrOfLevels={100}
//    percent={percent}  
//   arcsLength={[percent, 1 - percent]}  // Portion filled vs unfilled
//   colors={['#4caf50', '#e0e0e0']}      // Green and light gray
//   arcPadding={0.02}
//   arcWidth={0.3}
//   cornerRadius={3}
//   animate={true}
//   needleColor="#333"
//   needleBaseColor="#666"
//   style={{ width: '100%', height: 180 }}
//   hideText={true} // hides the default center percentage number
// />