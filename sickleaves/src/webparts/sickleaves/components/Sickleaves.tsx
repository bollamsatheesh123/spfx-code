// import * as React from 'react';
// import styles from './Sickleaves.module.scss';
// import { sp } from '@pnp/sp/presets/all';
// import GaugeChart from 'react-gauge-chart';
// import type { ISickleavesProps } from './ISickleavesProps';

// export interface ISickleavesState {
//   loading: boolean;
//   sickLeaves: number | null;
//   userName: string | null;
//   error: string | null;
// }

// // Define minimal interface inline for the context object passed to sp.setup()
// interface MinimalSPFXContext {
//   pageContext: any;
//   msGraphClientFactory: {
//     getClient: () => Promise<any>;
//   };
//   aadHttpClientFactory?: any;
// }

// export default class Sickleaves extends React.Component<ISickleavesProps, ISickleavesState> {
//   constructor(props: ISickleavesProps) {
//     super(props);

//     // Create a minimal context object matching what PnPjs expects
//     const minimalContext: MinimalSPFXContext = {
//       pageContext: props.context.pageContext,
//       msGraphClientFactory: {
//         getClient: () => props.context.msGraphClientFactory.getClient("3"), // pass version "3"
//       },
//       aadHttpClientFactory: props.context.aadHttpClientFactory,
//     };

//     sp.setup({ spfxContext: minimalContext });

//     this.state = {
//       loading: true,
//       sickLeaves: null,
//       userName: null,
//       error: null,
//     };
//   }

//   public async componentDidMount(): Promise<void> {
//     try {
//       const currentUser = await sp.web.currentUser.get();
//       const userEmail = currentUser.Email;
//       const userTitle = currentUser.Title;

//       this.setState({ userName: userTitle });

//       const list = sp.web.lists.getByTitle('leavespiechart');
//       let items: any[] = [];

//       try {
//         items = await list.items
//           .select('Id', 'Sickleaves', 'Employename/Title', 'Employename/EMail')
//           .expand('Employename')
//           .filter(`Employename/EMail eq '${userEmail}'`)
//           .get();
//       } catch {
//         items = [];
//       }

//       if (items.length === 0) {
//         items = await list.items
//           .select('Id', 'Title', 'Sickleaves')
//           .filter(`Title eq '${userTitle}'`)
//           .get();
//       }

//       if (items.length > 0) {
//         const val = items[0].Sickleaves;
//         const num = typeof val === 'number' ? val : parseFloat(val) || 0;
//         this.setState({ sickLeaves: num, loading: false });
//       } else {
//         this.setState({ sickLeaves: null, loading: false });
//       }
//     } catch (err) {
//       console.error(err);
//       this.setState({ error: 'Failed to fetch sick leave data.', loading: false });
//     }
//   }

//   public render(): React.ReactElement<ISickleavesProps> {
//     const { loading, sickLeaves, userName, error } = this.state;
//     const maxLeaves = 12;
//     const value = sickLeaves !== null ? Math.min(sickLeaves, maxLeaves) : 0;
//     const percent = value / maxLeaves;

//     return (
//       <section className={styles.sickleaves}>
//         <div className={styles.contentWrapper}>
//           <h3>{userName ? `${userName}'s Sick Leaves` : 'Sick Leaves'}</h3>

//           {loading && <div className={styles.loadingText}>Loading...</div>}
//           {error && <div className={styles.errorMessage}>{error}</div>}
//           {!loading && !error && sickLeaves === null && <div>No record found.</div>}

//           {!loading && !error && sickLeaves !== null && (
//             <div className={styles.gaugeContainer}>
//               <GaugeChart
//                 id="sick-leaves-gauge"
//                 nrOfLevels={100}
//                 percent={percent}
//                 arcsLength={[percent, 1 - percent]}
//                 colors={['#f44336', '#4caf50']}
//                 arcPadding={0.02}
//                 arcWidth={0.3}
//                 cornerRadius={3}
//                 animate={true}
//                 needleColor="#333"
//                 needleBaseColor="#666"
//                 style={{ width: '100%', height: 180 }}
//                 hideText={true}
//               />

//               <div className={styles.valueText}>
//                 {value} / {maxLeaves} Sick Leaves
//               </div>
//             </div>
//           )}
//         </div>
//       </section>
//     );
//   }
// }



import * as React from 'react';
import styles from './Sickleaves.module.scss';
import { sp } from '@pnp/sp/presets/all';
import GaugeChart from 'react-gauge-chart';
import type { ISickleavesProps } from './ISickleavesProps';

export interface ISickleavesState {
  loading: boolean;
  sickLeaves: number | null;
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

export default class Sickleaves extends React.Component<ISickleavesProps, ISickleavesState> {
  constructor(props: ISickleavesProps) {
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
      sickLeaves: null,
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
        // ✅ Query by person field 'EmployeName'
        items = await list.items
          .select('Id', 'SickLeaves', 'EmployeName/Title', 'EmployeName/EMail')
          .expand('EmployeName')
          .filter(`EmployeName/EMail eq '${userEmail}'`)
          .get();
      } catch (err) {
        console.warn('Query by EmployeName failed. Trying fallback.', err);
        items = [];
      }

      if (items.length === 0) {
        // ✅ Fallback if user field fails or not found
        items = await list.items
          .select('Id', 'Title', 'SickLeaves')
          .filter(`Title eq '${userTitle}'`)
          .get();
      }

      if (items.length > 0) {
        const val = items[0].SickLeaves;
        const num = typeof val === 'number' ? val : parseFloat(val) || 0;
        this.setState({ sickLeaves: num, loading: false });
      } else {
        this.setState({ sickLeaves: null, loading: false });
      }
    } catch (err) {
      console.error(err);
      this.setState({ error: 'Failed to fetch sick leave data.', loading: false });
    }
  }

  public render(): React.ReactElement<ISickleavesProps> {
    const { loading, sickLeaves, userName, error } = this.state;
    const maxLeaves = 12;
    const value = sickLeaves !== null ? Math.min(sickLeaves, maxLeaves) : 0;
    const percent = value / maxLeaves;

    return (
      <section className={styles.sickleaves}>
        <div className={styles.contentWrapper}>
          <h3>{userName ? `${userName}'s Sick Leaves` : 'Sick Leaves'}</h3>

          {loading && <div className={styles.loadingText}>Loading...</div>}
          {error && <div className={styles.errorMessage}>{error}</div>}
          {!loading && !error && sickLeaves === null && <div>No record found.</div>}

          {!loading && !error && sickLeaves !== null && (
            <div className={styles.gaugeContainer}>
              <GaugeChart
                id="sick-leaves-gauge"
                nrOfLevels={100}
                percent={percent}
                arcsLength={[percent, 1 - percent]}
                colors={['#f44336', '#4caf50']}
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
                {value} / {maxLeaves} Sick Leaves
              </div>
            </div>
          )}
        </div>
      </section>
    );
  }
}
