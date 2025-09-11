import * as React from 'react';
import { useState } from 'react';
import { IFirstWebpartProps } from './IFirstWebpartProps';
import styles from './FirstWebpart.module.scss';

const FirstWebpart: React.FC<IFirstWebpartProps> = ({ listItems, selectedFields }) => {
  const statuses = ['In Progress', 'Open', 'In Review', 'Resolved', 'Closed'];
  const [filterText, setFilterText] = useState<string>('');

  
  const filteredItems = listItems.filter(item =>
    item.Title.toLowerCase().includes(filterText.toLowerCase())
  );


  const groupedItems: Record<string, typeof listItems> = {};
  statuses.forEach(status => { groupedItems[status] = []; });

  filteredItems.forEach(item => {
    const itemStatus = item.Status as string || 'Open';
    if (groupedItems[itemStatus]) groupedItems[itemStatus].push(item);
    else groupedItems.Open.push(item);
  });

  return (
    <section className={styles.firstWebpart}>
      <h3>📂 Éléments de la liste :</h3>

     
      <input
        type="text"
        placeholder="Filtrer par titre..."
        value={filterText}
        onChange={e => setFilterText(e.target.value)}
        style={{ marginBottom: '1rem', padding: '0.5rem', width: '100%' }}
      />

      <div className={styles.statusBoard}>
        {statuses.map(status => (
          <div key={status} className={styles.statusColumn}>
            <h4>{status} ({groupedItems[status].length})</h4>
            {groupedItems[status].length === 0 ? (
              <p>Aucun élément.</p>
            ) : (
              <div className={styles.cardContainer}>
                {groupedItems[status].map((item, idx) => (
                  <div key={idx} className={styles.card}>
                    {selectedFields.length === 0 ? (
                      <p>{item.Title}</p>
                    ) : (
                      selectedFields.map(field => (
                        <p key={field}><b>{field}:</b> {item[field] as string}</p>
                      ))
                    )}
                  </div>
                ))}
              </div>
            )}
          </div>
        ))}
      </div>
    </section>
  );
};

export default FirstWebpart;
