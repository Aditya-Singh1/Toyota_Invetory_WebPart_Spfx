import * as React from 'react';
import { useEffect, useMemo, useState } from 'react';
import { spfi, SPFx, SPFI } from '@pnp/sp';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import styles from './ToyotaDashboard.module.scss';

export interface IToyotaDashboardProps {
  context: WebPartContext;
}

interface ICar {
  Id: number;
  CarModel: string;
  BodyType: string;
  Price: number;
  Status: string;
}

const ToyotaDashboard: React.FC<IToyotaDashboardProps> = ({ context }) => {

  const sp: SPFI = useMemo(() => spfi().using(SPFx(context)), [context]);

  const [cars, setCars] = useState<ICar[]>([]);
  const [loading, setLoading] = useState(true);

  // Add new car form
  const [model, setModel] = useState('');
  const [body, setBody] = useState('');
  const [price, setPrice] = useState<number>(0);

  /* ================= LOAD CARS ================= */
  const loadCars = async (): Promise<void> => {
    const items = await sp.web.lists
      .getByTitle('Car_Inventory')
      .items.select('Id', 'LinkTitle', 'Category', 'Price', 'Status')();

    const mapped: ICar[] = items.map(i => ({
      Id: i.Id,
      CarModel: i.LinkTitle,
      BodyType: i.Category,
      Price: i.Price,
      Status: i.Status
    }));

    setCars(mapped);
    setLoading(false);
  };

  useEffect(() => {
    loadCars().catch(console.error);
  }, []);

  /* ================= ADD NEW CAR ================= */
  const addNewCar = async (): Promise<void> => {
    if (!model || !body || !price) {
      alert('Please fill all fields');
      return;
    }

    await sp.web.lists.getByTitle('Car_Inventory').items.add({
      Title: model,
      Category: body,
      Price: price,
      Status: 'Available'
    });

    setModel('');
    setBody('');
    setPrice(0);
    loadCars().catch(console.error);
  };

  /* ================= ACTIONS ================= */
  const bookCar = async (id: number): Promise<void> => {
    await sp.web.lists.getByTitle('Car_Inventory')
      .items.getById(id)
      .update({ Status: 'Booked' });

    loadCars().catch(console.error);
  };

  const markOutOfStock = async (id: number): Promise<void> => {
    await sp.web.lists.getByTitle('Car_Inventory')
      .items.getById(id)
      .update({ Status: 'Out_of_Stock' });

    loadCars().catch(console.error);
  };

  const deleteCar = async (id: number): Promise<void> => {
    if (!confirm('Remove this car from inventory?')) return;

    await sp.web.lists.getByTitle('Car_Inventory')
      .items.getById(id)
      .delete();

    loadCars().catch(console.error);
  };

  /* ================= UI ================= */
  return (
    <div className={styles.toyotaDashboard}>
      <h2>Toyota Showroom Inventory</h2>

      {/* ADD NEW CAR */}
      <div className={styles.addBox}>
        <input
          placeholder="Car Model"
          value={model}
          onChange={e => setModel(e.target.value)}
        />
        <input
          placeholder="Body Type"
          value={body}
          onChange={e => setBody(e.target.value)}
        />
        <input
          type="number"
          placeholder="Ex-Showroom Price"
          value={price}
          onChange={e => setPrice(Number(e.target.value))}
        />
        <button onClick={() => { addNewCar().catch(console.error); }}>
          Add New Car
        </button>
      </div>

      {loading ? (
        <p>Loading cars...</p>
      ) : (
        <table className={styles.table}>
          <thead>
            <tr>
              <th>Car Model</th>
              <th>Body Type</th>
              <th>Price</th>
              <th>Status</th>
              <th>Action</th>
            </tr>
          </thead>
          <tbody>
            {cars.map(car => (
              <tr key={car.Id}>
                <td>{car.CarModel}</td>
                <td>{car.BodyType}</td>
                <td>₹ {car.Price}</td>
                <td>{car.Status}</td>
                <td>

                  {car.Status === 'Available' && (
                    <button onClick={() => { bookCar(car.Id).catch(console.error); }}>
                      Book
                    </button>
                  )}

                  {car.Status === 'Booked' && (
                    <button onClick={() => { markOutOfStock(car.Id).catch(console.error); }}>
                      Out of Stock
                    </button>
                  )}

                  {car.Status === 'Out_of_Stock' && (
                    <button onClick={() => { deleteCar(car.Id).catch(console.error); }}>
                      Delete
                    </button>
                  )}

                </td>
              </tr>
            ))}
          </tbody>
        </table>
      )}
    </div>
  );
};

export default ToyotaDashboard;
