import { useState, useMemo } from "react";
import * as XLSX from "xlsx";
import Papa from "papaparse";
import {
  format,
  parseISO,
  isWithinInterval,
  startOfWeek,
  endOfWeek,
  startOfMonth,
  endOfMonth,
} from "date-fns";
import {
  LineChart, Line, XAxis, YAxis, Tooltip, CartesianGrid,
  BarChart, Bar, PieChart, Pie, Cell, Legend, ResponsiveContainer
} from "recharts";

// Helper: format currency
const currencyFormatter = (value) =>
  new Intl.NumberFormat("en-IN", { style: "currency", currency: "INR" }).format(value);

function safeParseDate(value) {
  if (!value) return null;
  if (value instanceof Date && !isNaN(value)) return value;
  const iso = new Date(value);
  if (!isNaN(iso)) return iso;
  return null;
}

function detectColumns(row) {
  const keys = Object.keys(row || {});
  return {
    dateKey: "timestamp",
    amountKey: "amount_paid",
    orderId: "order_id",
    paymentId: "payment_id",
    paymentMethod: "payment_method",
    quantity: "quantity",
    status: "status",
    voucherCode: "voucher_code",
    currency: "currency"
  };
}

function normalizeRows(rows) {
  const firstValidRow = rows.find(r => Object.keys(r).length > 0);
  if (!firstValidRow) return [];

  const columns = detectColumns(firstValidRow);

  return rows
    .map(row => {
      const date = safeParseDate(row[columns.dateKey]);
      const amount = parseFloat(row[columns.amountKey] || 0) / 100; // Convert to rupees from paise
      const orderId = row[columns.orderId];
      const paymentId = row[columns.paymentId];
      const paymentMethod = row[columns.paymentMethod];
      const quantity = parseInt(row[columns.quantity] || 1);
      const status = row[columns.status];
      const voucherCode = row[columns.voucherCode] === "Null()" ? "-" : (row[columns.voucherCode] || "-");
      const currency = row[columns.currency];

      if (!date || isNaN(amount)) return null;

      return {
        date: date.toISOString(),
        amount,
        orderId,
        paymentId,
        paymentMethod,
        quantity,
        status,
        voucherCode,
        currency
      };
    })
    .filter(Boolean);
}

export default function App() {
  const [expenses, setExpenses] = useState([]);
  const [filter, setFilter] = useState("All");
  const [customRange, setCustomRange] = useState({ from: "", to: "" });
  const [fileName, setFileName] = useState("");
  const [selectedDate, setSelectedDate] = useState(null);
  const [paymentView, setPaymentView] = useState('transactions');

  const handleFile = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    setFileName(file.name);

    const reader = new FileReader();
    const ext = file.name.split(".").pop().toLowerCase();

    reader.onload = (evt) => {
      let data;
      if (ext === "csv") {
        const parsed = Papa.parse(evt.target.result, { header: true, skipEmptyLines: true });
        data = parsed.data;
      } else if (ext === "xlsx") {
        const workbook = XLSX.read(new Uint8Array(evt.target.result), { type: "array" });
        const sheet = workbook.Sheets[workbook.SheetNames[0]];
        data = XLSX.utils.sheet_to_json(sheet);
      } else {
        alert("Unsupported file type");
        return;
      }
      setExpenses(normalizeRows(data));
    };

    if (ext === "csv") reader.readAsText(file);
    else reader.readAsArrayBuffer(file);
  };

  const filteredExpenses = useMemo(() => {
    if (!expenses.length) return [];

    if (filter === "All") return expenses;

    const now = new Date();
    let start, end;

    switch (filter) {
      case "Day":
        // Set start to beginning of current day and end to end of current day
        start = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 0, 0, 0);
        end = new Date(now.getFullYear(), now.getMonth(), now.getDate(), 23, 59, 59);
        break;
      case "Week":
        // Use startOfWeek and endOfWeek from date-fns, considering Sunday as start of week
        start = startOfWeek(now, { weekStartsOn: 0 });
        end = endOfWeek(now, { weekStartsOn: 0 });
        break;
      case "Month":
        start = startOfMonth(now);
        end = endOfMonth(now);
        break;
      case "Custom":
        if (!customRange.from || !customRange.to) return expenses;
        // Set time to beginning and end of day for custom range
        start = new Date(customRange.from);
        start.setHours(0, 0, 0, 0);
        end = new Date(customRange.to);
        end.setHours(23, 59, 59, 999);
        break;
      default:
        return expenses;
    }

    return expenses.filter(expense => {
      const expenseDate = parseISO(expense.date);
      return isWithinInterval(expenseDate, { start, end });
    });
  }, [expenses, filter, customRange]);

  const lineData = useMemo(() => {
    const map = {};
    filteredExpenses.forEach(e => {
      const d = format(parseISO(e.date), "yyyy-MM-dd");
      map[d] = (map[d] || 0) + e.amount;
    });
    return Object.entries(map).map(([date, amount]) => ({ date, amount }))
      .sort((a, b) => a.date.localeCompare(b.date));
  }, [filteredExpenses]);

  const quantityData = useMemo(() => {
    // Group transactions by their quantity
    const quantityGroups = {
      "Single Item (Qty: 1)": filteredExpenses.filter(e => e.quantity === 1).length,
      "Double Items (Qty: 2)": filteredExpenses.filter(e => e.quantity === 2).length,
      "Triple Items (Qty: 3)": filteredExpenses.filter(e => e.quantity === 3).length
    };

    return Object.entries(quantityGroups).map(([name, count]) => ({
      name,
      count,
      amount: filteredExpenses
        .filter(e => {
          if (name.includes("Single")) return e.quantity === 1;
          if (name.includes("Double")) return e.quantity === 2;
          if (name.includes("Triple")) return e.quantity === 3;
          return false;
        })
        .reduce((sum, e) => sum + e.amount, 0)
    }));
  }, [filteredExpenses]);

  const quantityStats = useMemo(() => {
    const quantities = filteredExpenses.map(e => e.quantity);
    return {
      total: quantities.reduce((a, b) => a + b, 0),
      average: quantities.length ? Math.round(quantities.reduce((a, b) => a + b, 0) / quantities.length * 10) / 10 : 0,
      max: Math.max(...quantities, 0),
      min: Math.min(...quantities.filter(q => q > 0), Infinity) || 0
    };
  }, [filteredExpenses]);

  const barData = useMemo(() => {
    const map = {};
    filteredExpenses.forEach(e => { map[e.category] = (map[e.category] || 0) + e.amount; });
    return Object.entries(map).map(([category, amount]) => ({ category, amount }));
  }, [filteredExpenses]);

  const COLORS = ["#4f46e5", "#10b981", "#6366f1", "#f59e0b", "#ef4444", "#8b5cf6", "#14b8a6", "#f97316"];

  // Function to get details for selected date
  const getDateDetails = (date) => {
    const dayExpenses = filteredExpenses.filter(e =>
      format(parseISO(e.date), 'yyyy-MM-dd') === date
    );
    return {
      totalAmount: dayExpenses.reduce((sum, e) => sum + e.amount, 0),
      totalQuantity: dayExpenses.reduce((sum, e) => sum + e.quantity, 0),
      voucherCount: dayExpenses.filter(e => e.voucherCode !== "-").length,
      transactions: dayExpenses.length
    };
  };

  // Function to get details for selected payment method
  const getPaymentMethodDetails = (method) => {
    const methodExpenses = filteredExpenses.filter(e =>
      e.paymentMethod.replace(/_/g, ' ') === method
    );
    return {
      totalAmount: methodExpenses.reduce((sum, e) => sum + e.amount, 0),
      totalQuantity: methodExpenses.reduce((sum, e) => sum + e.quantity, 0),
      voucherCount: methodExpenses.filter(e => e.voucherCode !== "-").length,
      transactions: methodExpenses.length
    };
  };

  const DetailsPopup = ({ title, details }) => (
    <div className="bg-white p-6 rounded-lg shadow-lg border border-gray-100 mb-4">
      <h3 className="text-lg font-semibold mb-4">{title}</h3>
      <div className="grid grid-cols-2 gap-6">
        <div>
          <p className="text-gray-500 text-sm mb-1">Total Amount</p>
          <p className="text-xl font-semibold text-gray-900">{currencyFormatter(details.totalAmount)}</p>
        </div>
        <div>
          <p className="text-gray-500 text-sm mb-1">Total Quantity</p>
          <p className="text-xl font-semibold text-gray-900">{details.totalQuantity}</p>
        </div>
        <div>
          <p className="text-gray-500 text-sm mb-1">Vouchers Used</p>
          <p className="text-xl font-semibold text-gray-900">{details.voucherCount}</p>
        </div>
        <div>
          <p className="text-gray-500 text-sm mb-1">Transactions</p>
          <p className="text-xl font-semibold text-gray-900">{details.transactions}</p>
        </div>
      </div>
    </div>
  );

  return (
    <div className="min-h-screen bg-gray-50 p-6">
      <div className="max-w-7xl mx-auto space-y-6">
        <h1 className="text-4xl font-bold text-gray-800">Expense Dashboard</h1>

        {/* File Upload */}
        <div className="bg-white p-6 rounded-lg shadow-sm border border-gray-200">
          <label className="cursor-pointer block text-center text-gray-500">
            {fileName ? `File selected: ${fileName}` : "Click to upload CSV or Excel"}
            <input type="file" accept=".csv,.xlsx" onChange={handleFile} className="hidden" />
          </label>
        </div>

        {/* Filters */}
        <div className="bg-white p-4 rounded-lg shadow-sm">
          <div className="flex flex-wrap gap-3 mb-4">
            {["All", "Day", "Week", "Month", "Custom"].map(f => (
              <button
                key={f}
                onClick={() => {
                  setFilter(f);
                  if (f !== "Custom") {
                    setCustomRange({ from: "", to: "" });
                  }
                }}
                className={`px-4 py-2 rounded-full text-sm font-medium transition-colors
                ${filter === f ? "bg-blue-600 text-white" : "bg-gray-100 text-gray-600 hover:bg-gray-200"}`}
              >
                {f}
              </button>
            ))}
          </div>

          {filter === "Custom" && (
            <div className="flex flex-wrap items-center gap-4">
              <div className="flex items-center gap-2">
                <label className="text-sm text-gray-600">From:</label>
                <input
                  type="date"
                  value={customRange.from}
                  onChange={e => setCustomRange({ ...customRange, from: e.target.value })}
                  className="border px-3 py-2 rounded focus:ring-2 focus:ring-blue-500 focus:border-blue-500"
                />
              </div>
              <div className="flex items-center gap-2">
                <label className="text-sm text-gray-600">To:</label>
                <input
                  type="date"
                  value={customRange.to}
                  onChange={e => setCustomRange({ ...customRange, to: e.target.value })}
                  className="border px-3 py-2 rounded focus:ring-2 focus:ring-blue-500 focus:border-blue-500"
                />
              </div>
              {(customRange.from || customRange.to) && (
                <button
                  onClick={() => setCustomRange({ from: "", to: "" })}
                  className="text-sm text-gray-500 hover:text-gray-700"
                >
                  Clear Dates
                </button>
              )}
            </div>
          )}
          <div className="mt-2 text-sm text-gray-500">
            {filter !== "All" && (
              <span>
                Showing data for: {" "}
                {filter === "Custom"
                  ? (customRange.from && customRange.to
                    ? `${format(new Date(customRange.from), 'MMM dd, yyyy')} to ${format(new Date(customRange.to), 'MMM dd, yyyy')}`
                    : "Select both dates")
                  : filter === "Day"
                    ? format(new Date(), 'MMMM dd, yyyy')
                    : filter === "Week"
                      ? `${format(startOfWeek(new Date(), { weekStartsOn: 0 }), 'MMM dd')} - ${format(endOfWeek(new Date(), { weekStartsOn: 0 }), 'MMM dd, yyyy')}`
                      : `${format(new Date(), 'MMMM yyyy')}`
                }
              </span>
            )}
          </div>
        </div>

        {/* Summary Cards */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-6">
          <div className="bg-gradient-to-br from-indigo-50 to-white p-6 rounded-xl shadow-lg border border-indigo-100 hover:shadow-xl transition-shadow duration-300">
            <div className="flex items-center justify-between mb-4">
              <div className="p-2 bg-indigo-100 rounded-lg">
                <svg xmlns="http://www.w3.org/2000/svg" className="h-6 w-6 text-indigo-600" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                  <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 8c-1.657 0-3 .895-3 2s1.343 2 3 2 3 .895 3 2-1.343 2-3 2m0-8c1.11 0 2.08.402 2.599 1M12 8V7m0 1v8m0 0v1m0-1c-1.11 0-2.08-.402-2.599-1M21 12a9 9 0 11-18 0 9 9 0 0118 0z" />
                </svg>
              </div>
            </div>
            <div className="space-y-2">
              <p className="text-sm font-medium text-indigo-600">Total Spending</p>
              <p className="text-3xl font-bold text-gray-800">{currencyFormatter(filteredExpenses.reduce((a, b) => a + b.amount, 0))}</p>
              <p className="text-sm text-indigo-500 font-medium">
                {filteredExpenses.length} transactions total
              </p>
            </div>
          </div>

          <div className="bg-gradient-to-br from-emerald-50 to-white p-6 rounded-xl shadow-lg border border-emerald-100 hover:shadow-xl transition-shadow duration-300">
            <div className="flex items-center justify-between mb-4">
              <div className="p-2 bg-emerald-100 rounded-lg">
                <svg xmlns="http://www.w3.org/2000/svg" className="h-6 w-6 text-emerald-600" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                  <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M16 11V7a4 4 0 00-8 0v4M5 9h14l1 12H4L5 9z" />
                </svg>
              </div>
            </div>
            <div className="space-y-2">
              <p className="text-sm font-medium text-emerald-600">Total Items Purchased</p>
              <p className="text-3xl font-bold text-gray-800">
                {filteredExpenses.reduce((sum, exp) => sum + exp.quantity, 0)}
              </p>
              <p className="text-sm text-emerald-500 font-medium">
                Across all transactions
              </p>
            </div>
          </div>

          <div className="bg-gradient-to-br from-violet-50 to-white p-6 rounded-xl shadow-lg border border-violet-100 hover:shadow-xl transition-shadow duration-300">
            <div className="flex items-center justify-between mb-4">
              <div className="p-2 bg-violet-100 rounded-lg">
                <svg xmlns="http://www.w3.org/2000/svg" className="h-6 w-6 text-violet-600" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                  <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M3 10h18M7 15h1m4 0h1m-7 4h12a3 3 0 003-3V8a3 3 0 00-3-3H6a3 3 0 00-3 3v8a3 3 0 003 3z" />
                </svg>
              </div>
            </div>
            <div className="space-y-2">
              <p className="text-sm font-medium text-violet-600">Most Used Payment</p>
              <p className="text-2xl font-bold text-gray-800 capitalize">
                {Object.entries(
                  filteredExpenses.reduce((acc, curr) => {
                    const method = curr.paymentMethod;
                    acc[method] = (acc[method] || 0) + 1;
                    return acc;
                  }, {})
                )
                  .sort((a, b) => b[1] - a[1])[0]?.[0]
                  .replace(/_/g, ' ') || "-"}
              </p>
              <p className="text-sm text-violet-500 font-medium">
                By number of transactions
              </p>
            </div>
          </div>

          <div className="bg-gradient-to-br from-amber-50 to-white p-6 rounded-xl shadow-lg border border-amber-100 hover:shadow-xl transition-shadow duration-300">
            <div className="flex items-center justify-between mb-4">
              <div className="p-2 bg-amber-100 rounded-lg">
                <svg xmlns="http://www.w3.org/2000/svg" className="h-6 w-6 text-amber-600" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                  <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M15 5v2m0 4v2m0 4v2M5 5a2 2 0 00-2 2v3a2 2 0 110 4v3a2 2 0 002 2h14a2 2 0 002-2v-3a2 2 0 110-4V7a2 2 0 00-2-2H5z" />
                </svg>
              </div>
            </div>
            <div className="space-y-2">
              <p className="text-sm font-medium text-amber-600">Voucher Usage</p>
              <p className="text-3xl font-bold text-gray-800">
                {filteredExpenses.filter(e => e.voucherCode !== "-").length}
              </p>
              <p className="text-sm text-amber-500 font-medium">
                Out of {filteredExpenses.length} transactions
              </p>
            </div>
          </div>
        </div>

        {/* Charts */}
        <div className="grid grid-cols-1 md:grid-cols-2 gap-6 mt-6">
          <div className="bg-white p-6 rounded-lg shadow-sm border border-gray-100">
            <div className="flex justify-between items-center mb-4">
              <h2 className="text-lg font-semibold">Spending Trend</h2>
              {selectedDate && (
                <button
                  onClick={() => setSelectedDate(null)}
                  className="text-sm text-gray-500 hover:text-gray-700"
                >
                  Clear Selection
                </button>
              )}
            </div>
            <p className="text-sm text-gray-500 mb-4">Click on any data point to see detailed information</p>
            {selectedDate && (
              <DetailsPopup
                title={`Details for ${selectedDate}`}
                details={getDateDetails(selectedDate)}
              />
            )}
            <ResponsiveContainer width="100%" height={300}>
              <LineChart data={lineData}>
                <CartesianGrid strokeDasharray="3 3" />
                <XAxis dataKey="date" />
                <YAxis />
                <Tooltip formatter={value => currencyFormatter(value)} />
                <Line
                  type="monotone"
                  dataKey="amount"
                  stroke="#4f46e5"
                  strokeWidth={2}
                  onClick={(data) => setSelectedDate(data.date)}
                  style={{ cursor: 'pointer' }}
                />
              </LineChart>
            </ResponsiveContainer>
          </div>

          <div className="bg-white p-6 rounded-lg shadow-sm border border-gray-100">
            <div className="flex flex-col">
              <div className="flex justify-between items-center mb-6">
                <h2 className="text-xl font-semibold text-gray-800">Payment Method Analysis</h2>
                <div className="flex rounded-lg bg-gray-100 p-1">
                  <button
                    onClick={() => setPaymentView('transactions')}
                    className={`px-4 py-2 text-sm rounded-lg transition-all ${paymentView === 'transactions'
                        ? 'bg-blue-600 text-white shadow-sm'
                        : 'text-gray-600 hover:text-gray-800'
                      }`}
                  >
                    Transactions
                  </button>
                  <button
                    onClick={() => setPaymentView('amount')}
                    className={`px-4 py-2 text-sm rounded-lg transition-all ${paymentView === 'amount'
                        ? 'bg-blue-600 text-white shadow-sm'
                        : 'text-gray-600 hover:text-gray-800'
                      }`}
                  >
                    Amount
                  </button>
                  <button
                    onClick={() => setPaymentView('quantity')}
                    className={`px-4 py-2 text-sm rounded-lg transition-all ${paymentView === 'quantity'
                        ? 'bg-blue-600 text-white shadow-sm'
                        : 'text-gray-600 hover:text-gray-800'
                      }`}
                  >
                    Quantity
                  </button>
                </div>
              </div>

              {/* Payment Method Stats Cards */}
              <div className="grid grid-cols-1 gap-6 mb-6">
                {Object.entries(
                  filteredExpenses.reduce((acc, curr) => {
                    const method = curr.paymentMethod.replace(/_/g, ' ');
                    if (!acc[method]) {
                      acc[method] = {
                        transactions: 0,
                        amount: 0,
                        quantity: 0,
                        vouchers: 0
                      };
                    }
                    acc[method].transactions += 1;
                    acc[method].amount += curr.amount;
                    acc[method].quantity += curr.quantity;
                    if (curr.voucherCode !== "-") acc[method].vouchers += 1;
                    return acc;
                  }, {})
                ).map(([method, stats]) => (
                  <div
                    key={method}
                    className="bg-white rounded-lg p-6"
                  >
                    <h3 className="text-xl font-semibold mb-6 text-gray-800">{method}</h3>
                    <div className="grid grid-cols-2 gap-y-6 gap-x-12">
                      <div>
                        <p className="text-gray-500 text-sm mb-1">Total Amount</p>
                        <p className="text-xl font-semibold text-gray-900">{currencyFormatter(stats.amount)}</p>
                      </div>
                      <div>
                        <p className="text-gray-500 text-sm mb-1">Total Quantity</p>
                        <p className="text-xl font-semibold text-gray-900">{stats.quantity}</p>
                      </div>
                      <div>
                        <p className="text-gray-500 text-sm mb-1">Vouchers Used</p>
                        <p className="text-xl font-semibold text-gray-900">{stats.vouchers}</p>
                      </div>
                      <div>
                        <p className="text-gray-500 text-sm mb-1">Transactions</p>
                        <p className="text-xl font-semibold text-gray-900">{stats.transactions}</p>
                      </div>
                    </div>
                  </div>
                ))}
              </div>

              <ResponsiveContainer width="100%" height={400}>
                <PieChart>
                  <Pie
                    data={Object.entries(filteredExpenses.reduce((acc, curr) => {
                      const method = curr.paymentMethod.replace(/_/g, ' ');
                      if (!acc[method]) {
                        acc[method] = {
                          transactions: 0,
                          amount: 0,
                          quantity: 0
                        };
                      }
                      acc[method].transactions += 1;
                      acc[method].amount += curr.amount;
                      acc[method].quantity += curr.quantity;
                      return acc;
                    }, {})).map(([name, value]) => ({
                      name,
                      value: paymentView === 'amount' ? value.amount :
                        paymentView === 'quantity' ? value.quantity :
                          value.transactions
                    }))}
                    dataKey="value"
                    nameKey="name"
                    outerRadius={160}
                    innerRadius={80}
                    paddingAngle={2}
                  >
                    {barData.map((entry, index) => (
                      <Cell
                        key={index}
                        fill={COLORS[index % COLORS.length]}
                      />
                    ))}
                  </Pie>
                  <Tooltip
                    formatter={(value, name) => {
                      if (paymentView === 'amount') return [currencyFormatter(value), name];
                      if (paymentView === 'quantity') return [`${value} items`, name];
                      return [`${value} transactions`, name];
                    }}
                  />
                  <Legend />
                </PieChart>
              </ResponsiveContainer>
            </div>
          </div>
        </div>

        {/* Quantity Analysis Section */}
        <div className="bg-white p-6 rounded-lg shadow-sm border border-gray-100 mt-6">
          <h2 className="text-lg font-semibold mb-6">Quantity Analysis</h2>

          {/* Total Quantity Stats */}
          <div className="mb-6">
            <div className="p-4 bg-blue-50 rounded-lg">
              <p className="text-sm text-blue-600 mb-1">Total Quantity</p>
              <p className="text-2xl font-bold text-blue-700">{quantityStats.total}</p>
              <p className="text-xs text-blue-500 mt-1">All items purchased</p>
            </div>
          </div>

          {/* Quantity Analysis Charts */}
          <div className="grid grid-cols-1 gap-6">
            {/* Quantity Distribution */}
            <div>
              <h3 className="text-md font-semibold mb-4">Order Quantity Distribution</h3>
              <div className="grid grid-cols-1 lg:grid-cols-3 gap-6 mb-6">
                {quantityData.map((data, index) => (
                  <div key={data.name} className={`p-6 rounded-lg ${index === 0 ? 'bg-blue-50' :
                    index === 1 ? 'bg-purple-50' :
                      'bg-green-50'
                    }`}>
                    <h4 className={`text-lg font-semibold mb-2 ${index === 0 ? 'text-blue-700' :
                      index === 1 ? 'text-purple-700' :
                        'text-green-700'
                      }`}>{data.name}</h4>
                    <div className="grid grid-cols-2 gap-4">
                      <div>
                        <p className={`text-sm ${index === 0 ? 'text-blue-600' :
                          index === 1 ? 'text-purple-600' :
                            'text-green-600'
                          }`}>Orders</p>
                        <p className="text-2xl font-bold">{data.count}</p>
                      </div>
                      <div>
                        <p className={`text-sm ${index === 0 ? 'text-blue-600' :
                          index === 1 ? 'text-purple-600' :
                            'text-green-600'
                          }`}>Total Amount</p>
                        <p className="text-lg font-semibold">{currencyFormatter(data.amount)}</p>
                      </div>
                    </div>
                  </div>
                ))}
              </div>

              <ResponsiveContainer width="100%" height={400}>
                <BarChart
                  data={quantityData}
                  margin={{ top: 20, right: 60, left: 30, bottom: 20 }}
                >
                  <CartesianGrid strokeDasharray="3 3" />
                  <XAxis
                    dataKey="name"
                    tick={{ fontSize: 12 }}
                    interval={0}
                    angle={0}
                    textAnchor="middle"
                  />
                  <YAxis yAxisId="left" orientation="left" label={{ value: 'Number of Orders', angle: -90, position: 'insideLeft' }} />
                  <YAxis yAxisId="right" orientation="right" label={{ value: 'Total Amount (₹)', angle: 90, position: 'insideRight' }} />
                  <Tooltip
                    formatter={(value, name, props) => {
                      if (props.dataKey === 'count') return [`${value} orders`, 'Orders'];
                      if (props.dataKey === 'amount') return [currencyFormatter(value), 'Amount'];
                    }}
                  />
                  <Legend wrapperStyle={{ paddingTop: 20 }} />
                  <Bar yAxisId="left" dataKey="count" name="Number of Orders" fill="#8884d8" radius={[4, 4, 0, 0]} />
                  <Bar yAxisId="right" dataKey="amount" name="Total Amount" fill="#82ca9d" radius={[4, 4, 0, 0]} />
                </BarChart>
              </ResponsiveContainer>
            </div>
          </div>
        </div>

        {/* Detailed Transactions Table */}
        <div className="bg-white p-6 rounded-lg shadow-sm border border-gray-100 mt-6">
          <div className="flex justify-between items-center mb-4">
            <h2 className="text-lg font-semibold">Transaction Details</h2>
            <div className="text-sm text-gray-500">
              Showing {filteredExpenses.length} transactions
            </div>
          </div>

          <div className="overflow-x-auto">
            <table className="min-w-full divide-y divide-gray-200">
              <thead className="bg-gray-50">
                <tr>
                  <th className="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Date & Time</th>
                  <th className="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Amount</th>
                  <th className="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Order ID</th>
                  <th className="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Payment ID</th>
                  <th className="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Payment Method</th>
                  <th className="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Quantity</th>
                  <th className="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Status</th>
                  <th className="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Voucher Code</th>
                </tr>
              </thead>
              <tbody className="bg-white divide-y divide-gray-200">
                {filteredExpenses
                  .sort((a, b) => new Date(b.date) - new Date(a.date))
                  .map((expense, index) => (
                    <tr key={expense.orderId} className={index % 2 === 0 ? 'bg-white' : 'bg-gray-50'}>
                      <td className="px-6 py-4 whitespace-nowrap text-sm text-gray-900">
                        {format(parseISO(expense.date), 'dd MMM yyyy HH:mm')}
                      </td>
                      <td className="px-6 py-4 whitespace-nowrap text-sm font-medium text-gray-900">
                        {currencyFormatter(expense.amount)}
                      </td>
                      <td className="px-6 py-4 whitespace-nowrap text-sm text-gray-500">
                        {expense.orderId}
                      </td>
                      <td className="px-6 py-4 whitespace-nowrap text-sm text-gray-500">
                        {expense.paymentId}
                      </td>
                      <td className="px-6 py-4 whitespace-nowrap text-sm text-gray-900 capitalize">
                        {expense.paymentMethod.replace(/_/g, ' ')}
                      </td>
                      <td className="px-6 py-4 whitespace-nowrap text-sm text-gray-900 text-center">
                        {expense.quantity}
                      </td>
                      <td className="px-6 py-4 whitespace-nowrap text-sm">
                        <span className={`px-2 inline-flex text-xs leading-5 font-semibold rounded-full 
                        ${expense.status === 'completed' ? 'bg-green-100 text-green-800' : 'bg-yellow-100 text-yellow-800'}`}>
                          {expense.status}
                        </span>
                      </td>
                      <td className="px-6 py-4 whitespace-nowrap text-sm text-gray-900">
                        {expense.voucherCode}
                      </td>
                    </tr>
                  ))}
              </tbody>
            </table>
          </div>
        </div>

      </div>
    </div>
  );
}
