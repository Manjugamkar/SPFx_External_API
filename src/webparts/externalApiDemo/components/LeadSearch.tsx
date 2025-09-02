import * as React from 'react';
import { useState } from 'react';
import { HttpClient, HttpClientResponse } from '@microsoft/sp-http';
import { ILeadSearchProps } from './ILeadSearchProps';
import jsPDF from 'jspdf';

const LeadSearch: React.FC<ILeadSearchProps> = (props) => {
  const [name, setName] = useState<string>('');
  const [lead, setLead] = useState<any>(null);
  const [loading, setLoading] = useState<boolean>(false);
  const [error, setError] = useState<string>('');

  const interestRate = 0.05;

  const handleSearch = async (): Promise<void> => {
    if (!name.trim()) {
      setError('Please enter a valid name.');
      setLead(null);
      return;
    }

    setLoading(true);
    setError('');
    setLead(null);

    try {
      const response: HttpClientResponse = await props.context.httpClient.get(
        `http://localhost:5286/api/Lead/byname/${encodeURIComponent(name.trim())}`,
        HttpClient.configurations.v1
      );

      if (!response.ok) {
        throw new Error(`Error: ${response.statusText}`);
      }

      const data = await response.json();
      setLead(data);
    } catch (err) {
      setError('Lead not found or server error.');
      setLead(null);
    } finally {
      setLoading(false);
    }
  };

  const calculateMaturityAmount = (sumAssured: number, term: number): number => {
    return sumAssured + (sumAssured * interestRate * term);
  };

  const generatePDF = (): void => {
    if (!lead) return;

    const maturityAmount = calculateMaturityAmount(lead.sumAssured, lead.termOfInsurance);

    const doc = new jsPDF();
    doc.setFontSize(18);
    doc.text('Lead Details', 14, 22);
    doc.setFontSize(12);

    doc.text(`ID: ${lead.id}`, 14, 32);
    doc.text(`Name: ${lead.firstName} ${lead.lastName}`, 14, 40);
    doc.text(`DOB: ${new Date(lead.dob).toLocaleDateString()}`, 14, 48);
    doc.text(`Gender: ${lead.gender}`, 14, 56);
    doc.text(`Mother&apos;s Name: ${lead.motherName || 'N/A'}`, 14, 64);
    doc.text(`Medical Conditions: ${lead.hasMedicalConditions}`, 14, 72);
    doc.text(`Household Size: ${lead.householdSize}`, 14, 80);
    doc.text(`Household Income: ₹${lead.estimatedHouseholdIncome}`, 14, 88);
    doc.text(`Life Events: ${lead.lifeEvents}`, 14, 96);
    doc.text(`Address: ${lead.address}`, 14, 104);
    doc.text(`Zip Code: ${lead.zipCode}`, 14, 112);
    doc.text(`Phone: ${lead.phoneNumber}`, 14, 120);
    doc.text(`Insurance Type: ${lead.insuranceType}`, 14, 128);
    doc.text(`Term: ${lead.termOfInsurance} years`, 14, 136);
    doc.text(`Sum Assured: ₹${lead.sumAssured}`, 14, 144);
    doc.text(`Maturity Amount: ₹${maturityAmount.toFixed(2)}`, 14, 152);

    doc.save(`LeadDetails_${lead.id}.pdf`);
  };

  return (
    <div>
      <input
        type="text"
        value={name}
        onChange={e => setName(e.target.value)}
        onKeyDown={e => { if (e.key === 'Enter') void handleSearch(); }}
        placeholder="Enter Full Name"
        style={{ padding: '8px', width: '70%' }}
      />
      <button onClick={() => void handleSearch()} style={{ marginLeft: '10px' }}>
        View Details
      </button>

      {loading && <p>Loading...</p>}
      {error && <p style={{ color: 'red' }}>{error}</p>}

      {lead && (
        <div style={{ marginTop: '20px', padding: '20px', border: '1px solid #ccc', background: '#fff' }}>
          <h3>Lead Details (ID: {lead.id})</h3>
          <p><strong>Name:</strong> {lead.firstName} {lead.lastName}</p>
          <p><strong>DOB:</strong> {new Date(lead.dob).toLocaleDateString()}</p>
          <p><strong>Gender:</strong> {lead.gender}</p>
          <p><strong>Mother&apos;s Name:</strong> {lead.motherName || 'N/A'}</p>
          <p><strong>Medical Conditions:</strong> {lead.hasMedicalConditions}</p>
          <p><strong>Household Size:</strong> {lead.householdSize}</p>
          <p><strong>Income:</strong> ₹{lead.estimatedHouseholdIncome}</p>
          <p><strong>Life Events:</strong> {lead.lifeEvents}</p>
          <p><strong>Address:</strong> {lead.address}</p>
          <p><strong>Zip Code:</strong> {lead.zipCode}</p>
          <p><strong>Phone:</strong> {lead.phoneNumber}</p>
          <p><strong>Insurance Type:</strong> {lead.insuranceType}</p>
          <p><strong>Term:</strong> {lead.termOfInsurance} years</p>
          <p><strong>Sum Assured:</strong> ₹{lead.sumAssured}</p>
          <p><strong>Maturity Amount:</strong> ₹{calculateMaturityAmount(lead.sumAssured, lead.termOfInsurance).toFixed(2)}</p>

          <button style={{ marginTop: '10px' }} onClick={generatePDF}>
            Download PDF
          </button>
        </div>
      )}
    </div>
  );
};

export default LeadSearch;
