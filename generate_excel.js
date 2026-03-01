import * as XLSX from 'xlsx';

// Mock data structures
const artworksData = [
    { id: 1, title: 'The Silent Conversation', artist: 'Neha Sharma', dimensions: '36 × 48 in', price: 125000, category: 'Painting', image: 'https://images.unsplash.com/photo-1579783902614-a3fb3927b6a5?auto=format&fit=crop&q=80&w=800' },
    { id: 2, title: 'Urban Geometry II', artist: 'Vikram Singh', dimensions: '24 × 24 in', price: 85000, category: 'Mixed Media', image: 'https://images.unsplash.com/photo-1549887552-cb1071d3e5ca?auto=format&fit=crop&q=80&w=800' },
    { id: 3, title: 'Monsoon Memories', artist: 'Priya Patel', dimensions: '48 × 60 in', price: 350000, category: 'Painting', image: 'https://images.unsplash.com/photo-1574567104925-540292723f5b?auto=format&fit=crop&q=80&w=800' },
    { id: 4, title: 'Echoes of the Past', artist: 'Amit Kumar', dimensions: '30 × 40 in', price: 45000, category: 'Drawing', image: 'https://images.unsplash.com/photo-1510126749870-13ad81e626e3?auto=format&fit=crop&q=80&w=800' },
    { id: 5, title: 'Abstract Elements', artist: 'Anish Kapoor', dimensions: '40 × 40 in', price: 500000, category: 'Sculpture', image: 'https://images.unsplash.com/photo-1551187893-ffb721e548cc?auto=format&fit=crop&q=80&w=800' },
    { id: 6, title: 'Divine Intervention', artist: 'Subodh Gupta', dimensions: '60 × 60 in', price: 800000, category: 'Mixed Media', image: 'https://images.unsplash.com/photo-1582561424760-0321d686915e?auto=format&fit=crop&q=80&w=800' },
    { id: 7, title: 'Nature\'s Symphony', artist: 'Bharti Kher', dimensions: '48 × 48 in', price: 420000, category: 'Painting', image: 'https://images.unsplash.com/photo-1543857778-c4a1a3e0b2eb?auto=format&fit=crop&q=80&w=800' },
    { id: 8, title: 'Whispering Winds', artist: 'Ayesha Green', dimensions: '24 × 36 in', price: 65000, category: 'Painting', image: 'https://images.unsplash.com/photo-1573521193826-58c7dc2e13e3?auto=format&fit=crop&q=80&w=800' },
    { id: 9, title: 'From Nothing', artist: 'Yuvan Bothysathuvar', dimensions: '72 × 72 in', price: 1500000, category: 'Mixed Media', image: 'https://images.unsplash.com/photo-1605721911519-3dfeb3be25e7?auto=format&fit=crop&q=80&w=800' },
    { id: 10, title: 'Mask', artist: 'Yuvan Bothysathuvar', dimensions: '48 × 48 in', price: 800000, category: 'Collage', image: 'https://images.unsplash.com/photo-1513364776144-60967b0f800f?auto=format&fit=crop&q=80&w=800' },
    { id: 11, title: 'Dilemma', artist: 'Yuvan Bothysathuvar', dimensions: '60 × 80 in', price: 1200000, category: 'Mixed Media', image: 'https://images.unsplash.com/photo-1541961017774-22349e4a1262?auto=format&fit=crop&q=80&w=800' },
    { id: 12, title: 'Similar', artist: 'Yuvan Bothysathuvar', dimensions: '36 × 36 in', price: 500000, category: 'Collage', image: 'https://images.unsplash.com/photo-1501472312651-726afe119ff1?auto=format&fit=crop&q=80&w=800' },
    { id: 13, title: 'Plural', artist: 'Yuvan Bothysathuvar', dimensions: '24 × 36 in', price: 350000, category: 'Painting', image: 'https://images.unsplash.com/photo-1578301978018-3005759f48f7?auto=format&fit=crop&q=80&w=800' },
    { id: 14, title: 'Ascent', artist: 'Yuvan Bothysathuvar', dimensions: '40 × 60 in', price: 900000, category: 'Mixed Media', image: 'https://images.unsplash.com/photo-1543857778-c4a1a3e0b2eb?auto=format&fit=crop&q=80&w=800' }
];

const artistsData = [
    { id: '101', name: 'Sandilya Theuerkauf', tier: 'Exclusive', imageURL: 'https://images.unsplash.com/photo-1544005313-94ddf0286df2?auto=format&fit=crop&q=80&w=600', portraitImage: 'https://images.unsplash.com/photo-1544005313-94ddf0286df2?auto=format&fit=crop&q=80&w=600', bannerImage: 'https://images.unsplash.com/photo-1507608616759-54f48f0af0ee?auto=format&fit=crop&q=80&w=1600' },
    { id: '102', name: 'Meenal Singh', tier: 'Exclusive', imageURL: 'https://images.unsplash.com/photo-1506794778202-cad84cf45f1d?auto=format&fit=crop&q=80&w=600', portraitImage: 'https://images.unsplash.com/photo-1506794778202-cad84cf45f1d?auto=format&fit=crop&q=80&w=600', bannerImage: 'https://images.unsplash.com/photo-1493246507139-91e8fad9978e?auto=format&fit=crop&q=80&w=1600' },
    { id: '103', name: 'Naina Maithani', tier: 'Exclusive', imageURL: 'https://images.unsplash.com/photo-1534528741775-53994a69daeb?auto=format&fit=crop&q=80&w=600', portraitImage: 'https://images.unsplash.com/photo-1534528741775-53994a69daeb?auto=format&fit=crop&q=80&w=600', bannerImage: 'https://images.unsplash.com/photo-1532298229144-0ec0c57515c7?auto=format&fit=crop&q=80&w=1600' },
    { id: '104', name: 'Gurusiddappa G E', tier: 'Exclusive', imageURL: 'https://images.unsplash.com/photo-1507003211169-0a1dd7228f2d?auto=format&fit=crop&q=80&w=600', portraitImage: 'https://images.unsplash.com/photo-1507003211169-0a1dd7228f2d?auto=format&fit=crop&q=80&w=600', bannerImage: 'https://images.unsplash.com/photo-1518991669955-9c7e78ec80ca?auto=format&fit=crop&q=80&w=1600' },
    { id: '201', name: 'Priyanka Aelay', tier: 'Featured', imageURL: 'https://images.unsplash.com/photo-1510172951991-856a654063f9?auto=format&fit=crop&q=80&w=600', portraitImage: 'https://images.unsplash.com/photo-1510172951991-856a654063f9?auto=format&fit=crop&q=80&w=600', bannerImage: 'https://images.unsplash.com/photo-1505909182942-e2f09aee3e89?auto=format&fit=crop&q=80&w=1600' },
    { id: '202', name: 'Yuvan Bothysathuvar', tier: 'Featured', imageURL: 'https://images.unsplash.com/photo-1502823403499-6ccfcf4fb453?auto=format&fit=crop&q=80&w=600', portraitImage: 'https://images.unsplash.com/photo-1502823403499-6ccfcf4fb453?auto=format&fit=crop&q=80&w=600', bannerImage: 'https://images.unsplash.com/photo-1498084063388-348e65860715?auto=format&fit=crop&q=80&w=1600' },
    { id: '203', name: 'Ganapati Hegde', tier: 'Featured', imageURL: 'https://images.unsplash.com/photo-1518991669955-9c7e78ec80ca?auto=format&fit=crop&q=80&w=600', portraitImage: 'https://images.unsplash.com/photo-1518991669955-9c7e78ec80ca?auto=format&fit=crop&q=80&w=600', bannerImage: 'https://images.unsplash.com/photo-1482160549825-59d1b23cb208?auto=format&fit=crop&q=80&w=1600' },
    { id: '204', name: 'Bhaskar Rao Botcha', tier: 'Featured', imageURL: 'https://images.unsplash.com/photo-1490260400179-d656f04fbe7d?auto=format&fit=crop&q=80&w=600', portraitImage: 'https://images.unsplash.com/photo-1490260400179-d656f04fbe7d?auto=format&fit=crop&q=80&w=600', bannerImage: 'https://images.unsplash.com/photo-1513279922550-250c2129b13a?auto=format&fit=crop&q=80&w=1600' },
    { id: '301', name: 'Meghana Kishore', tier: 'Launchpad', imageURL: 'https://images.unsplash.com/photo-1517849845537-4d257902454a?auto=format&fit=crop&q=80&w=600', portraitImage: 'https://images.unsplash.com/photo-1517849845537-4d257902454a?auto=format&fit=crop&q=80&w=600', bannerImage: 'https://images.unsplash.com/photo-1554147090-e1221a04a025?auto=format&fit=crop&q=80&w=1600' },
    { id: '302', name: 'Payal Rokade', tier: 'Launchpad', imageURL: 'https://images.unsplash.com/photo-1530268729831-4b0b9e170218?auto=format&fit=crop&q=80&w=600', portraitImage: 'https://images.unsplash.com/photo-1530268729831-4b0b9e170218?auto=format&fit=crop&q=80&w=600', bannerImage: 'https://images.unsplash.com/photo-1549887534-1541e9326642?auto=format&fit=crop&q=80&w=1600' },
    { id: '303', name: 'Puviyarasu Kannadasan', tier: 'Launchpad', imageURL: 'https://images.unsplash.com/photo-1513279922550-250c2129b13a?auto=format&fit=crop&q=80&w=600', portraitImage: 'https://images.unsplash.com/photo-1513279922550-250c2129b13a?auto=format&fit=crop&q=80&w=600', bannerImage: 'https://images.unsplash.com/photo-1460661419201-fd4cecdf8a8b?auto=format&fit=crop&q=80&w=1600' },
    { id: '304', name: 'Krisha Bhuva', tier: 'Launchpad', imageURL: 'https://images.unsplash.com/photo-1494790108377-be9c29b29330?auto=format&fit=crop&q=80&w=600', portraitImage: 'https://images.unsplash.com/photo-1494790108377-be9c29b29330?auto=format&fit=crop&q=80&w=600', bannerImage: 'https://images.unsplash.com/photo-1502823403499-6ccfcf4fb453?auto=format&fit=crop&q=80&w=1600' },
    { id: '401', name: 'Babu Xavier', tier: 'All', imageURL: 'https://images.unsplash.com/photo-1491349174775-aaaf10fbf4fd?auto=format&fit=crop&q=80&w=600', portraitImage: 'https://images.unsplash.com/photo-1491349174775-aaaf10fbf4fd?auto=format&fit=crop&q=80&w=600', bannerImage: 'https://images.unsplash.com/photo-1543857778-c4a1a3e0b2eb?auto=format&fit=crop&q=80&w=1600' },
    { id: '402', name: 'Bakula Nayak', tier: 'All', imageURL: 'https://images.unsplash.com/photo-1500917293891-ef795e70e1f6?auto=format&fit=crop&q=80&w=600', portraitImage: 'https://images.unsplash.com/photo-1500917293891-ef795e70e1f6?auto=format&fit=crop&q=80&w=600', bannerImage: 'https://images.unsplash.com/photo-1579762715459-5a068c289fda?auto=format&fit=crop&q=80&w=1600' },
    { id: '403', name: 'Basuki Dasgupta', tier: 'All', imageURL: 'https://images.unsplash.com/photo-1438761681033-6461ffad8d80?auto=format&fit=crop&q=80&w=600', portraitImage: 'https://images.unsplash.com/photo-1438761681033-6461ffad8d80?auto=format&fit=crop&q=80&w=600', bannerImage: 'https://images.unsplash.com/photo-1510126749870-13ad81e626e3?auto=format&fit=crop&q=80&w=1600' },
    { id: '404', name: 'Devika Sundar', tier: 'All', imageURL: 'https://images.unsplash.com/photo-1499952127939-9bbf5af6c51c?auto=format&fit=crop&q=80&w=600', portraitImage: 'https://images.unsplash.com/photo-1499952127939-9bbf5af6c51c?auto=format&fit=crop&q=80&w=600', bannerImage: 'https://images.unsplash.com/photo-1582561424760-0321d686915e?auto=format&fit=crop&q=80&w=1600' }
];

const exhibitionsData = [
    {
        id: 1,
        title: 'Shadows & Light',
        status: 'Current',
        dates: 'Oct 15 - Nov 30, 2026',
        artists: 'Neha Sharma, Vikram Singh',
        description: 'An exploration of duality through monochromatic masterpieces by leading conceptual artists. This exhibition questions the boundaries between presence and absence.',
        image: 'https://images.unsplash.com/photo-1536924430914-91f9e2041b83?auto=format&fit=crop&q=80&w=1000'
    },
    {
        id: 2,
        title: 'The New Wave: Emerging Voices',
        status: 'Upcoming',
        dates: 'Dec 10 - Jan 25, 2027',
        artists: 'Ayesha Green, Raul Sharma',
        description: 'Showcasing the next generation of creative minds shaping the future of Indian contemporary art. Focusing on multimedia installations and digital interventions.',
        image: 'https://images.unsplash.com/photo-1582561424760-0321d686915e?auto=format&fit=crop&q=80&w=1000'
    },
    {
        id: 3,
        title: 'Echoes of the Past',
        status: 'Past',
        dates: 'Aug 01 - Sep 15, 2026',
        artists: 'Amit Kumar, Priya Patel',
        description: 'A retrospective look at how historical narratives influence modern practice, featuring works that bridge millennia of cultural heritage with contemporary critique.',
        image: 'https://images.unsplash.com/photo-1510126749870-13ad81e626e3?auto=format&fit=crop&q=80&w=1000'
    }
];

// Create workbook
const wb = XLSX.utils.book_new();

// Add Worksheets
const wsArtworks = XLSX.utils.json_to_sheet(artworksData);
const wsArtists = XLSX.utils.json_to_sheet(artistsData);
const wsExhibitions = XLSX.utils.json_to_sheet(exhibitionsData);

XLSX.utils.book_append_sheet(wb, wsArtworks, 'Artworks');
XLSX.utils.book_append_sheet(wb, wsArtists, 'Artists');
XLSX.utils.book_append_sheet(wb, wsExhibitions, 'Exhibitions');

// Write to public folder
XLSX.writeFile(wb, './public/master_data.xlsx');
console.log('Successfully generated master_data.xlsx in public folder!');
