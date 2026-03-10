import { useState, useEffect } from 'react';
import TaskScreen from './TaskScreen';
import { AN_ProjectsService } from './generated/services/AN_ProjectsService';
import type { AN_ProjectsRead, AN_ProjectsWrite } from './generated/models/AN_ProjectsModel';
import { initialize } from '@pa-client/power-code-sdk/lib/Lifecycle';

type StatusOption = {
  "@odata.type": string;
  Value: string;
  Id: number;
};

const getStatusClass = (statusValue: string | undefined): string => {
  if (!statusValue) return 'status-unknown';
  const statusLower = statusValue.toLowerCase();
  
  // Map English status names to CSS classes
  const statusMap: { [key: string]: string } = {
    'planned': 'status-planned',
    'active': 'status-active',
    'completed': 'status-completed',
    'closed': 'status-closed',
  };
  
  return statusMap[statusLower] || 'status-unknown';
};

export default function App() {
  const [currentScreen, setCurrentScreen] = useState<'projects' | 'tasks'>('projects');
  const [selectedProject, setSelectedProject] = useState<AN_ProjectsRead | null>(null);
  const [projects, setProjects] = useState<AN_ProjectsRead[]>([]);
  const [statuses, setStatuses] = useState<StatusOption[]>([]);
  const [loading, setLoading] = useState(true);
  const [showForm, setShowForm] = useState(false);
  const [editingProject, setEditingProject] = useState<AN_ProjectsRead | null>(null);
  const [showDeleteConfirm, setShowDeleteConfirm] = useState(false);
  const [projectToDelete, setProjectToDelete] = useState<number | null>(null);
  const [selectedStatusId, setSelectedStatusId] = useState<number | null>(null);
  const [formData, setFormData] = useState<Partial<AN_ProjectsWrite>>({
    Title: '',
    Description: '',
    StartDate: '',
    EndDate: '',
  });

  useEffect(() => {
    const initializeAndFetch = async () => {
      try {
        console.log('Initializing SDK before fetching data...');
        await initialize();
        console.log('SDK initialized, now fetching data...');
        
        await Promise.all([
          fetchProjects(),
          fetchStatuses()
        ]);
      } catch (error) {
        console.error('Error during initialization:', error);
        setLoading(false);
      }
    };
    
    initializeAndFetch();
  }, []);

  const fetchProjects = async () => {
    console.log('Starting to fetch projects from API...');
    try {
      const result = await AN_ProjectsService.getAll();
      console.log('Fetch result:', result);
      if (result && result.data) {
        setProjects(result.data || []);
        console.log('Projects loaded:', (result.data as any[])?.length || 0);
      } else {
        setProjects([]);
        console.log('Failed to fetch projects, result:', result);
      }
    } catch (error) {
      console.error('Error fetching projects:', error);
      setProjects([]);
    } finally {
      setLoading(false);
      console.log('Loading set to false');
    }
  };

  const fetchStatuses = async () => {
    console.log('Fetching statuses from API...');
    try {
      const result = await AN_ProjectsService.getReferencedEntity('', 'Statut');
      console.log('Statuses result:', result);
      if (result && result.data && (result.data as any).value && Array.isArray((result.data as any).value)) {
        const statusList = (result.data as any).value as StatusOption[];
        setStatuses(statusList || []);
        console.log('Statuses loaded:', statusList);
        statusList.forEach((s, idx) => console.log(`  [${idx}] Value="${s.Value}", Id=${s.Id}`));
      } else {
        console.log('Statuses not in expected format:', result);
      }
    } catch (error) {
      console.error('Error fetching statuses:', error);
    }
  };

  const handleAdd = () => {
    setEditingProject(null);
    setFormData({ Title: '', Description: '', StartDate: '', EndDate: '' });
    setSelectedStatusId(null);
    setShowForm(true);
  };

  const handleEdit = (project: AN_ProjectsRead) => {
    setEditingProject(project);
    setFormData({
      Title: project.Title || '',
      Description: project.Description || '',
      StartDate: project.StartDate || '',
      EndDate: project.EndDate || '',
    });
    const statusId = statuses.find(s => s.Value === project.Statut?.Value)?.Id || null;
    setSelectedStatusId(statusId);
    setShowForm(true);
  };

  const handleDelete = (id: number) => {
    setProjectToDelete(id);
    setShowDeleteConfirm(true);
  };

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    try {
      // Version restaurée : on envoie Statut comme string (ancienne logique)
      const dataToSave: any = { ...formData };
      if (selectedStatusId !== null) {
        // Trouver la valeur du statut à partir de l'ID sélectionné
        const selectedStatus = statuses.find(s => s.Id === selectedStatusId);
        if (selectedStatus) {
          dataToSave["Statut"] = selectedStatus.Value;
        }
      }
      console.log('=== SUBMIT DEBUG ===');
      console.log('selectedStatusId:', selectedStatusId);
      console.log('Full dataToSave:', dataToSave);
      console.log('Keys in dataToSave:', Object.keys(dataToSave));

      if (editingProject) {
        console.log('>>> Updating project with ID:', editingProject.ID);
        const result = await AN_ProjectsService.update(editingProject.ID!.toString(), dataToSave);
        console.log('Update result.success:', result.success);
        console.log('Update result.error:', result.error);
        if (result.success) {
          setProjects(projects.map(p => p.ID === editingProject.ID ? result.data! : p));
          console.log('✓ Project updated successfully');
        } else {
          console.log('✗ Update failed');
        }
      } else {
        console.log('>>> Creating new project');
        const result = await AN_ProjectsService.create(dataToSave);
        console.log('Create result.success:', result.success);
        console.log('Create result.error:', result.error);
        if (result.success) {
          setProjects([...projects, result.data!]);
          console.log('✓ Project created successfully');
        } else {
          console.log('✗ Create failed');
        }
      }
      setShowForm(false);
      setFormData({ Title: '', Description: '', StartDate: '', EndDate: '' });
      setSelectedStatusId(null);
      setEditingProject(null);
    } catch (error) {
      console.error('❌ EXCEPTION in handleSubmit:', error);
    }
  };

  const confirmDelete = async () => {
    if (projectToDelete) {
      try {
        await AN_ProjectsService.delete(projectToDelete.toString());
        setProjects(projects.filter(p => p.ID !== projectToDelete));
      } catch (error) {
        console.error('Error deleting project:', error);
      }
    }
    setShowDeleteConfirm(false);
    setProjectToDelete(null);
  };

  const cancelDelete = () => {
    setShowDeleteConfirm(false);
    setProjectToDelete(null);
  };

  const handleCancel = () => {
    setShowForm(false);
    setEditingProject(null);
    setFormData({ Title: '', Description: '', StartDate: '', EndDate: '' });
    setSelectedStatusId(null);
  };

  if (loading) return <div className="loading">Loading projects...</div>;
  if (currentScreen === 'tasks' && selectedProject) {
    return (
      <div className="app">
        <header className="header">
          <div className="header-content">
            <h1>Tasks - {selectedProject.Title}</h1>
            <button className="back-btn" onClick={() => { setCurrentScreen('projects'); setSelectedProject(null); }}>← Back to Projects</button>
          </div>
        </header>
        <main className="container">
          <TaskScreen projectId={selectedProject.ID!} />
        </main>
      </div>
    );
  }

  return (
    <div className="app">

      <header className="header">
        <h1>Project Manager</h1>
      </header>

      <main className="container">
        <div className="card">
          <button onClick={handleAdd} className="add-btn">Add New Project</button>

          {showForm && (
            <form onSubmit={handleSubmit} className="project-form">
              <input
                type="text"
                placeholder="Project Title"
                value={formData.Title}
                onChange={(e) => setFormData({ ...formData, Title: e.target.value })}
                required
              />
              <textarea
                placeholder="Description"
                value={formData.Description}
                onChange={(e) => setFormData({ ...formData, Description: e.target.value })}
                rows={3}
              />
              <select
                value={selectedStatusId || ''}
                onChange={(e) => setSelectedStatusId(e.target.value ? Number(e.target.value) : null)}
                required
              >
                <option value="">Select Status</option>
                {statuses.map(s => <option key={s.Id} value={s.Id}>{s.Value}</option>)}
              </select>
              <input
                type="date"
                value={formData.StartDate}
                onChange={(e) => setFormData({ ...formData, StartDate: e.target.value })}
                required
              />
              <input
                type="date"
                value={formData.EndDate}
                onChange={(e) => setFormData({ ...formData, EndDate: e.target.value })}
              />
              <div className="form-buttons">
                <button type="submit" className="submit-btn">{editingProject ? 'Update Project' : 'Add Project'}</button>
                <button type="button" onClick={handleCancel} className="cancel-btn">Cancel</button>
              </div>
            </form>
          )}

          <div className="project-list">
            {projects.length === 0 ? (
              <p className="no-projects">No projects yet. Add your first project!</p>
            ) : (
              projects.map(project => (
                <div key={project.ID} className="project-item">
                  <h3>{project.Title}</h3>
                  <p className="description">{project.Description}</p>
                  <div className="project-details">
                    <span className={`status ${getStatusClass(project.Statut?.Value)}`}>{project.Statut?.Value || 'Unknown'}</span>
                    <span className="dates">Start: {new Date(project.StartDate).toLocaleDateString()}</span>
                    {project.EndDate && <span className="dates">End: {new Date(project.EndDate).toLocaleDateString()}</span>}
                  </div>
                  <div className="project-actions">
                    <button onClick={() => handleEdit(project)} className="edit-btn">Edit</button>
                    <button onClick={() => handleDelete(project.ID!)} className="delete-btn">Delete</button>
                    <button onClick={() => { setSelectedProject(project); setCurrentScreen('tasks'); }} className="view-tasks-btn">View Tasks</button>
                  </div>
                </div>
              ))
            )}
          </div>
        </div>
      </main>

      {showDeleteConfirm && (
        <div className="modal-overlay">
          <div className="modal">
            <h3>Confirmer la suppression</h3>
            <p>Êtes-vous sûr de vouloir supprimer ce projet ? Cette action est irréversible.</p>
            <div className="modal-buttons">
              <button onClick={cancelDelete} className="cancel-btn">Annuler</button>
              <button onClick={confirmDelete} className="delete-confirm-btn">Supprimer</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}