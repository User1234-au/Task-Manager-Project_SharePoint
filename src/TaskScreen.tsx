import React, { useEffect, useState } from 'react';
import { AN_TasksService } from './generated/services/AN_TasksService';
import { AN_CommentsService } from './generated/services/AN_CommentsService';
import { Office365UsersService } from './generated/services/Office365UsersService';
import type { AN_TasksRead, StatusValue, PriorityValue, ProjectValue, AssignToValue } from './generated/models/AN_TasksModel';
import type { AN_CommentsRead, TaskValue, Author0Value } from './generated/models/AN_CommentsModel';
import type { User } from './generated/models/Office365UsersModel';

interface TaskScreenProps {
  projectId: number;
}

interface TaskForm {
  Title: string;
  Description: string;
  DueDate: string;
  Status: StatusValue | undefined;
  Priority: PriorityValue | undefined;
  AssignTo: AssignToValue | undefined;
  Project: ProjectValue | undefined;
}

export default function TaskScreen({ projectId }: TaskScreenProps) {
  const [tasks, setTasks] = useState<AN_TasksRead[]>([]);
  const [selectedTask, setSelectedTask] = useState<AN_TasksRead | null>(null);
  const [comments, setComments] = useState<AN_CommentsRead[]>([]);
  const [statuses, setStatuses] = useState<StatusValue[]>([]);
  const [priorities, setPriorities] = useState<PriorityValue[]>([]);
  const [assignToUsers, setAssignToUsers] = useState<User[]>([]);
  const [assignToSearch, setAssignToSearch] = useState('');
  const [editingComment, setEditingComment] = useState<AN_CommentsRead | null>(null);
  
  const [taskForm, setTaskForm] = useState<TaskForm>({
    Title: '',
    Description: '',
    DueDate: '',
    Status: undefined,
    Priority: undefined,
    AssignTo: undefined,
    Project: undefined,
  });
  
  const [commentText, setCommentText] = useState('');
  const [showTaskForm, setShowTaskForm] = useState(false);
  const [editingTask, setEditingTask] = useState<AN_TasksRead | null>(null);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [showDeleteConfirm, setShowDeleteConfirm] = useState<{ type: 'task' | 'comment', id: number, title: string } | null>(null);
  const [currentUser, setCurrentUser] = useState<Author0Value | null>(null);

  useEffect(() => {
    initializeScreen();
  }, [projectId]);

  useEffect(() => {
    if (selectedTask) {
      fetchComments(selectedTask.ID!);
    } else {
      setComments([]);
    }
  }, [selectedTask]);

  async function initializeScreen() {
    try {
      setLoading(true);
      await Promise.all([
        fetchTasks(),
        fetchStatuses(),
        fetchPriorities(),
        fetchCurrentUser(),
      ]);
      // Don't load all users initially, wait for search
    } catch (err) {
      console.error('Error initializing:', err);
      setError('Failed to load data');
    } finally {
      setLoading(false);
    }
  }

  async function fetchTasks() {
    try {
      const result = await AN_TasksService.getAll();
      const projTasks = (result.data || []).filter(t => t.Project?.Id === projectId);
      setTasks(projTasks);
    } catch (error) {
      console.error('Error fetching tasks:', error);
    }
  }

  async function fetchComments(taskId: number) {
    try {
      const result = await AN_CommentsService.getAll({ expand: ['Author0', 'Author'] });
      const taskComments = (result.data || []).filter(c => c.Task?.Id === taskId);
      console.log('Fetched comments:', taskComments);
      taskComments.forEach(c => console.log(`  Comment ID ${c.ID}: Author0=`, c.Author0, ', Author=', c.Author));
      setComments(taskComments);
    } catch (error) {
      console.error('Error fetching comments:', error);
    }
  }

  async function fetchStatuses() {
    try {
      const result = await AN_TasksService.getReferencedEntity('', 'Status');
      const dataArray = ((result.data as any)?.value || result.data) as StatusValue[];
      setStatuses(Array.isArray(dataArray) ? dataArray : []);
      console.log('Statuses loaded:', dataArray);
    } catch (error) {
      console.error('Error fetching statuses:', error);
    }
  }

  async function fetchPriorities() {
    try {
      const result = await AN_TasksService.getReferencedEntity('', 'Priority');
      const dataArray = ((result.data as any)?.value || result.data) as PriorityValue[];
      setPriorities(Array.isArray(dataArray) ? dataArray : []);
      console.log('Priorities loaded:', dataArray);
    } catch (error) {
      console.error('Error fetching priorities:', error);
    }
  }

  async function fetchCurrentUser() {
    try {
      const result = await Office365UsersService.MyProfile();
      console.log('Current user:', result);
      // Access the data property from the operation result
      const userData = (result as any)?.data || result;
      if (userData && userData.DisplayName) {
        const user: Author0Value = {
          "@odata.type": "#microsoft.graph.user",
          Claims: userData.UserPrincipalName || userData.Id || '',
          DisplayName: userData.DisplayName || '',
          Email: userData.Mail || '',
          Picture: '',
          Department: userData.Department || '',
          JobTitle: userData.JobTitle || '',
        };
        setCurrentUser(user);
      }
    } catch (error) {
      console.error('Error fetching current user:', error);
    }
  }

  async function fetchAssignToUsers(searchTerm: string = '') {
    try {
      const result = await Office365UsersService.SearchUser(searchTerm, 50);
      const users = (result.data || []).filter(user => user.DisplayName && user.Mail);
      setAssignToUsers(users);
      console.log('AssignTo users loaded:', users);
    } catch (error) {
      console.error('Error fetching assign to users:', error);
    }
  }

  function handleAddTask() {
    setEditingTask(null);
    setTaskForm({
      Title: '',
      Description: '',
      DueDate: '',
      Status: undefined,
      Priority: undefined,
      AssignTo: undefined,
      Project: undefined,
    });
    setShowTaskForm(true);
    setError(null);
  }

  function handleEditTask(task: AN_TasksRead) {
    setEditingTask(task);
    setTaskForm({
      Title: task.Title || '',
      Description: task.Description || '',
      DueDate: task.DueDate || '',
      Status: task.Status,
      Priority: task.Priority,
      AssignTo: task.AssignTo,
      Project: task.Project,
    });
    setShowTaskForm(true);
    setError(null);
  }

  async function handleTaskSubmit(e: React.FormEvent) {
    e.preventDefault();
    setError(null);
    
    try {
      // Build payload according to SharePoint API docs
      // Don't send fields with # in name, send complete objects instead
      const payload: any = {
        Title: taskForm.Title,
        Description: taskForm.Description,
        DueDate: taskForm.DueDate,
      };

      // Include referenced objects (complete objects, not IDs)
      if (taskForm.Status) {
        payload.Status = taskForm.Status;
      }
      if (taskForm.Priority) {
        payload.Priority = taskForm.Priority;
      }
      if (taskForm.AssignTo) {
        payload.AssignTo = taskForm.AssignTo;
      }
      
      // For new tasks, include the Project
      if (!editingTask) {
        const projValue: ProjectValue = {
          "@odata.type": "#Microsoft.Azure.Connectors.SharePoint.SPListExpandedReference",
          Id: projectId,
          Value: projectId.toString(),
        };
        payload.Project = projValue;
      }
      
      console.log('Saving task with payload:', JSON.stringify(payload, null, 2));
      
      if (editingTask) {
        const result = await AN_TasksService.update(editingTask.ID!.toString(), payload);
        console.log('Update result:', result);
        if (result.success) {
          await fetchTasks();
          setShowTaskForm(false);
          if (selectedTask?.ID === editingTask.ID) {
            handleTaskSelect(result.data!);
          }
        } else {
          setError(`Failed to update task: ${result.error?.message || 'Unknown error'}`);
        }
      } else {
        const result = await AN_TasksService.create(payload);
        console.log('Create result:', result);
        if (result.success) {
          await fetchTasks();
          setShowTaskForm(false);
        } else {
          setError(`Failed to create task: ${result.error?.message || 'Unknown error'}`);
        }
      }
      setTaskForm({
        Title: '',
        Description: '',
        DueDate: '',
        Status: undefined,
        Priority: undefined,
        AssignTo: undefined,
        Project: undefined,
      });
    } catch (error: any) {
      console.error('Error saving task:', error);
      setError(`Error: ${error.message || 'Failed to save task'}`);
    }
  }

  async function handleDeleteTask(taskId: number) {
    const taskToDelete = tasks.find(t => t.ID === taskId);
    setShowDeleteConfirm({ type: 'task', id: taskId, title: taskToDelete?.Title || 'Task' });
  }

  async function confirmDeleteTask() {
    if (!showDeleteConfirm || showDeleteConfirm.type !== 'task') return;
    try {
      await AN_TasksService.delete(showDeleteConfirm.id.toString());
      await fetchTasks();
      if (selectedTask?.ID === showDeleteConfirm.id) {
        setSelectedTask(null);
      }
      setShowDeleteConfirm(null);
    } catch (error: any) {
      setError(`Failed to delete task: ${error.message || 'Unknown error'}`);
      setShowDeleteConfirm(null);
    }
  }

  function handleTaskSelect(task: AN_TasksRead) {
    setSelectedTask(task);
    setEditingComment(null);
  }

  async function handleCommentSubmit(e: React.FormEvent) {
    e.preventDefault();
    if (!selectedTask) return;
    setError(null);

    try {
      if (editingComment) {
        const result = await AN_CommentsService.update(
          editingComment.ID!.toString(),
          { CommenText: commentText }
        );
        if (result.success) {
          await fetchComments(selectedTask.ID!);
          setEditingComment(null);
          setCommentText('');
        } else {
          setError(`Failed to update comment: ${result.error?.message || 'Unknown error'}`);
        }
      } else {
        if (!commentText.trim()) {
          setError('Comment cannot be empty');
          return;
        }
        
        if (!selectedTask || !selectedTask.ID) {
          setError('No task selected');
          return;
        }
        
        // Build payload according to SharePoint API docs
        // Send complete Task object, not Task#Id
        const taskObj: TaskValue = {
          "@odata.type": "#Microsoft.Azure.Connectors.SharePoint.SPListExpandedReference",
          Id: selectedTask.ID,
          Value: selectedTask.ID.toString(),
        };
        
        const payload = {
          CommenText: commentText,
          Task: taskObj,
          Created0: new Date().toISOString().split('T')[0], // Format YYYY-MM-DD
          Created: new Date().toISOString(),
          ...(currentUser && { Author0: currentUser }),
        };
        
        console.log('Saving comment with payload:', JSON.stringify(payload, null, 2));
        
        const result = await AN_CommentsService.create(payload);
        console.log('Comment result:', result);
        if (result.success) {
          await fetchComments(selectedTask.ID);
          setCommentText('');
        } else {
          setError(`Failed to add comment: ${result.error?.message || 'Unknown error'}`);
        }
      }
    } catch (error: any) {
      console.error('Error saving comment:', error);
      setError(`Error: ${error.message || 'Failed to save comment'}`);
    }
  }

  async function handleDeleteComment(commentId: number) {
    setShowDeleteConfirm({ type: 'comment', id: commentId, title: 'Comment' });
  }

  async function confirmDeleteComment() {
    if (!showDeleteConfirm || showDeleteConfirm.type !== 'comment') return;
    try {
      await AN_CommentsService.delete(showDeleteConfirm.id.toString());
      if (selectedTask) await fetchComments(selectedTask.ID!);
      setShowDeleteConfirm(null);
    } catch (error: any) {
      setError(`Failed to delete comment: ${error.message || 'Unknown error'}`);
      setShowDeleteConfirm(null);
    }
  }

  function userToAssignToValue(user: User): AssignToValue {
    return {
      "@odata.type": "#Microsoft.Azure.Connectors.SharePoint.SPListExpandedReference",
      Claims: user.UserPrincipalName || user.Id,
      DisplayName: user.DisplayName || '',
      Email: user.Mail || '',
      Picture: '',
      Department: user.Department || '',
      JobTitle: user.JobTitle || '',
    };
  }

  function startEditComment(comment: AN_CommentsRead) {
    setEditingComment(comment);
    setCommentText(comment.CommenText || '');
  }

  function cancelEditComment() {
    setEditingComment(null);
    setCommentText('');
  }

  if (loading) return <div className="loading">Loading tasks...</div>;

  return (
    <div className="task-screen">
      {error && <div className="error-banner">{error}</div>}
      
      <div className="tasks-container">
        <div className="tasks-section">
          <div className="tasks-header">
            <h2>Tasks</h2>
            <button onClick={handleAddTask} className="add-task-btn">+ New Task</button>
          </div>

          {showTaskForm && (
            <div className="task-form-container">
              <form onSubmit={handleTaskSubmit} className="task-form">
                <h3>{editingTask ? 'Edit Task' : 'Add New Task'}</h3>
                
                <input
                  type="text"
                  placeholder="Task Title *"
                  value={taskForm.Title}
                  onChange={e => setTaskForm({ ...taskForm, Title: e.target.value })}
                  required
                  className="form-input"
                />
                
                <textarea
                  placeholder="Description"
                  value={taskForm.Description}
                  onChange={e => setTaskForm({ ...taskForm, Description: e.target.value })}
                  className="form-textarea"
                  rows={2}
                />

                <select
                  value={taskForm.Status ? statuses.findIndex(s => s.Id === taskForm.Status?.Id) : -1}
                  onChange={e => {
                    const index = Number(e.target.value);
                    const status = index >= 0 ? statuses[index] : undefined;
                    setTaskForm({ ...taskForm, Status: status });
                  }}
                  className="form-input"
                >
                  <option value={-1}>Select Status</option>
                  {statuses.map((s, index) => <option key={s.Id} value={index}>{s.Value}</option>)}
                </select>

                <select
                  value={taskForm.Priority ? priorities.findIndex(p => p.Id === taskForm.Priority?.Id) : -1}
                  onChange={e => {
                    const index = Number(e.target.value);
                    const priority = index >= 0 ? priorities[index] : undefined;
                    setTaskForm({ ...taskForm, Priority: priority });
                  }}
                  className="form-input"
                >
                  <option value={-1}>Select Priority</option>
                  {priorities.map((p, index) => <option key={p.Id} value={index}>{p.Value}</option>)}
                </select>

                <div className="assign-to-container">
                  <input
                    type="text"
                    placeholder="Search and select user..."
                    value={assignToSearch}
                    onChange={async (e) => {
                      const searchTerm = e.target.value;
                      setAssignToSearch(searchTerm);
                      if (searchTerm.length > 2) {
                        await fetchAssignToUsers(searchTerm);
                      } else if (searchTerm.length === 0) {
                        setAssignToUsers([]);
                      }
                    }}
                    className="form-input"
                  />
                  {assignToUsers.length > 0 && assignToSearch && (
                    <div className="user-suggestions">
                      {assignToUsers.slice(0, 10).map(u => (
                        <div
                          key={u.Id}
                          className="user-suggestion"
                          onClick={() => {
                            setTaskForm({ ...taskForm, AssignTo: userToAssignToValue(u) });
                            setAssignToSearch(u.DisplayName || '');
                            setAssignToUsers([]);
                          }}
                        >
                          <div className="user-name">{u.DisplayName}</div>
                          <div className="user-email">{u.Mail}</div>
                        </div>
                      ))}
                    </div>
                  )}
                  {taskForm.AssignTo && (
                    <div className="selected-user">
                      Selected: {taskForm.AssignTo.DisplayName}
                      <button
                        type="button"
                        onClick={() => setTaskForm({ ...taskForm, AssignTo: undefined })}
                        className="clear-user-btn"
                      >
                        ×
                      </button>
                    </div>
                  )}
                </div>

                <input
                  type="date"
                  placeholder="Due Date"
                  value={taskForm.DueDate}
                  onChange={e => setTaskForm({ ...taskForm, DueDate: e.target.value })}
                  className="form-input"
                />

                <div className="form-buttons">
                  <button type="submit" className="submit-btn">{editingTask ? 'Update' : 'Create'}</button>
                  <button type="button" onClick={() => { setShowTaskForm(false); setTaskForm({ Title: '', Description: '', DueDate: '', Status: undefined, Priority: undefined, AssignTo: undefined, Project: undefined }); }} className="cancel-btn">Cancel</button>
                </div>
              </form>
            </div>
          )}

          <div className="tasks-list">
            {tasks.length === 0 ? (
              <p className="empty-state">No tasks yet. Create your first task!</p>
            ) : (
              tasks.map(task => (
                <div
                  key={task.ID}
                  className={`task-item ${selectedTask?.ID === task.ID ? 'active' : ''}`}
                  onClick={() => handleTaskSelect(task)}
                >
                  <div className="task-content">
                    <h4>{task.Title}</h4>
                    {task.Description && <p className="task-desc">{task.Description}</p>}
                    <div className="task-meta">
                      {task.Status && <span className="task-status" data-status={task.Status.Value}>{task.Status.Value}</span>}
                      {task.Priority && <span className="task-priority" data-priority={task.Priority.Value}>{task.Priority.Value}</span>}
                      {task.AssignTo?.DisplayName && <span className="task-assignto">{task.AssignTo.DisplayName}</span>}
                      {task.DueDate && <span className="task-date">{new Date(task.DueDate).toLocaleDateString()}</span>}
                    </div>
                  </div>
                  <div className="task-buttons">
                    <button
                      className="edit-task-btn"
                      onClick={(e) => { e.stopPropagation(); handleEditTask(task); }}
                    >
                      Edit
                    </button>
                    <button
                      className="delete-task-btn"
                      onClick={(e) => { e.stopPropagation(); handleDeleteTask(task.ID!); }}
                    >
                      Delete
                    </button>
                  </div>
                </div>
              ))
            )}
          </div>
        </div>

        <div className="comments-section">
          {selectedTask ? (
            <>
              <div className="comments-header">
                <h3>Comments</h3>
                <span className="task-title">{selectedTask.Title}</span>
              </div>

              <form onSubmit={handleCommentSubmit} className="comment-form">
                <textarea
                  placeholder="Add a comment..."
                  value={commentText}
                  onChange={e => setCommentText(e.target.value)}
                  className="comment-input"
                  rows={editingComment ? 3 : 2}
                />
                <div className="comment-form-buttons">
                  <button type="submit" className="comment-submit-btn">
                    {editingComment ? 'Update Comment' : 'Add Comment'}
                  </button>
                  {editingComment && (
                    <button type="button" className="cancel-btn" onClick={cancelEditComment}>
                      Cancel Edit
                    </button>
                  )}
                </div>
              </form>

              <div className="comments-list">
                {comments.length === 0 ? (
                  <p className="empty-state">No comments yet.</p>
                ) : (
                  comments.map(comment => (
                    <div key={comment.ID} className={`comment-item ${editingComment?.ID === comment.ID ? 'editing' : ''}`}>
                      <div className="comment-content">
                        <span className="comment-author">{comment.Author0?.DisplayName || comment.Author?.DisplayName || 'Anonymous'}</span>
                        <p className="comment-text">{comment.CommenText}</p>
                        <span className="comment-date">{new Date((comment.Created0 || comment.Created) || '').toLocaleDateString()}</span>
                      </div>
                      <div className="comment-actions">
                        <button
                          className="edit-comment-btn"
                          onClick={() => startEditComment(comment)}
                          title="Edit comment"
                        >
                          Edit
                        </button>
                        <button
                          className="delete-comment-btn"
                          onClick={() => handleDeleteComment(comment.ID!)}
                          title="Delete comment"
                        >
                          ✕
                        </button>
                      </div>
                    </div>
                  ))
                )}
              </div>
            </>
          ) : (
            <div className="comments-empty">
              <p>Select a task to view and add comments</p>
            </div>
          )}
        </div>
        
        {showDeleteConfirm && (
          <div className="delete-confirm-overlay">
            <div className="delete-confirm-modal">
              <h3>Confirm Deletion</h3>
              <p>Are you sure you want to delete this {showDeleteConfirm.type}?</p>
              {showDeleteConfirm.type === 'task' && (
                <p className="delete-item-title"><strong>{showDeleteConfirm.title}</strong></p>
              )}
              <div className="delete-confirm-buttons">
                <button 
                  className="delete-confirm-btn" 
                  onClick={showDeleteConfirm.type === 'task' ? confirmDeleteTask : confirmDeleteComment}
                >
                  Delete
                </button>
                <button 
                  className="delete-cancel-btn" 
                  onClick={() => setShowDeleteConfirm(null)}
                >
                  Cancel
                </button>
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
