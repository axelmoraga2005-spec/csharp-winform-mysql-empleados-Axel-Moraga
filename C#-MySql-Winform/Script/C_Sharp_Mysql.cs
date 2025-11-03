using System;
using System.Data;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

// Ajusta si tus namespaces reales son otros
using CapaNegocio;
using CapaEntidad;

namespace CapaPresentacion.UI
{
    public partial class Form1 : Form
    {
        // ======== CAMPOS PRIVADOS ========
        private readonly EmpleadoNegocio _negocio = new EmpleadoNegocio();
        private byte[] _fotoActual = null;        // Foto desde BD (modo edición)
        private bool _modoEdicion = false;        // true = actualizar
        private int _idEditando = 0;              // id en edición
        private bool _enAccion = false;           // guard anti-reentrada
        private bool _iniciado = false;           // para que Form1_Load no corra doble

        public Form1()
        {
            InitializeComponent();

            // Cableo seguro (si el diseñador ya lo hace, no habrá efectos por el guard _enAccion / _iniciado)
            this.Load += Form1_Load;

            btnGuardar.Click += btnGuardar_Click;
            btnEditar.Click += btnEditar_Click;
            btnEliminar.Click += btnEliminar_Click;
            btnActualizar.Click += btnActualizar_Click;

            btnCargarFoto.Click += btnCargarFoto_Click;
            linkFoto.LinkClicked += linkFoto_LinkClicked;

            dgvEmpleados.CellDoubleClick += dgvEmpleados_CellDoubleClick;
            dgvEmpleados.DataBindingComplete += dgvEmpleados_DataBindingComplete;
            dgvEmpleados.DataError += dgvEmpleados_DataError;   // <— evita cuadro de error GDI+
        }

        // =========================================================
        // =============== CICLO DE VIDA Y CONFIG ==================
        // =========================================================
        private void Form1_Load(object sender, EventArgs e)
        {
            if (_iniciado) return;   // si el diseñador también llama, evitamos correr 2 veces
            _iniciado = true;

            ConfigurarGrid();
            CargarEmpleados();   // <-- carga datos al abrir
            LimpiarCampos();
        }

        private void ConfigurarGrid()
        {
            dgvEmpleados.AutoGenerateColumns = true;
            dgvEmpleados.MultiSelect = false;
            dgvEmpleados.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            dgvEmpleados.ReadOnly = true;
            dgvEmpleados.RowHeadersVisible = false;
            dgvEmpleados.AllowUserToAddRows = false;
            dgvEmpleados.AllowUserToDeleteRows = false;
        }

        // =========================================================
        // ==================== CARGA Y LIMPIEZA ===================
        // =========================================================
        private void CargarEmpleados()
        {
            DataTable dt = _negocio.Listar();   // Debe devolver columnas: id, nombre, apellido, foto (varbinary)
            dgvEmpleados.DataSource = dt;

            // Encabezados legibles
            if (dgvEmpleados.Columns.Contains("id")) dgvEmpleados.Columns["id"].HeaderText = "Id";
            if (dgvEmpleados.Columns.Contains("nombre")) dgvEmpleados.Columns["nombre"].HeaderText = "Nombres";
            if (dgvEmpleados.Columns.Contains("apellido")) dgvEmpleados.Columns["apellido"].HeaderText = "Apellidos";

            // Oculto la columna binaria original 'foto'
            if (dgvEmpleados.Columns.Contains("foto"))
                dgvEmpleados.Columns["foto"].Visible = false;

            // Creo (si no existe) la columna visual de imagen "Foto" NO ENLAZADA
            if (!dgvEmpleados.Columns.Contains("Foto"))
            {
                var colImg = new DataGridViewImageColumn();
                colImg.Name = "Foto";
                colImg.HeaderText = "Foto";
                colImg.ImageLayout = DataGridViewImageCellLayout.Zoom;
                colImg.DataPropertyName = null;            // <— MUY IMPORTANTE: columna NO enlazada
                colImg.ReadOnly = true;                    // <— solo lectura
                colImg.ValueType = typeof(Image);          // <— para que el grid no intente convertir a bytes
                dgvEmpleados.Columns.Add(colImg);
            }
            else
            {
                // Si ya existe, aseguro que esté desenlazada y solo lectura
                var col = dgvEmpleados.Columns["Foto"] as DataGridViewImageColumn;
                if (col != null)
                {
                    col.DataPropertyName = null;
                    col.ReadOnly = true;
                    col.ValueType = typeof(Image);
                    col.ImageLayout = DataGridViewImageCellLayout.Zoom;
                }
            }

            // Muevo "Foto" al final SIEMPRE
            dgvEmpleados.Columns["Foto"].DisplayIndex = dgvEmpleados.Columns.Count - 1;

            // Poblamos las miniaturas de la foto ahora mismo
            PintarColumnaFoto();

            // Limpio selección para que no disparen validaciones molestas
            dgvEmpleados.ClearSelection();
        }

        private void dgvEmpleados_DataBindingComplete(object sender, DataGridViewBindingCompleteEventArgs e)
        {
            // Por si el DataSource se reasigna desde otro lado, garantizamos miniaturas y orden
            if (dgvEmpleados.Columns.Contains("foto"))
                dgvEmpleados.Columns["foto"].Visible = false;

            if (!dgvEmpleados.Columns.Contains("Foto"))
            {
                var colImg = new DataGridViewImageColumn();
                colImg.Name = "Foto";
                colImg.HeaderText = "Foto";
                colImg.ImageLayout = DataGridViewImageCellLayout.Zoom;
                colImg.DataPropertyName = null;   // <— NO enlazada
                colImg.ReadOnly = true;
                colImg.ValueType = typeof(Image);
                dgvEmpleados.Columns.Add(colImg);
            }
            else
            {
                var col = dgvEmpleados.Columns["Foto"] as DataGridViewImageColumn;
                if (col != null)
                {
                    col.DataPropertyName = null;
                    col.ReadOnly = true;
                    col.ValueType = typeof(Image);
                    col.ImageLayout = DataGridViewImageCellLayout.Zoom;
                }
            }

            dgvEmpleados.Columns["Foto"].DisplayIndex = dgvEmpleados.Columns.Count - 1;
            PintarColumnaFoto();
            dgvEmpleados.ClearSelection();
        }

        private void dgvEmpleados_DataError(object sender, DataGridViewDataErrorEventArgs e)
        {
            // Evita que el DGV muestre el cuadro de error predeterminado (GDI+, conversiones, etc.)
            e.ThrowException = false;
            e.Cancel = true;
        }

        private void PintarColumnaFoto()
        {
            if (!dgvEmpleados.Columns.Contains("foto")) return; // si la consulta no trae foto, salgo
            if (!dgvEmpleados.Columns.Contains("Foto")) return;

            foreach (DataGridViewRow row in dgvEmpleados.Rows)
            {
                Image img = null;
                try
                {
                    var bytes = row.Cells["foto"].Value as byte[];
                    if (bytes != null && bytes.Length > 0)
                    {
                        using (var ms = new MemoryStream(bytes))
                        {
                            // No usamos Save() ni conversiones de ida y vuelta; solo creamos la Image
                            img = Image.FromStream(ms);
                        }
                    }
                }
                catch
                {
                    img = null;
                }
                row.Cells["Foto"].Value = img;
            }
        }

        private void LimpiarCampos()
        {
            _modoEdicion = false;
            _idEditando = 0;
            txtId.Value = 0;
            txtNombre.Clear();
            txtApellido.Clear();
            _fotoActual = null;
            picFoto.Image = null;

            dgvEmpleados.ClearSelection();
            txtNombre.Focus();
        }

        // =========================================================
        // ===================== VALIDACIÓN ========================
        // =========================================================
        private enum Accion { Crear, Editar }

        private bool TryValidar(Accion accion, out string mensaje)
        {
            mensaje = null;

            if (string.IsNullOrWhiteSpace(txtNombre.Text))
            {
                mensaje = "El nombre es obligatorio.";
                return false;
            }
            if (string.IsNullOrWhiteSpace(txtApellido.Text))
            {
                mensaje = "El apellido es obligatorio.";
                return false;
            }

            bool tieneFotoNueva = picFoto.Image != null;
            bool tieneFotoGuardada = _fotoActual != null;

            if (accion == Accion.Crear && !tieneFotoNueva)
            {
                mensaje = "La foto es obligatoria para crear un empleado.";
                return false;
            }
            if (accion == Accion.Editar && !(tieneFotoNueva || tieneFotoGuardada))
            {
                mensaje = "Este empleado no tiene foto. Cargue una foto antes de editar.";
                return false;
            }
            return true;
        }

        private byte[] ObtenerFotoParaGuardar()
        {
            if (picFoto.Image != null)
            {
                using (var ms = new MemoryStream())
                {
                    // JPEG da buen equilibrio peso/calidad
                    picFoto.Image.Save(ms, System.Drawing.Imaging.ImageFormat.Jpeg);
                    return ms.ToArray();
                }
            }
            return _fotoActual; // si no hay nueva, usamos la existente en edición
        }

        // =========================================================
        // ======================= BOTONES =========================
        // =========================================================
        private void btnActualizar_Click(object sender, EventArgs e)
        {
            if (_enAccion) return; _enAccion = true;
            try
            {
                CargarEmpleados();
            }
            finally { _enAccion = false; }
        }

        private void CargarFoto()
        {
            if (_enAccion) return; _enAccion = true;
            try
            {
                using (var ofd = new OpenFileDialog())
                {
                    ofd.Title = "Seleccionar foto";
                    ofd.Filter = "Imágenes|*.jpg;*.jpeg;*.png;*.bmp";
                    if (ofd.ShowDialog() == DialogResult.OK)
                    {
                        picFoto.Image = Image.FromFile(ofd.FileName);
                    }
                }
            }
            finally { _enAccion = false; }
        }

        private void btnCargarFoto_Click(object sender, EventArgs e) => CargarFoto();
        private void linkFoto_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e) => CargarFoto();

        private void dgvEmpleados_CellDoubleClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex < 0) return;
            var fila = dgvEmpleados.Rows[e.RowIndex];
            LlenarControlesDesdeFila(fila);
        }

        private void btnEditar_Click(object sender, EventArgs e)
        {
            if (_enAccion) return; _enAccion = true;
            try
            {
                var fila = GetFilaSeleccionadaOrNull();
                if (fila == null)
                {
                    MessageBox.Show("Seleccione un registro en la tabla.", "Aviso", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                LlenarControlesDesdeFila(fila);
            }
            finally { _enAccion = false; }
        }

        private void btnGuardar_Click(object sender, EventArgs e)
        {
            if (_enAccion) return; _enAccion = true;
            try
            {
                if (_modoEdicion)
                {
                    string msg;
                    if (!TryValidar(Accion.Editar, out msg))
                    {
                        MessageBox.Show(msg, "Validación", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    if (MessageBox.Show("¿Desea actualizar este empleado?", "Confirmar edición",
                        MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                        return;

                    var emp = new Empleado
                    {
                        Id = _idEditando,
                        Nombre = txtNombre.Text.Trim(),
                        Apellido = txtApellido.Text.Trim(),
                        Foto = ObtenerFotoParaGuardar()
                    };

                    bool ok = _negocio.Actualizar(emp);
                    if (ok)
                    {
                        MessageBox.Show("Empleado actualizado.", "Información", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        CargarEmpleados();
                        LimpiarCampos();
                        return;
                    }
                    else
                    {
                        MessageBox.Show("No se pudo actualizar el empleado.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                }
                else
                {
                    string msg;
                    if (!TryValidar(Accion.Crear, out msg))
                    {
                        MessageBox.Show(msg, "Validación", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }

                    var emp = new Empleado
                    {
                        Nombre = txtNombre.Text.Trim(),
                        Apellido = txtApellido.Text.Trim(),
                        Foto = ObtenerFotoParaGuardar()
                    };

                    bool ok = _negocio.Insertar(emp);
                    if (ok)
                    {
                        MessageBox.Show("Empleado creado.", "Información", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        CargarEmpleados();
                        LimpiarCampos();
                        return;
                    }
                    else
                    {
                        MessageBox.Show("No se pudo crear el empleado.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error al guardar: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally { _enAccion = false; }
        }

        private void btnEliminar_Click(object sender, EventArgs e)
        {
            if (_enAccion) return; _enAccion = true;
            try
            {
                int id = (int)txtId.Value;

                if (id <= 0)
                {
                    var fila = GetFilaSeleccionadaOrNull();
                    if (fila != null) id = Convert.ToInt32(fila.Cells["id"].Value);
                }

                if (id <= 0)
                {
                    MessageBox.Show("Seleccione un registro en la tabla.", "Aviso", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }

                if (MessageBox.Show("¿Desea eliminar este empleado?", "Confirmar eliminación",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                    return;

                bool ok = _negocio.Eliminar(id);
                if (ok)
                {
                    MessageBox.Show("Empleado eliminado.", "Información", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    CargarEmpleados();
                    LimpiarCampos();
                    return;
                }
                else
                {
                    MessageBox.Show("No se pudo eliminar el empleado.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error al eliminar: " + ex.Message, "Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally { _enAccion = false; }
        }

        // =========================================================
        // =================== HELPERS DE SELECCIÓN ================
        // =========================================================
        private DataGridViewRow GetFilaSeleccionadaOrNull()
        {
            if (dgvEmpleados.CurrentRow != null && dgvEmpleados.CurrentRow.Index >= 0)
                return dgvEmpleados.CurrentRow;
            if (dgvEmpleados.SelectedRows.Count > 0)
                return dgvEmpleados.SelectedRows[0];
            return null;
        }

        private void LlenarControlesDesdeFila(DataGridViewRow fila)
        {
            txtId.Value = Convert.ToInt32(fila.Cells["id"].Value);
            txtNombre.Text = Convert.ToString(fila.Cells["nombre"].Value);
            txtApellido.Text = Convert.ToString(fila.Cells["apellido"].Value);

            _fotoActual = null;
            picFoto.Image = null;

            if (dgvEmpleados.Columns.Contains("foto"))
            {
                var bytes = fila.Cells["foto"].Value as byte[];
                _fotoActual = bytes;
                if (bytes != null)
                {
                    try
                    {
                        using (var ms = new MemoryStream(bytes))
                            picFoto.Image = Image.FromStream(ms);
                    }
                    catch { picFoto.Image = null; }
                }
            }

            _modoEdicion = true;
            _idEditando = (int)txtId.Value;
            txtNombre.Focus();
        }
    }
}