<%@ Page Title="Canciones" Language="C#" MasterPageFile="~/Site.Master" AutoEventWireup="true" CodeBehind="Song.aspx.cs" Inherits="WebAppPoliMusicV3.Song" %>

<asp:Content ID="BodyContent" ContentPlaceHolderID="MainContent" runat="server">
    <style>
        .song-header { border-bottom: 1px solid #dee2e6; padding-bottom: 12px; margin-bottom: 20px; }
        .song-audio { width: 240px; max-width: 100%; height: 34px; }
        .song-table th { white-space: nowrap; }
        .song-form .form-control { max-width: 100%; }
    </style>

    <main>
        <div class="song-header d-flex flex-wrap justify-content-between align-items-end gap-2">
            <div>
                <h2 class="mb-0">Canciones</h2>
                <small class="text-muted">Sube, edita y escucha las canciones del catálogo de PoliMusic</small>
            </div>
            <span class="badge bg-secondary fs-6"><asp:Literal ID="litCount" runat="server"></asp:Literal></span>
        </div>

        <asp:Panel ID="pnlMessage" Visible="false" runat="server" role="alert">
            <asp:Label ID="lblMessage" runat="server"></asp:Label>
        </asp:Panel>

        <div class="row g-4">
            <div class="col-lg-4">
                <div class="card shadow-sm song-form">
                    <div class="card-header bg-dark text-white">
                        <asp:Literal ID="litFormTitle" runat="server" Text="Nueva canción"></asp:Literal>
                    </div>
                    <div class="card-body">
                        <asp:HiddenField ID="hfIdSong" Value="0" runat="server" />
                        <div class="mb-3">
                            <asp:Label AssociatedControlID="txtSongName" CssClass="form-label" runat="server">Nombre <span class="text-danger">*</span></asp:Label>
                            <asp:TextBox ID="txtSongName" runat="server" CssClass="form-control" MaxLength="50" placeholder="Nombre de la canción"></asp:TextBox>
                        </div>
                        <div class="mb-3">
                            <asp:Label AssociatedControlID="fupSong" CssClass="form-label" runat="server">Archivo MP3 <asp:Label ID="lblFileRequired" CssClass="text-danger" Text="*" runat="server"></asp:Label></asp:Label>
                            <asp:FileUpload ID="fupSong" runat="server" CssClass="form-control" accept=".mp3,audio/mpeg" />
                            <div class="form-text">Solo archivos .mp3, máximo 50 MB.</div>
                            <asp:Label ID="lblCurrentFile" CssClass="form-text d-block text-break" runat="server"></asp:Label>
                        </div>
                        <div class="d-flex gap-2">
                            <asp:Button ID="btnSave" runat="server" Text="Guardar" CssClass="btn btn-primary" OnClick="btnSave_Click" />
                            <asp:Button ID="btnCancel" runat="server" Text="Cancelar" CssClass="btn btn-outline-secondary" OnClick="btnCancel_Click" CausesValidation="false" />
                        </div>
                    </div>
                </div>
            </div>

            <div class="col-lg-8">
                <div class="table-responsive">
                    <asp:GridView ID="gvSongs" runat="server" AutoGenerateColumns="false" DataKeyNames="ID_SONG"
                        CssClass="table table-hover align-middle song-table" GridLines="None" HeaderStyle-CssClass="table-dark"
                        OnRowCommand="gvSongs_RowCommand" EmptyDataText="Todavía no hay canciones registradas.">
                        <Columns>
                            <asp:BoundField DataField="ID_SONG" HeaderText="#" />
                            <asp:TemplateField HeaderText="Nombre">
                                <ItemTemplate>
                                    <strong><%#: Eval("SONG_NAME") %></strong>
                                </ItemTemplate>
                            </asp:TemplateField>
                            <asp:TemplateField HeaderText="Escuchar">
                                <ItemTemplate>
                                    <audio class="song-audio" controls preload="none" src='<%#: ResolveUrl(Eval("SONG_PATH").ToString()) %>'></audio>
                                </ItemTemplate>
                            </asp:TemplateField>
                            <asp:BoundField DataField="PLAYS" HeaderText="Reproducciones" ItemStyle-CssClass="text-center" HeaderStyle-CssClass="text-center" />
                            <asp:TemplateField HeaderText="Acciones">
                                <ItemTemplate>
                                    <div class="d-flex gap-1">
                                        <asp:LinkButton ID="lnkEdit" runat="server" CommandName="EditSong" CommandArgument='<%# Eval("ID_SONG") %>'
                                            CssClass="btn btn-sm btn-outline-primary" CausesValidation="false">Editar</asp:LinkButton>
                                        <asp:LinkButton ID="lnkDelete" runat="server" CommandName="DeleteSong" CommandArgument='<%# Eval("ID_SONG") %>'
                                            CssClass="btn btn-sm btn-outline-danger" CausesValidation="false"
                                            OnClientClick="return confirm('¿Eliminar esta canción?');">Eliminar</asp:LinkButton>
                                    </div>
                                </ItemTemplate>
                            </asp:TemplateField>
                        </Columns>
                    </asp:GridView>
                </div>
            </div>
        </div>
    </main>
</asp:Content>
